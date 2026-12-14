import {
  copyFileSync,
  existsSync,
  mkdirSync,
  readFileSync,
  readSync,
  renameSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { homedir } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { AI_PROVIDER_ADAPTERS, sanitizeBaseUrl, type AiProviderId } from '@onedesk/ai-provider'
import { aiSettingsPath } from '../cloud'
import { flagBool, type ParsedArgs } from '../args'
import type { CommandContext, CommandDef } from '../registry'
import { CliError, EXIT, type Warning } from '../result'
import { didYouMean } from '../suggest'

const KNOWN_PROVIDERS = Object.keys(AI_PROVIDER_ADAPTERS) as AiProviderId[]

/**
 * Non-interactive Settings → AI: merge a JSON fragment (the ai-settings.json
 * shape the app reads) into the settings file in the shell's userData
 * directory — read-modify-write, unknown keys in the file survive, an
 * unreachable fragment exits 1 with a stable reason instead of half-writing.
 * The app picks the file up on its next launch or settings read; no restart
 * signal is needed because the app re-reads on every AI call.
 */
export const configCommand: CommandDef = {
  name: 'config',
  summary:
    'Merge-write OneDesk settings (AI provider, keys, models, custom endpoints) from a JSON fragment, non-interactively.',
  usage: 'config apply <file.json | -> [--stdin]',
  options: [
    { name: 'stdin', description: 'read the settings fragment from stdin instead of a file' },
  ],
  async run(args, ctx) {
    const sub = args.positionals[0] ?? 'apply'
    if (sub !== 'apply') {
      throw new CliError(
        EXIT.usage,
        `unknown config subcommand: ${sub}`,
        { supported: ['apply'] },
        {
          reason: 'invalid_argument',
          suggestion: didYouMean(sub, ['apply'])
            ? `did you mean \`${didYouMean(sub, ['apply'])}\`?`
            : 'use `onedesk config apply <file.json>`',
        },
      )
    }
    return apply(args, ctx)
  },
}

function readFragment(args: ParsedArgs): unknown {
  const fromStdin = flagBool(args, 'stdin') || args.positionals[1] === '-'
  let text: string
  if (fromStdin) {
    text = readStdin()
  } else {
    const file = args.positionals[1]
    if (!file) {
      throw new CliError(EXIT.usage, 'config apply needs a JSON file or --stdin', undefined, {
        reason: 'missing_argument',
        suggestion: 'write the settings fragment to a file, or pipe it with --stdin',
      })
    }
    if (!existsSync(file)) {
      throw new CliError(
        EXIT.file,
        `no such file: ${file}`,
        { path: file },
        { reason: 'file_not_found' },
      )
    }
    text = readFileSync(file, 'utf-8')
  }
  try {
    return JSON.parse(text)
  } catch (err) {
    throw new CliError(
      EXIT.usage,
      `the fragment is not valid JSON: ${(err as Error).message}`,
      {
        source: fromStdin ? 'stdin' : 'file',
      },
      { reason: 'invalid_json' },
    )
  }
}

function readStdin(): string {
  // fd 0 read synchronously in 64 KiB chunks: the command runs to completion,
  // so no event loop is needed for a piped fragment
  const buf = Buffer.alloc(65_536)
  const chunks: Buffer[] = []
  let n: number
  for (;;) {
    try {
      n = readSync(0, buf, 0, buf.length, null)
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code === 'EAGAIN') continue
      break
    }
    if (n <= 0) break
    chunks.push(Buffer.from(buf.subarray(0, n)))
  }
  return Buffer.concat(chunks).toString('utf-8')
}

function apply(args: ParsedArgs, ctx: CommandContext) {
  const fragment = readFragment(args)
  const path = aiSettingsPath(ctx.env)
  validateFragment(fragment)
  let existing: Record<string, unknown> = {}
  if (existsSync(path)) {
    try {
      const parsed: unknown = JSON.parse(readFileSync(path, 'utf-8'))
      if (typeof parsed === 'object' && parsed !== null && !Array.isArray(parsed)) {
        existing = parsed as Record<string, unknown>
      } else {
        ctx.warn(corruptWarning(path))
      }
    } catch {
      ctx.warn(corruptWarning(path))
    }
  }
  const merged = deepMerge(existing, fragment as Record<string, unknown>)
  checkMerged(merged)
  const mode = existsSync(path) ? statSync(path).mode & 0o7777 : 0o600
  atomicWrite(path, JSON.stringify(merged, null, 2) + '\n', mode)
  // entry 99's tail: the same bytes land in the ~/.OneDesk plaintext mirror
  // the app maintains, so an agent reading either path sees what was applied
  const mirrorPath = mirrorToHome(path, ctx)
  const secrets = maskSecrets(merged)
  const detail: Record<string, unknown> = {
    path,
    ...(mirrorPath ? { mirror: mirrorPath } : {}),
    provider: String(merged.provider ?? ''),
    changed: changedProviderIds(fragment as Record<string, unknown>),
    ...(Object.keys(secrets).length > 0 ? { api_keys: secrets } : {}),
  }
  return {
    summary: `wrote ${path}${mirrorPath ? ` and ${mirrorPath}` : ''} (provider: ${String(merged.provider ?? '?')})`,
    detail,
  }
}

/**
 * Where `config apply` refreshes the ~/.OneDesk mirror of the settings file
 * it just wrote. Best-effort by the mirror's contract: a failed copy never
 * fails the apply, it just goes unnamed in `detail`. An existing mirror
 * entry is unlinked first and replaced by a plain copy (never a link the
 * first write would replace).
 *
 * `ONEDESK_CONFIG_MIRROR_DIR` overrides the location (the same hook the app's
 * mirror honors, read from `ctx.env` first so an embedded caller with a
 * substituted environment can redirect it); otherwise the default is
 * `~/.OneDesk` under the invocation's home. `HOME` is resolved per invocation
 * like every other userData path.
 */
export function mirrorToHome(path: string, ctx: CommandContext): string | undefined {
  try {
    const home = ctx.env.HOME || ctx.env.USERPROFILE || homedir()
    const dir =
      ctx.env.ONEDESK_CONFIG_MIRROR_DIR ||
      process.env.ONEDESK_CONFIG_MIRROR_DIR ||
      join(home, '.OneDesk')
    mkdirSync(dir, { recursive: true })
    const mirrorPath = join(dir, basename(path))
    try {
      unlinkSync(mirrorPath)
    } catch {
      /* absent — nothing to replace */
    }
    copyFileSync(path, mirrorPath)
    return mirrorPath
  } catch (error) {
    // diagnostics only: the apply itself already landed
    ctx.log(`mirror of ${basename(path)} skipped: ${(error as Error)?.message ?? error}`)
    return undefined
  }
}

function corruptWarning(path: string): Warning {
  return {
    code: 'settings_corrupt',
    message: `${path} could not be parsed and was replaced by the fragment alone`,
    suggestion:
      'the previous settings are gone; re-add anything you need from the app Settings pane',
  }
}

/** The fragment's own shape, checked before anything touches the disk. */
function validateFragment(fragment: unknown): void {
  if (typeof fragment !== 'object' || fragment === null || Array.isArray(fragment)) {
    throw new CliError(
      EXIT.usage,
      'the settings fragment must be a JSON object',
      { got: typeof fragment },
      {
        reason: 'invalid_settings',
        suggestion:
          'send { "provider": "…", "providers": { "…": { "model": "…" } } } or a partial of it',
      },
    )
  }
  const raw = fragment as Record<string, unknown>
  if ('provider' in raw && raw.provider !== undefined) {
    if (
      typeof raw.provider !== 'string' ||
      !KNOWN_PROVIDERS.includes(raw.provider as AiProviderId)
    ) {
      throw new CliError(
        EXIT.usage,
        `unknown provider: ${String(raw.provider)}`,
        {
          provider: raw.provider,
        },
        {
          reason: 'invalid_settings',
          suggestion: didYouMean(String(raw.provider), KNOWN_PROVIDERS)
            ? `did you mean \`${didYouMean(String(raw.provider), KNOWN_PROVIDERS)}\`?`
            : `pick one of: ${KNOWN_PROVIDERS.join(', ')}`,
        },
      )
    }
  }
  if ('providers' in raw && raw.providers !== undefined) {
    if (
      typeof raw.providers !== 'object' ||
      raw.providers === null ||
      Array.isArray(raw.providers)
    ) {
      throw new CliError(
        EXIT.usage,
        "the fragment's providers must be an object keyed by provider id",
        undefined,
        {
          reason: 'invalid_settings',
        },
      )
    }
    for (const [id, config] of Object.entries(raw.providers as Record<string, unknown>)) {
      if (!KNOWN_PROVIDERS.includes(id as AiProviderId)) {
        throw new CliError(
          EXIT.usage,
          `unknown provider id: ${id}`,
          { provider: id },
          {
            reason: 'invalid_settings',
            suggestion: didYouMean(id, KNOWN_PROVIDERS)
              ? `did you mean \`${didYouMean(id, KNOWN_PROVIDERS)}\`?`
              : `pick one of: ${KNOWN_PROVIDERS.join(', ')}`,
          },
        )
      }
      validateProviderConfig(id, config)
    }
  }
  if (Array.isArray(raw.customEndpoints)) {
    for (const [i, entry] of raw.customEndpoints.entries()) {
      if (typeof entry !== 'object' || entry === null || Array.isArray(entry)) {
        throw new CliError(EXIT.usage, `customEndpoints[${i}] must be an object`, undefined, {
          reason: 'invalid_settings',
        })
      }
      const e = entry as Record<string, unknown>
      if (typeof e.id !== 'string' || !e.id.trim()) {
        throw new CliError(EXIT.usage, `customEndpoints[${i}] needs an id`, undefined, {
          reason: 'invalid_settings',
        })
      }
      if (typeof e.baseUrl !== 'string' || sanitizeBaseUrl(e.baseUrl) === undefined) {
        throw new CliError(
          EXIT.usage,
          `customEndpoints[${i}] (${String(e.id)}) needs an http(s) baseUrl`,
          { endpoint: e.id },
          { reason: 'invalid_settings' },
        )
      }
    }
  }
}

function validateProviderConfig(id: string, config: unknown): void {
  if (typeof config !== 'object' || config === null || Array.isArray(config)) {
    throw new CliError(
      EXIT.usage,
      `providers.${id} must be an object`,
      { provider: id },
      {
        reason: 'invalid_settings',
      },
    )
  }
  const raw = config as Record<string, unknown>
  if (raw.baseUrl !== undefined && raw.baseUrl !== null && raw.baseUrl !== '') {
    if (typeof raw.baseUrl !== 'string' || sanitizeBaseUrl(raw.baseUrl) === undefined) {
      throw new CliError(
        EXIT.usage,
        `providers.${id}.baseUrl is not an http(s) URL`,
        { provider: id },
        {
          reason: 'invalid_settings',
        },
      )
    }
  }
}

/**
 * The merged file must be a settings object the app can use: a known
 * `provider`, and that provider carrying a model, a nested profile, or a
 * custom endpoint with a model. Missing pieces name themselves.
 */
function checkMerged(merged: Record<string, unknown>): void {
  const provider = merged.provider
  if (typeof provider !== 'string' || !KNOWN_PROVIDERS.includes(provider as AiProviderId)) {
    throw new CliError(
      EXIT.usage,
      'the merged settings carry no usable provider',
      {
        provider: provider ?? null,
      },
      {
        reason: 'invalid_settings',
        suggestion: 'send { "provider": "…", "providers": { "…": { "model": "…" } } }',
      },
    )
  }
  const providers = merged.providers
  const config =
    typeof providers === 'object' && providers !== null
      ? (providers as Record<string, unknown>)[provider]
      : undefined
  const hasModel =
    typeof (config as Record<string, unknown> | undefined)?.model === 'string' &&
    ((config as Record<string, unknown> | undefined)?.model as string).trim() !== ''
  const hasProfile =
    typeof (config as Record<string, unknown> | undefined)?.profile === 'object' &&
    (config as Record<string, unknown> | undefined)?.profile !== null
  const endpointId = merged.customEndpoint
  const endpoints = Array.isArray(merged.customEndpoints) ? merged.customEndpoints : []
  const endpoint =
    typeof endpointId === 'string'
      ? endpoints.find((e): e is Record<string, unknown> => {
          return (
            typeof e === 'object' && e !== null && (e as Record<string, unknown>).id === endpointId
          )
        })
      : undefined
  const hasEndpointModel =
    typeof endpoint?.model === 'string' && (endpoint?.model as string).trim() !== ''
  if (!hasModel && !hasProfile && !(provider === 'custom' && hasEndpointModel)) {
    throw new CliError(
      EXIT.usage,
      `provider ${provider} needs a model`,
      { provider },
      {
        reason: 'invalid_settings',
        suggestion:
          provider === 'custom'
            ? 'set providers.custom.model, or a customEndpoint entry with model plus customEndpoint naming its id'
            : `send { "providers": { "${provider}": { "model": "…" } } }`,
      },
    )
  }
}

/** Recursive object merge; arrays and scalars in the fragment replace what is there. */
export function deepMerge(
  base: Record<string, unknown>,
  patch: Record<string, unknown>,
): Record<string, unknown> {
  const out: Record<string, unknown> = { ...base }
  for (const [key, value] of Object.entries(patch)) {
    const prev = out[key]
    if (isPlainObject(prev) && isPlainObject(value)) {
      out[key] = deepMerge(prev, value)
    } else {
      out[key] = value
    }
  }
  return out
}

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}

/** Provider ids the fragment itself touched: the providers block it sends, its
 *  chosen provider, its endpoint ids. */
function changedProviderIds(fragment: Record<string, unknown>): string[] {
  const ids = new Set<string>()
  if (isPlainObject(fragment.providers))
    for (const id of Object.keys(fragment.providers)) ids.add(id)
  if (typeof fragment.provider === 'string') ids.add(fragment.provider)
  if (Array.isArray(fragment.customEndpoints)) {
    for (const e of fragment.customEndpoints) {
      if (isPlainObject(e) && typeof e.id === 'string') ids.add(String(e.id))
    }
  }
  return [...ids].sort()
}

const SECRET_KEY = /^(api[-_]?key|token|secret)$/i

/** `{ "providers.custom.apiKey": "••••abcd" }` for every secret the merged file carries — masked, never the bytes. */
function maskSecrets(merged: Record<string, unknown>): Record<string, string> {
  const out: Record<string, string> = {}
  const visit = (obj: Record<string, unknown> | unknown[], prefix: string) => {
    for (const [key, value] of Object.entries(obj)) {
      if (typeof value === 'string' && SECRET_KEY.test(key)) {
        if (value.trim()) out[`${prefix}${key}`] = maskSecret(value)
        continue
      }
      if (Array.isArray(value)) visit(value, `${prefix}${key}.`)
      else if (isPlainObject(value)) visit(value, `${prefix}${key}.`)
    }
  }
  visit(merged, '')
  return out
}

export function maskSecret(value: string): string {
  const trimmed = value.trim()
  if (trimmed.length <= 4) return '••••'
  return `••••${trimmed.slice(-4)}`
}

/** Same-directory temp file + rename: a reader never sees a half-written settings file. */
function atomicWrite(path: string, content: string, mode: number): void {
  const dir = dirname(path)
  if (!existsSync(dir)) mkdirSync(dir, { recursive: true })
  const tmp = join(dir, `.ai-settings.json.tmp-${process.pid}`)
  writeFileSync(tmp, content, { mode })
  renameSync(tmp, path)
}
