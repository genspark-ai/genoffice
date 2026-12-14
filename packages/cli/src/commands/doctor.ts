import { mkdtempSync, existsSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { homedir, tmpdir } from 'node:os'
import { join } from 'node:path'
import { aiSettingsPath } from '../cloud'
import {
  compareVersions,
  installedApp,
  parseUpdateFeed,
  channelFileName,
  feedBaseUrl,
} from '../update-feed'
import type { CommandContext, CommandDef } from '../registry'
import { CliError, EXIT } from '../result'
import { VERSION } from '../cli'

export type DoctorStatus = 'ok' | 'warn' | 'fail'

export interface DoctorStep {
  name: 'cli' | 'app' | 'config' | 'mirror' | 'smoke'
  status: DoctorStatus
  /** stable machine-readable outcome code */
  code: string
  message: string
  suggestion?: string
  detail?: Record<string, unknown>
}

const SMOKE_MARKDOWN = '# OneDesk smoke test\n\nIf you can read this, the document engines work.\n'

/**
 * One JSON report answering "is OneDesk usable on this machine": the CLI is
 * here and current, the app is installed and (when the feed is reachable) up
 * to date, the AI settings exist with a usable provider/model (secrets
 * masked), the ~/.OneDesk mirror matches when the app maintains one, and a
 * throwaway docx goes through create + check to prove the engines run. An
 * agent runs this once after install and reads `detail.overall`; any `fail`
 * step exits 4 with its own `code` and `suggestion`.
 */
export const doctorCommand: CommandDef = {
  name: 'doctor',
  summary:
    'Self-check the whole setup: CLI, app (present and current), AI config (masked), the ~/.OneDesk mirror, and a throwaway document.',
  usage: 'doctor',
  async run(_args, ctx) {
    const steps: DoctorStep[] = []
    steps.push(cliStep())
    steps.push(await appStep(ctx))
    steps.push(configStep(ctx))
    steps.push(mirrorStep(ctx))
    steps.push(await smokeStep(ctx))
    const failed = steps.filter((s) => s.status === 'fail')
    const warned = steps.filter((s) => s.status === 'warn')
    const detail = {
      overall: failed.length === 0,
      version: VERSION,
      steps,
    }
    if (failed.length > 0) {
      const first = failed[0]!
      throw new CliError(
        EXIT.app,
        `doctor: ${failed.length} check${failed.length > 1 ? 's' : ''} failed (first: ${first.code})`,
        detail,
        {
          reason: 'doctor_failed',
          suggestion: first.suggestion ?? `see detail.steps[].suggestion for each failed check`,
        },
      )
    }
    return {
      summary:
        warned.length > 0
          ? `all checks passed, ${warned.length} warning${warned.length > 1 ? 's' : ''} (see detail.steps)`
          : 'all checks passed',
      detail,
    }
  },
}

function cliStep(): DoctorStep {
  return {
    name: 'cli',
    status: 'ok',
    code: 'cli_present',
    message: `onedesk CLI ${VERSION} runs`,
    detail: { version: VERSION },
  }
}

async function appStep(ctx: CommandContext): Promise<DoctorStep> {
  const app = installedApp(process.platform, ctx.env)
  if (!app.path || app.version === null) {
    return {
      name: 'app',
      status: 'fail',
      code: 'app_missing',
      message: 'the OneDesk app is not installed',
      suggestion:
        'run `onedesk install` (or the install.sh bootstrap on a machine with no CLI yet)',
    }
  }
  let latest: string | null = null
  let feedCode = 'feed_checked'
  let feedMessage = `the feed carries OneDesk ${'…'}`
  try {
    const yml = await fetchText(
      `${feedBaseUrl(ctx.env)}/${channelFileName(process.platform)}`,
      8000,
    )
    const channel = parseUpdateFeed(yml)
    latest = channel?.version ?? null
    if (!latest) feedCode = 'feed_unparsed'
    else feedMessage = `the feed carries OneDesk ${latest}`
  } catch {
    feedCode = 'feed_unreachable'
    feedMessage = 'the update feed could not be reached; the version comparison was skipped'
  }
  if (latest && compareVersions(app.version, latest) < 0) {
    return {
      name: 'app',
      status: 'warn',
      code: 'app_outdated',
      message: `OneDesk ${app.version} is installed; the feed carries ${latest}`,
      suggestion: 'run `onedesk install` to upgrade',
      detail: { path: app.path, version: app.version, latest },
    }
  }
  return {
    name: 'app',
    status: 'ok',
    code: 'app_current',
    message: `OneDesk ${app.version} installed${latest ? ' and current' : ''}`,
    detail: {
      path: app.path,
      version: app.version,
      ...(latest ? { latest } : {}),
      feed: { code: feedCode, message: feedMessage },
    },
  }
}

function configStep(ctx: CommandContext): DoctorStep {
  const path = aiSettingsPath(ctx.env)
  if (!existsSync(path)) {
    return {
      name: 'config',
      status: 'fail',
      code: 'config_missing',
      message: `no AI settings at ${path}`,
      suggestion:
        'run `onedesk config apply <file.json>` with a provider, model and key (see the skill)',
      detail: { path },
    }
  }
  let settings: Record<string, unknown>
  try {
    const parsed: unknown = JSON.parse(readFileSync(path, 'utf-8'))
    if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed))
      throw new Error('shape')
    settings = parsed as Record<string, unknown>
  } catch {
    return {
      name: 'config',
      status: 'fail',
      code: 'config_unreadable',
      message: `${path} could not be parsed`,
      suggestion: 're-write it with `onedesk config apply <file.json>`',
      detail: { path },
    }
  }
  const provider = typeof settings.provider === 'string' ? settings.provider : ''
  const providers =
    typeof settings.providers === 'object' && settings.providers !== null
      ? (settings.providers as Record<string, unknown>)
      : {}
  const config = providers[provider] as Record<string, unknown> | undefined
  const model = typeof config?.model === 'string' ? (config.model as string) : ''
  const apiKey = typeof config?.apiKey === 'string' ? (config.apiKey as string) : ''
  const needsKey = provider !== '' && provider !== 'onedesk' && provider !== 'codex'
  const problems: string[] = []
  if (!provider) problems.push('provider')
  if (!model) problems.push('model')
  if (needsKey && !apiKey) problems.push('apiKey')
  if (problems.length > 0) {
    return {
      name: 'config',
      status: 'fail',
      code: 'config_incomplete',
      message: `${path} configures provider ${provider} but is missing: ${problems.join(', ')}`,
      suggestion: 'fill the gap with `onedesk config apply <file.json>`',
      detail: {
        path,
        provider,
        model: model || null,
        ...(apiKey ? { api_key_masked: mask(apiKey) } : {}),
      },
    }
  }
  return {
    name: 'config',
    status: 'ok',
    code: 'config_present',
    message: `provider ${provider} configured`,
    detail: {
      path,
      provider,
      model: model || null,
      ...(apiKey ? { api_key_masked: mask(apiKey) } : {}),
      ...(config?.baseUrl ? { base_url: config.baseUrl } : {}),
    },
  }
}

/**
 * The ~/.OneDesk plaintext mirror: the app's config mirror (the sibling
 * feature) writes the same ai-settings bytes there. Present and equal is
 * good; equal-or-stale is a warning; absent is expected on builds whose
 * mirror write has not shipped yet, so never a failure.
 */
function mirrorStep(ctx: CommandContext): DoctorStep {
  const mirror = join(ctx.env.HOME || homedir(), '.OneDesk', 'ai-settings.json')
  const source = aiSettingsPath(ctx.env)
  if (!existsSync(source)) {
    return {
      name: 'mirror',
      status: 'warn',
      code: 'mirror_skipped',
      message: 'no settings to mirror yet',
      suggestion: 'configure with `onedesk config apply` first',
      detail: { mirror },
    }
  }
  if (!existsSync(mirror)) {
    return {
      name: 'mirror',
      status: 'warn',
      code: 'mirror_absent',
      message: `${mirror} does not exist`,
      suggestion:
        'the app writes it once a OneDesk with the config mirror has run; not required for the CLI',
      detail: { mirror },
    }
  }
  try {
    const same = readFileSync(mirror, 'utf-8').trim() === readFileSync(source, 'utf-8').trim()
    return same
      ? {
          name: 'mirror',
          status: 'ok',
          code: 'mirror_synced',
          message: `${mirror} matches the settings file`,
          detail: { mirror },
        }
      : {
          name: 'mirror',
          status: 'warn',
          code: 'mirror_differs',
          message: `${mirror} differs from ${source}`,
          suggestion:
            'the app re-syncs it on its next settings write; re-run `onedesk config apply` to refresh',
          detail: { mirror },
        }
  } catch {
    return {
      name: 'mirror',
      status: 'warn',
      code: 'mirror_unreadable',
      message: `${mirror} could not be read`,
      detail: { mirror },
    }
  }
}

async function smokeStep(ctx: CommandContext): Promise<DoctorStep> {
  const dir = mkdtempSync(join(tmpdir(), 'onedesk-doctor-'))
  const docx = join(dir, 'smoke.docx')
  try {
    const { runCli } = await import('../cli')
    const io = { stdout: () => {}, stderr: () => {} }
    const env = { ...ctx.env, ONEDESK_AUDIT_LOG: 'off' }
    writeFileSync(join(dir, 'smoke.md'), SMOKE_MARKDOWN)
    const created = await runCli(
      ['create', '--type', 'docx', '--from', join(dir, 'smoke.md'), '--out', docx],
      { env, io, cwd: dir },
    )
    if (created !== EXIT.ok || !existsSync(docx)) {
      return {
        name: 'smoke',
        status: 'fail',
        code: 'smoke_create_failed',
        message: 'the engines could not create the throwaway docx',
        suggestion:
          'run `onedesk create --type docx --from <file.md> --out <file.docx>` to see the error',
      }
    }
    const checked = await runCli(['docs', 'check', docx], { env, io, cwd: dir })
    if (checked !== EXIT.ok) {
      return {
        name: 'smoke',
        status: 'fail',
        code: 'smoke_check_failed',
        message: 'the engines created the docx but `docs check` rejected it',
        suggestion: 'run `onedesk docs check <file.docx>` on any real document to see the error',
      }
    }
    return {
      name: 'smoke',
      status: 'ok',
      code: 'smoke_ok',
      message: 'a throwaway docx created and checked headless',
    }
  } catch (err) {
    return {
      name: 'smoke',
      status: 'fail',
      code: 'smoke_crashed',
      message: `the smoke run threw: ${(err as Error).message}`,
    }
  } finally {
    rmSync(dir, { recursive: true, force: true })
  }
}

function mask(value: string): string {
  const trimmed = value.trim()
  return trimmed.length <= 4 ? '••••' : `••••${trimmed.slice(-4)}`
}

async function fetchText(url: string, timeoutMs: number): Promise<string> {
  const res = await fetch(url, { signal: AbortSignal.timeout(timeoutMs) })
  if (!res.ok) throw new Error(`HTTP ${res.status}`)
  return res.text()
}
