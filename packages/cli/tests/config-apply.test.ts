import {
  existsSync,
  lstatSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { run } from './helpers'
import { deepMerge, maskSecret } from '../src/commands/config'

function userData(): string {
  return mkdtempSync(join(tmpdir(), 'onedesk-config-'))
}

function env(dir: string): NodeJS.ProcessEnv {
  return {
    ...process.env,
    ONEDESK_USER_DATA: dir,
    ONEDESK_AUDIT_LOG: 'off',
    ONEDESK_FEED_URL: 'http://127.0.0.1:9/',
  }
}

const CUSTOM_FRAGMENT = {
  provider: 'custom',
  providers: { custom: { model: 'deepseek-v3' } },
  customEndpoints: [
    {
      id: 'work',
      name: 'Work relay',
      baseUrl: 'https://relay.example/v1',
      apiKey: 'sk-work-secret-987654',
      model: 'deepseek-v3',
    },
  ],
  customEndpoint: 'work',
}

describe('config apply', () => {
  it('writes a valid fragment and reports masked secrets', async () => {
    const dir = userData()
    const file = join(dir, 'fragment.json')
    writeFileSync(file, JSON.stringify(CUSTOM_FRAGMENT))
    const r = await run(['config', 'apply', file, '--json'], { env: env(dir) })
    expect(r.code).toBe(0)
    const json = r.json()
    expect(json.status).toBe('ok')
    const written = join(dir, 'ai-settings.json')
    expect(existsSync(written)).toBe(true)
    const stored = JSON.parse(readFileSync(written, 'utf-8'))
    expect(stored.provider).toBe('custom')
    expect(stored.customEndpoints[0].apiKey).toBe('sk-work-secret-987654')
    // the secret is masked in the JSON envelope, never echoed whole
    expect(JSON.stringify(json.detail)).not.toContain('sk-work-secret')
    expect(json.detail.api_keys['customEndpoints.0.apiKey']).toBe('••••7654')
  })

  it('merges into an existing file and keeps unknown keys', async () => {
    const dir = userData()
    const written = join(dir, 'ai-settings.json')
    writeFileSync(
      written,
      JSON.stringify({
        provider: 'anthropic',
        providers: {
          anthropic: { apiKey: 'sk-ant-old', model: 'claude-old' },
          kimi: { apiKey: 'k', model: 'k1' },
        },
        futureSetting: { keepMe: true },
        maxOutputTokens: 4096,
      }),
    )
    const file = join(dir, 'fragment.json')
    writeFileSync(
      file,
      JSON.stringify({
        providers: { anthropic: { model: 'claude-new' } },
        newTopLevelKey: 'value',
      }),
    )
    const r = await run(['config', 'apply', file, '--json'], { env: env(dir) })
    expect(r.code).toBe(0)
    const stored = JSON.parse(readFileSync(written, 'utf-8'))
    expect(stored.futureSetting).toEqual({ keepMe: true })
    expect(stored.maxOutputTokens).toBe(4096)
    expect(stored.newTopLevelKey).toBe('value')
    expect(stored.provider).toBe('anthropic')
    // object merge: the old key survives, the model was replaced
    expect(stored.providers.anthropic.apiKey).toBe('sk-ant-old')
    expect(stored.providers.anthropic.model).toBe('claude-new')
    // a provider nobody touched stays
    expect(stored.providers.kimi.model).toBe('k1')
    expect(r.json().detail.changed).toContain('anthropic')
  })

  it('rejects a bad provider with a stable reason and exit 1, writing nothing', async () => {
    const dir = userData()
    const file = join(dir, 'fragment.json')
    writeFileSync(file, JSON.stringify({ provider: 'gpp', providers: { gpp: { model: 'x' } } }))
    const r = await run(['config', 'apply', file, '--json'], { env: env(dir) })
    expect(r.code).toBe(1)
    const json = r.json()
    expect(json.status).toBe('error')
    expect(json.error).toBe('invalid_settings')
    expect(json.detail.provider).toBe('gpp')
    expect(existsSync(join(dir, 'ai-settings.json'))).toBe(false)
  })

  it('rejects a non-object fragment', async () => {
    const dir = userData()
    const file = join(dir, 'fragment.json')
    writeFileSync(file, '[1,2,3]')
    const r = await run(['config', 'apply', file, '--json'], { env: env(dir) })
    expect(r.code).toBe(1)
    expect(r.json().error).toBe('invalid_settings')
  })

  it('rejects invalid JSON with invalid_json', async () => {
    const dir = userData()
    const file = join(dir, 'fragment.json')
    writeFileSync(file, '{oops')
    const r = await run(['config', 'apply', file, '--json'], { env: env(dir) })
    expect(r.code).toBe(1)
    expect(r.json().error).toBe('invalid_json')
  })

  it('requires a model for the chosen provider', async () => {
    const dir = userData()
    const file = join(dir, 'fragment.json')
    writeFileSync(
      file,
      JSON.stringify({ provider: 'anthropic', providers: { anthropic: { apiKey: 'k' } } }),
    )
    const r = await run(['config', 'apply', file, '--json'], { env: env(dir) })
    expect(r.code).toBe(1)
    expect(r.json().error).toBe('invalid_settings')
    expect(r.json().message).toMatch(/model/)
  })

  it('rejects a custom endpoint without a baseUrl', async () => {
    const dir = userData()
    const file = join(dir, 'fragment.json')
    writeFileSync(
      file,
      JSON.stringify({
        provider: 'custom',
        providers: { custom: { model: 'm' } },
        customEndpoints: [{ id: 'x', name: 'X', apiKey: 'k', model: 'm' }],
        customEndpoint: 'x',
      }),
    )
    const r = await run(['config', 'apply', file, '--json'], { env: env(dir) })
    expect(r.code).toBe(1)
    expect(r.json().error).toBe('invalid_settings')
    expect(r.json().message).toMatch(/baseUrl/)
  })

  it('warns and replaces a corrupt existing file', async () => {
    const dir = userData()
    writeFileSync(join(dir, 'ai-settings.json'), 'not json{')
    const file = join(dir, 'fragment.json')
    writeFileSync(
      file,
      JSON.stringify({ provider: 'openai', providers: { openai: { apiKey: 'k', model: 'gpt' } } }),
    )
    const r = await run(['config', 'apply', file, '--json'], { env: env(dir) })
    expect(r.code).toBe(0)
    expect(r.json().warnings?.[0]?.code).toBe('settings_corrupt')
    expect(JSON.parse(readFileSync(join(dir, 'ai-settings.json'), 'utf-8')).provider).toBe('openai')
  })

  it('rejects an unknown subcommand', async () => {
    const r = await run(['config', 'clear', '--json'], { env: env(userData()) })
    expect(r.code).toBe(1)
    expect(r.json().error).toBe('invalid_argument')
  })

  // entry 99's tail: the CLI writes the ~/.OneDesk plaintext mirror too
  it('refreshes the ~/.OneDesk mirror with the same bytes', async () => {
    const home = userData()
    const mirrorDir = join(home, 'mirror')
    const file = join(home, 'fragment.json')
    writeFileSync(file, JSON.stringify(CUSTOM_FRAGMENT))
    const r = await run(['config', 'apply', file, '--json'], {
      env: { ...env(join(home, 'userData')), HOME: home, ONEDESK_CONFIG_MIRROR_DIR: mirrorDir },
    })
    expect(r.code).toBe(0)
    const mirrorPath = join(mirrorDir, 'ai-settings.json')
    expect(r.json().detail.mirror, JSON.stringify(r.json().detail)).toBe(mirrorPath)
    expect(existsSync(mirrorPath)).toBe(true)
    expect(readFileSync(mirrorPath, 'utf-8')).toBe(
      readFileSync(join(home, 'userData', 'ai-settings.json'), 'utf-8'),
    )
    expect(r.stdout).toContain(mirrorPath)
  })

  it('replaces a leftover mirror symlink with a plain copy', async () => {
    const home = userData()
    const mirrorDir = join(home, 'mirror')
    const sourceDir = join(home, 'userData')
    mkdirSync(mirrorDir, { recursive: true })
    mkdirSync(sourceDir, { recursive: true })
    const source = join(sourceDir, 'ai-settings.json')
    writeFileSync(source, '{}')
    const mirrorPath = join(mirrorDir, 'ai-settings.json')
    symlinkSync(source, mirrorPath)
    const file = join(home, 'fragment.json')
    writeFileSync(
      file,
      JSON.stringify({ provider: 'openai', providers: { openai: { apiKey: 'k', model: 'gpt' } } }),
    )
    const r = await run(['config', 'apply', file, '--json'], {
      env: { ...env(join(home, 'userData')), HOME: home, ONEDESK_CONFIG_MIRROR_DIR: mirrorDir },
    })
    expect(r.code).toBe(0)
    expect(lstatSync(mirrorPath).isSymbolicLink()).toBe(false)
    expect(readFileSync(mirrorPath, 'utf-8')).toBe(readFileSync(source, 'utf-8'))
  })

  it('still succeeds when the mirror cannot be written', async () => {
    const home = userData()
    // a regular file where the mirror directory needs to be: mkdir fails
    writeFileSync(join(home, 'mirror'), 'blocked')
    const file = join(home, 'fragment.json')
    writeFileSync(
      file,
      JSON.stringify({ provider: 'openai', providers: { openai: { apiKey: 'k', model: 'gpt' } } }),
    )
    const r = await run(['config', 'apply', file, '--json'], {
      env: {
        ...env(join(home, 'userData')),
        HOME: home,
        ONEDESK_CONFIG_MIRROR_DIR: join(home, 'mirror'),
      },
    })
    expect(r.code).toBe(0)
    expect(r.json().detail.mirror).toBeUndefined()
    expect(existsSync(join(home, 'userData', 'ai-settings.json'))).toBe(true)
  })

  it('masks secrets for the detail report', () => {
    expect(maskSecret('sk-1234')).toBe('••••1234')
    expect(maskSecret('abcd')).toBe('••••')
  })
})

describe('deepMerge', () => {
  it('merges nested objects and replaces arrays', () => {
    expect(
      deepMerge(
        { a: { x: 1, y: 2 }, list: [1, 2, 3], s: 'old' },
        { a: { y: 3 }, list: [4], s: 'new', extra: { n: 1 } },
      ),
    ).toEqual({ a: { x: 1, y: 3 }, list: [4], s: 'new', extra: { n: 1 } })
  })
})
