import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { run } from './helpers'

function baseEnv(dir: string): NodeJS.ProcessEnv {
  return {
    ...process.env,
    ONEDESK_USER_DATA: dir,
    ONEDESK_AUDIT_LOG: 'off',
    // an unreachable port fails fast: the feed step reports, it does not hang
    ONEDESK_FEED_URL: 'http://127.0.0.1:9/',
  }
}

describe('doctor', () => {
  it('reports every step with a stable code and exits 4 while checks fail', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'onedesk-doctor-'))
    const r = await run(['doctor', '--json'], { env: baseEnv(dir) })
    expect(r.code).toBe(4)
    const json = r.json()
    expect(json.status).toBe('error')
    expect(json.error).toBe('doctor_failed')
    expect(json.detail.overall).toBe(false)
    const steps: Record<string, { status: string; code: string; suggestion?: string }> = {}
    for (const s of json.detail.steps) steps[s.name] = s
    expect(Object.keys(steps).sort()).toEqual(['app', 'cli', 'config', 'mirror', 'smoke'])
    expect(steps.cli.status).toBe('ok')
    expect(steps.cli.code).toBe('cli_present')
    expect(steps.config.code).toBe('config_missing')
    expect(steps.config.suggestion).toContain('config apply')
    expect(steps.mirror.status).toBe('warn')
    expect(steps.smoke.status).toBe('ok')
  })

  it('turns green on config once a valid settings file exists', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'onedesk-doctor-'))
    writeFileSync(
      join(dir, 'ai-settings.json'),
      JSON.stringify({
        provider: 'anthropic',
        providers: { anthropic: { apiKey: 'sk-ant-secret-value', model: 'claude-x' } },
      }),
    )
    const r = await run(['doctor', '--json'], { env: baseEnv(dir) })
    const json = r.json()
    const steps: Record<
      string,
      { status: string; code: string; detail?: Record<string, unknown> }
    > = {}
    for (const s of json.detail?.steps ?? []) steps[s.name] = s
    expect(steps.config.code).toBe('config_present')
    expect(steps.config.detail?.api_key_masked).toBe('••••alue')
    expect(JSON.stringify(json)).not.toContain('sk-ant-secret-value')
    expect(steps.app.code).toMatch(/app_(missing|outdated|current)/)
    // overall mirrors the fail steps whatever this machine happens to have
    expect(json.detail.overall).toBe(
      json.detail.steps.every((s: { status: string }) => s.status !== 'fail'),
    )
    expect(r.code).toBe(json.detail.overall ? 0 : 4)
  })
})
