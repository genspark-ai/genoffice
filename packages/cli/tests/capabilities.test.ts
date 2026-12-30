import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import * as aiSearch from '@genoffice/ai-search'
import { run, tempDir } from './helpers'

// hasGskAuth reads process.env, not the command context: isolate the login state per test
const saved: Record<string, string | undefined> = {}
beforeEach(() => {
  for (const k of ['GENOFFICE_AUTH_DIR', 'AI_SEARCH_DISABLE_GSK']) saved[k] = process.env[k]
  process.env.GENOFFICE_AUTH_DIR = join(tempDir(), 'no-auth')
  process.env.AI_SEARCH_DISABLE_GSK = '1'
})
afterEach(() => {
  vi.restoreAllMocks()
  for (const [k, v] of Object.entries(saved)) {
    if (v === undefined) delete process.env[k]
    else process.env[k] = v
  }
})

// a real settings file always carries the chat provider block; without it every section resets to defaults
function settingsFile(dir: string, settings: Record<string, unknown>): string {
  const path = join(dir, 'ai-settings.json')
  writeFileSync(path, JSON.stringify({ provider: 'anthropic', providers: {}, ...settings }))
  return path
}

describe('genoffice capabilities', () => {
  it('reports nothing configured when signed out with default settings', async () => {
    const dir = tempDir()
    const r = await run(['capabilities', '--json'], {
      env: {
        ...process.env,
        GENOFFICE_AI_SETTINGS: join(dir, 'missing.json'),
        GENOFFICE_APP_BIN: '',
      },
    })
    expect(r.code).toBe(0)
    const d = r.json().detail
    // the search command still answers keyless: unconfigured must not read as unreachable
    expect(d.search).toEqual({ available: false, via: null, fallback: 'keyless' })
    expect(d.image_search).toEqual({ available: false, via: null, fallback: 'keyless' })
    expect(d.image_generation.available).toBe(false)
    expect(d.media_analysis.available).toBe(false)
    // the families a deck style may name, by script: never counted as a configured feature
    expect(Object.values(d.fonts as Record<string, string[]>).every(Array.isArray)).toBe(true)
    expect(r.json().summary).not.toContain('fonts')
  })

  it('counts a Serper key as search + image search and a BYOK image model as generation', async () => {
    const dir = tempDir()
    mkdirSync(join(dir, 'bin'))
    const settings = settingsFile(dir, {
      search: {
        provider: 'serper',
        providers: { serper: { apiKey: 'k' }, tavily: { apiKey: '' } },
      },
      media: {
        imageProvider: 'openai',
        providers: { openai: { apiKey: 'sk', imageModel: 'gpt-image-2.6-sunburst' } },
      },
    })
    const r = await run(['capabilities', '--json'], {
      env: {
        ...process.env,
        GENOFFICE_AI_SETTINGS: settings,
        GENOFFICE_APP_BIN: join(dir, 'bin', 'app'),
      },
    })
    expect(r.code).toBe(0)
    const d = r.json().detail
    expect(d.search).toEqual({ available: true, via: 'serper' })
    expect(d.image_search).toEqual({ available: true, via: 'serper' })
    expect(d.image_generation).toEqual({ available: true, via: 'openai' })
    expect(d.media_analysis.available).toBe(false)
    expect(d.app.available).toBe(true)
    expect(r.json().summary).toContain('image_generation')
  })

  it('counts a Serply key as search + image search', async () => {
    const settings = settingsFile(tempDir(), {
      search: { provider: 'serply', providers: { serply: { apiKey: 'k' } } },
    })
    const r = await run(['capabilities', '--json'], {
      env: { ...process.env, GENOFFICE_AI_SETTINGS: settings },
    })
    const d = r.json().detail
    expect(d.search).toEqual({ available: true, via: 'serply' })
    expect(d.image_search).toEqual({ available: true, via: 'serply' })
  })

  it('counts a SearchApi key as search + image search', async () => {
    const settings = settingsFile(tempDir(), {
      search: { provider: 'searchapi', providers: { searchapi: { apiKey: 'k' } } },
    })
    const r = await run(['capabilities', '--json'], {
      env: { ...process.env, GENOFFICE_AI_SETTINGS: settings },
    })
    const d = r.json().detail
    expect(d.search).toEqual({ available: true, via: 'searchapi' })
    expect(d.image_search).toEqual({ available: true, via: 'searchapi' })
  })

  it.each(['tavily', 'parallel'])('%s gives web search but no image search', async (provider) => {
    const dir = tempDir()
    const settings = settingsFile(dir, {
      search: {
        provider,
        providers: { [provider]: { apiKey: 'test-key' } },
      },
    })
    const r = await run(['capabilities', '--json'], {
      env: { ...process.env, GENOFFICE_AI_SETTINGS: settings },
    })
    const d = r.json().detail
    expect(d.search).toEqual({ available: true, via: provider })
    expect(d.image_search.available).toBe(false)
  })

  it.each(['tavily', 'parallel'])(
    '%s does not advertise Genspark image search when signed in',
    async (provider) => {
      vi.spyOn(aiSearch, 'hasGskAuth').mockReturnValue(true)
      const settings = settingsFile(tempDir(), {
        search: { provider, providers: { [provider]: { apiKey: 'test-key' } } },
      })
      const r = await run(['capabilities', '--json'], {
        env: { ...process.env, GENOFFICE_AI_SETTINGS: settings },
      })
      const d = r.json().detail
      expect(d.search).toEqual({ available: true, via: provider })
      expect(d.image_search).toEqual({ available: false, via: null, fallback: 'keyless' })
      expect(d.image_generation).toEqual({ available: true, via: 'genspark' })
      expect(d.media_analysis).toEqual({ available: true, via: 'genspark' })
    },
  )

  it('reports selected keyless Parallel as web search without requiring a login', async () => {
    const settings = settingsFile(tempDir(), {
      search: { provider: 'parallel', providers: { parallel: { apiKey: '' } } },
    })
    const r = await run(['capabilities', '--json'], {
      env: { ...process.env, GENOFFICE_AI_SETTINGS: settings },
    })
    expect(r.json().detail.search).toEqual({ available: true, via: 'parallel' })
    expect(r.json().detail.image_search).toEqual({
      available: false,
      via: null,
      fallback: 'keyless',
    })
  })

  it('reports selected Gen Search as web search with no image search fallback', async () => {
    const settings = settingsFile(tempDir(), {
      search: {
        provider: 'gensearch',
        providers: { gensearch: { apiKey: '', baseUrl: 'http://127.0.0.1:8199' } },
      },
    })
    const r = await run(['capabilities', '--json'], {
      env: { ...process.env, GENOFFICE_AI_SETTINGS: settings },
    })
    expect(r.json().detail.search).toEqual({ available: true, via: 'gensearch' })
    expect(r.json().detail.image_search).toEqual({ available: false, via: null })
  })
})
