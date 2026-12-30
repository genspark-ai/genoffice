import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { defaultAiSettings } from '@genoffice/ai-provider'
import { imageSearch, webSearch } from '../src/index'
import { searchOptionsFromSettings, testSearchProvider } from '../src/search-tools'

const base = 'http://192.168.1.20:8199'
const answer = () =>
  Response.json({
    query: 'photosynthesis',
    results: [
      {
        title: 'Photosynthesis',
        url: 'https://en.wikipedia.org/wiki/Photosynthesis',
        local_ref: 'http://gen-search.invalid/content/wikipedia_en/Photosynthesis',
        snippet: ' Photosynthesis converts light energy into chemical energy. ',
        lang: 'en',
      },
      { title: 'Local only', url: 'http://gen-search.invalid/x', snippet: 'kept' },
      { title: '', url: 'https://en.wikipedia.org/wiki/Calvin_cycle', snippet: 'Calvin cycle.' },
    ],
    index: { updated_at: '2026-12-28' },
  })
const gensearch = { useGsk: false, genSearchUrl: base, prefer: 'gensearch' } as const

beforeEach(() => {
  vi.stubEnv('AI_SEARCH_DISABLE_GSK', '1')
  vi.stubEnv('SERPER_API_KEY', 'serper-key')
})

afterEach(() => {
  vi.unstubAllGlobals()
  vi.unstubAllEnvs()
})

describe('Gen Search web search', () => {
  it('posts the query and limit to /v1/search and maps the results', async () => {
    const fetch = vi.fn<typeof globalThis.fetch>(async () => answer())
    vi.stubGlobal('fetch', fetch)
    const r = await webSearch('photosynthesis', 5, { ...gensearch, genSearchKey: 'idx-key' })
    expect(r).toEqual({
      results: [
        {
          title: 'Photosynthesis',
          url: 'https://en.wikipedia.org/wiki/Photosynthesis',
          snippet: 'Photosynthesis converts light energy into chemical energy.',
        },
        { title: 'Local only', url: 'http://gen-search.invalid/x', snippet: 'kept' },
        {
          title: 'https://en.wikipedia.org/wiki/Calvin_cycle',
          url: 'https://en.wikipedia.org/wiki/Calvin_cycle',
          snippet: 'Calvin cycle.',
        },
      ],
      method: 'gensearch',
    })
    const [url, init] = fetch.mock.calls[0]!
    expect(url).toBe(`${base}/v1/search`)
    expect(init?.method).toBe('POST')
    expect(JSON.parse(String(init?.body))).toEqual({ query: 'photosynthesis', limit: 5 })
    expect((init?.headers as Record<string, string>).Authorization).toBe('Bearer idx-key')
  })

  it('sends no Authorization header without a key and tolerates a trailing slash', async () => {
    const fetch = vi.fn<typeof globalThis.fetch>(async () => answer())
    vi.stubGlobal('fetch', fetch)
    await webSearch('photosynthesis', 3, { ...gensearch, genSearchUrl: `${base}/` })
    const [url, init] = fetch.mock.calls[0]!
    expect(url).toBe(`${base}/v1/search`)
    expect((init?.headers as Record<string, string>).Authorization).toBeUndefined()
  })

  it('never falls back to an internet backend when the index fails or finds nothing', async () => {
    const fetch = vi.fn<typeof globalThis.fetch>(async () =>
      Response.json({ error: 'down' }, { status: 503 }),
    )
    vi.stubGlobal('fetch', fetch)
    expect(await webSearch('q', 5, gensearch)).toEqual({
      results: [],
      method: 'error',
      error: 'gensearch: HTTP 503',
    })
    vi.stubGlobal(
      'fetch',
      vi.fn<typeof globalThis.fetch>(async () => Response.json({ results: [] })),
    )
    expect(await webSearch('q', 5, gensearch)).toEqual({ results: [], method: 'gensearch' })
    expect(fetch).toHaveBeenCalledTimes(1)
  })

  it('keeps a query string of the base URL after the API path', async () => {
    const fetch = vi.fn<typeof globalThis.fetch>(async () => answer())
    vi.stubGlobal('fetch', fetch)
    await webSearch('q', 3, { ...gensearch, genSearchUrl: `${base}/gs/?tenant=a` })
    expect(fetch.mock.calls[0]![0]).toBe(`${base}/gs/v1/search?tenant=a`)
  })

  it('rejects a base URL that is not http(s) without calling out', async () => {
    const fetch = vi.fn<typeof globalThis.fetch>(async () => answer())
    vi.stubGlobal('fetch', fetch)
    const r = await webSearch('q', 5, { ...gensearch, genSearchUrl: 'file:///etc' })
    expect(r.method).toBe('error')
    expect(fetch).not.toHaveBeenCalled()
  })

  it('fails without calling out when the saved URL was empty or rejected', async () => {
    const fetch = vi.fn<typeof globalThis.fetch>(async () => answer())
    vi.stubGlobal('fetch', fetch)
    const d = defaultAiSettings()
    const settings = {
      ...d,
      search: {
        provider: 'gensearch' as const,
        providers: { ...d.search!.providers, gensearch: { apiKey: '', baseUrl: '' } },
      },
    }
    expect(await webSearch('q', 5, searchOptionsFromSettings(settings))).toEqual({
      results: [],
      method: 'error',
      error: 'gensearch: no URL is set',
    })
    expect(fetch).not.toHaveBeenCalled()
  })

  it('returns no images and calls nothing for image search', async () => {
    const fetch = vi.fn<typeof globalThis.fetch>(async () => answer())
    vi.stubGlobal('fetch', fetch)
    expect(await imageSearch('q', 5, gensearch)).toEqual({ images: [], method: 'gensearch' })
    expect(fetch).not.toHaveBeenCalled()
  })
})

describe('Gen Search settings wiring', () => {
  it('maps the selected index URL and key onto SearchOptions', () => {
    const d = defaultAiSettings()
    const settings = {
      ...d,
      search: {
        provider: 'gensearch' as const,
        providers: { ...d.search!.providers, gensearch: { apiKey: ' k ', baseUrl: ` ${base} ` } },
      },
    }
    expect(searchOptionsFromSettings(settings)).toEqual({
      useGsk: false,
      genSearchUrl: base,
      genSearchKey: 'k',
      prefer: 'gensearch',
    })
  })

  it('tests the index with one query and needs a URL but no key', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn<typeof globalThis.fetch>(async () => answer()),
    )
    expect(await testSearchProvider('gensearch', '', base)).toEqual({ ok: true })
    expect(await testSearchProvider('gensearch', '', ' ')).toEqual({
      ok: false,
      error: 'Gen Search URL is empty',
    })
    vi.stubGlobal(
      'fetch',
      vi.fn<typeof globalThis.fetch>(async () => {
        throw new TypeError('fetch failed')
      }),
    )
    const down = await testSearchProvider('gensearch', '', base)
    expect(down.ok).toBe(false)
    expect(down.error).toMatch(/gensearch/)
  })
})
