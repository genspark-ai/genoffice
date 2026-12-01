import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { defaultAiSettings } from '@genoffice/ai-provider'
import { imageSearch, webSearch } from '../src/index'
import { searchOptionsFromSettings, testSearchProvider } from '../src/search-tools'

const endpoint = 'https://api.tapline.sh/v1/brave-search/search'
const webResponse = () =>
  Response.json({
    results: [
      {
        position: 1,
        title: 'GenOffice',
        url: 'https://genoffice.ai/',
        description: 'A free, open-source office suite.',
      },
      { position: 2, title: 'Not a page', url: 'javascript:void(0)', description: 'dropped' },
      {
        position: 3,
        title: 'Docs',
        url: 'https://genoffice.ai/docs',
        description: 'Documentation.',
      },
    ],
    news: [],
  })
const fallback = () =>
  new Response('<a class="result__a" href="https://fallback.example.com">Fallback</a>')

beforeEach(() => {
  vi.stubEnv('AI_SEARCH_DISABLE_GSK', '1')
  for (const key of [
    'SERPER_API_KEY',
    'SERPLY_API_KEY',
    'SEARCHAPI_API_KEY',
    'TAVILY_API_KEY',
    'PARALLEL_API_KEY',
    'TAPLINE_API_KEY',
  ])
    vi.stubEnv(key, '')
})

afterEach(() => {
  vi.unstubAllGlobals()
  vi.unstubAllEnvs()
})

describe('Tapline web search', () => {
  it('sends a GET with X-API-Key and maps results[]', async () => {
    const fetch = vi.fn<typeof globalThis.fetch>(async () => webResponse())
    vi.stubGlobal('fetch', fetch)
    const r = await webSearch('genoffice', 5, {
      useGsk: false,
      taplineKey: 'user-key',
      serperKey: 'serper-key',
      prefer: 'tapline',
    })
    expect(r).toEqual({
      results: [
        {
          title: 'GenOffice',
          url: 'https://genoffice.ai/',
          snippet: 'A free, open-source office suite.',
        },
        { title: 'Docs', url: 'https://genoffice.ai/docs', snippet: 'Documentation.' },
      ],
      method: 'tapline',
    })
    expect(fetch).toHaveBeenCalledOnce()
    const [url, init] = fetch.mock.calls[0]!
    const parsed = new URL(String(url))
    expect(`${parsed.origin}${parsed.pathname}`).toBe(endpoint)
    expect(parsed.searchParams.get('query')).toBe('genoffice')
    expect(init?.method).toBeUndefined()
    expect(init?.headers).toEqual({
      'X-API-Key': 'user-key',
      'User-Agent': 'genoffice-web-search',
    })
  })

  it('reads TAPLINE_API_KEY and caps the mapped results at maxResults', async () => {
    vi.stubEnv('TAPLINE_API_KEY', 'environment-key')
    vi.stubGlobal(
      'fetch',
      vi.fn<typeof globalThis.fetch>(async (input) =>
        String(input).startsWith(endpoint) ? webResponse() : new Response(null, { status: 503 }),
      ),
    )
    const r = await webSearch('genoffice', 1)
    expect(r.method).toBe('tapline')
    expect(r.results.map((x) => x.url)).toEqual(['https://genoffice.ai/'])
  })

  it('is never called without a key', async () => {
    const urls: string[] = []
    vi.stubGlobal(
      'fetch',
      vi.fn<typeof globalThis.fetch>(async (input) => {
        urls.push(String(input))
        if (String(input) === 'https://search.parallel.ai/mcp')
          return new Response(null, { status: 503 })
        return fallback()
      }),
    )
    const r = await webSearch('genoffice', 3, { useGsk: false })
    expect(r.method).toBe('duckduckgo')
    expect(urls.some((u) => u.includes('api.tapline.sh'))).toBe(false)
  })

  it('falls through to the next backend when Tapline rejects the key', async () => {
    const urls: string[] = []
    vi.stubGlobal(
      'fetch',
      vi.fn<typeof globalThis.fetch>(async (input) => {
        const url = String(input)
        urls.push(url)
        if (url.startsWith(endpoint))
          return Response.json({ detail: 'Invalid API key' }, { status: 401 })
        if (url === 'https://search.parallel.ai/mcp') return new Response(null, { status: 503 })
        return fallback()
      }),
    )
    const r = await webSearch('genoffice', 3, {
      useGsk: false,
      taplineKey: 'bad-key',
      prefer: 'tapline',
    })
    expect(urls[0]!.startsWith(endpoint)).toBe(true)
    expect(r.method).toBe('duckduckgo')
  })

  it('treats an empty page as no answer so the next backend runs', async () => {
    const urls: string[] = []
    vi.stubGlobal(
      'fetch',
      vi.fn<typeof globalThis.fetch>(async (input) => {
        const url = String(input)
        urls.push(url)
        if (url.startsWith(endpoint)) return Response.json({ results: [] })
        if (url.startsWith('https://google.serper.dev/'))
          return Response.json({
            organic: [{ title: 'S', link: 'https://s.example.com', snippet: 's' }],
          })
        return fallback()
      }),
    )
    const r = await webSearch('genoffice', 3, {
      useGsk: false,
      taplineKey: 'k',
      serperKey: 'serper-key',
      prefer: 'tapline',
    })
    expect(r.method).toBe('serper')
    expect(urls[0]!.startsWith(endpoint)).toBe(true)
  })

  it('leaves image search to the other backends', async () => {
    const urls: string[] = []
    vi.stubGlobal(
      'fetch',
      vi.fn<typeof globalThis.fetch>(async (input) => {
        urls.push(String(input))
        return new Response('')
      }),
    )
    await imageSearch('cats', 3, { useGsk: false, taplineKey: 'k', prefer: 'tapline' })
    expect(urls.some((u) => u.includes('api.tapline.sh'))).toBe(false)
  })
})

describe('Tapline settings wiring', () => {
  it('maps a selected Tapline key onto SearchOptions', () => {
    const base = defaultAiSettings()
    const settings = {
      ...base,
      search: {
        provider: 'tapline' as const,
        providers: { ...base.search!.providers, tapline: { apiKey: ' k ' } },
      },
    }
    expect(searchOptionsFromSettings(settings)).toEqual({
      useGsk: false,
      taplineKey: 'k',
      prefer: 'tapline',
    })
  })

  it('tests a Tapline key with one query and reports a rejected key', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn<typeof globalThis.fetch>(async () => webResponse()),
    )
    expect(await testSearchProvider('tapline', 'right')).toEqual({ ok: true })
    vi.stubGlobal(
      'fetch',
      vi.fn<typeof globalThis.fetch>(async (input) =>
        String(input).startsWith(endpoint)
          ? Response.json({ detail: 'Invalid API key' }, { status: 401 })
          : fallback(),
      ),
    )
    const bad = await testSearchProvider('tapline', 'wrong')
    expect(bad.ok).toBe(false)
    expect(bad.error).toMatch(/tapline/)
    expect(await testSearchProvider('tapline', '')).toEqual({
      ok: false,
      error: 'API key is empty',
    })
  })
})
