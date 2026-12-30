/**
 * Search utilities (main process) — gsk (Genspark CLI) first, then Serper Google API,
 * then Serply, SearchApi, Tavily, Parallel (whose free Search MCP answers keyless), Exa,
 * Firecrawl and Keenable (keyless only when selected), before the DuckDuckGo last resort. Runs
 * in the main process (Node fetch / child process) to avoid renderer CORS; the Serper key reuses
 * SERPER_API_KEY, the Serply key reuses SERPLY_API_KEY, the SearchApi key reuses
 * SEARCHAPI_API_KEY, the Tavily key reuses TAVILY_API_KEY, Parallel uses PARALLEL_API_KEY, Exa
 * uses EXA_API_KEY, Firecrawl uses FIRECRAWL_API_KEY and Keenable uses KEENABLE_API_KEY.
 * A selected Gen Search (a self-hosted index) is the only backend that runs: its queries never go
 * to an internet search service, and image search returns nothing.
 * For Genspark auth see ./gsk.ts (GenOffice sign-in or explicit GSK_API_KEY).
 */

import { normalizeBaseUrl } from '@genoffice/ai-provider'
import {
  asRecord,
  isCopyrightHost,
  safeHost,
  type ImageSearchResult,
  type WebSearchResult,
} from './shared'
import { gskImageSearch, gskWebSearch, hasGskAuth } from './gsk'
import { parallelMcpSearch } from './parallel-mcp'

export type { ImageSearchResult, WebSearchResult } from './shared'
export * from './gsk'
export * from './own-voice'
export * from './genoffice-auth'
export * from './media-tools'
export * from './search-tools'

const SERPER_KEY = () => process.env.SERPER_API_KEY ?? ''
const SERPLY_KEY = () => process.env.SERPLY_API_KEY ?? ''
const SEARCHAPI_KEY = () => process.env.SEARCHAPI_API_KEY ?? ''
const TAVILY_KEY = () => process.env.TAVILY_API_KEY ?? ''
const PARALLEL_KEY = () => process.env.PARALLEL_API_KEY ?? ''
const EXA_KEY = () => process.env.EXA_API_KEY ?? ''
const FIRECRAWL_KEY = () => process.env.FIRECRAWL_API_KEY ?? ''
const KEENABLE_KEY = () => process.env.KEENABLE_API_KEY ?? ''

/**
 * Backend selection for one search. Keys default to the SERPER_API_KEY /
 * SERPLY_API_KEY / SEARCHAPI_API_KEY / TAVILY_API_KEY / PARALLEL_API_KEY env vars; settings-driven
 * callers (search-tools.ts) pass the user's key and turn gsk off so the chosen backend runs first.
 */
export interface SearchOptions {
  /** false = skip the Genspark backend (cloud tools off, or a BYOK search provider is active) */
  useGsk?: boolean
  serperKey?: string
  serplyKey?: string
  searchapiKey?: string
  tavilyKey?: string
  parallelKey?: string
  exaKey?: string
  firecrawlKey?: string
  keenableKey?: string
  /** base URL of a self-hosted Gen Search index; used only when prefer is 'gensearch' */
  genSearchUrl?: string
  genSearchKey?: string
  /** which backend to try first (default serper); 'gensearch' runs alone, with no fallback */
  prefer?:
    | 'serper'
    | 'serply'
    | 'searchapi'
    | 'tavily'
    | 'parallel'
    | 'exa'
    | 'firecrawl'
    | 'keenable'
    | 'gensearch'
}

const SEARCH_BACKENDS = new Set([
  'serper',
  'serply',
  'searchapi',
  'tavily',
  'parallel',
  'exa',
  'firecrawl',
  'keenable',
  'gensearch',
] as const)

function normalizeOptions(opts: boolean | SearchOptions | undefined): Required<SearchOptions> {
  const o = typeof opts === 'boolean' ? { useGsk: opts } : (opts ?? {})
  return {
    useGsk: o.useGsk ?? true,
    serperKey: o.serperKey ?? SERPER_KEY(),
    serplyKey: o.serplyKey ?? SERPLY_KEY(),
    searchapiKey: o.searchapiKey ?? SEARCHAPI_KEY(),
    tavilyKey: o.tavilyKey ?? TAVILY_KEY(),
    parallelKey: o.parallelKey ?? PARALLEL_KEY(),
    exaKey: o.exaKey ?? EXA_KEY(),
    firecrawlKey: o.firecrawlKey ?? FIRECRAWL_KEY(),
    keenableKey: o.keenableKey ?? KEENABLE_KEY(),
    genSearchUrl: o.genSearchUrl ?? '',
    genSearchKey: o.genSearchKey ?? '',
    // `prefer` arrives from an ipc payload cast with `as`; an unknown id would make the
    // dispatch call a missing function.
    prefer:
      o.prefer !== undefined && SEARCH_BACKENDS.has(o.prefer) ? o.prefer : ('serper' as const),
  }
}

type WebSearchResponse = {
  results: WebSearchResult[]
  answer?: string
  method: string
  error?: string
}

/** Serper Google web search; null when the key is empty, the call fails, or nothing comes back */
async function serperWebSearch(
  key: string,
  query: string,
  maxResults: number,
): Promise<WebSearchResponse | null> {
  if (!key) return null
  try {
    return await fetchWithTimeout(
      'https://google.serper.dev/search',
      {
        method: 'POST',
        headers: { 'X-API-KEY': key, 'Content-Type': 'application/json' },
        body: JSON.stringify({ q: query, num: maxResults, gl: 'us', hl: 'en' }),
      },
      async (resp) => {
        if (!resp.ok) return null
        const data = asRecord(await resp.json())
        const organic: unknown[] = Array.isArray(data.organic) ? data.organic : []
        const results: WebSearchResult[] = []
        for (const item of organic) {
          const o = asRecord(item)
          if (typeof o.link !== 'string' || !/^https?:\/\//i.test(o.link)) continue
          results.push({
            title: String(o.title ?? ''),
            url: o.link,
            snippet: String(o.snippet ?? ''),
          })
          if (results.length >= maxResults) break
        }
        const answerBox = asRecord(data.answerBox)
        const answerRaw =
          answerBox.answer || answerBox.snippet || asRecord(data.knowledgeGraph).description
        const answer = typeof answerRaw === 'string' && answerRaw ? answerRaw : undefined
        if (!results.length) return null
        return answer !== undefined
          ? { results, answer, method: 'serper' }
          : { results, method: 'serper' }
      },
    )
  } catch {
    return null
  }
}

/** Serply's Google results API authenticates with X-Api-Key on a GET query string. */
const SERPLY_HEADERS = (key: string) => ({ 'X-Api-Key': key, 'User-Agent': 'genoffice' })

/** Serply Google web search; null when the key is empty, the call fails, or nothing comes back */
async function serplyWebSearch(
  key: string,
  query: string,
  maxResults: number,
): Promise<WebSearchResponse | null> {
  if (!key) return null
  try {
    const params = new URLSearchParams({ q: query, num: String(maxResults) })
    return await fetchWithTimeout(
      `https://api.serply.io/v1/search?${params}`,
      { headers: SERPLY_HEADERS(key) },
      async (resp) => {
        if (!resp.ok) return null
        const data = asRecord(await resp.json())
        const raw: unknown[] = Array.isArray(data.results) ? data.results : []
        const results: WebSearchResult[] = []
        for (const item of raw) {
          const o = asRecord(item)
          if (typeof o.link !== 'string' || !/^https?:\/\//i.test(o.link)) continue
          results.push({
            title: String(o.title ?? ''),
            url: o.link,
            snippet: String(o.description ?? ''),
          })
          if (results.length >= maxResults) break
        }
        return results.length ? { results, method: 'serply' } : null
      },
    )
  } catch {
    return null
  }
}

/** SearchApi's Google results API authenticates with a Bearer token on a GET query string. */
const SEARCHAPI_HEADERS = (key: string) => ({
  Authorization: `Bearer ${key}`,
  'User-Agent': 'genoffice',
})

/**
 * SearchApi Google web search; null when the key is empty, the call fails, or nothing comes
 * back. Google no longer honors a result count, so one call returns one page (up to 10 organic
 * rows) and the limit is applied locally.
 */
async function searchapiWebSearch(
  key: string,
  query: string,
  maxResults: number,
): Promise<WebSearchResponse | null> {
  if (!key) return null
  try {
    const params = new URLSearchParams({ engine: 'google', q: query })
    return await fetchWithTimeout(
      `https://www.searchapi.io/api/v1/search?${params}`,
      { headers: SEARCHAPI_HEADERS(key) },
      async (resp) => {
        if (!resp.ok) return null
        const data = asRecord(await resp.json())
        const raw: unknown[] = Array.isArray(data.organic_results) ? data.organic_results : []
        const results: WebSearchResult[] = []
        for (const item of raw) {
          const o = asRecord(item)
          if (typeof o.link !== 'string' || !/^https?:\/\//i.test(o.link)) continue
          results.push({
            title: String(o.title ?? ''),
            url: o.link,
            snippet: String(o.snippet ?? ''),
          })
          if (results.length >= maxResults) break
        }
        return results.length ? { results, method: 'searchapi' } : null
      },
    )
  } catch {
    return null
  }
}

async function tavilyWebSearch(
  key: string,
  query: string,
  maxResults: number,
): Promise<WebSearchResponse | null> {
  if (!key) return null
  try {
    return await fetchWithTimeout(
      'https://api.tavily.com/search',
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          api_key: key,
          query,
          max_results: maxResults,
          include_answer: true,
        }),
      },
      async (resp) => {
        if (!resp.ok) return null
        const data = asRecord(await resp.json())
        const raw: unknown[] = Array.isArray(data.results) ? data.results : []
        const results: WebSearchResult[] = []
        for (const item of raw) {
          const o = asRecord(item)
          if (typeof o.url !== 'string' || !/^https?:\/\//i.test(o.url)) continue
          results.push({
            title: String(o.title ?? ''),
            url: o.url,
            snippet: String(o.content ?? ''),
          })
          if (results.length >= maxResults) break
        }
        const answerRaw = data.answer
        const answer = typeof answerRaw === 'string' && answerRaw ? answerRaw : undefined
        if (!results.length) return null
        return answer !== undefined
          ? { results, answer, method: 'tavily' }
          : { results, method: 'tavily' }
      },
    )
  } catch {
    return null
  }
}

/**
 * Parallel's API and free Search MCP return source excerpts, not a synthesized answer.
 * Without a key the anonymous MCP runs, so an unconfigured install still gets real
 * results before the DuckDuckGo scrape.
 */
async function parallelWebSearch(
  key: string,
  query: string,
  maxResults: number,
): Promise<WebSearchResponse | null> {
  key = key.trim()
  try {
    let data: Record<string, unknown>
    if (key) {
      const responseData = await fetchWithTimeout(
        'https://api.parallel.ai/v1/search',
        {
          method: 'POST',
          headers: { 'x-api-key': key, 'Content-Type': 'application/json' },
          body: JSON.stringify({ search_queries: [query], mode: 'fast' }),
        },
        async (resp) => (resp.ok ? asRecord(await resp.json()) : null),
      )
      if (!responseData) return null
      data = responseData
    } else {
      data = asRecord(await parallelMcpSearch(query))
    }
    const raw: unknown[] = Array.isArray(data.results) ? data.results : []
    const results: WebSearchResult[] = []
    for (const item of raw) {
      // v1 search has no result-count parameter, so GenOffice's limit is applied
      // here. Cut the loop off once the list is full instead of slicing the source
      // first: the URL check below drops entries, and slicing first would both
      // concatenate excerpts for results that are then thrown away and under-fill
      // the list whenever the leading items are unusable.
      if (results.length >= maxResults) break
      const result = asRecord(item)
      if (typeof result.url !== 'string' || !/^https?:\/\//i.test(result.url)) continue
      const excerpts: unknown[] = Array.isArray(result.excerpts) ? result.excerpts : []
      results.push({
        title: typeof result.title === 'string' && result.title ? result.title : result.url,
        url: result.url,
        snippet: excerpts
          .filter((excerpt): excerpt is string => typeof excerpt === 'string')
          .join('\n'),
      })
    }
    return results.length ? { results, method: 'parallel' } : null
  } catch {
    return null
  }
}

/**
 * Exa's AI search (api.exa.ai/search): results carry the page contents we ask
 * for, so a capped text pass (not the default full text) serves as the
 * snippet. No synthesized answer on this endpoint — results only.
 */
async function exaWebSearch(
  key: string,
  query: string,
  maxResults: number,
): Promise<WebSearchResponse | null> {
  if (!key) return null
  try {
    return await fetchWithTimeout(
      'https://api.exa.ai/search',
      {
        method: 'POST',
        headers: { 'x-api-key': key, 'Content-Type': 'application/json' },
        body: JSON.stringify({
          query,
          numResults: maxResults,
          contents: { text: { maxCharacters: 500 } },
        }),
      },
      async (resp) => {
        if (!resp.ok) return null
        const data = asRecord(await resp.json())
        const raw: unknown[] = Array.isArray(data.results) ? data.results : []
        const results: WebSearchResult[] = []
        for (const item of raw) {
          if (results.length >= maxResults) break
          const o = asRecord(item)
          const url = typeof o.url === 'string' ? o.url : ''
          if (!/^https?:\/\//i.test(url)) continue
          const text = o.text
          const summary = o.summary
          results.push({
            title: String(o.title ?? url),
            url,
            snippet:
              typeof text === 'string' && text ? text : typeof summary === 'string' ? summary : '',
          })
        }
        return results.length ? { results, method: 'exa' } : null
      },
    )
  } catch {
    return null
  }
}

/**
 * Firecrawl's /v2/search groups results by source; the web list is the
 * snippet-bearing one (news carries `snippet` instead of `description` and
 * serves as the fallback). No scrapeOptions: scraping costs extra credits and
 * the plain description is exactly the snippet shape we need.
 */
async function firecrawlWebSearch(
  key: string,
  query: string,
  maxResults: number,
): Promise<WebSearchResponse | null> {
  if (!key) return null
  try {
    return await fetchWithTimeout(
      'https://api.firecrawl.dev/v2/search',
      {
        method: 'POST',
        headers: { Authorization: `Bearer ${key}`, 'Content-Type': 'application/json' },
        body: JSON.stringify({ query, limit: maxResults }),
      },
      async (resp) => {
        if (!resp.ok) return null
        const data = asRecord(asRecord(await resp.json()).data)
        // an empty web list must fall through to news, not read as "no results"
        const web = Array.isArray(data.web) ? data.web : []
        const news = Array.isArray(data.news) ? data.news : []
        const raw: unknown[] = web.length > 0 ? web : news
        const results: WebSearchResult[] = []
        for (const item of raw) {
          if (results.length >= maxResults) break
          const o = asRecord(item)
          const url = typeof o.url === 'string' ? o.url : ''
          if (!/^https?:\/\//i.test(url)) continue
          results.push({
            title: String(o.title ?? url),
            url,
            snippet: String(o.description ?? o.snippet ?? ''),
          })
        }
        return results.length ? { results, method: 'firecrawl' } : null
      },
    )
  } catch {
    return null
  }
}

/** The keyless endpoint identifies the calling app by this header instead of a key. */
const KEENABLE_TITLE = 'GenOffice'
const KEENABLE_SNIPPET_CHARS = 500

/**
 * Keenable's search API: with a key /v1/search, without one the free /v1/search/public
 * (rate-limited per IP). The keyless call runs only when Keenable is the selected provider,
 * so the default chain never reaches it. `snippet` carries raw page text (`description` is
 * empty), capped like Exa's text pass. Results only, no synthesized answer.
 */
async function keenableWebSearch(
  key: string,
  query: string,
  maxResults: number,
  keyless: boolean,
): Promise<WebSearchResponse | null> {
  key = key.trim()
  if (!key && !keyless) return null
  try {
    return await fetchWithTimeout(
      key ? 'https://api.keenable.ai/v1/search' : 'https://api.keenable.ai/v1/search/public',
      {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'X-Keenable-Title': KEENABLE_TITLE,
          ...(key ? { 'X-API-Key': key } : {}),
        },
        body: JSON.stringify({ query, max_results: maxResults }),
      },
      async (resp) => {
        if (!resp.ok) return null
        const data = asRecord(await resp.json())
        const raw: unknown[] = Array.isArray(data.results) ? data.results : []
        const results: WebSearchResult[] = []
        for (const item of raw) {
          if (results.length >= maxResults) break
          const o = asRecord(item)
          const url = typeof o.url === 'string' ? o.url : ''
          if (!/^https?:\/\//i.test(url)) continue
          const text = String(o.snippet || o.description || '').trim()
          results.push({
            title: typeof o.title === 'string' && o.title ? o.title : url,
            url,
            snippet: text.slice(0, KEENABLE_SNIPPET_CHARS),
          })
        }
        return results.length ? { results, method: 'keenable' } : null
      },
    )
  } catch {
    return null
  }
}

// The index ranks with an embedding pass and may rewrite the query with a local LLM first.
const GEN_SEARCH_TIMEOUT_MS = 30000

/**
 * Gen Search API v1 (POST {base}/v1/search, optional bearer key). A result's url is the page's
 * original address; the local copy behind local_ref is not readable from here.
 */
async function genSearchWebSearch(
  baseUrl: string,
  key: string,
  query: string,
  maxResults: number,
): Promise<WebSearchResponse> {
  if (!baseUrl.trim()) return { results: [], method: 'error', error: 'gensearch: no URL is set' }
  let endpoint: string
  try {
    const url = new URL(normalizeBaseUrl(baseUrl, ''))
    url.pathname = `${url.pathname.replace(/\/+$/, '')}/v1/search`
    endpoint = url.toString()
  } catch (err) {
    return { results: [], method: 'error', error: `gensearch: ${(err as Error).message}` }
  }
  try {
    return await fetchWithTimeout(
      endpoint,
      {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          ...(key ? { Authorization: `Bearer ${key}` } : {}),
        },
        body: JSON.stringify({ query, limit: maxResults }),
        timeoutMs: GEN_SEARCH_TIMEOUT_MS,
      },
      async (resp) => {
        if (!resp.ok) {
          return { results: [], method: 'error', error: `gensearch: HTTP ${resp.status}` }
        }
        const data = asRecord(await resp.json())
        const raw: unknown[] = Array.isArray(data.results) ? data.results : []
        const results: WebSearchResult[] = []
        for (const item of raw) {
          if (results.length >= maxResults) break
          const o = asRecord(item)
          const url = typeof o.url === 'string' ? o.url : ''
          if (!/^https?:\/\//i.test(url)) continue
          results.push({
            title: typeof o.title === 'string' && o.title ? o.title : url,
            url,
            snippet: String(o.snippet ?? '').trim(),
          })
        }
        return { results, method: 'gensearch' }
      },
    )
  } catch (err) {
    return { results: [], method: 'error', error: `gensearch: ${String(err)}` }
  }
}

// ── Web search ──────────────────────────────────────────────────────

/**
 * Model-driven search args arrive unvalidated: clamp the result count to a
 * finite 1..20 and truncate the query so a wild maxResults cannot inflate
 * backend cost/loops and a megabyte query cannot flood request bodies.
 */
function normalizeSearchArgs(
  query: string,
  maxResults: number,
  fallback: number,
): { query: string; max: number } {
  const max = Number.isFinite(maxResults)
    ? Math.min(Math.max(1, Math.floor(maxResults)), 20)
    : fallback
  return { query: typeof query === 'string' ? query.slice(0, 500) : '', max }
}

export async function webSearch(
  query: string,
  maxResults = 6,
  options: boolean | SearchOptions = true,
): Promise<WebSearchResponse> {
  const o = normalizeOptions(options)
  const { query: q, max } = normalizeSearchArgs(query, maxResults, 6)
  if (o.prefer === 'gensearch') return genSearchWebSearch(o.genSearchUrl, o.genSearchKey, q, max)
  // useGsk=false: the user turned Genspark cloud tools off or picked their own
  // search key — skip straight to the keyed/free backends
  if (o.useGsk && hasGskAuth()) {
    try {
      const r = await gskWebSearch(q, max)
      if (r.results.length) return { ...r, method: 'gsk' }
    } catch {
      /* fall back to Serper/Serply/SearchApi/Tavily/Parallel/DuckDuckGo */
    }
  }
  const keyed = {
    serper: () => serperWebSearch(o.serperKey, q, max),
    serply: () => serplyWebSearch(o.serplyKey, q, max),
    searchapi: () => searchapiWebSearch(o.searchapiKey, q, max),
    tavily: () => tavilyWebSearch(o.tavilyKey, q, max),
    parallel: () => parallelWebSearch(o.parallelKey, q, max),
    exa: () => exaWebSearch(o.exaKey, q, max),
    firecrawl: () => firecrawlWebSearch(o.firecrawlKey, q, max),
    keenable: () => keenableWebSearch(o.keenableKey, q, max, o.prefer === 'keenable'),
  }
  const order = [
    o.prefer,
    ...(
      [
        'serper',
        'serply',
        'searchapi',
        'tavily',
        'parallel',
        'exa',
        'firecrawl',
        'keenable',
      ] as const
    ).filter((id) => id !== o.prefer),
  ]
  for (const id of order) {
    const r = await keyed[id]()
    if (r) return r
  }
  try {
    return { results: await duckWebSearch(q, max), method: 'duckduckgo' }
  } catch (err) {
    // an unreachable backend must not read as an empty result set
    return { results: [], method: 'error', error: `duckduckgo: ${String(err)}` }
  }
}

// ── Image search ────────────────────────────────────────────────────

export async function imageSearch(
  query: string,
  maxResults = 8,
  options: boolean | SearchOptions = true,
): Promise<{
  images: ImageSearchResult[]
  method: string
  error?: string
}> {
  const o = normalizeOptions(options)
  const { query: q, max } = normalizeSearchArgs(query, maxResults, 8)
  if (o.prefer === 'gensearch') return { images: [], method: 'gensearch' }
  if (o.useGsk && hasGskAuth()) {
    try {
      const images = filterUsableImages(await gskImageSearch(q, max))
      if (images.length) return { images, method: 'gsk' }
    } catch {
      /* fall back to Serper/Serply/SearchApi/DuckDuckGo */
    }
  }
  // Tavily and Parallel have no image endpoint; Serper, Serply and SearchApi are the keyed
  // image backends. Serper goes first unless another one is the preferred provider.
  const keyed = {
    serper: () => serperImageSearch(o.serperKey, q, max),
    serply: () => serplyImageSearch(o.serplyKey, q, max),
    searchapi: () => searchapiImageSearch(o.searchapiKey, q, max),
  }
  const order = (['serper', 'serply', 'searchapi'] as const).filter((id) => id !== o.prefer)
  if (o.prefer in keyed) order.unshift(o.prefer as keyof typeof keyed)
  for (const id of order) {
    const r = await keyed[id]()
    // A backend that only offered unusable (tiny) images falls through to the next one
    if (r && r.images.length > 0) {
      const usable = filterUsableImages(r.images)
      if (usable.length) return { images: usable, method: r.method }
    }
  }
  try {
    return { images: filterUsableImages(await duckImageSearch(q, max)), method: 'duckduckgo' }
  } catch (err) {
    // an unreachable backend must not read as an empty gallery
    return { images: [], method: 'error', error: `duckduckgo: ${String(err)}` }
  }
}

/** Icons, buttons and avatars render as junk when a slide crops them into a
 * content frame — anything a backend reports smaller than this is dropped
 * (genoffice#1819). Entries without dimension metadata are kept (no evidence, no verdict). */
export const MIN_USABLE_IMAGE_PX = 200

export function filterUsableImages(images: ImageSearchResult[]): ImageSearchResult[] {
  return images.filter((im) => {
    if (typeof im.width !== 'number' && typeof im.height !== 'number') return true
    return (
      (im.width ?? Number.POSITIVE_INFINITY) >= MIN_USABLE_IMAGE_PX &&
      (im.height ?? Number.POSITIVE_INFINITY) >= MIN_USABLE_IMAGE_PX
    )
  })
}

async function serperImageSearch(
  key: string,
  q: string,
  max: number,
): Promise<{ images: ImageSearchResult[]; method: string } | null> {
  if (!key) return null
  try {
    const data = await fetchWithTimeout(
      'https://google.serper.dev/images',
      {
        method: 'POST',
        headers: { 'X-API-KEY': key, 'Content-Type': 'application/json' },
        body: JSON.stringify({ q, num: Math.min(max, 10), gl: 'us', hl: 'en' }),
      },
      async (resp) => (resp.ok ? asRecord(await resp.json()) : null),
    )
    if (!data) return null
    const raw: unknown[] = Array.isArray(data.images) ? data.images : []
    const images: ImageSearchResult[] = []
    for (const item of raw) {
      const img = asRecord(item)
      const imageUrl = String(img.imageUrl ?? img.original ?? '')
      if (!imageUrl) continue
      if (isCopyrightHost(imageUrl)) continue
      const entry: ImageSearchResult = {
        title: String(img.title ?? ''),
        imageUrl,
        sourceUrl: String(img.link ?? ''),
        source: String(img.source ?? safeHost(img.link)),
      }
      if (typeof img.imageWidth === 'number') entry.width = img.imageWidth
      if (typeof img.imageHeight === 'number') entry.height = img.imageHeight
      images.push(entry)
      if (images.length >= max) break
    }
    return images.length ? { images, method: 'serper' } : null
  } catch {
    return null
  }
}

/** Serply returns a fixed page of 20 images, so the limit is applied locally. */
async function serplyImageSearch(
  key: string,
  q: string,
  max: number,
): Promise<{ images: ImageSearchResult[]; method: string } | null> {
  if (!key) return null
  try {
    const data = await fetchWithTimeout(
      `https://api.serply.io/v1/image?${new URLSearchParams({ q })}`,
      { headers: SERPLY_HEADERS(key) },
      async (resp) => (resp.ok ? asRecord(await resp.json()) : null),
    )
    if (!data) return null
    const raw: unknown[] = Array.isArray(data.image_results) ? data.image_results : []
    const images: ImageSearchResult[] = []
    for (const item of raw) {
      const result = asRecord(item)
      const original = asRecord(result.original_image)
      const thumb = asRecord(result.image)
      const link = asRecord(result.link)
      const imageUrl = String(original.src ?? thumb.src ?? '')
      if (!/^https?:\/\//i.test(imageUrl) || isCopyrightHost(imageUrl)) continue
      const entry: ImageSearchResult = {
        title: String(link.title ?? thumb.alt ?? ''),
        imageUrl,
        sourceUrl: String(link.href ?? ''),
        source: String(link.domain ?? safeHost(link.href)),
      }
      // dimensions arrive as strings ("330")
      const width = Number(original.width)
      const height = Number(original.height)
      if (Number.isFinite(width) && width > 0) entry.width = width
      if (Number.isFinite(height) && height > 0) entry.height = height
      images.push(entry)
      if (images.length >= max) break
    }
    return images.length ? { images, method: 'serply' } : null
  } catch {
    return null
  }
}

/** SearchApi returns a fixed page of Google Images results, so the limit is applied locally. */
async function searchapiImageSearch(
  key: string,
  q: string,
  max: number,
): Promise<{ images: ImageSearchResult[]; method: string } | null> {
  if (!key) return null
  try {
    const data = await fetchWithTimeout(
      `https://www.searchapi.io/api/v1/search?${new URLSearchParams({ engine: 'google_images', q })}`,
      { headers: SEARCHAPI_HEADERS(key) },
      async (resp) => (resp.ok ? asRecord(await resp.json()) : null),
    )
    if (!data) return null
    const raw: unknown[] = Array.isArray(data.images) ? data.images : []
    const images: ImageSearchResult[] = []
    for (const item of raw) {
      const result = asRecord(item)
      const original = asRecord(result.original)
      const source = asRecord(result.source)
      const imageUrl = String(original.link ?? result.thumbnail ?? '')
      if (!/^https?:\/\//i.test(imageUrl) || isCopyrightHost(imageUrl)) continue
      const entry: ImageSearchResult = {
        title: String(result.title ?? ''),
        imageUrl,
        sourceUrl: String(source.link ?? ''),
        source: String(source.name ?? safeHost(source.link)),
      }
      if (typeof original.width === 'number' && original.width > 0) entry.width = original.width
      if (typeof original.height === 'number' && original.height > 0) entry.height = original.height
      images.push(entry)
      if (images.length >= max) break
    }
    return images.length ? { images, method: 'searchapi' } : null
  } catch {
    return null
  }
}

// ── DuckDuckGo fallback (no key / quota exhausted) ──────────────────
// These throw on network/HTTP failure so the caller can distinguish
// "backend unreachable" from a genuinely empty result set.

// short timeout: an unreachable backend should fail fast so the next one gets its turn
const FALLBACK_TIMEOUT_MS = 5000

const BROWSER_HEADERS = {
  'User-Agent':
    'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36',
  'Accept-Language': 'en-US,en;q=0.9',
}

async function duckWebSearch(query: string, maxResults: number): Promise<WebSearchResult[]> {
  // DuckDuckGo HTML endpoint (lightweight, no key needed)
  const html = await fetchWithTimeout(
    `https://html.duckduckgo.com/html/?q=${encodeURIComponent(query)}`,
    { headers: BROWSER_HEADERS, timeoutMs: FALLBACK_TIMEOUT_MS },
    async (resp) => {
      if (!resp.ok) throw new Error(`http ${resp.status}`)
      return await resp.text()
    },
  )
  const results: WebSearchResult[] = []
  const re = /<a[^>]*class="result__a"[^>]*href="([^"]+)"[^>]*>([\s\S]*?)<\/a>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(html)) !== null && results.length < maxResults) {
    const url = decodeDuckUrl(m[1]!)
    const title = stripTags(m[2]!)
    if (url && title) results.push({ title, url, snippet: '' })
  }
  return results
}

async function duckImageSearch(query: string, maxResults: number): Promise<ImageSearchResult[]> {
  // DuckDuckGo i.js needs a vqd token, so it takes two steps
  const tokenHtml = await fetchWithTimeout(
    `https://duckduckgo.com/?q=${encodeURIComponent(query)}`,
    { headers: BROWSER_HEADERS, timeoutMs: FALLBACK_TIMEOUT_MS },
    async (resp) => {
      if (!resp.ok) throw new Error(`http ${resp.status}`)
      return await resp.text()
    },
  )
  const vqd = /vqd=["']?([\d-]+)["']?/.exec(tokenHtml)?.[1]
  if (!vqd) throw new Error('no vqd token')
  const data = await fetchWithTimeout(
    `https://duckduckgo.com/i.js?l=us-en&o=json&q=${encodeURIComponent(query)}&vqd=${vqd}`,
    {
      headers: { ...BROWSER_HEADERS, Referer: 'https://duckduckgo.com/' },
      timeoutMs: FALLBACK_TIMEOUT_MS,
    },
    async (resp) => {
      if (!resp.ok) throw new Error(`http ${resp.status}`)
      return asRecord(await resp.json())
    },
  )
  const list: unknown[] = Array.isArray(data.results) ? data.results : []
  const out: ImageSearchResult[] = []
  for (const item of list) {
    const img = asRecord(item)
    const imageUrl = String(img.image ?? '')
    if (!imageUrl || isCopyrightHost(imageUrl)) continue
    const entry: ImageSearchResult = {
      title: String(img.title ?? ''),
      imageUrl,
      sourceUrl: String(img.url ?? ''),
      source: safeHost(img.url),
    }
    if (typeof img.width === 'number') entry.width = img.width
    if (typeof img.height === 'number') entry.height = img.height
    out.push(entry)
    if (out.length >= maxResults) break
  }
  return out
}

// ── utils ───────────────────────────────────────────────────────────

async function fetchWithTimeout<T>(
  url: string,
  init: RequestInit & { timeoutMs?: number },
  consume: (response: Response) => Promise<T>,
): Promise<T> {
  const controller = new AbortController()
  const timer = setTimeout(() => controller.abort(), init.timeoutMs ?? 15000)
  try {
    const response = await fetch(url, { ...init, signal: controller.signal })
    return await consume(response)
  } finally {
    clearTimeout(timer)
  }
}

function stripTags(s: string): string {
  return s
    .replace(/<[^>]+>/g, '')
    .replace(/&quot;/g, '"')
    .replace(/&#x27;/g, "'")
    .replace(/&#39;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
    .trim()
}

function decodeDuckUrl(href: string): string {
  // DuckDuckGo result links are often /l/?uddg=<encoded>
  const m = /[?&]uddg=([^&]+)/.exec(href)
  if (m) {
    try {
      return decodeURIComponent(m[1]!)
    } catch {
      return '' // a malformed escape is one dead link, not a failed search
    }
  }
  return href.startsWith('http') ? href : ''
}
