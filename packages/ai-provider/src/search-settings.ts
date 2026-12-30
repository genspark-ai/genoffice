import type {
  AiSearchProviderId,
  AiSearchProviderMeta,
  AiSearchSettings,
  AiSettings,
} from './types'

export const AI_SEARCH_PROVIDERS: AiSearchProviderMeta[] = [
  {
    id: 'genspark',
    label: 'Genspark',
    keyPlaceholder: 'Not required - sign in to Genspark',
    imageSearch: true,
  },
  { id: 'serper', label: 'Serper', keyPlaceholder: 'Serper API key', imageSearch: true },
  { id: 'serply', label: 'Serply', keyPlaceholder: 'Serply API key', imageSearch: true },
  { id: 'searchapi', label: 'SearchApi', keyPlaceholder: 'SearchApi API key', imageSearch: true },
  { id: 'tavily', label: 'Tavily', keyPlaceholder: 'tvly-...', imageSearch: false },
  { id: 'parallel', label: 'Parallel', keyPlaceholder: 'Parallel API key', imageSearch: false },
  // exa/firecrawl: AI-search APIs without an image endpoint (like Tavily/Parallel)
  { id: 'exa', label: 'Exa', keyPlaceholder: 'Exa API key', imageSearch: false },
  { id: 'firecrawl', label: 'Firecrawl', keyPlaceholder: 'fc-...', imageSearch: false },
  // keenable: keyless like Parallel; a key only raises the rate limits
  { id: 'keenable', label: 'Keenable', keyPlaceholder: 'Keenable API key', imageSearch: false },
  {
    id: 'gensearch',
    label: 'Gen Search (local)',
    keyPlaceholder: 'Optional - only if the index requires a key',
    imageSearch: false,
  },
]

export function defaultAiSearchSettings(): AiSearchSettings {
  return {
    provider: 'genspark',
    providers: {
      serper: { apiKey: '' },
      serply: { apiKey: '' },
      searchapi: { apiKey: '' },
      tavily: { apiKey: '' },
      parallel: { apiKey: '' },
      exa: { apiKey: '' },
      firecrawl: { apiKey: '' },
      keenable: { apiKey: '' },
      gensearch: { apiKey: '', baseUrl: '' },
    },
  }
}

export function resolveAiSearchSettings(
  stored: Partial<AiSearchSettings> | undefined,
): AiSearchSettings {
  const defaults = defaultAiSearchSettings()
  if (!stored) return defaults
  const providers = { ...defaults.providers }
  for (const id of [
    'serper',
    'serply',
    'searchapi',
    'tavily',
    'parallel',
    'exa',
    'firecrawl',
    'keenable',
  ] as const) {
    const key = stored.providers?.[id]?.apiKey
    if (typeof key === 'string') providers[id] = { apiKey: key.trim() }
  }
  const gensearch = stored.providers?.gensearch
  providers.gensearch = {
    apiKey: typeof gensearch?.apiKey === 'string' ? gensearch.apiKey.trim() : '',
    baseUrl: typeof gensearch?.baseUrl === 'string' ? gensearch.baseUrl.trim() : '',
  }
  return { provider: stored.provider ?? defaults.provider, providers }
}

/**
 * Parallel and Keenable can run keylessly; Gen Search never falls back (a key is optional);
 * other custom providers require a key or fall back to Genspark.
 */
export function activeSearchProvider(settings: Pick<AiSettings, 'search'>): AiSearchProviderId {
  const search = settings.search
  if (!search || search.provider === 'genspark') return 'genspark'
  if (!AI_SEARCH_PROVIDERS.some((m) => m.id === search.provider)) return 'genspark'
  if (search.provider === 'parallel' || search.provider === 'keenable') return search.provider
  // Gen Search stays selected without a usable URL: its search then fails instead of
  // falling back to an internet backend, since its queries must not leave the site.
  if (search.provider === 'gensearch') return 'gensearch'
  // Trim-aware: a whitespace-only key from in-memory settings falls back
  // instead of sending `Bearer    ` to the search backend.
  return search.providers?.[search.provider]?.apiKey?.trim() ? search.provider : 'genspark'
}
