/**
 * ai:web-search / ai:image-search for the editors' main processes: reads
 * ai-settings.json live and turns the search provider choice into
 * SearchOptions — Genspark keeps the historic chain (gsk when signed in and
 * cloud tools are on, then env keys, then free Parallel MCP, then DuckDuckGo); a
 * selected custom provider runs first and skips gsk. Keenable's free endpoint
 * only runs when Keenable is the selected provider.
 *
 * Keenable also takes optional context with a search (see keenableContext in ./index): the
 * caller's `objective`, a random session id and the configured model id. Only Keenable reads
 * them; no other backend's request changes.
 */

import { randomUUID } from 'node:crypto'
import {
  activeSearchProvider,
  cloudToolsEnabled,
  type AiSearchProviderId,
  type AiSettings,
} from '@genoffice/ai-provider'
import { imageSearch, webSearch, type SearchOptions } from './index'
import { readAiSettingsFile } from './media-tools'

export function searchOptionsFromSettings(settings: AiSettings): SearchOptions {
  const provider = activeSearchProvider(settings)
  if (provider === 'genspark') return { useGsk: cloudToolsEnabled(settings) }
  const key = settings.search!.providers?.[provider]?.apiKey?.trim() ?? ''
  if (provider === 'parallel') return { useGsk: false, parallelKey: key, prefer: 'parallel' }
  if (provider === 'serply') return { useGsk: false, serplyKey: key, prefer: 'serply' }
  if (provider === 'searchapi') return { useGsk: false, searchapiKey: key, prefer: 'searchapi' }
  if (provider === 'exa') return { useGsk: false, exaKey: key, prefer: 'exa' }
  if (provider === 'firecrawl') return { useGsk: false, firecrawlKey: key, prefer: 'firecrawl' }
  if (provider === 'keenable') return { useGsk: false, keenableKey: key, prefer: 'keenable' }
  return provider === 'tavily'
    ? { useGsk: false, tavilyKey: key, prefer: 'tavily' }
    : { useGsk: false, serperKey: key }
}

/**
 * One random id for this process, so Keenable can group the searches of one app run. The main
 * process is not told where a conversation starts, so this is per run, never a user or account id.
 */
const SESSION_ID = randomUUID()

export interface WebSearchContext {
  /** public task context for the search; omitted when absent */
  objective?: string | undefined
  /** model id sent to Keenable; '' sends none, undefined uses the configured model */
  clientModel?: string | undefined
}

export function webSearchTool(
  settingsPath: string,
  query: string,
  maxResults = 6,
  context: WebSearchContext = {},
) {
  const settings = readAiSettingsFile(settingsPath)
  const options = searchOptionsFromSettings(settings)
  if (options.prefer === 'keenable') {
    options.sessionId = SESSION_ID
    options.clientModel =
      context.clientModel ?? settings.providers?.[settings.provider]?.model ?? ''
    if (context.objective) options.objective = context.objective
  }
  return webSearch(query, maxResults, options)
}

export function imageSearchTool(settingsPath: string, query: string, maxResults = 8) {
  return imageSearch(query, maxResults, searchOptionsFromSettings(readAiSettingsFile(settingsPath)))
}

/** settings-UI test: the selected backend (keyed or free) must answer one minimal query. */
export async function testSearchProvider(
  provider: AiSearchProviderId,
  apiKey: string,
): Promise<{ ok: boolean; error?: string }> {
  if (provider === 'genspark') return { ok: true }
  apiKey = apiKey.trim()
  if (!apiKey && provider !== 'parallel' && provider !== 'keenable')
    return { ok: false, error: 'API key is empty' }
  const options: SearchOptions = {
    useGsk: false,
    serperKey: provider === 'serper' ? apiKey : '',
    serplyKey: provider === 'serply' ? apiKey : '',
    searchapiKey: provider === 'searchapi' ? apiKey : '',
    tavilyKey: provider === 'tavily' ? apiKey : '',
    parallelKey: provider === 'parallel' ? apiKey : '',
    exaKey: provider === 'exa' ? apiKey : '',
    firecrawlKey: provider === 'firecrawl' ? apiKey : '',
    keenableKey: provider === 'keenable' ? apiKey : '',
    prefer: provider,
  }
  const r = await webSearch('GenOffice', 1, options)
  if (r.method === provider) return { ok: true }
  return {
    ok: false,
    error:
      r.method === 'error'
        ? (r.error ?? 'search failed')
        : `${provider} did not answer (service unavailable, key rejected or quota exhausted); fell back to ${r.method}`,
  }
}
