import { chatAnthropic } from './protocols/anthropic'
import { chatGemini } from './protocols/gemini'
import { chatOpenAiCompatible } from './protocols/openai-compatible'
import { chatOpenAiResponses } from './protocols/openai-responses'
import { ResponseBodyTooLargeError } from './protocols/shared'
import { chatCodexAppServer } from './codex-app-server'
import { getProviderAdapter, type ResolvedEndpoint } from './registry'
import {
  anthropicThinkingFields,
  geminiThinkingLevelFor,
  openAiEffortFor,
  toggleThinkingBodyFor,
} from './thinking-effort'
import type { AiChatResponse, AiProviderConfig, AiProviderId } from './types'
import { AI_CHAT_RESPONSE_TIMEOUT_MS, createEndpointWatchdog } from './watchdog'

/** route a one-shot (non-streaming, non-tool-calling) chat call by provider id */
export async function chatForProvider(
  provider: AiProviderId,
  config: AiProviderConfig,
  system: string,
  user: string,
  signal?: AbortSignal,
): Promise<AiChatResponse> {
  // Resolve the endpoint before the watchdog: a config error (unknown
  // provider, missing base URL) reports as a failed reply, not a rejection,
  // and an endpoint's own idle budget must reach the watchdog before the
  // request starts.
  let endpoint: ResolvedEndpoint
  try {
    endpoint = getProviderAdapter(provider).resolveEndpoint(config)
  } catch (e) {
    return { ok: false as const, error: e instanceof Error ? e.message : String(e) }
  }
  // non-streaming: the server generates the full answer before the headers arrive,
  // so the connect phase gets the long budget; the body read then gets the idle budget
  const wd = createEndpointWatchdog(
    signal,
    endpoint.idleTimeoutMs,
    undefined,
    AI_CHAT_RESPONSE_TIMEOUT_MS,
  )
  const result = wd.guard(() => {
    const wireConfig = endpoint.model ? { ...config, model: endpoint.model } : config
    switch (endpoint.protocol) {
      case 'codex-app-server':
        return chatCodexAppServer(wireConfig, system, user, wd.signal)
      case 'anthropic':
        return chatAnthropic(wd, wireConfig, system, user, endpoint.baseUrl, {
          headers: endpoint.headers,
          ...anthropicThinkingFields(config),
        })
      case 'gemini':
        return chatGemini(wd, wireConfig, system, user, endpoint.baseUrl, {
          omitTemperature: endpoint.omitTemperature,
          headers: endpoint.headers,
          thinkingLevel: geminiThinkingLevelFor(config),
        })
      case 'openai-compatible':
        return chatOpenAiCompatible(wd, endpoint.baseUrl, wireConfig, system, user, {
          omitTemperature: endpoint.omitTemperature,
          // a stored pick outranks the profile's own body extras
          bodyExtras: { ...endpoint.bodyExtras, ...toggleThinkingBodyFor(config) },
          headers: endpoint.headers,
          reasoningEffort: openAiEffortFor(config, endpoint.protocol),
        })
      case 'openai-responses':
        return chatOpenAiResponses(wd, endpoint.baseUrl, wireConfig, system, user, {
          bodyExtras: endpoint.bodyExtras,
          headers: endpoint.headers,
          reasoningEffort: openAiEffortFor(config, endpoint.protocol),
        })
    }
  })
  return result.catch((e) => {
    if (e instanceof ResponseBodyTooLargeError) return { ok: false as const, error: e.message }
    throw e
  })
}
