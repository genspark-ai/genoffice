import type { AgentMessage, AgentToolDef } from '@genoffice/agent-core'
import { withOutputCapFallback } from './output-cap'
import { streamAnthropic } from './protocols/anthropic'
import { streamGemini } from './protocols/gemini'
import { streamOpenAiCompatible } from './protocols/openai-compatible'
import { streamOpenAiResponses } from './protocols/openai-responses'
import { streamCodexAppServer } from './codex-app-server'
import type { StreamCallbacks } from './protocols/shared'
import { getProviderAdapter, type AiProtocol } from './registry'
import {
  anthropicThinkingFields,
  geminiThinkingLevelFor,
  openAiEffortFor,
  toggleThinkingBodyFor,
} from './thinking-effort'
import type { AiProviderConfig, AiProviderId } from './types'

export { streamAnthropic } from './protocols/anthropic'
export { streamGemini } from './protocols/gemini'
export { streamOpenAiCompatible } from './protocols/openai-compatible'
export { streamOpenAiResponses } from './protocols/openai-responses'
export { AiCreditsError, sseLines } from './protocols/shared'
export type { StreamCallbacks } from './protocols/shared'

/** route a streaming, tool-calling-capable turn by provider id */
export async function streamForProvider(
  provider: AiProviderId,
  config: AiProviderConfig,
  system: string,
  messages: AgentMessage[],
  tools: AgentToolDef[],
  maxTokens: number,
  cb: StreamCallbacks,
): Promise<void> {
  const endpoint = getProviderAdapter(provider).resolveEndpoint(config)
  const { baseUrl } = endpoint
  const wireConfig = endpoint.model ? { ...config, model: endpoint.model } : config
  if (endpoint.protocol === 'codex-app-server') {
    return streamCodexAppServer(wireConfig, system, messages, tools, maxTokens, cb)
  }
  // A model the user declared a ceiling for outranks the caller's budget; the
  // endpoint's own 400 would otherwise cost a billed round trip.
  const cap = endpoint.maxTokens !== undefined ? Math.min(maxTokens, endpoint.maxTokens) : maxTokens
  const protocol: Exclude<AiProtocol, 'codex-app-server'> = endpoint.protocol
  return withOutputCapFallback(baseUrl, wireConfig.model, cap, (tokens) => {
    switch (protocol) {
      case 'anthropic':
        return streamAnthropic(wireConfig, system, messages, tools, tokens, cb, baseUrl, {
          headers: endpoint.headers,
          idleTimeoutMs: endpoint.idleTimeoutMs,
          ...anthropicThinkingFields(config),
        })
      case 'gemini':
        return streamGemini(wireConfig, system, messages, tools, tokens, cb, baseUrl, {
          omitTemperature: endpoint.omitTemperature,
          headers: endpoint.headers,
          idleTimeoutMs: endpoint.idleTimeoutMs,
          thinkingLevel: geminiThinkingLevelFor(config),
        })
      case 'openai-compatible':
        return streamOpenAiCompatible(baseUrl, wireConfig, system, messages, tools, tokens, cb, {
          omitTemperature: endpoint.omitTemperature,
          useMaxCompletionTokens: endpoint.useMaxCompletionTokens,
          // a stored pick outranks the profile's own body extras
          bodyExtras: { ...endpoint.bodyExtras, ...toggleThinkingBodyFor(config) },
          echoReasoning: endpoint.echoReasoning,
          headers: endpoint.headers,
          idleTimeoutMs: endpoint.idleTimeoutMs,
          reasoningEffort: openAiEffortFor(config, endpoint.protocol),
        })
      case 'openai-responses':
        return streamOpenAiResponses(baseUrl, wireConfig, system, messages, tools, tokens, cb, {
          bodyExtras: endpoint.bodyExtras,
          headers: endpoint.headers,
          idleTimeoutMs: endpoint.idleTimeoutMs,
          reasoningEffort: openAiEffortFor(config, endpoint.protocol),
        })
    }
  })
}
