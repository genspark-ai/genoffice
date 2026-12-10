import type { AiProviderId } from './types'

/**
 * OpenAI's `GET /v1/models` lists every model the key can reach: embeddings,
 * speech, transcription, realtime, image, moderation and search models sit next
 * to the chat ones. Only ids the chat turn can drive belong in the chat picker.
 */
const OPENAI_CHAT_ID = /^(?:gpt-|chatgpt-|o\d)/i
const OPENAI_NOT_CHAT =
  /(?:embed|tts|whisper|transcribe|realtime|audio|image|dall-e|moderation|search|deep-research|instruct)/i

export const isOpenAiChatModel = (id: string): boolean =>
  OPENAI_CHAT_ID.test(id) && !OPENAI_NOT_CHAT.test(id)

/**
 * The model picker's list once a provider's own /models route has answered
 * (genspark-ai/genoffice#3038).
 *
 * OpenAI: the shipped list stays first and in its order (the models the app is
 * tuned and tool-tested for), followed by the other chat models the key can
 * use, so a newer release is pickable before the app ships it. `keepsShipped`
 * tells the caller the shipped default is still the right one.
 *
 * Any other provider (OpenRouter): the live list replaces the shipped one.
 */
export function liveModelList(
  providerId: AiProviderId | string,
  shipped: readonly string[],
  live: readonly string[],
): { models: string[]; keepsShipped: boolean } {
  if (providerId !== 'openai') return { models: [...live], keepsShipped: false }
  const known = new Set(shipped)
  const extra = [...new Set(live)].filter((id) => !known.has(id) && isOpenAiChatModel(id)).sort()
  return { models: [...shipped, ...extra], keepsShipped: true }
}
