/**
 * The three kinds of request voice control makes, against an OpenAI-compatible
 * endpoint or the model chosen under AI Model.
 *
 * Electron-free, so the request shapes run under vitest against a fake fetch.
 */

import type { AgentImage, AgentMessage, AgentToolCall, AgentToolDef } from '@genoffice/agent-core'
import { streamForProvider, type AiProviderConfig, type AiProviderId } from '@genoffice/ai-provider'
import type { VoiceEndpoint } from '../../shared/voice-shell-api'
import type { ChatMessage, ChatRequest, ChatToolCall } from './voice-agent'

export interface ChatEndpoint extends VoiceEndpoint {
  headers?: Record<string, string>
  /** fields merged into the request body */
  extra?: Record<string, unknown>
}

const MAX_TOKENS = 2000
// the main model may reason before it answers, out of the same budget
const MAIN_MODEL_MAX_TOKENS = 8000

/** `path` goes before any query string, so a base that pins `?api-version=` keeps it last. */
export function endpointUrl(baseUrl: string, path: string): string {
  const q = baseUrl.indexOf('?')
  const base = (q === -1 ? baseUrl : baseUrl.slice(0, q)).replace(/\/+$/, '')
  return `${base}${path}${q === -1 ? '' : baseUrl.slice(q)}`
}

function auth(endpoint: {
  apiKey: string
  headers?: Record<string, string>
}): Record<string, string> {
  return {
    ...(endpoint.apiKey ? { Authorization: `Bearer ${endpoint.apiKey}` } : {}),
    ...endpoint.headers,
  }
}

/** The endpoint does not have the voice it was asked to speak in. */
export class UnknownVoiceError extends Error {}

async function failure(response: Response, what: string): Promise<Error> {
  const body = (await response.json().catch(() => null)) as {
    error?: { message?: unknown; param?: unknown } | string
  } | null
  const error = typeof body?.error === 'string' ? { message: body.error } : body?.error
  const detail = error?.message
  const message =
    typeof detail === 'string' && detail ? detail : `${what} failed (HTTP ${response.status}).`
  return response.status === 400 && error?.param === 'voice'
    ? new UnknownVoiceError(message)
    : new Error(message)
}

export async function completeOpenAi(
  endpoint: ChatEndpoint,
  request: ChatRequest,
  signal: AbortSignal,
  onBody?: (body: string) => void,
): Promise<{
  message: ChatMessage
  usage: { prompt_tokens?: number; completion_tokens?: number }
}> {
  const requestBody = JSON.stringify({
    model: endpoint.model,
    ...endpoint.extra,
    max_tokens: MAX_TOKENS,
    messages: request.messages,
    ...(request.tools.length ? { tools: request.tools } : {}),
  })
  onBody?.(requestBody)
  const response = await fetch(endpointUrl(endpoint.baseUrl, '/chat/completions'), {
    method: 'POST',
    headers: { ...auth(endpoint), 'Content-Type': 'application/json' },
    body: requestBody,
    signal,
  })
  if (!response.ok) throw await failure(response, 'The model request')
  const body = (await response.json().catch(() => null)) as {
    choices?: Array<{ message?: ChatMessage }>
    usage?: { prompt_tokens?: number; completion_tokens?: number }
  } | null
  const message = body?.choices?.[0]?.message
  if (!message) throw new Error('The model sent no reply.')
  return { message, usage: body?.usage ?? {} }
}

const DATA_URL_RE = /^data:([^;,]+);base64,(.*)$/s

function parseArguments(raw: string): Record<string, unknown> {
  try {
    const value: unknown = JSON.parse(raw || '{}')
    return value && typeof value === 'object' && !Array.isArray(value)
      ? (value as Record<string, unknown>)
      : {}
  } catch {
    return {}
  }
}

/** The loop's OpenAI-shaped turns as the provider package takes them. */
export function toAgentTurns(messages: ChatMessage[]): { system: string; turns: AgentMessage[] } {
  const system: string[] = []
  const turns: AgentMessage[] = []
  const names = new Map<string, string>()
  for (const message of messages) {
    const parts = typeof message.content === 'string' ? null : (message.content ?? [])
    const words =
      typeof message.content === 'string'
        ? message.content
        : (parts ?? []).flatMap((part) => (part.type === 'text' ? [part.text] : [])).join('\n')
    if (message.role === 'system') {
      system.push(words)
    } else if (message.role === 'user') {
      const images: AgentImage[] = (parts ?? []).flatMap((part) => {
        const match = part.type === 'image_url' ? DATA_URL_RE.exec(part.image_url.url) : null
        return match ? [{ mime: match[1]!, base64: match[2]! }] : []
      })
      turns.push({ role: 'user', text: words, ...(images.length ? { images } : {}) })
    } else if (message.role === 'assistant') {
      const toolCalls: AgentToolCall[] = (message.tool_calls ?? []).map((call) => {
        names.set(call.id, call.function.name)
        return {
          id: call.id,
          name: call.function.name,
          input: parseArguments(call.function.arguments),
          ...(call.signature ? { signature: call.signature } : {}),
        }
      })
      const reasoning = message.reasoning_content
      turns.push({
        role: 'assistant',
        text: words,
        ...(toolCalls.length ? { toolCalls } : {}),
        ...(typeof reasoning === 'string' && reasoning ? { reasoning } : {}),
      })
    } else {
      const result = {
        id: message.tool_call_id ?? '',
        name: names.get(message.tool_call_id ?? '') ?? '',
        output: words,
      }
      const last = turns.at(-1)
      // the results of one assistant turn travel together
      if (last?.role === 'tool') last.results.push(result)
      else turns.push({ role: 'tool', results: [result] })
    }
  }
  return { system: system.join('\n\n'), turns }
}

/** One round on the model chosen under AI Model, whatever protocol it speaks. */
export async function completeWithProvider(
  provider: AiProviderId,
  config: AiProviderConfig,
  request: ChatRequest,
  signal: AbortSignal,
): Promise<ChatMessage> {
  const { system, turns } = toAgentTurns(request.messages)
  const tools: AgentToolDef[] = request.tools.map((tool) => ({
    name: tool.function.name,
    description: tool.function.description,
    inputSchema: tool.function.parameters,
  }))
  let content = ''
  let reasoning = ''
  const calls: ChatToolCall[] = []
  let stopReason = ''
  await streamForProvider(provider, config, system, turns, tools, MAIN_MODEL_MAX_TOKENS, {
    onDelta: (delta) => {
      content += delta
    },
    onReasoningDelta: (delta) => {
      reasoning += delta
    },
    onToolCall: (call) => {
      calls.push({
        id: call.id,
        type: 'function',
        function: {
          name: call.name,
          // not JSON on purpose: the loop refuses the call and tells the model why
          arguments: call.inputError
            ? `invalid arguments: ${call.inputError}`
            : JSON.stringify(call.input ?? {}),
        },
        ...(call.signature ? { signature: call.signature } : {}),
      })
    },
    onStopReason: (reason) => {
      stopReason = reason
    },
    signal,
  })
  if (stopReason === 'max_tokens') {
    throw new Error('The main model ran out of output before it finished. Try a shorter command.')
  }
  return {
    role: 'assistant',
    content,
    ...(calls.length ? { tool_calls: calls } : {}),
    ...(reasoning ? { reasoning_content: reasoning } : {}),
  }
}

/** Mono PCM16 in a WAV container, the one audio format every transcription endpoint reads. */
export function pcmToWav(pcm: Uint8Array, sampleRate: number): Uint8Array<ArrayBuffer> {
  const wav = new Uint8Array(44 + pcm.byteLength)
  const view = new DataView(wav.buffer)
  const ascii = (offset: number, value: string) => {
    for (let i = 0; i < value.length; i++) view.setUint8(offset + i, value.charCodeAt(i))
  }
  ascii(0, 'RIFF')
  view.setUint32(4, 36 + pcm.byteLength, true)
  ascii(8, 'WAVEfmt ')
  view.setUint32(16, 16, true)
  view.setUint16(20, 1, true)
  view.setUint16(22, 1, true)
  view.setUint32(24, sampleRate, true)
  view.setUint32(28, sampleRate * 2, true)
  view.setUint16(32, 2, true)
  view.setUint16(34, 16, true)
  ascii(36, 'data')
  view.setUint32(40, pcm.byteLength, true)
  wav.set(pcm, 44)
  return wav
}

/** `pcm`: mono PCM16. Resolves the text as the endpoint returned it. */
export async function transcribeOpenAi(
  endpoint: VoiceEndpoint,
  pcm: Uint8Array,
  sampleRate: number,
  prompt: string,
  signal: AbortSignal,
): Promise<string> {
  const form = new FormData()
  form.append('file', new Blob([pcmToWav(pcm, sampleRate)], { type: 'audio/wav' }), 'speech.wav')
  form.append('model', endpoint.model)
  form.append('response_format', 'json')
  if (prompt) form.append('prompt', prompt)
  const response = await fetch(endpointUrl(endpoint.baseUrl, '/audio/transcriptions'), {
    method: 'POST',
    headers: auth(endpoint),
    body: form,
    signal,
  })
  if (!response.ok) throw await failure(response, 'Speech recognition')
  const body = (await response.json().catch(() => null)) as { text?: unknown } | null
  if (typeof body?.text !== 'string') throw new Error('Speech recognition sent no text.')
  return body.text
}

export interface SpeechEndpoint extends VoiceEndpoint {
  voice?: string
  headers?: Record<string, string>
}

function speechResponse(
  endpoint: SpeechEndpoint,
  text: string,
  format: 'mp3' | 'pcm',
  signal: AbortSignal,
): Promise<Response> {
  return fetch(endpointUrl(endpoint.baseUrl, '/audio/speech'), {
    method: 'POST',
    headers: { ...auth(endpoint), 'Content-Type': 'application/json' },
    body: JSON.stringify({
      model: endpoint.model,
      input: text,
      ...(endpoint.voice ? { voice: endpoint.voice } : {}),
      response_format: format,
    }),
    signal,
  })
}

/** `text` read aloud as an MP3. */
export async function speechOpenAi(
  endpoint: SpeechEndpoint,
  text: string,
  signal: AbortSignal,
): Promise<ArrayBuffer> {
  const response = await speechResponse(endpoint, text, 'mp3', signal)
  if (!response.ok) throw await failure(response, 'Speech output')
  const audio = await response.arrayBuffer()
  if (!audio.byteLength) throw new Error('Speech output sent no audio.')
  return audio
}

const PCM_SAMPLE_RATE = 24000

export type SpeechFormat = 'pcm' | 'mp3'
export type SpeechPiece = { pcm: ArrayBuffer; sampleRate: number } | { mp3: ArrayBuffer }

/**
 * `text` read aloud, each piece handed on as it arrives. `timed` is told how fast the audio came,
 * in kbit/s, also for a stream that broke off: a link too slow for it is the likeliest reason.
 */
export async function streamSpeechOpenAi(
  endpoint: SpeechEndpoint,
  text: string,
  signal: AbortSignal,
  format: SpeechFormat,
  onPiece: (piece: SpeechPiece) => void,
  timed: (kbps: number | null) => void = () => {},
): Promise<void> {
  const response = await speechResponse(endpoint, text, format, signal)
  if (!response.ok) throw await failure(response, 'Speech output')
  // an endpoint that ignores the format sends something else, which would play as noise
  const type = response.headers.get('content-type') ?? ''
  if (!(format === 'pcm' ? /pcm|l16/i : /mpeg|mp3/i).test(type) || !response.body) {
    void response.body?.cancel()
    throw new Error(`Speech output is not ${format.toUpperCase()} audio.`)
  }
  const sampleRate = Number(response.headers.get('x-sample-rate')) || PCM_SAMPLE_RATE
  const reader = response.body.getReader()
  let carry: Uint8Array | null = null
  let since = 0
  let bits = 0
  try {
    await pieces()
  } finally {
    const ms = since ? Date.now() - since : 0
    timed(ms >= MIN_MEASURE_MS ? bits / ms : null)
  }
  if (!since) throw new Error('Speech output sent no audio.')

  async function pieces(): Promise<void> {
    for (;;) {
      const { done, value } = await reader.read()
      if (done) break
      if (!value.length) continue
      // the first piece is not counted: how long it took says nothing of the link
      if (since) bits += value.length * 8
      else since = Date.now()
      if (format === 'mp3') {
        onPiece({ mp3: value.slice().buffer as ArrayBuffer })
        continue
      }
      let bytes: Uint8Array = value
      if (carry) {
        bytes = new Uint8Array(1 + value.length)
        bytes[0] = carry[0]!
        bytes.set(value, 1)
      }
      // a network chunk can end in the middle of a sample
      const whole = bytes.length - (bytes.length % 2)
      carry = whole < bytes.length ? bytes.slice(whole) : null
      if (whole) onPiece({ pcm: bytes.slice(0, whole).buffer as ArrayBuffer, sampleRate })
    }
  }
}

// PCM at 24 kHz needs 384 kbit/s to keep up with its own playing
const MIN_MEASURE_MS = 300
const PCM_NEEDS_KBPS = 768
const PCM_PROVEN_KBPS = 500

/**
 * The format for the next reply, from how fast this one came: PCM while the link carries it with
 * room to spare, MP3 (an eighth of the bytes) once it does not. An MP3 never arrives faster than
 * it is made, so a link is taken as fast again on less than PCM asked for.
 */
export function nextSpeechFormat(format: SpeechFormat, kbps: number | null): SpeechFormat {
  if (kbps === null) return format
  if (format === 'pcm') return kbps < PCM_NEEDS_KBPS ? 'mp3' : 'pcm'
  return kbps >= PCM_PROVEN_KBPS ? 'pcm' : 'mp3'
}

const TRIAL_MS = 250

/**
 * Whether a link not timed yet carries PCM, from the first quarter second of a stream: told each
 * piece's bytes as it arrives, it answers once it knows. The pieces are kept back meanwhile, so
 * a slow link's reply can be asked for again as MP3 with nothing of it played.
 */
export function createLinkTrial(): (bytes: number, now: number) => 'wait' | 'fast' | 'slow' {
  let since = 0
  let bits = 0
  return (bytes, now) => {
    if (!since) {
      since = now
      return 'wait'
    }
    bits += bytes * 8
    const ms = now - since
    if (ms < TRIAL_MS) return 'wait'
    return bits / ms >= PCM_NEEDS_KBPS ? 'fast' : 'slow'
  }
}

/** A reply as the stretches to request at once: the first clause alone is ready sooner. */
export function spokenPieces(text: string): string[] {
  const cut = /^.{5,}?[\u3002\uff01\uff1f\uff0c\uff1b!?;,]\s*/.exec(text)
  if (!cut || text.length - cut[0].length < 6) return [text]
  return [cut[0].trim(), text.slice(cut[0].length).trim()]
}
