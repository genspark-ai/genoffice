/**
 * The user's own voice: a clone of a recording of them reading a set passage, made and kept by
 * Genspark under their account. Whatever speaks for the user (spoken replies, slide narration)
 * asks here for it, so all of it shares one voice and one record of whether it still exists.
 *
 * Electron-free: the file the voice is recorded in is passed in.
 */

import { createHash } from 'node:crypto'
import { readFileSync, rmSync, writeFileSync } from 'node:fs'
import { GENSPARK_LLM_BASE_URLS } from '@genoffice/ai-provider'
import { gskApiKey } from './gsk'

const TOOLS_URL = 'https://www.genspark.ai/api/tool_cli'
const CLONE_MODEL = 'elevenlabs/voice-clone'
// the clone call wants a line to read back; the audio is not used
const CLONE_LINE = 'OK.'
const HEADERS = { 'X-Agent-Type': 'genoffice' }

/** in the user data directory */
export const OWN_VOICE_FILE = 'own-voice.json'
/** the quickest to answer: for speech the user is waiting on */
export const OWN_VOICE_LIVE_MODEL = 'elevenlabs/eleven_flash_v2_5'
/** the closest to the speaker: for speech made ahead of time */
export const OWN_VOICE_STUDIO_MODEL = 'elevenlabs/eleven_multilingual_v2'

/** `lost`: Genspark no longer has the voice */
export type OwnVoiceStatus = 'none' | 'ready' | 'lost'

export interface StoredOwnVoice {
  voiceId: string
  lost: boolean
}

/** Genspark does not have the voice it was asked to speak in. */
export class OwnVoiceLostError extends Error {}

/** names a sign-in in the file without keeping its key */
export const ownVoiceAccount = (apiKey: string): string =>
  createHash('sha256').update(apiKey).digest('hex').slice(0, 16)

type Voices = Record<string, StoredOwnVoice>

/** One voice a sign-in: another account neither speaks with it nor loses its own. */
export function sanitizeOwnVoices(raw: unknown): Voices {
  const voices: Voices = {}
  const given = (raw as { voices?: unknown } | null)?.voices
  for (const [account, entry] of Object.entries(given && typeof given === 'object' ? given : {})) {
    const { voiceId, lost } = (entry && typeof entry === 'object' ? entry : {}) as Record<
      string,
      unknown
    >
    if (!/^[0-9a-f]{16}$/.test(account)) continue
    if (typeof voiceId !== 'string' || !/^[A-Za-z0-9_\-.]{1,128}$/.test(voiceId)) continue
    voices[account] = { voiceId, lost: lost === true }
  }
  return voices
}

export const ownVoiceStatus = (stored: StoredOwnVoice | null): OwnVoiceStatus =>
  !stored ? 'none' : stored.lost ? 'lost' : 'ready'

// one record a file, shared by every module of the process that speaks for the user
const records = new Map<string, Voices>()
const listeners = new Set<() => void>()

function voicesIn(file: string): Voices {
  let voices = records.get(file)
  if (!voices) {
    try {
      voices = sanitizeOwnVoices(JSON.parse(readFileSync(file, 'utf8')))
    } catch {
      voices = {}
    }
    records.set(file, voices)
  }
  return voices
}

/** The voice of the sign-in `apiKey`. */
export function readOwnVoice(file: string, apiKey: string): StoredOwnVoice | null {
  return (apiKey && voicesIn(file)[ownVoiceAccount(apiKey)]) || null
}

export function writeOwnVoice(file: string, apiKey: string, next: StoredOwnVoice | null): void {
  const { [ownVoiceAccount(apiKey)]: _before, ...others } = voicesIn(file)
  const voices = next ? { ...others, [ownVoiceAccount(apiKey)]: next } : others
  if (Object.keys(voices).length) {
    writeFileSync(file, JSON.stringify({ voices }, null, 2) + '\n', { mode: 0o600 })
  } else rmSync(file, { force: true })
  records.set(file, voices)
  for (const listener of listeners) listener()
}

/** Told when a voice is made, removed or found gone. */
export function onOwnVoiceChange(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

export function markOwnVoiceLost(file: string, apiKey: string, voiceId: string): void {
  const stored = readOwnVoice(file, apiKey)
  if (stored?.voiceId === voiceId && !stored.lost) {
    writeOwnVoice(file, apiKey, { ...stored, lost: true })
  }
}

/** The answer is the last line that carries a status; the lines before it only say the call is alive. */
async function tool(
  apiKey: string,
  name: string,
  args: Record<string, unknown>,
  signal: AbortSignal,
): Promise<Record<string, unknown>> {
  const response = await fetch(`${TOOLS_URL}/${name}`, {
    method: 'POST',
    headers: { ...HEADERS, 'Content-Type': 'application/json', 'X-Api-Key': apiKey },
    body: JSON.stringify(args),
    signal,
  })
  const lines = (await response.text()).split('\n').filter((line) => line.trim())
  let answer: { status?: unknown; message?: unknown; data?: unknown } | null = null
  for (const line of lines) {
    try {
      const parsed = JSON.parse(line) as { status?: unknown }
      if (parsed && typeof parsed.status === 'string') answer = parsed
    } catch {
      /* not a line of the protocol */
    }
  }
  if (!response.ok || answer?.status !== 'ok') {
    const message = typeof answer?.message === 'string' ? answer.message : ''
    throw new Error(message || `Genspark answered HTTP ${response.status}.`)
  }
  return (answer.data && typeof answer.data === 'object' ? answer.data : {}) as Record<
    string,
    unknown
  >
}

/** Sends a WAV recording of the user to Genspark and has a voice made of it; resolves the voice id. */
export async function cloneOwnVoice(
  apiKey: string,
  wav: Uint8Array<ArrayBuffer>,
  signal: AbortSignal,
): Promise<string> {
  const upload = await tool(
    apiKey,
    'file/upload_url',
    { content_type: 'audio/wav', name: 'my-voice.wav' },
    signal,
  )
  const { upload_url: uploadUrl, file_wrapper_url: fileUrl } = upload
  if (typeof uploadUrl !== 'string' || typeof fileUrl !== 'string') {
    throw new Error('Genspark gave no place to upload the recording.')
  }
  const put = await fetch(uploadUrl, {
    method: 'PUT',
    headers: { 'Content-Type': 'audio/wav', 'x-ms-blob-type': 'BlockBlob' },
    body: wav,
    signal,
  })
  if (!put.ok) throw new Error(`The recording could not be uploaded (HTTP ${put.status}).`)
  const made = await tool(
    apiKey,
    'audio_generation',
    { model: CLONE_MODEL, prompt: CLONE_LINE, params: { voice_files: [fileUrl] } },
    signal,
  )
  const audio = (Array.isArray(made.generated_audios) ? made.generated_audios[0] : null) as {
    custom_voice_id?: unknown
    error_message?: unknown
    failure_reason?: unknown
  } | null
  const voiceId = audio?.custom_voice_id
  if (typeof voiceId === 'string' && voiceId) return voiceId
  // a refusal comes back as a successful call with the reason in place of the audio
  const reason = [audio?.error_message, audio?.failure_reason, made.result].find(
    (value) => typeof value === 'string' && value,
  )
  throw new Error(typeof reason === 'string' ? reason : 'Genspark made no voice of the recording.')
}

/** Removes the voice at Genspark, which frees its place there. */
export async function deleteOwnVoice(
  apiKey: string,
  voiceId: string,
  signal: AbortSignal,
): Promise<void> {
  await tool(apiKey, 'voice_management', { action: 'delete', voice_id: voiceId }, signal)
}

export interface OwnVoiceSpeechOptions {
  /** OWN_VOICE_STUDIO_MODEL when left out */
  model?: string
  speed?: number
  signal?: AbortSignal
}

/** `text` in the voice `voiceId`, as an MP3. */
export async function speakInVoice(
  apiKey: string,
  voiceId: string,
  text: string,
  options: OwnVoiceSpeechOptions = {},
): Promise<Uint8Array<ArrayBuffer>> {
  const response = await fetch(`${GENSPARK_LLM_BASE_URLS.openai}/audio/speech`, {
    method: 'POST',
    headers: { ...HEADERS, 'Content-Type': 'application/json', Authorization: `Bearer ${apiKey}` },
    body: JSON.stringify({
      model: options.model ?? OWN_VOICE_STUDIO_MODEL,
      input: text,
      voice: voiceId,
      response_format: 'mp3',
      ...(options.speed && options.speed !== 1 ? { speed: options.speed } : {}),
    }),
    signal: options.signal ?? null,
  })
  if (!response.ok) {
    const body = (await response.json().catch(() => null)) as {
      error?: { message?: unknown; param?: unknown }
    } | null
    const detail = body?.error?.message
    const message =
      typeof detail === 'string' && detail ? detail : `Speech failed (HTTP ${response.status}).`
    throw response.status === 400 && body?.error?.param === 'voice'
      ? new OwnVoiceLostError(message)
      : new Error(message)
  }
  const audio = new Uint8Array(await response.arrayBuffer())
  if (!audio.byteLength) throw new Error('Speech sent no audio.')
  return audio
}

/**
 * `text` in the user's own voice, as an MP3. Throws OwnVoiceLostError when the signed-in account
 * has no voice to speak in, also when this call is what found it gone.
 */
export async function speakInOwnVoice(
  file: string,
  text: string,
  options: OwnVoiceSpeechOptions = {},
): Promise<Uint8Array<ArrayBuffer>> {
  const apiKey = gskApiKey()
  const stored = readOwnVoice(file, apiKey)
  if (!stored || stored.lost) {
    throw new OwnVoiceLostError('There is no voice of your own to speak in.')
  }
  const { voiceId } = stored
  try {
    return await speakInVoice(apiKey, voiceId, text, options)
  } catch (error) {
    if (error instanceof OwnVoiceLostError) markOwnVoiceLost(file, apiKey, voiceId)
    throw error
  }
}
