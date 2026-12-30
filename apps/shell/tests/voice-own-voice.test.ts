import { afterEach, describe, expect, it, vi } from 'vitest'
import { speechOpenAi, UnknownVoiceError } from '../src/main/voice/voice-endpoints'
import { ownVoiceSampleFault, ownVoiceWav } from '../src/main/voice/voice-own-voice'
import { sanitizeVoicePrefs } from '../src/shared/voice-prefs'
import { OWN_VOICE_SAMPLE_RATE } from '../src/shared/voice-shell-api'

const seconds = (count: number): ArrayBuffer => new ArrayBuffer(count * OWN_VOICE_SAMPLE_RATE * 2)
const never = new AbortController().signal

afterEach(() => vi.unstubAllGlobals())

describe('a recording for the own voice', () => {
  it('has to be long enough, and not much over the limit', () => {
    expect(ownVoiceSampleFault(seconds(9))).toBe('short')
    expect(ownVoiceSampleFault(seconds(10))).toBeNull()
    expect(ownVoiceSampleFault(seconds(120))).toBeNull()
    expect(ownVoiceSampleFault(seconds(122))).toBe('long')
  })

  it('is sent as a WAV', () => {
    const wav = ownVoiceWav(seconds(10))
    expect(String.fromCharCode(...wav.slice(0, 4))).toBe('RIFF')
    expect(wav.byteLength).toBe(44 + seconds(10).byteLength)
  })
})

describe('replies in the own voice', () => {
  it('are on until the user turns them off', () => {
    expect(sanitizeVoicePrefs(null).ownVoice).toBe(true)
    expect(sanitizeVoicePrefs({ ownVoice: false }).ownVoice).toBe(false)
    expect(sanitizeVoicePrefs({ ownVoice: 'no' }).ownVoice).toBe(true)
  })
})

describe('speech in a voice the endpoint does not have', () => {
  it('is told apart from other failures', async () => {
    const refuse = (error: unknown) =>
      vi.stubGlobal(
        'fetch',
        vi.fn(async () => new Response(JSON.stringify({ error }), { status: 400 })),
      )
    const endpoint = { baseUrl: 'https://x/v1', apiKey: 'k', model: 'm', voice: 'gone' }
    refuse({ message: 'voice not found', param: 'voice' })
    await expect(speechOpenAi(endpoint, 'hi', never)).rejects.toBeInstanceOf(UnknownVoiceError)
    refuse({ message: 'text too long', param: 'input' })
    await expect(speechOpenAi(endpoint, 'hi', never)).rejects.not.toBeInstanceOf(UnknownVoiceError)
  })
})
