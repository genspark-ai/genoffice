import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import {
  cloneOwnVoice,
  deleteOwnVoice,
  markOwnVoiceLost,
  onOwnVoiceChange,
  OWN_VOICE_FILE,
  OWN_VOICE_STUDIO_MODEL,
  ownVoiceAccount,
  OwnVoiceLostError,
  ownVoiceStatus,
  readOwnVoice,
  sanitizeOwnVoices,
  speakInOwnVoice,
  writeOwnVoice,
} from '../src/own-voice'

const lines = (...values: unknown[]): Response =>
  new Response(values.map((value) => JSON.stringify(value)).join('\n') + '\n')
const ok = (data: unknown) => ({ version: 1, status: 'ok', message: 'success', data })
const never = new AbortController().signal
const wav = new Uint8Array([82, 73, 70, 70])
const stored = { voiceId: 'Voice_1', lost: false }

let dir = ''
let file = ''
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'own-voice-'))
  file = join(dir, OWN_VOICE_FILE)
  vi.stubEnv('GSK_API_KEY', 'key-a')
})
afterEach(() => {
  vi.unstubAllGlobals()
  vi.unstubAllEnvs()
  rmSync(dir, { recursive: true, force: true })
})

describe('the stored own voice', () => {
  it('is read back only when whole', () => {
    const account = ownVoiceAccount('key-a')
    expect(sanitizeOwnVoices({ voices: { [account]: stored } })).toEqual({ [account]: stored })
    expect(sanitizeOwnVoices({ voices: { [account]: { voiceId: 'a/b' } } })).toEqual({})
    expect(sanitizeOwnVoices({ voices: { someone: stored } })).toEqual({})
    expect(sanitizeOwnVoices(null)).toEqual({})
  })

  it('is kept apart for each sign-in', () => {
    writeOwnVoice(file, 'key-a', stored)
    expect(readOwnVoice(file, 'key-b')).toBeNull()
    expect(readOwnVoice(file, '')).toBeNull()
    writeOwnVoice(file, 'key-b', { voiceId: 'Voice_9', lost: false })
    expect(readOwnVoice(file, 'key-a')).toEqual(stored)
    writeOwnVoice(file, 'key-b', null)
    expect(readOwnVoice(file, 'key-a')).toEqual(stored)
    expect(readFileSync(file, 'utf8')).not.toContain('key-a')
  })

  it('says whether there is a voice to speak in', () => {
    expect(ownVoiceStatus(null)).toBe('none')
    expect(ownVoiceStatus(stored)).toBe('ready')
    expect(ownVoiceStatus({ ...stored, lost: true })).toBe('lost')
  })

  it('is one record a file, and tells who listens when it changes', () => {
    writeFileSync(file, JSON.stringify({ voices: { [ownVoiceAccount('key-a')]: stored } }))
    expect(readOwnVoice(file, 'key-a')).toEqual(stored)
    const told = vi.fn()
    const off = onOwnVoiceChange(told)
    markOwnVoiceLost(file, 'key-a', 'Another')
    expect(told).not.toHaveBeenCalled()
    markOwnVoiceLost(file, 'key-a', 'Voice_1')
    expect(told).toHaveBeenCalledTimes(1)
    expect(readOwnVoice(file, 'key-a')?.lost).toBe(true)
    off()
    writeOwnVoice(file, 'key-a', null)
    expect(told).toHaveBeenCalledTimes(1)
    expect(readOwnVoice(file, 'key-a')).toBeNull()
    expect(() => readFileSync(file)).toThrow()
  })
})

describe('a recording for the own voice', () => {
  it('is uploaded, then made into a voice', async () => {
    const calls: Array<{ url: string; init: RequestInit }> = []
    vi.stubGlobal(
      'fetch',
      vi.fn(async (url: string, init: RequestInit) => {
        calls.push({ url, init })
        if (url.endsWith('/file/upload_url')) {
          return lines(ok({ upload_url: 'https://blob.test/put', file_wrapper_url: 'https://f/1' }))
        }
        if (url === 'https://blob.test/put') return new Response(null, { status: 201 })
        return lines(
          { version: 1, heartbeat: 1 },
          ok({ generated_audios: [{ status: 'SUCCESS', custom_voice_id: 'Voice_2' }] }),
        )
      }),
    )
    expect(await cloneOwnVoice('key-a', wav, never)).toBe('Voice_2')
    expect(calls.map((call) => call.init.method)).toEqual(['POST', 'PUT', 'POST'])
    expect((calls[0]!.init.headers as Record<string, string>)['X-Api-Key']).toBe('key-a')
    expect(calls[1]!.init.body).toBe(wav)
    expect(JSON.parse(calls[2]!.init.body as string)).toMatchObject({
      model: 'elevenlabs/voice-clone',
      params: { voice_files: ['https://f/1'] },
    })
  })

  it('reports a refusal that arrives as a successful call', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async (url: string) =>
        url.endsWith('/file/upload_url')
          ? lines(ok({ upload_url: 'https://blob.test/put', file_wrapper_url: 'https://f/1' }))
          : url === 'https://blob.test/put'
            ? new Response(null, { status: 201 })
            : lines(ok({ result: 'Audio 1: the sample has no speech' })),
      ),
    )
    await expect(cloneOwnVoice('key-a', wav, never)).rejects.toThrow('no speech')
  })

  it('reports the reason a call was refused', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => lines({ version: 1, status: 'error', message: 'Not one of your voices.' })),
    )
    await expect(deleteOwnVoice('key-a', 'Voice_1', never)).rejects.toThrow('Not one of your')
  })
})

describe('speech in the own voice', () => {
  it('is an MP3 in the stored voice', async () => {
    writeOwnVoice(file, 'key-a', stored)
    const sent: Array<Record<string, unknown>> = []
    vi.stubGlobal(
      'fetch',
      vi.fn(async (_url: string, init: RequestInit) => {
        sent.push(JSON.parse(init.body as string))
        return new Response(new Uint8Array([1, 2, 3]))
      }),
    )
    expect((await speakInOwnVoice(file, 'Hello.', { speed: 1.2 })).byteLength).toBe(3)
    expect(sent[0]).toEqual({
      model: OWN_VOICE_STUDIO_MODEL,
      input: 'Hello.',
      voice: 'Voice_1',
      response_format: 'mp3',
      speed: 1.2,
    })
  })

  it('is refused without a voice, and for another sign-in', async () => {
    const fetched = vi.fn()
    vi.stubGlobal('fetch', fetched)
    await expect(speakInOwnVoice(file, 'Hello.')).rejects.toBeInstanceOf(OwnVoiceLostError)
    writeOwnVoice(file, 'key-b', stored)
    await expect(speakInOwnVoice(file, 'Hello.')).rejects.toBeInstanceOf(OwnVoiceLostError)
    expect(fetched).not.toHaveBeenCalled()
  })

  it('marks the voice lost when Genspark no longer has it, and only then', async () => {
    writeOwnVoice(file, 'key-a', stored)
    const refuse = (error: unknown) =>
      vi.stubGlobal(
        'fetch',
        vi.fn(async () => new Response(JSON.stringify({ error }), { status: 400 })),
      )
    refuse({ message: 'text too long', param: 'input' })
    await expect(speakInOwnVoice(file, 'Hello.')).rejects.toThrow('text too long')
    expect(readOwnVoice(file, 'key-a')?.lost).toBe(false)
    refuse({ message: 'voice not found', param: 'voice' })
    await expect(speakInOwnVoice(file, 'Hello.')).rejects.toBeInstanceOf(OwnVoiceLostError)
    expect(readOwnVoice(file, 'key-a')?.lost).toBe(true)
  })
})
