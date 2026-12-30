/** Voicing a script sentence by sentence: joined MP3, exact spans, only edited sentences redone. */
import { describe, it, expect } from 'vitest'
import {
  concatMp3,
  gainMp3,
  liftSteps,
  mp3DurationMs,
  padMp3,
  parseMp3,
  SENTENCE_PAUSE_MS,
  sentenceIn,
  voiceNarrationScript,
  voiceSpeed,
  NARRATION_OWN_VOICE,
  type NarrationScript,
  type SpeechSynth,
} from '../src/index'

/** MPEG-1 Layer III, 128 kbps, 44.1 kHz, mono: 417-byte frames of 1152 samples. */
function frame(fill: number, info = false): Uint8Array {
  const f = new Uint8Array(417).fill(fill)
  f.set([0xff, 0xfb, 0x90, 0xc0])
  if (info) f.set(Buffer.from('Info', 'latin1'), 21)
  return f
}

function mp3(frames: number, fill: number): Uint8Array {
  const id3 = new Uint8Array(10 + 20)
  id3.set([0x49, 0x44, 0x33, 4, 0, 0, 0, 0, 0, 20])
  return Buffer.concat([id3, frame(0, true), ...Array.from({ length: frames }, () => frame(fill))])
}

const FRAME_MS = (1152 * 1000) / 44100

/** The gain of a frame's two granules */
const gains = (f: Uint8Array): number[] =>
  [71, 130].map((bit) => (((f[bit >> 3]! << 8) | f[(bit >> 3) + 1]!) >> (8 - (bit & 7))) & 0xff)

describe('mp3 frames', () => {
  it('reads audio frames past the tag and the info frame', () => {
    const clip = parseMp3(mp3(10, 1))!
    expect(clip.frames).toHaveLength(10)
    expect(clip.sampleRate).toBe(44100)
    expect(mp3DurationMs(clip)).toBe(Math.round(10 * FRAME_MS))
    expect(parseMp3(new Uint8Array(500))).toBeNull()
  })

  it('joins clips and reports where each one plays', () => {
    const joined = concatMp3([parseMp3(mp3(10, 1))!, parseMp3(mp3(20, 2))!])!
    expect(joined.bytes.length).toBe(30 * 417)
    expect(joined.spans).toEqual([
      { startMs: 0, endMs: Math.round(10 * FRAME_MS) },
      { startMs: Math.round(10 * FRAME_MS), endMs: Math.round(30 * FRAME_MS) },
    ])
    expect(parseMp3(joined.bytes)!.frames).toHaveLength(30)
  })

  it('follows a clip with frames of silence in its own format', () => {
    const padded = padMp3(parseMp3(mp3(10, 1))!, 250)
    expect(padded.frames).toHaveLength(20)
    expect([...padded.frames[10]!.subarray(0, 6)]).toEqual([0xff, 0xfb, 0x90, 0xc0, 0, 0])
    expect(padded.frames[19]!.every((b, i) => i < 4 || b === 0)).toBe(true)
    expect(parseMp3(concatMp3([padded, padded])!.bytes)!.frames).toHaveLength(40)
  })

  it('moves the gain of both granules of every frame and nothing else', () => {
    const clip = parseMp3(mp3(3, 0))!
    const louder = gainMp3(clip, 10)
    expect(louder.frames.map(gains)).toEqual(Array(3).fill([10, 10]))
    expect(gainMp3(louder, -4).frames.map(gains)).toEqual(Array(3).fill([6, 6]))
    expect(gainMp3(louder, -300).frames.map((f) => [...f])).toEqual(clip.frames.map((f) => [...f]))
    expect(gains(clip.frames[0]!)).toEqual([0, 0])
  })

  it('lifts a quiet clip to the level of the others in whole steps, and never cuts', () => {
    expect(liftSteps(-2)).toBe(0)
    expect(liftSteps(-0.5)).toBe(0)
    expect(liftSteps(-16.7)).toBe(9)
    expect(liftSteps(-200)).toBe(30)
    expect(liftSteps(Number.NaN)).toBe(0)
  })
})

describe('voiceNarrationScript', () => {
  const synthOf = (calls: string[]) => async (text: string) => {
    calls.push(text)
    return mp3(text.length * 4, text.length)
  }

  it('voices each sentence and times it', async () => {
    const calls: string[] = []
    const script: NarrationScript = {
      sentences: [
        { text: '\u7b2c\u4e00\u53e5\u3002' },
        { text: 'genspark \u5f88\u597d\u3002', say: '\u52b2\u65af\u5e15\u514b\u5f88\u597d\u3002' },
      ],
    }
    const r = await voiceNarrationScript(script, { voice: 'v' }, synthOf(calls))
    expect(calls.sort()).toEqual(
      ['\u52b2\u65af\u5e15\u514b\u5f88\u597d\u3002', '\u7b2c\u4e00\u53e5\u3002'].sort(),
    )
    expect(r.synthesized).toBe(2)
    expect(r.script.voice).toBe('v')
    expect(r.script.sentences[0]).toMatchObject({ startMs: 0, voiced: '\u7b2c\u4e00\u53e5\u3002' })
    expect(r.script.sentences[1]!.startMs).toBe(r.script.sentences[0]!.endMs)
    const spoken = '\u7b2c\u4e00\u53e5\u3002'.length * 4 * FRAME_MS
    expect(Math.abs(r.script.sentences[0]!.endMs! - spoken - SENTENCE_PAUSE_MS)).toBeLessThan(
      FRAME_MS,
    )
    expect(r.script.sentences[1]!.endMs).toBe(r.audio.durationMs)
    expect(r.script.sentences[1]!.text).toBe('genspark \u5f88\u597d\u3002')
  })

  it('sends an accented word of a script that states English without its marks, and keeps the script as written', async () => {
    const calls: string[] = []
    const cafe = 'Caf\u00e9 coffee, na\u00efve r\u00e9sum\u00e9.'
    const script: NarrationScript = { sentences: [{ text: 'This is the menu.' }, { text: cafe }] }
    const r = await voiceNarrationScript(script, { language: 'en' }, synthOf(calls))
    expect(calls.sort()).toEqual(['Cafe coffee, naive resume.', 'This is the menu.'])
    expect(r.script.sentences[1]).toMatchObject({ text: cafe, voiced: cafe })
    calls.length = 0
    await voiceNarrationScript({ ...script, language: 'en-US' }, {}, synthOf(calls))
    expect(calls).toContain('Cafe coffee, naive resume.')
  })

  it('leaves the marks on a script that states another language, or none', async () => {
    const calls: string[] = []
    const cafe = 'This is the caf\u00e9, with your coffee.'
    await voiceNarrationScript({ sentences: [{ text: cafe }] }, {}, synthOf(calls))
    await voiceNarrationScript({ sentences: [{ text: cafe }] }, { language: 'fr' }, synthOf(calls))
    await voiceNarrationScript({ language: 'fr', sentences: [{ text: cafe }] }, {}, synthOf(calls))
    expect(calls).toEqual([cafe, cafe, cafe])
  })

  it('voices a kept sentence again once it would be sent differently', async () => {
    const calls: string[] = []
    const cafe = 'Caf\u00e9 latte.'
    const script: NarrationScript = { sentences: [{ text: 'Menu.' }, { text: cafe }] }
    const en = { language: 'en' }
    const first = await voiceNarrationScript(script, en, synthOf(calls))
    expect(first.script.sentences[1]).toMatchObject({ voiced: cafe, sent: 'Cafe latte.' })
    expect(first.script.sentences[0]!.sent).toBeUndefined()

    calls.length = 0
    const same = await voiceNarrationScript(first.script, en, synthOf(calls), {
      current: first.audio.bytes,
    })
    expect(calls).toEqual([])
    expect(same.script.sentences[1]!.sent).toBe('Cafe latte.')

    // asked for one sentence in another language: the other is no longer what would be sent
    const other = await voiceNarrationScript(first.script, { language: 'fr' }, synthOf(calls), {
      current: first.audio.bytes,
      only: new Set([0]),
    })
    expect(calls.sort()).toEqual([cafe, 'Menu.'])
    expect(other.script.sentences[1]!.sent).toBeUndefined()

    // audio from before the marks were left off was sent as written
    calls.length = 0
    const before: NarrationScript = { ...other.script, language: 'en' }
    const back = await voiceNarrationScript(before, en, synthOf(calls), {
      current: other.audio.bytes,
    })
    expect(calls).toEqual(['Cafe latte.'])
    expect(back.script.sentences[1]!.sent).toBe('Cafe latte.')
  })

  it('sends each sentence in the tone of the talk, and voices it again in another', async () => {
    const calls: string[] = []
    const script: NarrationScript = { tone: 'excited', sentences: [{ text: 'It ships today.' }] }
    const first = await voiceNarrationScript(script, {}, synthOf(calls))
    expect(calls).toEqual(['[excited] It ships today.'])
    expect(first.script.tone).toBe('excited')
    expect(first.script.sentences[0]).toMatchObject({ voiced: 'It ships today.' })

    calls.length = 0
    await voiceNarrationScript(first.script, {}, synthOf(calls), { current: first.audio.bytes })
    expect(calls).toEqual([])
    await voiceNarrationScript({ ...first.script, tone: 'serious' }, {}, synthOf(calls), {
      current: first.audio.bytes,
    })
    expect(calls).toEqual(['[serious] It ships today.'])
  })

  it("sends no tone to a person's own voice, nor one the service has no name for", async () => {
    const calls: string[] = []
    const sentences = [{ text: 'It ships today.' }]
    await voiceNarrationScript(
      { tone: 'excited', sentences },
      { voice: 'own-voice' },
      synthOf(calls),
    )
    await voiceNarrationScript({ tone: 'loud', sentences }, {}, synthOf(calls))
    expect(calls).toEqual(['It ships today.', 'It ships today.'])
  })

  it('a sentence loses its audio under a newly stated language only where it would be sent differently', () => {
    const at = { startMs: 0, endMs: 900 }
    const plain = { text: 'Menu.', voiced: 'Menu.', ...at }
    const cafe = { text: 'Caf\u00e9.', voiced: 'Caf\u00e9.', ...at }
    const sent = { ...cafe, sent: 'Cafe.' }
    expect(sentenceIn(plain, true)).toBe(plain)
    expect(sentenceIn(cafe, false)).toBe(cafe)
    expect(sentenceIn(cafe, true)).toEqual({ text: 'Caf\u00e9.' })
    expect(sentenceIn(sent, true)).toBe(sent)
    expect(sentenceIn(sent, false)).toEqual({ text: 'Caf\u00e9.' })
    // edited since it was voiced: already due, its place in the audio stays
    const edited = { ...cafe, text: 'Caf\u00e9 latte.' }
    expect(sentenceIn(edited, true)).toBe(edited)
    const toned = { ...plain, sent: '[excited] Menu.' }
    expect(sentenceIn(toned, true, '[excited] ')).toBe(toned)
    expect(sentenceIn(toned, true)).toEqual({ text: 'Menu.' })
  })

  it('voices only the edited sentence and keeps the bytes of the others', async () => {
    const calls: string[] = []
    const first = await voiceNarrationScript(
      {
        sentences: [
          { text: '\u7532\u3002' },
          { text: '\u4e59\u4e59\u3002' },
          { text: '\u4e19\u4e19\u4e19\u3002' },
        ],
      },
      { voice: 'v' },
      synthOf(calls),
    )
    calls.length = 0
    const edited: NarrationScript = {
      ...first.script,
      sentences: first.script.sentences.map((s, i) =>
        i === 1 ? { ...s, text: '\u6539\u8fc7\u7684\u4e59\u3002' } : s,
      ),
    }
    const second = await voiceNarrationScript(edited, { voice: 'v' }, synthOf(calls), {
      current: first.audio.bytes,
    })
    expect(calls).toEqual(['\u6539\u8fc7\u7684\u4e59\u3002'])
    expect(second.synthesized).toBe(1)
    const a = parseMp3(first.audio.bytes)!.frames
    const b = parseMp3(second.audio.bytes)!.frames
    expect(Buffer.from(b[0]!)).toEqual(Buffer.from(a[0]!))
    expect(Buffer.from(b[b.length - 1]!)).toEqual(Buffer.from(a[a.length - 1]!))
    expect(second.script.sentences[2]!.endMs).toBe(second.audio.durationMs)
  })

  it('brings up a sentence the voice returns quiet', async () => {
    const r = await voiceNarrationScript(
      { sentences: [{ text: 'ab' }, { text: 'abcd' }] },
      {},
      async (text) => mp3(text.length * 4, 0),
      {
        level: async (bytes) => ({
          peakDb: parseMp3(bytes)!.frames.length === 8 ? -17 : -2,
          tailMs: 0,
        }),
      },
    )
    const frames = parseMp3(r.audio.bytes)!.frames
    expect(gains(frames[0]!)).toEqual([9, 9])
    expect(gains(frames[20]!)).toEqual([0, 0])
  })

  it('ends every sentence the same pause after its last sound', async () => {
    const tails = [400, 0, 400]
    const r = await voiceNarrationScript(
      { sentences: [{ text: 'a' }, { text: 'bb' }, { text: 'ccc' }] },
      {},
      async (text) => mp3(40, text.length),
      {
        level: async (bytes) => ({
          peakDb: -2,
          tailMs: tails[parseMp3(bytes)!.frames[0]![10]! - 1]!,
        }),
      },
    )
    r.script.sentences.forEach((s, i) => {
      const sound = 40 * FRAME_MS - tails[i]!
      expect(Math.abs(s.endMs! - s.startMs! - sound - SENTENCE_PAUSE_MS)).toBeLessThan(FRAME_MS)
    })
  })

  it('fits a sentence kept from audio that was made without measuring', async () => {
    const synth = async (text: string): Promise<Uint8Array> => mp3(40, text.length)
    const script = { sentences: [{ text: 'a' }, { text: 'bb' }] }
    const first = await voiceNarrationScript(script, {}, synth)
    const second = await voiceNarrationScript(
      {
        ...first.script,
        sentences: first.script.sentences.map((s, i) => (i ? { ...s, text: 'cc' } : s)),
      },
      {},
      synth,
      { current: first.audio.bytes, level: async () => ({ peakDb: -2, tailMs: 650 }) },
    )
    expect(second.synthesized).toBe(1)
    const kept = second.script.sentences[0]!
    const before = first.script.sentences[0]!
    expect(before.endMs! - kept.endMs!).toBeGreaterThan(650 - SENTENCE_PAUSE_MS - FRAME_MS)
    expect(before.endMs! - kept.endMs!).toBeLessThanOrEqual(650 - SENTENCE_PAUSE_MS)
  })

  it('voices everything again when the voice changes', async () => {
    const calls: string[] = []
    const first = await voiceNarrationScript(
      { sentences: [{ text: '\u7532\u3002' }, { text: '\u4e59\u3002' }] },
      { voice: 'v' },
      synthOf(calls),
    )
    calls.length = 0
    await voiceNarrationScript(first.script, { voice: 'w' }, synthOf(calls), {
      current: first.audio.bytes,
    })
    expect(calls).toHaveLength(2)
  })

  it('asks a voice of the user for no more speed than it has, and says so in the script', async () => {
    const speeds: Array<number | undefined> = []
    const synth: SpeechSynth = async (_text, settings) => {
      speeds.push(settings.speed)
      return mp3(4, 1)
    }
    const fast = { voice: NARRATION_OWN_VOICE, speed: 1.5 }
    const first = await voiceNarrationScript({ sentences: [{ text: 'One.' }] }, fast, synth)
    expect(speeds).toEqual([1.2])
    expect(first.script.speed).toBe(1.2)
    // asked for the same again: the audio it has is what it would get
    const again = await voiceNarrationScript(first.script, fast, synth, {
      current: first.audio.bytes,
    })
    expect(again.synthesized).toBe(0)
    expect(voiceSpeed('v', 1.5)).toBe(1.5)
    expect(voiceSpeed(NARRATION_OWN_VOICE, 0.5)).toBe(0.7)
  })
})
