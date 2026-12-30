/** `slides narrate`: notes or a stored script become narration audio, timings and captions. */
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { beforeEach, describe, expect, it, vi } from 'vitest'
import {
  createBlankPptx,
  getNarrationScript,
  setNarrationScript,
  getSlideAdvanceTime,
  getSlideNotes,
  narrationSpids,
  openPptx,
  parseMp3,
  savePptx,
  setSlideNotes,
} from '@genoffice/pptx-engine'
import { runTxn } from '@genoffice/pptx-ops'

const spoken = vi.hoisted(() => ({
  texts: [] as string[],
  voices: [] as (string | undefined)[],
  signedIn: true,
  ownVoice: false,
  ownVoiceIn: '',
  files: [] as string[],
}))
const OwnVoiceLost = vi.hoisted(() => class extends Error {})

/** MPEG-1 Layer III 128 kbps 44.1 kHz frames, four per character spoken. */
function mp3(text: string): Uint8Array {
  const frame = new Uint8Array(417).fill(text.length)
  frame.set([0xff, 0xfb, 0x90, 0xc0])
  return Buffer.concat(Array.from({ length: text.length * 4 }, () => frame))
}

vi.mock('@genoffice/ai-search', () => ({
  hasGskAuth: () => spoken.signedIn,
  readAiSettingsFile: () => ({}),
  localMediaRoots: () => [],
  generateImageTool: async () => ({}),
  imageSearchTool: async () => ({}),
  gskSpeechVoices: async () => [
    { id: 'v1', name: 'One', gender: 'female', language: 'Chinese', scenario: '' },
  ],
  gskApiKey: () => 'key',
  OWN_VOICE_FILE: 'own-voice.json',
  OwnVoiceLostError: OwnVoiceLost,
  ownVoiceStatus: (file: string) =>
    spoken.ownVoice && file.includes(spoken.ownVoiceIn) ? 'ready' : 'none',
  readOwnVoice: (file: string) => file,
  speakInOwnVoice: async (file: string, text: string, o: { speed?: number }) => {
    if (!spoken.ownVoice) throw new OwnVoiceLost('There is no voice of your own to speak in.')
    spoken.files.push(file)
    spoken.texts.push(text)
    spoken.voices.push(`own@${o.speed}`)
    return mp3(text)
  },
  gskSpeech: async (o: { text: string; outputPath: string; voice?: string }) => {
    spoken.texts.push(o.text)
    spoken.voices.push(o.voice)
    writeFileSync(o.outputPath, mp3(o.text))
    return { path: o.outputPath, durationMs: null }
  },
}))
vi.mock('../src/cloud', () => ({ prepareCloud: async () => {}, aiSettingsPath: () => '' }))

const { slidesCommand } = await import('../src/commands/slides')

async function deckFile(notes: string[]): Promise<{ dir: string; file: string }> {
  const opened = await openPptx(await createBlankPptx())
  // copies first: a copy of a slide with notes would not be blank
  notes.forEach((_text, i) => {
    if (i > 0)
      runTxn(opened, { ops: [{ op: 'duplicateSlide', target: { slide: 0 }, clearText: true }] })
  })
  notes.forEach((text, i) => {
    if (text) setSlideNotes(opened, i, text)
  })
  const dir = mkdtempSync(join(tmpdir(), 'narrate-test-'))
  const file = join(dir, 'deck.pptx')
  writeFileSync(file, await savePptx(opened))
  return { dir, file }
}

const run = (
  dir: string,
  flags: Record<string, string | true> = {},
  pos = ['narrate', 'deck.pptx'],
) =>
  slidesCommand.run(
    { positionals: pos, flags: { 'from-notes': true, ...flags } },
    { cwd: dir, env: {}, log: () => {}, warn: () => {} },
  )

beforeEach(() => {
  spoken.texts = []
  spoken.voices = []
  spoken.signedIn = true
  spoken.ownVoice = false
  spoken.ownVoiceIn = ''
  spoken.files = []
})

describe('slides narrate', () => {
  it('voices the speaker notes sentence by sentence and writes captions', async () => {
    const { dir, file } = await deckFile([
      '\u5927\u5bb6\u597d\u3002\u4eca\u5929\u8bb2\u4e24\u70b9\u3002',
      '',
      'Thanks for watching.',
    ])
    const r = await run(dir, { voice: 'v1', srt: 'deck.srt' })
    expect(spoken.texts.sort()).toEqual(
      [
        'Thanks for watching.',
        '\u4eca\u5929\u8bb2\u4e24\u70b9\u3002',
        '\u5927\u5bb6\u597d\u3002',
      ].sort(),
    )
    expect(spoken.voices.every((v) => v === 'v1')).toBe(true)
    const detail = r.detail as { slides: { slide: number; voiced: number; skipped?: string }[] }
    expect(detail.slides.map((s) => [s.slide, s.voiced, s.skipped])).toEqual([
      [0, 2, undefined],
      [1, 0, 'no_script'],
      [2, 1, undefined],
    ])
    const back = await openPptx(new Uint8Array(readFileSync(file)))
    const script = getNarrationScript(back, 0)!
    expect(script.voice).toBe('v1')
    expect(script.sentences.map((s) => s.text)).toEqual([
      '\u5927\u5bb6\u597d\u3002',
      '\u4eca\u5929\u8bb2\u4e24\u70b9\u3002',
    ])
    expect(script.sentences[1]!.startMs).toBe(script.sentences[0]!.endMs)
    expect(narrationSpids(back.deck.slides[0]!)).toHaveLength(1)
    expect(narrationSpids(back.deck.slides[1]!)).toHaveLength(0)
    expect(getSlideAdvanceTime(back.deck.slides[0]!)).toBeGreaterThan(script.sentences[1]!.endMs!)
    expect(getSlideNotes(back.archive, back.deck.slides[0]!.path)).toBe(
      '\u5927\u5bb6\u597d\u3002\u4eca\u5929\u8bb2\u4e24\u70b9\u3002',
    )
    const media = [...back.archive.entries.keys()].filter((p) => p.endsWith('.mp3'))
    expect(media).toHaveLength(2)
    expect(parseMp3(back.archive.readBytes(media[0]!)!)).not.toBeNull()
    const srt = readFileSync(join(dir, 'deck.srt'), 'utf-8')
    expect(srt).toContain('1\n00:00:00,000 --> ')
    expect(srt).toContain('Thanks for watching.')
  })

  it('voices only what changed on a second run', async () => {
    const { dir, file } = await deckFile(['\u7b2c\u4e00\u53e5\u3002\u7b2c\u4e8c\u53e5\u3002'])
    await run(dir)
    spoken.texts = []
    const again = await run(dir)
    expect(spoken.texts).toEqual([])
    expect(again.summary).toContain('0 sentence(s) voiced')

    const opened = await openPptx(new Uint8Array(readFileSync(file)))
    const script = getNarrationScript(opened, 0)!
    setNarrationScript(opened, 0, {
      ...script,
      sentences: [script.sentences[0]!, { text: '\u6539\u8fc7\u7684\u7b2c\u4e8c\u53e5\u3002' }],
    })
    writeFileSync(file, await savePptx(opened))
    await run(dir)
    expect(spoken.texts).toEqual(['\u6539\u8fc7\u7684\u7b2c\u4e8c\u53e5\u3002'])
    spoken.texts = []
    await run(dir, { all: true })
    expect(spoken.texts).toHaveLength(2)
  })

  it('leaves the speaker notes alone: they are read only when asked, and never written', async () => {
    const { dir, file } = await deckFile(['Point at the chart. Then pause.'])
    const plain = (flags: Record<string, string | true> = {}) =>
      slidesCommand.run(
        { positionals: ['narrate', 'deck.pptx'], flags },
        { cwd: dir, env: {}, log: () => {}, warn: () => {} },
      )
    await expect(plain()).rejects.toThrow(/no slide has a narration script/)
    await plain({ 'from-notes': true })
    const opened = await openPptx(new Uint8Array(readFileSync(file)))
    setNarrationScript(opened, 0, { sentences: [{ text: 'The chart rises.' }] })
    writeFileSync(file, await savePptx(opened))
    spoken.texts = []
    await plain()
    expect(spoken.texts).toEqual(['The chart rises.'])
    const back = await openPptx(new Uint8Array(readFileSync(file)))
    expect(getSlideNotes(back.archive, back.deck.slides[0]!.path)).toBe(
      'Point at the chart. Then pause.',
    )
  })

  it('lists what it would voice without calling the service', async () => {
    const { dir } = await deckFile(['\u4e00\u4e8c\u4e09\u3002\u56db\u4e94\u516d\u3002'])
    const r = await run(dir, { 'dry-run': true })
    expect(spoken.texts).toEqual([])
    expect(r.summary).toContain('2 sentence(s)')
    expect((r.detail as { characters: number }).characters).toBe(8)
  })

  it('reports a deck with nothing to say, and a missing sign-in', async () => {
    const empty = await deckFile([''])
    await expect(run(empty.dir)).rejects.toThrow(/no slide has a narration script/)
    const { dir } = await deckFile(['\u6709\u8bdd\u8bf4\u3002'])
    spoken.signedIn = false
    await expect(run(dir)).rejects.toThrow(/voice service is not available/)
  })

  it('speaks in the voice of the user, no faster than that voice can', async () => {
    spoken.ownVoice = true
    const { dir, file } = await deckFile(['One. Two.'])
    await run(dir, { voice: 'own-voice', speed: '1.5' })
    expect(spoken.voices).toEqual(['own@1.2', 'own@1.2'])
    const script = getNarrationScript(await openPptx(new Uint8Array(readFileSync(file))), 0)!
    expect([script.voice, script.speed]).toEqual(['own-voice', 1.2])
    expect((await run(tmpdir(), { voices: true }, ['narrate'])).detail).toMatchObject({
      voices: [{ id: 'own-voice' }, { id: 'v1' }],
    })
  })

  it('finds a voice recorded in a development build', async () => {
    spoken.ownVoice = true
    spoken.ownVoiceIn = 'GenOffice-Dev'
    const { dir } = await deckFile(['One.'])
    await run(dir, { voice: 'own-voice' })
    expect(spoken.files).toHaveLength(1)
    expect(spoken.files[0]).toContain('GenOffice-Dev')
  })

  it('says where a voice is recorded when the user has none', async () => {
    const { dir } = await deckFile(['One.'])
    await expect(run(dir, { voice: 'own-voice' })).rejects.toMatchObject({
      suggestion: expect.stringContaining('Settings > Voice'),
    })
  })

  it('lists the voices', async () => {
    const r = await run(tmpdir(), { voices: true }, ['narrate'])
    expect((r.detail as { voices: { id: string }[] }).voices[0]!.id).toBe('v1')
  })
})
