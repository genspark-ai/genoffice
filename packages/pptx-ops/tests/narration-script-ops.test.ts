/** setNarrationScript: script, notes, narration audio and timed entrances in one transaction. */
import { describe, it, expect } from 'vitest'
import {
  addElement,
  createBlankPptx,
  elementDurableId,
  getNarrationScript,
  getSlideAdvanceTime,
  getSlideAnimations,
  getSlideNotes,
  narrationSpids,
  openPptx,
  savePptx,
  setSlideNotes,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import {
  NARRATION_TAIL_MS,
  readNarrationScript,
  slideNarrationScript,
  unvoiceNarrationScript,
} from '../src/ops/index'

const AUDIO = { bytes: Buffer.alloc(64, 1).toString('base64'), ext: 'mp3', durationMs: 3000 }

async function deck() {
  const opened = await openPptx(await createBlankPptx())
  const rect = addElement(opened.deck.slides[0]!, {
    kind: 'rect',
    offset: { x: 0, y: 0, cx: 100, cy: 100 },
  })!
  return { opened, el: elementDurableId(rect)! }
}

describe('setNarrationScript', () => {
  it('stores the script and leaves the speaker notes as they are', async () => {
    const { opened, el } = await deck()
    setSlideNotes(opened, 0, 'Point at the box.')
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setNarrationScript',
          target: { slide: 0 },
          sentences: ['Welcome.', { text: 'This box matters.', el }],
        },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    expect(readNarrationScript(opened, 0)).toEqual({
      sentences: [{ text: 'Welcome.' }, { text: 'This box matters.', el, action: 'appear' }],
    })
    const slide = opened.deck.slides[0]!
    expect(getSlideNotes(opened.archive, slide.path)).toBe('Point at the box.')
    // not voiced yet: nothing is timed
    expect(getSlideAnimations(slide)).toEqual([])
  })

  it('keeps the tone of the talk and refuses one the voices have no name for', async () => {
    const { opened } = await deck()
    const op = { op: 'setNarrationScript', target: { slide: 0 }, sentences: ['Welcome.'] }
    expect(runTxn(opened, { ops: [{ ...op, tone: 'confident' }] }).failures ?? []).toEqual([])
    expect(readNarrationScript(opened, 0)).toMatchObject({ tone: 'confident' })
    const bad = runTxn(opened, { ops: [{ ...op, tone: 'loud' }] })
    expect(bad.failures?.[0]?.error).toContain('"tone" must be one of')
  })

  it('embeds the audio, times the entrance and the slide', async () => {
    const { opened, el } = await deck()
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setNarrationScript',
          target: { slide: 0 },
          voice: 'v',
          sentences: [
            { text: '\u5f00\u573a\u3002', startMs: 0, endMs: 1200, voiced: '\u5f00\u573a\u3002' },
            {
              text: '\u770b\u8fd9\u91cc\u3002',
              startMs: 1200,
              endMs: 3000,
              voiced: '\u770b\u8fd9\u91cc\u3002',
              el,
            },
          ],
          audio: AUDIO,
        },
      ],
    })
    expect(r.failures ?? []).toEqual([])
    const back = await openPptx(await savePptx(opened))
    const slide = back.deck.slides[0]!
    expect(narrationSpids(slide)).toHaveLength(1)
    expect(getSlideAdvanceTime(slide)).toBe(3000 + NARRATION_TAIL_MS)
    expect(getSlideAnimations(slide).map((a) => [a.effect, a.trigger, a.delayMs])).toEqual([
      ['mediaPlay', 'afterPrev', 0],
      ['fade', 'withPrev', 1200],
    ])
    expect(getNarrationScript(back, 0)!.voice).toBe('v')
    expect(getSlideNotes(back.archive, slide.path).trim()).toBe('')
  })

  it('refuses audio whose sentences are not timed, and an unknown element', async () => {
    const { opened } = await deck()
    const untimed = runTxn(opened, {
      ops: [{ op: 'setNarrationScript', target: { slide: 0 }, sentences: ['a.'], audio: AUDIO }],
    })
    expect(untimed.failures?.[0]?.error).toMatch(/startMs, endMs and voiced/)
    const unknown = runTxn(opened, {
      ops: [
        {
          op: 'setNarrationScript',
          target: { slide: 0 },
          sentences: [{ text: 'a.', el: 'e_nope' }],
        },
      ],
    })
    expect(unknown.failures?.[0]?.error).toMatch(/not an element/)
  })

  it('removes the script', async () => {
    const { opened } = await deck()
    runTxn(opened, { ops: [{ op: 'setNarrationScript', target: { slide: 0 }, sentences: ['a.'] }] })
    runTxn(opened, { ops: [{ op: 'setNarrationScript', target: { slide: 0 }, sentences: null }] })
    expect(getNarrationScript(opened, 0)).toBeNull()
  })

  it('removes what the script wrote with it: audio, advance time, timed entrances', async () => {
    const { opened, el } = await deck()
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setNarrationScript',
          target: { slide: 0 },
          sentences: [{ text: 'a.', startMs: 0, endMs: 3000, voiced: 'a.', el }],
          audio: AUDIO,
        },
      ],
    })
    expect(r.applied).toBe(true)
    const slide = opened.deck.slides[0]!
    setSlideNotes(opened, 0, 'Mine.')
    expect(narrationSpids(slide)).toHaveLength(1)
    expect(getSlideAnimations(slide).length).toBeGreaterThan(1)
    runTxn(opened, { ops: [{ op: 'setNarrationScript', target: { slide: 0 }, sentences: null }] })
    expect(slideNarrationScript(opened, 0)).toBeNull()
    expect(getSlideNotes(opened.archive, slide.path)).toBe('Mine.')
    expect(narrationSpids(slide)).toHaveLength(0)
    expect(getSlideAdvanceTime(slide)).toBeNull()
    expect(getSlideAnimations(slide)).toHaveLength(0)
  })

  it('keeps what the voice was sent for a sentence, and drops it with the timing', async () => {
    const { opened, el } = await deck()
    const cafe = 'Caf\u00e9.'
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setNarrationScript',
          target: { slide: 0 },
          sentences: [{ text: cafe, startMs: 0, endMs: 3000, voiced: cafe, sent: 'Cafe.', el }],
          audio: AUDIO,
        },
      ],
    })
    expect(r.applied).toBe(true)
    expect(getNarrationScript(opened, 0)!.sentences[0]).toMatchObject({ sent: 'Cafe.' })
    expect(unvoiceNarrationScript(opened, 0)).toBe(true)
    expect(getNarrationScript(opened, 0)!.sentences[0]).toEqual(
      expect.not.objectContaining({ sent: expect.anything() }),
    )
  })

  const voicedOp = (el: string) => ({
    op: 'setNarrationScript',
    target: { slide: 0 },
    sentences: [{ text: 'a.', startMs: 0, endMs: 3000, voiced: 'a.', el }],
    audio: AUDIO,
  })

  it('removing a script never voiced leaves the entrance its object already had', async () => {
    const { opened, el } = await deck()
    runTxn(opened, {
      ops: [
        {
          op: 'setAnimations',
          target: { slide: 0 },
          items: [
            { sourceId: el, effect: 'fade', trigger: 'onClick', durationMs: 500, delayMs: 0 },
          ],
        },
      ],
    })
    expect(getSlideAnimations(opened.deck.slides[0]!)).toHaveLength(1)
    runTxn(opened, {
      ops: [{ op: 'setNarrationScript', target: { slide: 0 }, sentences: [{ text: 'a.', el }] }],
    })
    runTxn(opened, { ops: [{ op: 'setNarrationScript', target: { slide: 0 }, sentences: null }] })
    expect(getSlideAnimations(opened.deck.slides[0]!)).toHaveLength(1)
  })

  it("a narration recorded over the voiced one is not the script's to remove", async () => {
    const { opened, el } = await deck()
    runTxn(opened, { ops: [voicedOp(el)] })
    const rec = runTxn(opened, {
      ops: [{ op: 'addNarration', target: { slide: 0 }, ...AUDIO, durationMs: 5000 }],
    })
    expect(rec.applied).toBe(true)
    expect(getNarrationScript(opened, 0)!.sentences[0]!.voiced).toBeUndefined()
    expect(getSlideAdvanceTime(opened.deck.slides[0]!)).toBeNull()
    runTxn(opened, { ops: [{ op: 'setNarrationScript', target: { slide: 0 }, sentences: null }] })
    expect(narrationSpids(opened.deck.slides[0]!)).toHaveLength(1)
  })

  it('the advance time of a voiced script goes even when its audio is already gone', async () => {
    const { opened, el } = await deck()
    runTxn(opened, { ops: [voicedOp(el)] })
    runTxn(opened, { ops: [{ op: 'clearNarration', target: { slide: 0 } }] })
    expect(narrationSpids(opened.deck.slides[0]!)).toHaveLength(0)
    expect(getSlideAdvanceTime(opened.deck.slides[0]!)).toBeNull()
    expect(getSlideAnimations(opened.deck.slides[0]!)).toHaveLength(0)
  })

  it('speaker notes are not a script', async () => {
    const { opened } = await deck()
    setSlideNotes(opened, 0, 'One. Two.')
    expect(slideNarrationScript(opened, 0)).toBeNull()
  })
})
