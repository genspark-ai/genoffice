import { describe, it, expect } from 'vitest'
import {
  addElement,
  createBlankPptx,
  getSlideAdvanceTime,
  getSlideAnimations,
  getSlideTransition,
  getSlideTransitionOptions,
  insertBlankSlide,
  openPptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const blank = async () => openPptx(await createBlankPptx())

describe('setTransition with a variant, setTransitionOptions', () => {
  it('sets the kind with its direction, then changes direction, length and click advance', async () => {
    const opened = await blank()
    const slide = opened.deck.slides[0]!
    const target = { slide: 0 }
    expect(
      runTxn(opened, { ops: [{ op: 'setTransition', target, kind: 'push', variant: 'fromLeft' }] })
        .applied,
    ).toBe(true)
    expect(getSlideTransitionOptions(slide).variant).toBe('fromLeft')

    const r = runTxn(opened, {
      ops: [
        {
          op: 'setTransitionOptions',
          target,
          variant: 'fromTop',
          durationMs: 1234.4,
          advanceOnClick: false,
        },
        { op: 'setAdvanceTime', target, ms: 3000 },
      ],
    })
    expect(r.applied).toBe(true)
    expect(getSlideTransition(slide)).toBe('push')
    expect(getSlideTransitionOptions(slide)).toEqual({
      variant: 'fromTop',
      durationMs: 1234,
      advanceOnClick: false,
    })
    expect(getSlideAdvanceTime(slide)).toBe(3000)
  })

  it('writes the usual direction when the variant is not one the kind has', async () => {
    const opened = await blank()
    runTxn(opened, {
      ops: [{ op: 'setTransition', target: { slide: 0 }, kind: 'wipe', variant: 'verticalIn' }],
    })
    expect(getSlideTransitionOptions(opened.deck.slides[0]!).variant).toBe('fromRight')
  })

  it('rejects a negative duration and leaves the slide alone', async () => {
    const opened = await blank()
    runTxn(opened, { ops: [{ op: 'setTransition', target: { slide: 0 }, kind: 'fade' }] })
    const r = runTxn(opened, {
      ops: [{ op: 'setTransitionOptions', target: { slide: 0 }, durationMs: -1 }],
    })
    expect(r.applied).toBe(false)
    expect(r.failures![0]!.error).toContain('non-negative')
    // still the 700 ms a new Fade is written with
    expect(getSlideTransitionOptions(opened.deck.slides[0]!).durationMs).toBe(700)
  })

  it('copyTransition gives another slide a diagonal cover as the file has it, and leaves the source alone', async () => {
    const opened = await blank()
    insertBlankSlide(opened, 0)
    expect(opened.deck.slides).toHaveLength(2)
    const [from, to] = opened.deck.slides
    const diagonal =
      '<p:transition spd="med" advClick="0" advTm="2000"><p:cover dir="lu"/></p:transition>'
    runTxn(opened, { ops: [{ op: 'setTransition', target: { slide: 0 }, kind: 'cover' }] })
    from!.bodySuffix = from!.bodySuffix.replace(/<p:transition\b[^>]*>.*<\/p:transition>/, diagonal)
    expect(from!.bodySuffix).toContain(diagonal)
    const before = from!.bodySuffix

    const r = runTxn(opened, { ops: [{ op: 'copyTransition', target: { slide: 1 }, from: 0 }] })
    expect(r.failures ?? []).toEqual([])
    expect(r.applied).toBe(true)
    expect(to!.bodySuffix).toContain(diagonal)
    expect(getSlideTransitionOptions(to!)).toEqual({
      variant: 'fromBottomRight',
      durationMs: 750,
      advanceOnClick: false,
    })
    expect(getSlideAdvanceTime(to!)).toBe(2000)
    expect(from!.bodySuffix).toBe(before)
  })

  it('copyTransition rejects a source slide that does not exist', async () => {
    const opened = await blank()
    const r = runTxn(opened, { ops: [{ op: 'copyTransition', target: { slide: 0 }, from: 7 }] })
    expect(r.applied).toBe(false)
    expect(r.failures![0]!.error).toContain('"from"')
  })
})

describe("setTransition with PowerPoint's whole gallery", () => {
  it('applies a 2010 transition with one of its choices and keeps it through options', async () => {
    const opened = await blank()
    const slide = opened.deck.slides[0]!
    const target = { slide: 0 }
    const r = runTxn(opened, {
      ops: [{ op: 'setTransition', target, kind: 'glitter', variant: 'diamondsFromTop' }],
    })
    expect(r.applied).toBe(true)
    expect(getSlideTransition(slide)).toBe('glitter')
    expect(getSlideTransitionOptions(slide).variant).toBe('diamondsFromTop')
    runTxn(opened, { ops: [{ op: 'setTransitionOptions', target, variant: 'hexagonsFromRight' }] })
    expect(getSlideTransition(slide)).toBe('glitter')
    expect(getSlideTransitionOptions(slide).variant).toBe('hexagonsFromRight')
  })

  it('still takes the older name "circle" and writes the Circle choice of Shape', async () => {
    const opened = await blank()
    const slide = opened.deck.slides[0]!
    expect(
      runTxn(opened, { ops: [{ op: 'setTransition', target: { slide: 0 }, kind: 'circle' }] })
        .applied,
    ).toBe(true)
    expect(getSlideTransition(slide)).toBe('shape')
    expect(getSlideTransitionOptions(slide).variant).toBe('circle')
    expect(slide.bodySuffix).toContain('<p:circle/>')
  })

  it('copies a wrapped transition to another slide whole', async () => {
    const opened = await blank()
    insertBlankSlide(opened, 0)
    runTxn(opened, {
      ops: [
        { op: 'setTransition', target: { slide: 0 }, kind: 'pageCurl', variant: 'singleRight' },
        { op: 'copyTransition', target: { slide: 1 }, from: 0 },
      ],
    })
    const copy = opened.deck.slides[1]!
    expect(getSlideTransition(copy)).toBe('pageCurl')
    expect(getSlideTransitionOptions(copy).variant).toBe('singleRight')
  })
})

describe('animation directions', () => {
  it('takes a corner for a fly effect and refuses it for a wipe', async () => {
    const opened = await blank()
    const slide = opened.deck.slides[0]!
    const added = addElement(slide, {
      kind: 'textbox',
      offset: { x: 0, y: 0, cx: 1828800, cy: 914400 },
      paragraphs: [{ runs: [{ text: 'Hello' }] }],
    })
    const target = { slide: 0, el: added.id }
    const fly = runTxn(opened, {
      ops: [{ op: 'addAnimation', target, effect: 'flyIn', direction: 'topRight' }],
    })
    expect(fly.applied).toBe(true)
    const wipe = runTxn(opened, {
      ops: [{ op: 'addAnimation', target, effect: 'wipe', direction: 'topRight' }],
    })
    expect(wipe.applied).toBe(false)
    expect(wipe.failures![0]!.error).toContain('flyIn/flyOut direction')
    expect(getSlideAnimations(slide).map((a) => [a.effect, a.direction])).toEqual([
      ['flyIn', 'topRight'],
    ])
  })
})
