import { describe, expect, it } from 'vitest'
import { parseSlideRange, slideRangeErrors } from '../src/renderer/show-setup'
import {
  computePlayOrder,
  showAnimations,
  fromStoredShows,
  kioskTakesClick,
  kioskTakesKey,
  nextPreviewPos,
  presenterLoops,
  showOffersPresenterView,
  showTypeRules,
  showStart,
  showStepAfter,
  toStoredShows,
  transitionSoundAction,
} from '../src/renderer/slideshow-utils'

const deck = (hidden: number[] = [], n = 5) =>
  Array.from({ length: n }, (_, i) => ({ hidden: hidden.includes(i) }))

describe('Set Up Show: the slide range', () => {
  it('takes whole slide numbers inside the deck, first not after last', () => {
    expect(parseSlideRange('2', '4', 5)).toEqual({ start: 2, end: 4 })
    expect(parseSlideRange(' 3 ', '3', 5)).toEqual({ start: 3, end: 3 })
    expect(parseSlideRange('4', '2', 5)).toBeNull()
    expect(parseSlideRange('0', '2', 5)).toBeNull()
    expect(parseSlideRange('1', '6', 5)).toBeNull()
    expect(parseSlideRange('1.5', '2', 5)).toBeNull()
    expect(parseSlideRange('', '2', 5)).toBeNull()
  })

  it('marks the end that is wrong, and both only when they are crossed', () => {
    const wrong = (from: string, to: string) => {
      const e = slideRangeErrors(from, to, 5)
      return [e.from, e.to]
    }
    expect(wrong('2', '4')).toEqual([false, false])
    expect(wrong('99', '5')).toEqual([true, false])
    expect(wrong('', '5')).toEqual([true, false])
    expect(wrong('1', '6')).toEqual([false, true])
    expect(wrong('2', '')).toEqual([false, true])
    expect(wrong('4', '2')).toEqual([true, true])
    expect(wrong('0', '99')).toEqual([true, true])
  })

  it('plays only the range from the start, beginning at its first unhidden slide', () => {
    const start = showStart(deck([1]), 0, true, { start: 2, end: 4 })
    expect(start).toEqual({ startAt: 2, customOrder: [1, 2, 3] })
    expect(computePlayOrder(deck([1]), start.startAt, start.customOrder)).toEqual([2, 3])
  })

  it('keeps the range when playing from a slide inside it, and drops it from one outside', () => {
    const range = { start: 2, end: 4 }
    expect(showStart(deck(), 2, false, range)).toEqual({ startAt: 2, customOrder: [1, 2, 3] })
    expect(showStart(deck(), 4, false, range)).toEqual({ startAt: 4 })
  })

  it('is the plain show without a range, or with one that covers the deck', () => {
    expect(showStart(deck([0]), 3, true, null)).toEqual({ startAt: 1 })
    expect(showStart(deck(), 3, true, { start: 1, end: 9 })).toEqual({ startAt: 0 })
    expect(showStart(deck([0, 1, 2, 3, 4]), 3, true, null)).toEqual({ startAt: 0 })
  })
})

describe('Set Up Show: show without animation', () => {
  const anims = [{ effect: 'fade' }, { effect: 'mediaPlay' }, { effect: 'wipe' }]

  it('keeps the media commands, so narration and video still play', () => {
    expect(showAnimations(anims, { showAnimation: false })).toEqual([{ effect: 'mediaPlay' }])
  })

  it('plays everything when animations are on or the deck has no setup', () => {
    expect(showAnimations(anims, { showAnimation: true })).toEqual(anims)
    expect(showAnimations(anims, undefined)).toEqual(anims)
  })
})

describe('Set Up Show: loop', () => {
  it('goes on to the next slide, and past the last one ends or starts over', () => {
    expect(showStepAfter(0, 3, false)).toEqual({ pos: 1, restart: false })
    expect(showStepAfter(2, 3, false)).toBeNull()
    expect(showStepAfter(2, 3, true)).toEqual({ pos: 0, restart: false })
  })

  it('restarts the slide itself when a looping show has only that one', () => {
    expect(showStepAfter(0, 1, true)).toEqual({ pos: 0, restart: true })
    expect(showStepAfter(0, 1, false)).toBeNull()
  })
})

describe('Presenter View follows the loop', () => {
  it('a kiosk show loops there without the loop flag in the file', () => {
    expect(presenterLoops({ type: 'kiosk', loop: false })).toBe(true)
    expect(presenterLoops({ type: 'speaker', loop: false })).toBe(false)
    expect(presenterLoops({ type: 'speaker', loop: true })).toBe(true)
    expect(presenterLoops(null)).toBe(false)
  })

  it('the Next preview on the last slide of a looping show is the first slide', () => {
    expect(nextPreviewPos(0, 3, false, false)).toBe(1)
    expect(nextPreviewPos(2, 3, false, false)).toBeNull()
    expect(nextPreviewPos(2, 3, true, false)).toBe(0)
    expect(nextPreviewPos(0, 1, true, false)).toBe(0)
    expect(nextPreviewPos(2, 3, true, true)).toBeNull()
  })
})

describe('custom shows kept in the file', () => {
  it('a show the file has keeps its number; one made in the dialog takes the next free one', () => {
    const shows = [
      ...fromStoredShows([{ id: 1, name: 'Kept', slideIndexes: [2, 0] }]),
      { id: 'cs-abc', name: '  ', slideIndices: [0, 7, -1, 1] },
      { id: 'cs-def', name: 'New', slideIndices: [] },
    ]
    expect(toStoredShows(shows, 3, (n) => `Show ${n}`)).toEqual([
      { id: 1, name: 'Kept', slideIndexes: [2, 0] },
      { id: 0, name: 'Show 2', slideIndexes: [0, 1] },
    ])
    // a show whose slides are all gone is not stored
    expect(toStoredShows([{ id: '4', name: 'Gone', slideIndices: [7] }], 3, String)).toEqual([])
  })

  it('a show plays its slides in its own order, skipping hidden ones after the first', () => {
    expect(showStart(deck([3]), 0, true, null, [3, 1, 3, 0])).toEqual({
      startAt: 1,
      customOrder: [3, 1, 3, 0],
    })
    expect(showStart(deck(), 4, false, null, [3, 1])).toEqual({ startAt: 4 })
    expect(showStart(deck(), 0, true, { start: 2, end: 3 }, [])).toEqual({
      startAt: 1,
      customOrder: [1, 2],
    })
  })
})

describe('show type', () => {
  it('a kiosk show loops whatever the loop option says and answers Esc alone', () => {
    expect(showTypeRules({ type: 'kiosk', loop: false }, true)).toEqual({
      kiosk: true,
      windowed: false,
      loop: true,
    })
    expect(kioskTakesKey('exit')).toBe(true)
    for (const action of ['next', 'prev', 'first', 'last', 'goto']) {
      expect(kioskTakesKey(action)).toBe(false)
    }
  })

  // a kiosk show's link to a presentation with 2 s timings, watched in PowerPoint: the end screen stayed until a click
  it('a kiosk takes one click: the one that leaves the end screen of a presentation it linked to', () => {
    expect(kioskTakesClick(true, true)).toBe(true)
    expect(kioskTakesClick(true, false)).toBe(false)
    expect(kioskTakesClick(false, true)).toBe(false)
    expect(kioskTakesClick(false, false)).toBe(false)
  })

  it("the menu has Use Presenter View in a full-screen show, the calling presentation's or a linked one's, and in no other", () => {
    const fullScreen = showTypeRules({ type: 'speaker' }, true)
    expect(showOffersPresenterView(fullScreen)).toBe(true)
    expect(showOffersPresenterView(showTypeRules({ type: 'window' }, true))).toBe(false)
    expect(showOffersPresenterView(showTypeRules({ type: 'kiosk' }, true))).toBe(false)
    expect(showOffersPresenterView({ ...fullScreen, rehearseMode: true })).toBe(false)
    expect(showOffersPresenterView({ ...fullScreen, recordMode: true })).toBe(false)
  })

  it('a windowed show keeps the loop option; a speaker show is neither', () => {
    expect(showTypeRules({ type: 'window', loop: true }, true)).toEqual({
      kiosk: false,
      windowed: true,
      loop: true,
    })
    expect(showTypeRules({ type: 'speaker', loop: false }, true)).toEqual({
      kiosk: false,
      windowed: false,
      loop: false,
    })
  })

  it('a rehearsal or a recording runs as the speaker show once through', () => {
    expect(showTypeRules({ type: 'kiosk', loop: true }, false)).toEqual({
      kiosk: false,
      windowed: false,
      loop: false,
    })
  })
})

describe('transition sound in the show', () => {
  it('plays or stops on a slide moved on to, and is left alone on one gone back to', () => {
    expect(transitionSoundAction({ kind: 'file' }, 'fresh')).toBe('play')
    expect(transitionSoundAction({ kind: 'stop' }, 'fresh')).toBe('stop')
    expect(transitionSoundAction({ kind: 'none' }, 'fresh')).toBe('keep')
    expect(transitionSoundAction(undefined, 'fresh')).toBe('keep')
    expect(transitionSoundAction({ kind: 'file' }, 'all')).toBe('keep')
    expect(transitionSoundAction({ kind: 'stop' }, 'all')).toBe('keep')
  })
})
