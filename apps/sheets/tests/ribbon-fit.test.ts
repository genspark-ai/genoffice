import { describe, expect, it } from 'vitest'

import {
  CAPTIONLESS_CLASS,
  ICONS_ONLY_CLASS,
  SNUG_CLASS,
  TIGHT_CLASS,
  fitRibbon,
} from '../src/renderer/ribbon-fit'

type Widths = readonly [normal: number, tight: number, iconsOnly: number]

function classes() {
  const set = new Set<string>()
  return {
    set,
    classList: {
      add: (c: string) => void set.add(c),
      remove: (c: string) => void set.delete(c),
    },
  }
}

/// A band whose width depends on the classes fitRibbon sets, the way the real
/// layout does: each group has a normal width, a narrower one once the band is
/// tight, and a narrower one again once it is icon-only. `captions` is what the
/// large buttons' captions add across the band, given back once they hide, and
/// `gaps` what the cells between groups give back once they squeeze.
function band(clientWidth: number, groups: readonly Widths[], captions = 0, gaps = 0) {
  const own = classes()
  const state = groups.map((widths) => ({ ...classes(), widths }))
  const width = (g: (typeof state)[number]) => {
    if (g.set.has(ICONS_ONLY_CLASS)) return g.widths[2]
    return own.set.has(TIGHT_CLASS) ? g.widths[1] : g.widths[0]
  }
  return {
    own,
    state,
    clientWidth,
    classList: own.classList,
    get scrollWidth() {
      const saved =
        (own.set.has(CAPTIONLESS_CLASS) ? captions : 0) + (own.set.has(SNUG_CLASS) ? gaps : 0)
      return state.reduce((sum, g) => sum + width(g), 0) - saved
    },
    querySelectorAll: () => state,
  }
}

const three: readonly Widths[] = [
  [300, 280, 200],
  [300, 280, 200],
  [300, 280, 200],
]

const iconsOnly = (b: ReturnType<typeof band>) => b.state.map((g) => g.set.has(ICONS_ONLY_CLASS))
const tight = (b: ReturnType<typeof band>) => b.own.set.has(TIGHT_CLASS)
const captionless = (b: ReturnType<typeof band>) => b.own.set.has(CAPTIONLESS_CLASS)
const snug = (b: ReturnType<typeof band>) => b.own.set.has(SNUG_CLASS)

describe('fitRibbon', () => {
  it('leaves the band untouched when it fits', () => {
    const b = band(1000, three)
    expect(fitRibbon(b)).toEqual({ tight: false, iconsOnly: 0, snug: false, captionless: false })
    expect(tight(b)).toBe(false)
    expect(iconsOnly(b)).toEqual([false, false, false])
  })

  it('goes tight first and stops there when that is enough', () => {
    // 900 normal in 850: the tight band is 840
    const b = band(850, three)
    expect(fitRibbon(b)).toEqual({ tight: true, iconsOnly: 0, snug: false, captionless: false })
    expect(iconsOnly(b)).toEqual([false, false, false])
  })

  it('then squeezes from the rightmost group and stops once the band fits', () => {
    // tight 840 in 800: dropping the last group to 200 gives 760
    const b = band(800, three)
    expect(fitRibbon(b)).toEqual({ tight: true, iconsOnly: 1, snug: false, captionless: false })
    expect(iconsOnly(b)).toEqual([false, false, true])
  })

  it('keeps going left while it still overflows', () => {
    const b = band(700, three)
    expect(fitRibbon(b)).toEqual({ tight: true, iconsOnly: 2, snug: false, captionless: false })
    expect(iconsOnly(b)).toEqual([false, true, true])
  })

  it('gives the metrics and labels back when the window grows', () => {
    const b = band(700, three)
    fitRibbon(b)
    b.clientWidth = 1000
    expect(fitRibbon(b)).toEqual({ tight: false, iconsOnly: 0, snug: false, captionless: false })
    expect(tight(b)).toBe(false)
    expect(iconsOnly(b)).toEqual([false, false, false])
  })

  it('hides the large captions once every group is icon-only and it still overflows', () => {
    // all icons 600 in 560: the captions give back 60
    const b = band(560, three, 60)
    expect(fitRibbon(b)).toEqual({ tight: true, iconsOnly: 3, snug: true, captionless: true })
    expect(captionless(b)).toBe(true)
    expect(b.scrollWidth).toBe(540)
  })

  it('squeezes the cells between groups before any large caption goes', () => {
    // all icons 600 in 580: the cells give back 30, and the captions stay
    const b = band(580, three, 60, 30)
    expect(fitRibbon(b)).toEqual({ tight: true, iconsOnly: 3, snug: true, captionless: false })
    expect(snug(b)).toBe(true)
    expect(captionless(b)).toBe(false)
    expect(b.scrollWidth).toBe(570)
  })

  it('keeps the large captions while squeezing the groups is enough', () => {
    const b = band(700, three, 60)
    expect(fitRibbon(b)).toEqual({ tight: true, iconsOnly: 2, snug: false, captionless: false })
    expect(captionless(b)).toBe(false)
  })

  it('gives the large captions back when the window grows', () => {
    const b = band(560, three, 60)
    fitRibbon(b)
    b.clientWidth = 1000
    expect(fitRibbon(b)).toEqual({ tight: false, iconsOnly: 0, snug: false, captionless: false })
    expect(captionless(b)).toBe(false)
  })

  it('leaves a band that fits no way at all to scroll, with every step taken', () => {
    const b = band(500, three)
    expect(fitRibbon(b)).toEqual({ tight: true, iconsOnly: 3, snug: true, captionless: true })
    expect(b.scrollWidth).toBe(600)
  })

  it('tolerates the 1px a fractional zoom rounds up', () => {
    const b = band(899, three)
    expect(fitRibbon(b)).toEqual({ tight: false, iconsOnly: 0, snug: false, captionless: false })
  })
})
