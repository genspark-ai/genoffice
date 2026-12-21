import { describe, expect, it } from 'vitest'

import {
  COLLAPSED_CLASS,
  ICONS_ONLY_CLASS,
  MEDIUM_CLASS,
  TIGHT_CLASS,
  fitRibbon,
} from '../src/renderer/ribbon-fit'

/// normal, tight, medium (tall buttons as rows), icons only, folded
type Widths = readonly [
  normal: number,
  tight: number,
  medium: number,
  iconsOnly: number,
  collapsed: number,
]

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
/// layout does. `tall` is how many tall buttons a group holds (two or more
/// lets it go medium).
function band(clientWidth: number, groups: readonly (readonly [Widths, number?])[]) {
  const own = classes()
  const width = (g: { set: Set<string>; widths: Widths }) => {
    if (g.set.has(COLLAPSED_CLASS)) return g.widths[4]
    if (g.set.has(ICONS_ONLY_CLASS)) return g.widths[3]
    if (g.set.has(MEDIUM_CLASS)) return g.widths[2]
    return own.set.has(TIGHT_CLASS) ? g.widths[1] : g.widths[0]
  }
  const state = groups.map(([widths, tall = 0], index) => {
    const g = {
      ...classes(),
      widths,
      // tall buttons for the rows step; every group holds several buttons
      getAttribute: (name: string) => (name === 'data-group' ? `g${index}` : null),
      querySelectorAll: (selector: string) => ({ length: selector.endsWith('button') ? 5 : tall }),
      get offsetWidth(): number {
        return width(g)
      },
    }
    return g
  })
  return {
    own,
    state,
    clientWidth,
    classList: own.classList,
    get scrollWidth() {
      return state.reduce((sum, g) => sum + width(g), 0)
    },
    querySelectorAll: () => state,
  }
}

const plain: Widths = [300, 280, 280, 200, 60]
const three = [[plain], [plain], [plain]] as const

const has = (b: ReturnType<typeof band>, c: string) => b.state.map((g) => g.set.has(c))
const tight = (b: ReturnType<typeof band>) => b.own.set.has(TIGHT_CLASS)

const none = { medium: 0, iconsOnly: 0, collapsed: 0 }

describe('fitRibbon', () => {
  it('leaves the band untouched when it fits', () => {
    const b = band(1000, three)
    expect(fitRibbon(b)).toEqual({ tight: false, ...none })
    expect(tight(b)).toBe(false)
    expect(has(b, ICONS_ONLY_CLASS)).toEqual([false, false, false])
  })

  it('goes tight first and stops there when that is enough', () => {
    // 900 normal in 850: the tight band is 840
    const b = band(850, three)
    expect(fitRibbon(b)).toEqual({ tight: true, ...none })
  })

  it('then drops labels from the rightmost group and stops once the band fits', () => {
    // tight 840 in 800: the last group to 200 gives 760; the normal metrics
    // then fit too (300 + 300 + 200), so the tight ones go
    const b = band(800, three)
    expect(fitRibbon(b)).toEqual({ tight: false, ...none, iconsOnly: 1 })
    expect(has(b, ICONS_ONLY_CLASS)).toEqual([false, false, true])
  })

  it('lays tall buttons out as rows before any group drops its labels', () => {
    // the last group holds three tall buttons: rows bring it 300 → 180
    const b = band(800, [[plain], [plain], [[300, 280, 180, 150, 60], 3]])
    expect(fitRibbon(b)).toEqual({ tight: false, ...none, medium: 1 })
    expect(has(b, MEDIUM_CLASS)).toEqual([false, false, true])
  })

  it('takes back a step that does not make its group narrower', () => {
    // rows would widen the last group (280 → 320): it goes icons only instead
    const b = band(800, [[plain], [plain], [[300, 280, 320, 200, 60], 3]])
    expect(fitRibbon(b)).toEqual({ tight: false, ...none, iconsOnly: 1 })
    expect(has(b, MEDIUM_CLASS)).toEqual([false, false, false])
  })

  it("follows the tab's Excel order before the fallback", () => {
    // Excel folds the first group before touching the others
    const b = band(700, [[plain], [plain], [plain]])
    expect(fitRibbon(b, { order: [['g0', 'fold']] })).toEqual({
      tight: false,
      ...none,
      collapsed: 1,
    })
    expect(has(b, COLLAPSED_CLASS)).toEqual([true, false, false])
  })

  it('skips an ordered step that would not narrow its group, and unknown groups', () => {
    const b = band(800, [[plain], [plain], [[300, 280, 320, 200, 60], 3]])
    expect(
      fitRibbon(b, {
        order: [
          ['nope', 'fold'],
          ['g2', 'rows'],
          ['g2', 'icons'],
        ],
      }),
    ).toEqual({
      tight: false,
      ...none,
      iconsOnly: 1,
    })
    expect(has(b, MEDIUM_CLASS)).toEqual([false, false, false])
  })

  it('folds groups from the right once every group is icons only', () => {
    // all icons: 600 in 500 → fold the last (60): 460
    const b = band(500, three)
    expect(fitRibbon(b)).toEqual({ tight: false, medium: 0, iconsOnly: 2, collapsed: 1 })
    expect(has(b, COLLAPSED_CLASS)).toEqual([false, false, true])
  })

  it('folds every group and leaves the scrollbar when even that does not fit', () => {
    const b = band(150, three)
    expect(fitRibbon(b)).toEqual({ tight: true, ...none, collapsed: 3 })
    expect(b.scrollWidth).toBe(180)
  })

  it('skips the row layout on the compact band', () => {
    const b = band(800, [[plain], [plain], [[300, 280, 180, 150, 60], 3]])
    expect(fitRibbon(b, { compact: true })).toEqual({ tight: false, ...none, iconsOnly: 1 })
  })

  it('gives the metrics and labels back when the window grows', () => {
    const b = band(500, three)
    fitRibbon(b)
    b.clientWidth = 1000
    expect(fitRibbon(b)).toEqual({ tight: false, ...none })
    expect(tight(b)).toBe(false)
    expect(has(b, COLLAPSED_CLASS)).toEqual([false, false, false])
    expect(has(b, ICONS_ONLY_CLASS)).toEqual([false, false, false])
  })

  it('tolerates the 1px a fractional zoom rounds up', () => {
    const b = band(899, three)
    expect(fitRibbon(b)).toEqual({ tight: false, ...none })
  })

  it('never folds a group holding a single button', () => {
    const b = band(500, three)
    b.state[2]!.querySelectorAll = (selector: string) => ({
      length: selector.endsWith('button') ? 1 : 0,
    })
    // the last group cannot fold, so the middle one does: 200 + 60 + 200
    expect(fitRibbon(b)).toEqual({ tight: false, medium: 0, iconsOnly: 2, collapsed: 1 })
    expect(has(b, COLLAPSED_CLASS)).toEqual([false, true, false])
  })

  it('does not fold a single button because its menu is open', () => {
    const b = band(500, three)
    const entry = {
      closest: (selector: string) => (selector.includes('.menu-select-drop') ? {} : null),
    }
    const trigger = { closest: () => null }
    b.state[2]!.querySelectorAll = (selector: string) =>
      selector.endsWith('button') ? [trigger, entry, entry, entry] : { length: 0 }
    expect(fitRibbon(b)).toEqual({ tight: false, medium: 0, iconsOnly: 2, collapsed: 1 })
    expect(has(b, COLLAPSED_CLASS)).toEqual([false, true, false])
  })
})
