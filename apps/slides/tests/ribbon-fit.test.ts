import { describe, expect, it } from 'vitest'

import {
  BAND_CAPTIONLESS,
  BAND_SNUG,
  BAND_TIGHT,
  FIT_ATTR,
  fitAttrs,
  fitRibbon,
  type FitStep,
} from '../src/renderer/components/ribbon-fit'

const steps: FitStep[] = [
  ['insert', 'icons'],
  ['text', 'stack'],
  ['ill', 'rows'],
  ['ill', 'stack'],
]

describe('fitAttrs', () => {
  it('names the steps taken on each group, and none on a group that has taken none', () => {
    expect(Object.fromEntries(fitAttrs(steps, 0))).toEqual({ insert: null, text: null, ill: null })
    expect(Object.fromEntries(fitAttrs(steps, 3))).toEqual({
      insert: 'icons',
      text: 'rows icons',
      ill: 'rows',
    })
    // a stack is the rows without their labels
    expect(Object.fromEntries(fitAttrs(steps, 4))).toEqual({
      insert: 'icons',
      text: 'rows icons',
      ill: 'rows icons',
    })
  })
})

/**
 * A band whose width depends on what fitRibbon sets, the way the real layout
 * does: 1000 untouched, 960 tight; each small-label step gives room back
 * (Insert's icons 40, Text's stack 60, Illustrations' rows 50 and its stack 40
 * more), the squeezed cells between groups 30 and the big captions 200. Every
 * class and attribute is logged in the order it is first set.
 */
function band(clientWidth: number, shown: readonly string[] = ['insert', 'text', 'ill']) {
  const classes = new Set<string>()
  const attrs = new Map<string, string>()
  const log: string[] = []
  const saved: Record<string, Record<string, number>> = {
    insert: { icons: 40 },
    text: { 'rows icons': 60 },
    ill: { rows: 50, 'rows icons': 90 },
  }
  const group = (id: string) => ({
    setAttribute: (name: string, value: string) => {
      expect(name).toBe(FIT_ATTR)
      if (attrs.get(id) !== value) log.push(`${id}=${value}`)
      attrs.set(id, value)
    },
    removeAttribute: () => void attrs.delete(id),
  })
  return {
    classes,
    attrs,
    log,
    clientWidth,
    classList: {
      add: (...names: string[]) => {
        for (const name of names) {
          classes.add(name)
          log.push(name)
        }
      },
      remove: (...names: string[]) => {
        for (const name of names) classes.delete(name)
      },
    },
    get scrollWidth() {
      let width = classes.has(BAND_TIGHT) ? 960 : 1000
      for (const [id, value] of attrs) width -= saved[id]?.[value] ?? 0
      if (classes.has(BAND_SNUG)) width -= 30
      if (classes.has(BAND_CAPTIONLESS)) width -= 200
      return width
    },
    querySelector: (selector: string) => {
      const id = /data-rbgroup="(\w+)"/.exec(selector)?.[1]
      return id && shown.includes(id) ? group(id) : null
    },
    querySelectorAll: () => [...attrs.keys()].map(group),
  }
}

describe('fitRibbon', () => {
  it('leaves the band untouched when it fits', () => {
    const b = band(1000)
    expect(fitRibbon(b, steps)).toEqual({
      tight: false,
      steps: 0,
      snug: false,
      captionless: false,
    })
    expect(b.log).toEqual([])
  })

  it('goes tight first and stops there when that is enough', () => {
    const b = band(970)
    expect(fitRibbon(b, steps)).toEqual({ tight: true, steps: 0, snug: false, captionless: false })
    expect(b.log).toEqual([BAND_TIGHT])
  })

  it('then takes the small-label steps one at a time and stops once the band fits', () => {
    const one = band(930)
    expect(fitRibbon(one, steps).steps).toBe(1)
    expect(Object.fromEntries(one.attrs)).toEqual({ insert: 'icons' })
    // 810 with three steps is still too wide for 800: the fourth goes too
    const four = band(800)
    expect(fitRibbon(four, steps)).toEqual({
      tight: true,
      steps: 4,
      snug: false,
      captionless: false,
    })
    expect(Object.fromEntries(four.attrs)).toEqual({
      insert: 'icons',
      text: 'rows icons',
      ill: 'rows icons',
    })
  })

  it('squeezes the cells between groups before any big caption goes', () => {
    // every small label gone leaves 770: the cells give back 30, and the captions stay
    const b = band(750)
    expect(fitRibbon(b, steps)).toEqual({ tight: true, steps: 4, snug: true, captionless: false })
    expect(b.classes.has(BAND_CAPTIONLESS)).toBe(false)
    expect(b.scrollWidth).toBe(740)
  })

  it('drops the big captions last, all at once', () => {
    const b = band(600)
    expect(fitRibbon(b, steps)).toEqual({ tight: true, steps: 4, snug: true, captionless: true })
    expect(b.scrollWidth).toBe(540)
  })

  it('goes down the ladder in order: spacing, small labels, tightest spacing, big captions', () => {
    const b = band(500)
    fitRibbon(b, steps)
    expect(b.log).toEqual([
      BAND_TIGHT,
      'insert=icons',
      'text=rows icons',
      'ill=rows',
      'ill=rows icons',
      BAND_SNUG,
      BAND_CAPTIONLESS,
    ])
  })

  it('never folds a group: a band with nothing left to give up overflows, and scrolls', () => {
    const b = band(500)
    expect(fitRibbon(b, steps)).toEqual({ tight: true, steps: 4, snug: true, captionless: true })
    // still wider than its window, with every group on the band in its narrowest form
    expect(b.scrollWidth).toBeGreaterThan(b.clientWidth)
    for (const value of b.attrs.values()) expect(value).toMatch(/^(rows|icons|rows icons)$/)
    expect([...b.classes].sort()).toEqual([BAND_CAPTIONLESS, BAND_SNUG, BAND_TIGHT].sort())
  })

  it('a tab with no small-label steps goes from tight to snug to captionless', () => {
    const b = band(700)
    expect(fitRibbon(b, [])).toEqual({ tight: true, steps: 0, snug: true, captionless: true })
    expect(b.log).toEqual([BAND_TIGHT, BAND_SNUG, BAND_CAPTIONLESS])
  })

  it('gives the metrics, labels and captions back when the window grows', () => {
    const b = band(500)
    fitRibbon(b, steps)
    b.clientWidth = 1000
    expect(fitRibbon(b, steps)).toEqual({
      tight: false,
      steps: 0,
      snug: false,
      captionless: false,
    })
    expect(b.classes.size).toBe(0)
    expect(b.attrs.size).toBe(0)
    // and only as far as the new width asks for
    b.clientWidth = 930
    expect(fitRibbon(b, steps).steps).toBe(1)
    expect(Object.fromEntries(b.attrs)).toEqual({ insert: 'icons' })
  })

  it('skips the step of a group the tab is not showing and carries on with the next', () => {
    const b = band(900, ['insert', 'ill'])
    // Insert's icons leave 920, Text is not there, Illustrations' rows reach 870
    expect(fitRibbon(b, steps).steps).toBe(3)
    expect(Object.fromEntries(b.attrs)).toEqual({ insert: 'icons', ill: 'rows' })
  })

  it('clears what the steps of another tab left on a reused group', () => {
    const b = band(1000, ['insert', 'text', 'ill', 'other'])
    b.attrs.set('other', 'icons')
    fitRibbon(b, steps)
    expect(b.attrs.size).toBe(0)
  })

  it('leaves the compact band alone, however narrow: it has no label to give up', () => {
    const b = band(500)
    fitRibbon(b, steps)
    expect(fitRibbon(b, steps, true)).toEqual({
      tight: false,
      steps: 0,
      snug: false,
      captionless: false,
    })
    expect(b.classes.size).toBe(0)
    expect(b.attrs.size).toBe(0)
  })
})
