import { describe, expect, it } from 'vitest'

import {
  UNFOLD_SLACK,
  fitAttrs,
  foldedGroups,
  nextFitLevel,
  stepsFor,
  type FitStep,
} from '../src/renderer/components/ribbon-fit'

const steps: FitStep[] = [['insert', 'icons'], ['text', 'stack'], ['ill', 'rows'], 'insert', 'text']

describe('fitAttrs', () => {
  it('names the layout steps taken on each group, and none on a folded one', () => {
    expect(Object.fromEntries(fitAttrs(steps, 0))).toEqual({ insert: null, text: null, ill: null })
    expect(Object.fromEntries(fitAttrs(steps, 3))).toEqual({
      insert: 'icons',
      text: 'rows icons',
      ill: 'rows',
    })
    // folded: the drop-down shows the group whole
    expect(Object.fromEntries(fitAttrs(steps, 5))).toEqual({
      insert: null,
      text: null,
      ill: 'rows',
    })
  })

  it('lists the folded groups', () => {
    expect(foldedGroups(steps, 3)).toEqual([])
    expect(foldedGroups(steps, 4)).toEqual(['insert'])
    expect(foldedGroups(steps, 5)).toEqual(['insert', 'text'])
  })

  it('keeps only the folds on the compact band', () => {
    expect(stepsFor(steps, true)).toEqual(['insert', 'text'])
    expect(stepsFor(steps, false)).toEqual(steps)
  })
})

/** a band whose width at each level is given, folds counting only once rendered */
function band(widths: readonly number[], rendered = 0) {
  return {
    rendered,
    measure(level: number) {
      // layout steps apply at once; a fold only after its render
      let n = level
      for (let i = rendered; i < level; i++) if (typeof steps[i] === 'string') n = Math.min(n, i)
      return widths[n]!
    },
  }
}

describe('nextFitLevel', () => {
  // the band's width with 0..5 steps taken
  const widths = [1000, 950, 900, 850, 700, 600]

  it('stays put while the band fits', () => {
    const need = new Map<number, number>()
    expect(nextFitLevel({ steps, level: 0, room: 1200, need, ...band(widths) })).toBe(0)
  })

  it('takes layout steps on the spot and stops after the first fold', () => {
    const need = new Map<number, number>()
    // 820 of room: three layout steps reach 850, so the fold goes too
    expect(nextFitLevel({ steps, level: 0, room: 820, need, ...band(widths) })).toBe(4)
    expect(Object.fromEntries(need)).toEqual({ 1: 1000, 2: 950, 3: 900, 4: 850 })
  })

  it('stops at the first layout step that fits', () => {
    const need = new Map<number, number>()
    expect(nextFitLevel({ steps, level: 0, room: 930, need, ...band(widths) })).toBe(2)
  })

  it('gives steps back only with the slack to spare, a fold one at a time', () => {
    const need = new Map([
      [1, 1000],
      [2, 950],
      [3, 900],
      [4, 850],
    ])
    // 855 of room: 850 + 8 slack is not there yet
    expect(nextFitLevel({ steps, level: 4, room: 855, need, ...band(widths, 4) })).toBe(4)
    // room for the fold back: the render after it checks the rest
    expect(
      nextFitLevel({ steps, level: 4, room: 850 + UNFOLD_SLACK, need, ...band(widths, 4) }),
    ).toBe(3)
    // from 3, layout steps come back while they fit
    expect(nextFitLevel({ steps, level: 3, room: 960, need, ...band(widths, 3) })).toBe(1)
  })

  it('keeps a layout step whose return would overflow after all', () => {
    // the remembered width is stale: the band grew since (a font loaded)
    const need = new Map([[3, 900]])
    const grown = [1000, 990, 990, 850, 700, 600]
    expect(nextFitLevel({ steps, level: 3, room: 950, need, ...band(grown, 3) })).toBe(3)
  })
})
