// genoffice#3174: auto-fitted row heights reach the save journal
import { describe, expect, it } from 'vitest'

import { AutoFitTracker } from '../src/renderer/auto-fit-journal'

const toPoints = (px: number) => Math.round(px * 0.75 * 100) / 100

describe('AutoFitTracker', () => {
  it('saves the computed height of a row the user auto-fitted, as an auto height', () => {
    const tracker = new AutoFitTracker()
    tracker.fitted('s1', [2])
    expect(
      tracker.computed(
        's1',
        [
          { row: 2, autoHeight: 36 },
          { row: 7, autoHeight: 40 },
        ],
        toPoints,
      ),
    ).toEqual([{ kind: 'set-row-size', start: 2, end: 2, size: 27, auto: true }])
  })

  it('ignores heights computed for rows nobody auto-fitted, or on another sheet', () => {
    const tracker = new AutoFitTracker()
    tracker.fitted('s1', [2])
    expect(tracker.computed('s2', [{ row: 2, autoHeight: 36 }], toPoints)).toEqual([])
    expect(tracker.computed('s1', [{ row: 3, autoHeight: 36 }], toPoints)).toEqual([])
    expect(tracker.computed('s1', [{ row: 2 }], toPoints)).toEqual([])
  })

  it('restores the explicit height when an auto-fit is undone, and stops tracking the row', () => {
    const tracker = new AutoFitTracker()
    tracker.fitted('s1', [2, 3])
    const heights = new Map([[2, 22.5]])
    expect(tracker.unfitted('s1', [2, 3, 9], (row) => heights.get(row) ?? null)).toEqual([
      { kind: 'set-row-size', start: 2, end: 2, size: 22.5 },
      { kind: 'set-row-size', start: 3, end: 3, size: null },
    ])
    // the undo's own auto-height mutation does not re-save the fitted height
    expect(tracker.computed('s1', [{ row: 2, autoHeight: 36 }], toPoints)).toEqual([])
  })

  it('records nothing for rows that were never auto-fitted when auto height goes off', () => {
    const tracker = new AutoFitTracker()
    expect(tracker.unfitted('s1', [1, 2], () => 15)).toEqual([])
  })
})
