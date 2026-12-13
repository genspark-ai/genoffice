// genoffice#3174: auto-fitted row heights reach the save request
import { describe, expect, it } from 'vitest'

import { AutoFitTracker, MAX_ROW_HEIGHT_PT, shiftRow } from '../src/renderer/auto-fit-journal'

const toPoints = (px: number) => Math.round(px * 0.75 * 100) / 100

/** row data as Univer keeps it: `ia` 1 = auto height on, `ah` = computed pixels */
const rowsOf =
  (rows: Record<string, Record<number, { ia?: number; ah?: number }>>) =>
  (sheetId: string, row: number) =>
    rows[sheetId]?.[row]

describe('AutoFitTracker', () => {
  it('saves the computed height of a row the user auto-fitted, as an auto height', () => {
    const tracker = new AutoFitTracker()
    tracker.fitted('s1', [2])
    const read = rowsOf({ s1: { 2: { ia: 1, ah: 36 }, 7: { ia: 1, ah: 40 } } })
    expect(tracker.fittedHeightOps(read, toPoints)).toEqual([
      { sheetId: 's1', kind: 'set-row-size', start: 2, end: 2, size: 27, auto: true },
    ])
  })

  it('leaves rows out whose height was never computed or whose auto height is off', () => {
    const tracker = new AutoFitTracker()
    tracker.fitted('s1', [1, 2, 3])
    const read = rowsOf({ s1: { 1: { ia: 1 }, 2: { ia: 0, ah: 36 }, 3: { ia: 1, ah: 0 } } })
    expect(tracker.fittedHeightOps(read, toPoints)).toEqual([])
  })

  it('merges adjacent rows of the same height into one run (a 2,000-row fit is a few ops)', () => {
    const tracker = new AutoFitTracker()
    const rows = Array.from({ length: 2000 }, (_, i) => i)
    tracker.fitted('s1', rows)
    // rows 0-999 at 20px, 1000-1999 at 40px, row 1500 not yet rendered
    const read = (_: string, row: number) =>
      row === 1500 ? { ia: 1 } : { ia: 1, ah: row < 1000 ? 20 : 40 }
    expect(tracker.fittedHeightOps(read, toPoints)).toEqual([
      { sheetId: 's1', kind: 'set-row-size', start: 0, end: 999, size: 15, auto: true },
      { sheetId: 's1', kind: 'set-row-size', start: 1000, end: 1499, size: 30, auto: true },
      { sheetId: 's1', kind: 'set-row-size', start: 1501, end: 1999, size: 30, auto: true },
    ])
  })

  it("clamps a very tall fitted row to Excel's 409.5 pt maximum", () => {
    const tracker = new AutoFitTracker()
    tracker.fitted('s1', [4])
    const ops = tracker.fittedHeightOps(rowsOf({ s1: { 4: { ia: 1, ah: 2000 } } }), toPoints)
    expect(ops).toEqual([
      {
        sheetId: 's1',
        kind: 'set-row-size',
        start: 4,
        end: 4,
        size: MAX_ROW_HEIGHT_PT,
        auto: true,
      },
    ])
    expect(MAX_ROW_HEIGHT_PT).toBe(409.5)
  })

  it('produces the same ops on every call and keeps no per-save state', () => {
    const tracker = new AutoFitTracker()
    tracker.fitted('s1', [2, 3])
    const read = rowsOf({ s1: { 2: { ia: 1, ah: 36 }, 3: { ia: 1, ah: 36 } } })
    const first = tracker.fittedHeightOps(read, toPoints)
    for (let i = 0; i < 50; i++) expect(tracker.fittedHeightOps(read, toPoints)).toEqual(first)
    expect(first).toHaveLength(1)
  })

  it('restores the explicit height when an auto-fit is undone, and stops tracking the row', () => {
    const tracker = new AutoFitTracker()
    tracker.fitted('s1', [2, 3])
    const heights = new Map([[2, 22.5]])
    expect(tracker.unfitted('s1', [2, 3, 9], (row) => heights.get(row) ?? null)).toEqual([
      { kind: 'set-row-size', start: 2, end: 2, size: 22.5 },
      { kind: 'set-row-size', start: 3, end: 3, size: null },
    ])
    const read = rowsOf({ s1: { 2: { ia: 1, ah: 36 } } })
    expect(tracker.fittedHeightOps(read, toPoints)).toEqual([])
  })

  it('records nothing for rows that were never auto-fitted when auto height goes off', () => {
    const tracker = new AutoFitTracker()
    expect(tracker.unfitted('s1', [1, 2], () => 15)).toEqual([])
  })

  it('follows a fitted row when rows are inserted, removed or moved above it', () => {
    const tracker = new AutoFitTracker()
    tracker.fitted('s1', [5, 8])
    tracker.applyStructuralOp('s1', { kind: 'insert-rows', index: 0, count: 2 }) // 7, 10
    tracker.applyStructuralOp('s1', { kind: 'remove-rows', index: 10, count: 1 }) // 7
    const insertCols = { kind: 'insert-cols', index: 0, count: 3 }
    tracker.applyStructuralOp('s1', insertCols) // ignored
    const read = (_: string, row: number) => (row === 7 ? { ia: 1, ah: 36 } : { ia: 1, ah: 99 })
    expect(tracker.fittedHeightOps(read, toPoints)).toEqual([
      { sheetId: 's1', kind: 'set-row-size', start: 7, end: 7, size: 27, auto: true },
    ])
  })
})

describe('shiftRow', () => {
  it('shifts rows for inserts and removals', () => {
    expect(shiftRow(4, { kind: 'insert-rows', index: 4, count: 2 })).toBe(6)
    expect(shiftRow(3, { kind: 'insert-rows', index: 4, count: 2 })).toBe(3)
    // rows 2-3 removed
    expect(shiftRow(3, { kind: 'remove-rows', index: 2, count: 2 })).toBeNull()
    expect(shiftRow(4, { kind: 'remove-rows', index: 2, count: 2 })).toBe(2)
    expect(shiftRow(1, { kind: 'remove-rows', index: 2, count: 2 })).toBe(1)
  })

  it('moves rows with a moved block, down and up', () => {
    // rows 2-3 moved in front of row 6: 2,3 -> 4,5; 4,5 -> 2,3
    const down = { kind: 'move-rows', index: 2, count: 2, before: 6 } as const
    expect([2, 3, 4, 5, 6].map((r) => shiftRow(r, down))).toEqual([4, 5, 2, 3, 6])
    // rows 5-6 moved in front of row 1: 5,6 -> 1,2; 1..4 -> 3..6
    const up = { kind: 'move-rows', index: 5, count: 2, before: 1 } as const
    expect([0, 1, 4, 5, 6, 7].map((r) => shiftRow(r, up))).toEqual([0, 3, 6, 1, 2, 7])
  })
})
