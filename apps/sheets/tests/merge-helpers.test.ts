import { describe, expect, it } from 'vitest'

import { customWithPicture } from '../src/renderer/cell-picture'
import {
  cellHasMergeableValue,
  mergeWouldDiscardValues,
  planRibbonMergeAction,
  selectionReachesUnloadedCells,
} from '../src/renderer/merge-helpers'

describe('planRibbonMergeAction', () => {
  const b13d14 = { startRow: 12, endRow: 13, startColumn: 1, endColumn: 3 }
  const c14c14 = { startRow: 13, endRow: 13, startColumn: 2, endColumn: 2 }
  const b13c13 = { startRow: 12, endRow: 12, startColumn: 1, endColumn: 2 }

  it('returns noop for a clean single-cell selection on center or cells', () => {
    expect(
      planRibbonMergeAction({ argument: 'center', selection: c14c14, existingMerges: [] }),
    ).toEqual({ kind: 'noop' })
    expect(
      planRibbonMergeAction({ argument: 'cells', selection: c14c14, existingMerges: [] }),
    ).toEqual({ kind: 'noop' })
  })

  it('unmerges a stale 1x1 ghost merge even on single-cell center or cells', () => {
    expect(
      planRibbonMergeAction({
        argument: 'center',
        selection: c14c14,
        existingMerges: [c14c14],
      }),
    ).toEqual({ kind: 'unmerge' })
    expect(
      planRibbonMergeAction({
        argument: 'cells',
        selection: c14c14,
        existingMerges: [c14c14],
      }),
    ).toEqual({ kind: 'unmerge' })
  })

  it('toggles an exact multi-cell merge off for center and keeps noop for cells', () => {
    expect(
      planRibbonMergeAction({
        argument: 'center',
        selection: b13d14,
        existingMerges: [b13d14],
      }),
    ).toEqual({ kind: 'unmerge' })
    expect(
      planRibbonMergeAction({
        argument: 'cells',
        selection: b13d14,
        existingMerges: [b13d14],
      }),
    ).toEqual({ kind: 'noop' })
  })

  it('requests unmerge before merging when selection overlaps an existing merge', () => {
    expect(
      planRibbonMergeAction({
        argument: 'center',
        selection: b13d14,
        existingMerges: [b13c13],
      }),
    ).toEqual({ kind: 'merge', center: true, needsUnmergeFirst: true })

    expect(
      planRibbonMergeAction({
        argument: 'cells',
        selection: b13d14,
        existingMerges: [c14c14],
      }),
    ).toEqual({ kind: 'merge', center: false, needsUnmergeFirst: true })
  })

  it('handles unmerge and merge-across cleanly', () => {
    expect(
      planRibbonMergeAction({ argument: 'unmerge', selection: b13d14, existingMerges: [] }),
    ).toEqual({ kind: 'noop' })
    expect(
      planRibbonMergeAction({ argument: 'unmerge', selection: c14c14, existingMerges: [b13d14] }),
    ).toEqual({ kind: 'unmerge' })
    expect(
      planRibbonMergeAction({ argument: 'across', selection: c14c14, existingMerges: [] }),
    ).toEqual({ kind: 'noop' })
    expect(
      planRibbonMergeAction({ argument: 'across', selection: b13d14, existingMerges: [b13c13] }),
    ).toEqual({ kind: 'merge-across', needsUnmergeFirst: true })
  })
})

describe('cellHasMergeableValue & mergeWouldDiscardValues', () => {
  it('recognizes values, 0, false, formulas, and rich text', () => {
    expect(cellHasMergeableValue(null)).toBe(false)
    expect(cellHasMergeableValue({ v: '' })).toBe(false)
    expect(cellHasMergeableValue({ p: { body: { dataStream: '\r\n' } } })).toBe(false)
    expect(cellHasMergeableValue({ v: 0 })).toBe(true)
    expect(cellHasMergeableValue({ v: false })).toBe(true)
    expect(cellHasMergeableValue({ f: '=SUM(A1:A2)' })).toBe(true)
    expect(cellHasMergeableValue({ p: { body: { dataStream: 'abc\r\n' } } })).toBe(true)
  })

  it('asks before a merge drops the text beside a picture, or a second picture', () => {
    const picture = { custom: customWithPicture(null, '1') }
    expect(cellHasMergeableValue(picture)).toBe(true)
  })

  it('detects value loss for merge mode when 2+ populated cells exist', () => {
    const sparse = [
      { row: 13, col: 1, cell: { v: 'first' } },
      { row: 13, col: 2, cell: { v: 'second' } },
      { row: 0, col: 0, cell: { v: 'outside' } },
    ]
    const selection = { startRow: 12, endRow: 13, startColumn: 1, endColumn: 3 }
    expect(
      mergeWouldDiscardValues({
        mode: 'merge',
        selection,
        forEachCell: (cb) => {
          for (const item of sparse) {
            if (cb(item.row, item.col, item.cell) === false) break
          }
        },
      }),
    ).toBe(true)

    expect(
      mergeWouldDiscardValues({
        mode: 'merge',
        selection,
        forEachCell: (cb) => {
          cb(13, 2, { v: 'only-one' })
          cb(13, 1, { v: '' })
        },
      }),
    ).toBe(false)
  })

  it('checks per row for merge-across mode', () => {
    const selection = { startRow: 12, endRow: 13, startColumn: 1, endColumn: 3 }
    expect(
      mergeWouldDiscardValues({
        mode: 'merge-across',
        selection,
        forEachCell: (cb) => {
          cb(12, 1, { v: 'row13' })
          cb(13, 2, { v: 'row14' })
        },
      }),
    ).toBe(false)
    expect(
      mergeWouldDiscardValues({
        mode: 'merge-across',
        selection,
        forEachCell: (cb) => {
          cb(13, 1, { v: 'first' })
          cb(13, 2, { v: 'second' })
        },
      }),
    ).toBe(true)
  })
})

describe('selectionReachesUnloadedCells', () => {
  const loaded = { startRow: 0, endRow: 199, startColumn: 0, endColumn: 25 }
  const extent = { rows: 5000, columns: 60 }
  const sel = (startRow: number, endRow: number, startColumn = 0, endColumn = 3) => ({
    startRow,
    endRow,
    startColumn,
    endColumn,
  })
  it('is false inside the loaded window', () => {
    expect(selectionReachesUnloadedCells(sel(3, 9), loaded, extent)).toBe(false)
  })
  it('is true when the selection reaches rows or columns not loaded yet', () => {
    expect(selectionReachesUnloadedCells(sel(150, 400), loaded, extent)).toBe(true)
    expect(selectionReachesUnloadedCells(sel(3, 9, 20, 40), loaded, extent)).toBe(true)
    expect(selectionReachesUnloadedCells(sel(3, 9), undefined, extent)).toBe(true)
  })
  it('ignores cells past the end of the sheet', () => {
    const small = { rows: 200, columns: 26 }
    expect(selectionReachesUnloadedCells(sel(100, 900, 0, 90), loaded, small)).toBe(false)
    expect(selectionReachesUnloadedCells(sel(300, 900), loaded, small)).toBe(false)
  })
})
