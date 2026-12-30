import { CellValueType } from '@univerjs/core'
import { describe, expect, it } from 'vitest'

import {
  createEditJournal,
  bulkConstantFillValueAt,
  journalCellContentAt,
  isSheetRemoved,
  recordFilterChange,
  recordHyperlinkEdit,
  recordBulkConstantFill,
  removeBulkConstantFill,
  restoreJournalCells,
  restoreRemoved,
  fromNeutralStyle,
  journalEntriesInRange,
  journalSize,
  recordPageSetup,
  recordProtectedRangesChange,
  recordRemoveNumfmt,
  recordSetNumfmt,
  recordSetRangeValues,
  recordThemeColors,
  recordThemeFonts,
  recordWorkbookProtection,
  recordSheetDuplicate,
  recordSheetHidden,
  recordSheetTabColor,
  recordSheetInsert,
  recordSheetOrderChange,
  recordSheetRemove,
  recordSheetRename,
  recordChartEdit,
  recordPivotAdd,
  journalStylePatch,
  recordStructuralOp,
  recordTableAdd,
  recordVisualAdd,
  toNeutralStyle,
  toRecalcUserInput,
  toSaveChartEdits,
  toSaveBulkConstantFills,
  toSaveEdits,
  toSavePivotAdds,
  toSaveTableAdds,
  toSaveSheetOps,
  toSavePageSetupStates,
  toSaveStructuralOps,
  recordCellImageAdd,
  shiftVisualForStructuralOp,
} from '../src/renderer/edit-journal'
import { workbookPageSetupStateSchema } from '../src/shared/desktop-api'

describe('bulk constant-fill journal', () => {
  it('stores a whole-column fill as one save entry', () => {
    const journal = createEditJournal()
    recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 1,
      endRow: 88_587,
      startColumn: 97,
      endColumn: 97,
      value: 'merrick',
    })
    expect(journalSize(journal)).toBe(1)
    expect(toSaveBulkConstantFills(journal)).toEqual([
      {
        sheetId: 'sheet-1',
        startRow: 1,
        endRow: 88_587,
        startColumn: 97,
        endColumn: 97,
        value: 'merrick',
      },
    ])
    expect(bulkConstantFillValueAt(journal, 'sheet-1', 44_000, 97)).toEqual({
      found: true,
      value: 'merrick',
    })
    expect(bulkConstantFillValueAt(journal, 'sheet-1', 44_000, 96)).toEqual({ found: false })
  })

  it('lets an explicit cell edit override a bulk fill and supports undo removal', () => {
    const journal = createEditJournal()
    const { fill } = recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 1,
      endRow: 10,
      startColumn: 2,
      endColumn: 2,
      value: 'default',
    })
    recordSetRangeValues(journal, 'sheet-1', { 5: { 2: { v: 'override' } } })
    expect(bulkConstantFillValueAt(journal, 'sheet-1', 5, 2)).toEqual({ found: false })
    removeBulkConstantFill(journal, fill)
    expect(toSaveBulkConstantFills(journal)).toEqual([])
  })

  it('lets a bulk fill override earlier per-cell value entries (clear-then-fill)', () => {
    const journal = createEditJournal()
    // A clear_range journals one null-value entry per cell; a later fill over
    // the same cells must win in reads and at save, or the fill silently
    // reverts on disk while the viewport shows the filled values.
    recordSetRangeValues(journal, 'sheet-1', { 3: { 98: { v: null } }, 4: { 98: { v: null } } })
    recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 2,
      endRow: 88_587,
      startColumn: 98,
      endColumn: 98,
      value: 'merrick',
    })
    expect(bulkConstantFillValueAt(journal, 'sheet-1', 3, 98)).toEqual({
      found: true,
      value: 'merrick',
    })
    expect(toSaveEdits(journal)).toEqual([])
    expect(toSaveBulkConstantFills(journal)).toHaveLength(1)
  })

  it('restores the purged entries when the fill is undone', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 3: { 98: { v: null } }, 4: { 98: { v: null } } })
    const { fill, purgedCells } = recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 2,
      endRow: 88_587,
      startColumn: 98,
      endColumn: 98,
      value: 'merrick',
    })
    expect(purgedCells).toHaveLength(2)
    expect(toSaveEdits(journal)).toEqual([])

    removeBulkConstantFill(journal, fill)
    restoreJournalCells(journal, fill.sheetId, purgedCells)

    // The pre-fill clear is back: reads see the cleared cells again and the
    // save payload carries them.
    expect(bulkConstantFillValueAt(journal, 'sheet-1', 3, 98)).toEqual({ found: false })
    expect(journalCellContentAt(journal, 'sheet-1', 3, 98)).toEqual({
      found: true,
      value: null,
      formula: null,
    })
    expect(toSaveEdits(journal)).toHaveLength(2)
    expect(toSaveBulkConstantFills(journal)).toEqual([])
  })

  it('keeps the style part of an overridden earlier cell edit', () => {
    const journal = createEditJournal()
    journal.cells.set(
      'sheet-1',
      new Map([
        [
          '3:2',
          {
            row: 3,
            column: 2,
            hasValue: true,
            value: null,
            style: { bold: true },
            styleReset: true,
          },
        ],
      ]),
    )
    recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 1,
      endRow: 10,
      startColumn: 2,
      endColumn: 2,
      value: 'filled',
    })
    expect(bulkConstantFillValueAt(journal, 'sheet-1', 3, 2)).toEqual({
      found: true,
      value: 'filled',
    })
    expect(journal.cells.get('sheet-1')?.get('3:2')).toEqual({
      row: 3,
      column: 2,
      hasValue: false,
      value: null,
      style: { bold: true },
      styleReset: true,
    })
  })

  it('does not purge cell entries outside the fill rectangle', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 2: { v: 'header' } }, 3: { 5: { v: 'x' } } })
    recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 1,
      endRow: 10,
      startColumn: 2,
      endColumn: 2,
      value: 'filled',
    })
    expect(toSaveEdits(journal)).toHaveLength(2)
  })

  it('reads a just-journaled source value before the streamed viewport refreshes', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 1: { 97: { v: 'merrick' } } })
    expect(journalCellContentAt(journal, 'sheet-1', 1, 97)).toEqual({
      found: true,
      value: 'merrick',
      formula: null,
    })
  })

  it('keeps a bulk value visible through a style-only cell edit', () => {
    const journal = createEditJournal()
    recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 1,
      endRow: 10,
      startColumn: 2,
      endColumn: 2,
      value: 'default',
    })
    journal.cells.set(
      'sheet-1',
      new Map([['5:2', { row: 5, column: 2, hasValue: false, value: null }]]),
    )
    expect(journalCellContentAt(journal, 'sheet-1', 5, 2)).toEqual({
      found: true,
      value: 'default',
      formula: null,
    })
  })

  it('moves and splits fill ranges across later structural edits', () => {
    const journal = createEditJournal()
    recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 2,
      endRow: 8,
      startColumn: 4,
      endColumn: 4,
      value: 'filled',
    })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 5, count: 2 })

    expect(bulkConstantFillValueAt(journal, 'sheet-1', 4, 4)).toEqual({
      found: true,
      value: 'filled',
    })
    expect(bulkConstantFillValueAt(journal, 'sheet-1', 5, 4)).toEqual({ found: false })
    expect(bulkConstantFillValueAt(journal, 'sheet-1', 7, 4)).toEqual({
      found: true,
      value: 'filled',
    })

    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-cols', index: 3, count: 1 })
    expect(bulkConstantFillValueAt(journal, 'sheet-1', 7, 3)).toEqual({
      found: true,
      value: 'filled',
    })
    expect(bulkConstantFillValueAt(journal, 'sheet-1', 7, 4)).toEqual({ found: false })
  })

  it('removes every shifted fragment when undoing the original fill', () => {
    const journal = createEditJournal()
    const { fill } = recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 2,
      endRow: 8,
      startColumn: 4,
      endColumn: 4,
      value: 'filled',
    })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 5, count: 2 })
    expect(toSaveBulkConstantFills(journal)).toHaveLength(2)

    removeBulkConstantFill(journal, fill)
    expect(toSaveBulkConstantFills(journal)).toEqual([])
  })
})

describe('recordSetRangeValues cell types', () => {
  it('journals a BOOLEAN-typed 0/1 as a boolean so the save keeps t="b"', () => {
    // copy_range of a TRUE cell (file `<c t="b"><v>1</v>`) reaches the
    // mutation as Univer's normalized {v: 1, t: BOOLEAN}; journaling the
    // bare 1 saved a number where the source had TRUE.
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-2', {
      0: { 1: { v: 1, t: CellValueType.BOOLEAN }, 2: { v: 0, t: CellValueType.BOOLEAN } },
      1: { 1: { v: 1 }, 2: { v: '1', t: CellValueType.STRING } },
    })
    const at = (row: number, column: number) =>
      journalCellContentAt(journal, 'sheet-2', row, column)
    expect(at(0, 1)).toEqual({ found: true, value: true, formula: null })
    expect(at(0, 2)).toEqual({ found: true, value: false, formula: null })
    expect(at(1, 1)).toEqual({ found: true, value: 1, formula: null })
    expect(at(1, 2)).toEqual({ found: true, value: '1', formula: null })
    expect(toSaveEdits(journal).map((entry) => entry.value)).toEqual([true, false, 1, '1'])
  })
})

describe('recordTableAdd', () => {
  const table = {
    sheetId: 'sheet-1',
    area: { startRow: 0, startColumn: 0, endRow: 3, endColumn: 1 },
    name: 'Users',
    columnNames: ['Country', 'Users'],
    bandedRows: true,
  }

  it('counts toward the pending-edit badge and reaches the save payload', () => {
    const journal = createEditJournal()
    recordTableAdd(journal, table)
    expect(journalSize(journal)).toBe(1)
    expect(toSaveTableAdds(journal)).toEqual([table])
  })

  it('drops tables on removed sheets', () => {
    const journal = createEditJournal()
    recordTableAdd(journal, table)
    recordSheetRemove(journal, 'sheet-1')
    expect(journalSize(journal)).toBe(1) // the sheet removal itself
    expect(toSaveTableAdds(journal)).toEqual([])
  })
})

describe('recordPivotAdd', () => {
  const pivot = {
    sheetId: 'sheet-2',
    sourceSheetId: 'sheet-1',
    sourceArea: { startRow: 0, startColumn: 0, endRow: 99, endColumn: 3 },
    location: { startRow: 0, startColumn: 0, endRow: 5, endColumn: 1 },
    name: 'Pivot1',
    fieldNames: ['Region', 'Product', 'Quantity', 'Amount'],
    rowFieldIndices: [0],
    rowItems: ['East', 'South'],
    values: [{ fieldIndex: 3, agg: 'sum' as const }],
  }

  it('counts toward the badge and reaches the save payload', () => {
    const journal = createEditJournal()
    recordPivotAdd(journal, pivot)
    expect(journalSize(journal)).toBe(1)
    expect(toSavePivotAdds(journal)).toEqual([pivot])
  })

  it('drops pivots when the source or output sheet was removed', () => {
    const journal = createEditJournal()
    recordPivotAdd(journal, pivot)
    recordSheetRemove(journal, 'sheet-1')
    expect(toSavePivotAdds(journal)).toEqual([])
  })
})

describe('recordSetRangeValues', () => {
  it('records scalar values from a mutation matrix', () => {
    const journal = createEditJournal()
    const recorded = recordSetRangeValues(journal, 'sheet-1', {
      2: { 3: { v: 42 }, 4: { v: 'text' } },
      5: { 0: { v: true } },
    })
    expect(recorded).toHaveLength(3)
    expect(journalSize(journal)).toBe(3)
    expect(journal.cells.get('sheet-1')?.get('2:3')).toEqual({
      row: 2,
      column: 3,
      hasValue: true,
      value: 42,
    })
  })

  it('normalizes formulas to a leading equals sign', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { f: 'SUM(A1:A2)' } } })
    recordSetRangeValues(journal, 'sheet-1', { 0: { 1: { f: '=MAX(B1:B2)' } } })
    expect(journal.cells.get('sheet-1')?.get('0:0')?.formula).toBe('=SUM(A1:A2)')
    expect(journal.cells.get('sheet-1')?.get('0:1')?.formula).toBe('=MAX(B1:B2)')
  })

  it('treats null and empty-value cells as content clears', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 1: { 1: null, 3: { v: null } } })
    // A whole-cell null (Clear All) also resets formatting; a bare value
    // clear keeps the cell's style.
    expect(journal.cells.get('sheet-1')?.get('1:1')).toEqual({
      row: 1,
      column: 1,
      hasValue: true,
      value: null,
      styleReset: true,
      followsHorizontal: true,
    })
    expect(journal.cells.get('sheet-1')?.get('1:3')).toEqual({
      row: 1,
      column: 3,
      hasValue: true,
      value: null,
    })
  })

  it('records Clear Formats (s: null) as a style reset that drops earlier deltas', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { s: { bl: 1 } } } })
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { s: null } } })
    expect(journal.cells.get('sheet-1')?.get('0:0')).toEqual({
      row: 0,
      column: 0,
      hasValue: false,
      value: null,
      styleReset: true,
      followsHorizontal: true,
    })
  })

  it('stacks a delta arriving after a reset on top of the default style', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { s: null } } })
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { s: { it: 1 } } } })
    const entry = journal.cells.get('sheet-1')?.get('0:0')
    expect(entry?.styleReset).toBe(true)
    expect(entry?.style).toEqual({ italic: true })
  })

  it('journals the ribbon No Fill (bg: { rgb: null }) as a fill clear', () => {
    // setBackground(null) reaches the mutation wrapped as { rgb: null }, not
    // as a bare null. Dropping it left Save disabled and the fill in the
    // file after the ribbon had already painted the cells clear.
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 2: { s: { bg: { rgb: null } } } } })
    expect(journal.cells.get('sheet-1')?.get('0:2')).toEqual({
      row: 0,
      column: 2,
      hasValue: false,
      value: null,
      style: { fillColor: null },
    })
    expect(journalSize(journal)).toBe(1)
  })

  it('journals the empty-rgb no-fill sentinel and a wrapped Automatic font color', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', {
      0: { 0: { s: { bg: { rgb: '' }, cl: { rgb: null } } } },
    })
    expect(journal.cells.get('sheet-1')?.get('0:0')?.style).toEqual({
      fillColor: null,
      fontColor: null,
    })
  })

  it('lets a later fill override a journaled clear', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { s: { bg: { rgb: null } } } } })
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { s: { bg: { rgb: '#00FF00' } } } } })
    expect(journal.cells.get('sheet-1')?.get('0:0')?.style).toEqual({ fillColor: '#00FF00' })
  })

  it('flattens rich-text edits to plain text', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', {
      0: { 0: { p: { body: { dataStream: 'styled text\r\n' } } } },
    })
    expect(journal.cells.get('sheet-1')?.get('0:0')?.value).toBe('styled text')
  })

  it('captures a style delta without marking the value as edited', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { s: { bl: 1 } } } })
    expect(journal.cells.get('sheet-1')?.get('0:0')).toEqual({
      row: 0,
      column: 0,
      hasValue: false,
      value: null,
      style: { bold: true },
    })
  })

  it('merges successive style deltas and value edits on one cell', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { s: { bl: 1 } } } })
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { s: { cl: { rgb: '#c00000' } } } } })
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 7 } } })
    expect(journal.cells.get('sheet-1')?.get('0:0')).toEqual({
      row: 0,
      column: 0,
      hasValue: true,
      value: 7,
      style: { bold: true, fontColor: '#C00000' },
    })
    expect(journalSize(journal)).toBe(1)
  })

  it('keeps a journaled formula when the engine writes its cached result', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { f: '=SUM(1,2,3)' } } })
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 6 } } })
    expect(journal.cells.get('sheet-1')?.get('0:0')?.formula).toBe('=SUM(1,2,3)')
  })

  it('clears a journaled formula on an explicit editor overwrite (f: null)', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { f: '=SUM(1,2,3)' } } })
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 7, f: null, si: null } } })
    expect(journal.cells.get('sheet-1')?.get('0:0')).toEqual({
      row: 0,
      column: 0,
      hasValue: true,
      value: 7,
    })
  })

  it('ignores malformed keys and non-finite numbers', () => {
    const journal = createEditJournal()
    const recorded = recordSetRangeValues(journal, 'sheet-1', {
      'not-a-row': { 0: { v: 1 } },
      0: { 'not-a-column': { v: 1 }, 1: { v: Number.NaN } },
    })
    expect(recorded).toHaveLength(0)
    expect(journalSize(journal)).toBe(0)
  })
})

describe('recordRemoveNumfmt', () => {
  it('journals a cleared format as General so the save drops the old one', () => {
    const journal = createEditJournal()
    const recorded = recordRemoveNumfmt(journal, 'sheet-1', {
      ranges: [{ startRow: 0, endRow: 1, startColumn: 6, endColumn: 6 }],
    })
    expect(recorded).toHaveLength(2)
    expect(journal.cells.get('sheet-1')?.get('0:6')?.style).toEqual({ numberFormat: 'General' })
    expect(journal.cells.get('sheet-1')?.get('1:6')?.style).toEqual({ numberFormat: 'General' })
  })

  it('ignores malformed or unbounded ranges', () => {
    const journal = createEditJournal()
    expect(recordRemoveNumfmt(journal, 'sheet-1', {})).toEqual([])
    expect(
      recordRemoveNumfmt(journal, 'sheet-1', {
        ranges: [{ startRow: 0, endRow: Number.NaN, startColumn: 0, endColumn: 0 }],
      }),
    ).toEqual([])
  })
})

describe('recordSetNumfmt', () => {
  it('expands pattern ranges into per-cell style entries', () => {
    const journal = createEditJournal()
    const recorded = recordSetNumfmt(journal, 'sheet-1', {
      refMap: { 1: { pattern: '0.00%' } },
      values: { 1: { ranges: [{ startRow: 2, endRow: 3, startColumn: 1, endColumn: 1 }] } },
    })
    expect(recorded).toHaveLength(2)
    expect(journal.cells.get('sheet-1')?.get('2:1')?.style).toEqual({ numberFormat: '0.00%' })
    expect(journal.cells.get('sheet-1')?.get('3:1')?.hasValue).toBe(false)
  })

  it('rejects unbounded ranges', () => {
    const journal = createEditJournal()
    const recorded = recordSetNumfmt(journal, 'sheet-1', {
      refMap: { 1: { pattern: '0.00' } },
      values: {
        1: {
          ranges: [{ startRow: 0, endRow: Number.MAX_SAFE_INTEGER, startColumn: 0, endColumn: 0 }],
        },
      },
    })
    expect(recorded).toHaveLength(0)
  })
})

describe('style conversion', () => {
  it('maps Univer deltas to the neutral wire format', () => {
    expect(
      toNeutralStyle({
        bl: 1,
        it: null,
        ul: { s: 1 },
        st: null,
        ff: 'Arial',
        fs: 14,
        cl: { rgb: '#c00000' },
        bg: { rgb: 'FFF2CC' },
        ht: 2,
        vt: 3,
        tb: 3,
        n: { pattern: '#,##0' },
      }),
    ).toEqual({
      bold: true,
      italic: false,
      underline: true,
      underlineStyle: 'single',
      strikethrough: false,
      fontFamily: 'Arial',
      fontSize: 14,
      fontColor: '#C00000',
      fillColor: '#FFF2CC',
      horizontalAlignment: 'center',
      verticalAlignment: 'bottom',
      wrapText: true,
      numberFormat: '#,##0',
    })
  })

  it('maps Center Across Selection both ways', () => {
    expect(toNeutralStyle({ ht: 7 })).toEqual({ horizontalAlignment: 'centerContinuous' })
    expect(fromNeutralStyle({ horizontalAlignment: 'centerContinuous' })).toEqual({ ht: 7 })
  })

  it('keeps General as a value of the cell, so a row or column alignment stays out', () => {
    expect(toNeutralStyle({ ht: 0 })).toEqual({ horizontalAlignment: 'general' })
    expect(fromNeutralStyle({ horizontalAlignment: 'general' })).toEqual({ ht: 0 })
  })

  it('journals an undone alignment as following the row or column, not as a value', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 4: { 6: { s: { ht: 1 } } } })
    const [entry] = recordSetRangeValues(journal, 'sheet-1', { 4: { 6: { s: { ht: null } } } })
    expect(entry).toEqual({
      row: 4,
      column: 6,
      hasValue: false,
      value: null,
      followsHorizontal: true,
    })
    // replay leaves the cell without a key of its own, so the grid keeps inheriting
    expect(journalStylePatch(entry!)).toEqual({ ht: null })
    const savedAs = (shown: unknown) =>
      toSaveEdits(journal, () => shown)[0]?.style?.horizontalAlignment
    expect(savedAs(2)).toBe('center')
    // the column changes afterwards: the save follows the grid, not the undo
    expect(savedAs(3)).toBe('right')
    expect(savedAs(7)).toBe('centerContinuous')
    expect(savedAs(undefined)).toBe('general')
    expect(toSaveEdits(journal)[0]?.style).toEqual({ horizontalAlignment: 'general' })
  })

  it('asks for what a following cell shows where the cell is now', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 4: { 6: { s: { bl: 1, ht: null } } } })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-cols', index: 2, count: 1 })
    const asked: unknown[] = []
    const edits = toSaveEdits(journal, (sheetId, row, column) => {
      asked.push([sheetId, row, column])
      return 2
    })
    expect(asked).toEqual([['sheet-1', 4, 7]])
    expect(edits[0]).toMatchObject({
      row: 4,
      column: 7,
      style: { bold: true, horizontalAlignment: 'center' },
    })
  })

  it('keeps an alignment of the cell own, General included, whatever its row or column shows', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { s: { ht: null } } } })
    recordSetRangeValues(journal, 'sheet-1', {
      0: { 0: { s: { ht: 0 } } },
      1: { 0: { s: { ht: 3 } } },
    })
    const edits = toSaveEdits(journal, () => 2)
    expect(edits.map((edit) => edit.style)).toEqual([
      { horizontalAlignment: 'general' },
      { horizontalAlignment: 'right' },
    ])
    expect(journal.cells.get('sheet-1')?.get('0:0')?.followsHorizontal).toBeUndefined()
  })

  it('lets a cell moved in without an alignment follow the row or column it lands in', () => {
    const journal = createEditJournal()
    // a move journals the target as a reset, then the whole style the cell brought
    recordSetRangeValues(journal, 'sheet-1', { 14: { 6: { s: null } }, 6: { 9: { s: null } } })
    recordSetRangeValues(journal, 'sheet-1', {
      14: { 6: { v: 'a', s: { bl: 1 } } },
      6: { 9: { v: 'b', s: {} } },
    })
    recordSetRangeValues(journal, 'sheet-1', { 20: { 6: { s: null } } })
    recordSetRangeValues(journal, 'sheet-1', { 20: { 6: { v: 'c', s: { ht: 1 } } } })
    const edits = toSaveEdits(journal, (_sheet, _row, column) => (column === 6 ? 2 : undefined))
    expect(edits.map((edit) => [edit.row, edit.column, edit.styleReset, edit.style])).toEqual([
      [6, 9, true, undefined],
      [14, 6, true, { bold: true, horizontalAlignment: 'center' }],
      [20, 6, true, { horizontalAlignment: 'left' }],
    ])
  })

  it('maps text rotation and double underline both ways', () => {
    expect(toNeutralStyle({ va: 3 })).toEqual({ vertAlign: 'superscript' })
    expect(toNeutralStyle({ va: 2 })).toEqual({ vertAlign: 'subscript' })
    expect(toNeutralStyle({ va: null })).toEqual({ vertAlign: null })
    expect(fromNeutralStyle({ vertAlign: 'subscript' })).toEqual({ va: 2 })
    expect(fromNeutralStyle({ vertAlign: null })).toEqual({ va: null })
    expect(toNeutralStyle({ tr: { a: -45 } })).toEqual({ textRotation: 45 })
    expect(toNeutralStyle({ tr: { a: 45 } })).toEqual({ textRotation: 135 })
    expect(toNeutralStyle({ tr: { a: 0, v: 1 } })).toEqual({ textRotation: 255 })
    expect(toNeutralStyle({ tr: null })).toEqual({ textRotation: 0 })
    expect(toNeutralStyle({ ul: { s: 1, t: 10 } })).toEqual({
      underline: true,
      underlineStyle: 'double',
    })
    expect(fromNeutralStyle({ textRotation: 135 })).toEqual({ tr: { a: 45 } })
    for (const textRotation of [1, 45, 90, 91, 135, 180, 255])
      expect(toNeutralStyle(fromNeutralStyle({ textRotation }))).toEqual({ textRotation })
    expect(fromNeutralStyle({ textRotation: 255 })).toEqual({ tr: { a: 0, v: 1 } })
    expect(fromNeutralStyle({ textRotation: 0 })).toEqual({ tr: null })
    expect(fromNeutralStyle({ underline: true, underlineStyle: 'double' })).toEqual({
      ul: { s: 1, t: 10 },
    })
  })

  it('carries an unspecified vertical alignment as a return to the default', () => {
    expect(toNeutralStyle({ ht: 0, vt: 0 })).toEqual({
      horizontalAlignment: 'general',
      verticalAlignment: null,
    })
    expect(toNeutralStyle({ vt: 2 })).toEqual({ verticalAlignment: 'center' })
    expect(fromNeutralStyle({ horizontalAlignment: 'general', verticalAlignment: null })).toEqual({
      ht: 0,
      vt: 0,
    })
  })

  it('maps indent to left padding both ways', () => {
    expect(toNeutralStyle({ pd: { l: 16 } })).toEqual({ indent: 2 })
    expect(toNeutralStyle({ pd: null })).toEqual({ indent: 0 })
    // Foreign padding rounds to the nearest step and clamps to OOXML's 250.
    expect(toNeutralStyle({ pd: { l: 13 } })).toEqual({ indent: 2 })
    expect(toNeutralStyle({ pd: { l: 99_999 } })).toEqual({ indent: 250 })
    expect(fromNeutralStyle({ indent: 2 })).toEqual({ pd: { l: 16 } })
    expect(fromNeutralStyle({ indent: 0 })).toEqual({ pd: null })
  })

  it('round-trips through fromNeutralStyle', () => {
    const neutral = toNeutralStyle({ bl: 1, cl: { rgb: '#C00000' }, ht: 3, tb: 3 })
    expect(neutral).toBeDefined()
    expect(fromNeutralStyle(neutral ?? {})).toEqual({
      bl: 1,
      cl: { rgb: '#C00000' },
      ht: 3,
      tb: 3,
    })
  })

  it('returns undefined for an empty or unknown delta', () => {
    expect(toNeutralStyle({})).toBeUndefined()
    expect(toNeutralStyle({ unknown: true })).toBeUndefined()
  })
})

describe('journalEntriesInRange', () => {
  it('returns only entries inside the range for the right sheet', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 10: { 2: { v: 'in' } }, 99: { 2: { v: 'out' } } })
    recordSetRangeValues(journal, 'sheet-2', { 10: { 2: { v: 'other sheet' } } })
    const entries = journalEntriesInRange(journal, 'sheet-1', {
      startRow: 0,
      endRow: 50,
      startColumn: 0,
      endColumn: 5,
    })
    expect(entries).toEqual([{ row: 10, column: 2, hasValue: true, value: 'in' }])
  })
})

describe('recordStructuralOp', () => {
  it('shifts existing cell entries below an inserted row', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 2: { 0: { v: 'above' } }, 8: { 0: { v: 'below' } } })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 5, count: 2 })
    expect(journal.cells.get('sheet-1')?.get('2:0')?.value).toBe('above')
    expect(journal.cells.get('sheet-1')?.get('10:0')?.value).toBe('below')
    expect(journal.cells.get('sheet-1')?.has('8:0')).toBe(false)
  })

  it('drops entries inside a removed range and shifts the rest', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', {
      0: { 1: { v: 'left' }, 2: { v: 'gone' }, 4: { v: 'shifts' } },
    })
    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-cols', index: 2, count: 2 })
    expect(journal.cells.get('sheet-1')?.get('0:1')?.value).toBe('left')
    expect(journal.cells.get('sheet-1')?.get('0:2')?.value).toBe('shifts')
    expect(journalSize(journal)).toBe(3)
  })

  it('an exact inverse remove (undo of a just-recorded insert) cancels the pair', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 8: { 0: { v: 'below' } } })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 5, count: 2 })
    expect(journal.cells.get('sheet-1')?.has('10:0')).toBe(true)
    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-rows', index: 5, count: 2 })
    // net no-op: no structural ops left, the cell entry back at its original spot
    expect(journal.structuralOps.has('sheet-1')).toBe(false)
    expect(journal.cells.get('sheet-1')?.get('8:0')?.value).toBe('below')

    // a remove that is NOT the inverse of the last op still stacks
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 5, count: 2 })
    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-rows', index: 3, count: 2 })
    expect(journal.structuralOps.get('sheet-1')).toHaveLength(2)
  })

  describe('undoing a removal', () => {
    const removal = () => ({ kind: 'remove-rows', index: 5, count: 2 }) as const
    const insert = () => ({ kind: 'insert-rows', index: 5, count: 2 }) as const
    const setup = () => {
      const journal = createEditJournal()
      return {
        journal,
        ops: () => journal.structuralOps.get('sheet-1') ?? [],
        record: (op: Parameters<typeof recordStructuralOp>[2], range?: object) =>
          recordStructuralOp(journal, 'sheet-1', op, undefined, range),
      }
    }

    it('takes the removal out again, so the file keeps its rows', () => {
      const { journal, ops, record } = setup()
      const [op, range] = [removal(), {}]
      record(op, range)
      expect(record(insert(), range)).toEqual({ undone: op, inFile: true })
      expect(ops()).toEqual([])
      expect(journalSize(journal)).toBe(0)
      // redo and undo
      record(removal(), range)
      expect(ops()).toEqual([removal()])
      record(insert(), range)
      expect(ops()).toEqual([])
    })

    it('is not the insert that a user makes at the same place', () => {
      const { ops, record } = setup()
      record(removal(), {})
      expect(record(insert(), {})).toEqual({ undone: null, inFile: false })
      expect(ops()).toEqual([removal(), insert()])
    })

    it('goes back one removal at a time', () => {
      const { ops, record } = setup()
      const [rows, columns] = [{}, {}]
      record(removal(), rows)
      record({ kind: 'remove-cols', index: 0, count: 3 }, columns)
      record({ kind: 'insert-cols', index: 0, count: 3 }, columns)
      expect(ops()).toEqual([removal()])
      record(insert(), rows)
      expect(ops()).toEqual([])
    })

    it('puts rows back that the file does not have, with their cells', () => {
      const { journal, ops, record } = setup()
      const [first, second] = [{}, {}]
      record(removal(), first)
      record(insert(), {})
      recordSetRangeValues(journal, 'sheet-1', { 5: { 0: { v: 'new' } } })
      const op = removal()
      record(op, second)
      expect(ops()).toEqual([removal()])
      expect(record(insert(), second)).toEqual({ undone: op, inFile: false })
      restoreRemoved(op)
      expect(ops()).toEqual([removal(), insert()])
      expect(journal.cells.get('sheet-1')?.get('5:0')?.value).toBe('new')
    })

    it('inserts the rows again if the removal has been saved', () => {
      const [saved, next] = [setup(), setup()]
      const range = {}
      saved.record(removal(), range)
      expect(next.record(insert(), range)).toEqual({ undone: null, inFile: false })
      expect(next.ops()).toEqual([insert()])
    })

    it('moves sizes and merges recorded since then, but not over the rows that are back', () => {
      const { ops, record } = setup()
      const range = {}
      record(removal(), range)
      const size = (start: number, end: number) =>
        ({ kind: 'set-row-size', start, end, size: 30 }) as const
      const width = { kind: 'set-col-size', start: 6, end: 6, size: 12 } as const
      const merge = (row: number) =>
        ({
          kind: 'merge-cells',
          range: { startRow: row, endRow: row, startColumn: 0, endColumn: 1 },
        }) as const
      for (const op of [size(3, 8), width, merge(6), merge(2)]) record(op)
      record(insert(), range)
      expect(ops()).toEqual([size(3, 4), size(7, 10), width, merge(8), merge(2)])
    })

    it('is not kept from it by an insert that was undone before', () => {
      const { ops, record } = setup()
      const [removed, inserted] = [{}, {}]
      const size = (start: number, end: number, points: number) =>
        ({ kind: 'set-row-size', start, end, size: points }) as const
      record(removal(), removed)
      const other = { kind: 'insert-rows', index: 2, count: 3 } as const
      record(other, inserted)
      // a resize and its undo, partly in the new rows
      record(size(1, 3, 30))
      record(size(1, 3, 15))
      record(size(3, 4, 30))
      record(size(9, 9, 30))
      expect(record({ ...other, kind: 'remove-rows' }, inserted)).toEqual({
        undone: other,
        inFile: false,
      })
      expect(ops()).toEqual([removal(), size(1, 1, 30), size(1, 1, 15), size(6, 6, 30)])
      record(insert(), removed)
      expect(ops()).toEqual([size(1, 1, 30), size(1, 1, 15), size(8, 8, 30)])
    })

    it('brings back what was set in the rows', () => {
      const { journal, record } = setup()
      recordSetRangeValues(journal, 'sheet-1', { 5: { 0: { v: 'in' } }, 8: { 0: { v: 'below' } } })
      recordHyperlinkEdit(journal, 'sheet-1', 6, 1, 'https://example.com')
      recordCellImageAdd(journal, {
        sheetId: 'sheet-1',
        row: 6,
        column: 2,
        mediaType: 'image/gif',
        dataUrl: 'data:image/gif;base64,R0lGODlh',
      })
      const page = { printArea: 'A1:C7', printTitles: '6:7', rowBreaks: [3, 6] }
      recordPageSetup(journal, 'sheet-1', page)
      const before = structuredClone(journal)
      recordBulkConstantFill(journal, {
        sheetId: 'sheet-1',
        startRow: 2,
        endRow: 9,
        startColumn: 3,
        endColumn: 3,
        value: 1,
      })
      const range = {}
      record(removal(), range)
      expect(journal.cells.get('sheet-1')?.has('5:0')).toBe(false)
      expect(journal.hyperlinks.get('sheet-1')?.size).toBe(0)
      expect(journal.cellImageAdds).toEqual([])
      expect(journal.pageSetup.get('sheet-1')).toMatchObject({ printTitles: null, rowBreaks: [3] })

      restoreRemoved(record(insert(), range).undone!)
      expect(journal.cells).toEqual(before.cells)
      expect(journal.hyperlinks).toEqual(before.hyperlinks)
      expect(journal.cellImageAdds).toEqual(before.cellImageAdds)
      expect(journal.pageSetup.get('sheet-1')).toEqual(page)
      const filled = (row: number): unknown => bulkConstantFillValueAt(journal, 'sheet-1', row, 3)
      const one = { found: true, value: 1 }
      expect([1, 2, 5, 6, 9, 10].map(filled)).toEqual([
        { found: false },
        one,
        one,
        one,
        one,
        { found: false },
      ])
    })
  })

  it('records sizing and visibility ops without shifting cell entries', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 5: { 2: { v: 'keep' } } })
    recordStructuralOp(journal, 'sheet-1', {
      kind: 'set-row-size',
      start: 0,
      end: 9,
      size: 24,
    })
    recordStructuralOp(journal, 'sheet-1', {
      kind: 'set-cols-hidden',
      start: 1,
      end: 1,
      hidden: true,
    })
    expect(journal.cells.get('sheet-1')?.get('5:2')).toEqual({
      row: 5,
      column: 2,
      hasValue: true,
      value: 'keep',
    })
    expect(toSaveStructuralOps(journal)).toEqual([
      { sheetId: 'sheet-1', kind: 'set-row-size', start: 0, end: 9, size: 24 },
      { sheetId: 'sheet-1', kind: 'set-cols-hidden', start: 1, end: 1, hidden: true },
    ])
  })

  it('sends a whole-range resize undone twice as spans, not one op per row', () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 'sheet-1', { kind: 'set-row-size', start: 0, end: 999, size: 30 })
    for (let round = 0; round < 2; round += 1) {
      for (let row = 0; row < 1000; row += 1) {
        recordStructuralOp(journal, 'sheet-1', {
          kind: 'set-row-size',
          start: row,
          end: row,
          size: row < 400 ? 15 : 18,
        })
      }
      recordStructuralOp(journal, 'sheet-1', { kind: 'set-row-size', start: 0, end: 999, size: 30 })
    }
    recordStructuralOp(journal, 'sheet-1', { kind: 'set-row-size', start: 400, end: 400, size: 18 })
    for (let row = 0; row < 400; row += 1) {
      recordStructuralOp(journal, 'sheet-1', {
        kind: 'set-row-size',
        start: row,
        end: row,
        size: 15,
      })
    }
    expect(toSaveStructuralOps(journal)).toEqual([
      { sheetId: 'sheet-1', kind: 'set-row-size', start: 0, end: 399, size: 15 },
      { sheetId: 'sheet-1', kind: 'set-row-size', start: 400, end: 400, size: 18 },
      { sheetId: 'sheet-1', kind: 'set-row-size', start: 401, end: 999, size: 30 },
    ])
    expect(journal.structuralOps.get('sheet-1')).toHaveLength(2404)
  })

  it('keeps sizes on either side of a row shift apart and compacts hidden flags', () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 'sheet-1', { kind: 'set-row-size', start: 2, end: 2, size: 20 })
    recordStructuralOp(journal, 'sheet-1', {
      kind: 'set-rows-hidden',
      start: 0,
      end: 4,
      hidden: true,
    })
    recordStructuralOp(journal, 'sheet-1', {
      kind: 'set-rows-hidden',
      start: 1,
      end: 2,
      hidden: false,
    })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 0, count: 1 })
    recordStructuralOp(journal, 'sheet-1', { kind: 'set-row-size', start: 2, end: 2, size: 20 })
    recordStructuralOp(journal, 'sheet-1', { kind: 'set-row-size', start: 3, end: 3, size: 20 })
    recordStructuralOp(journal, 'sheet-1', { kind: 'set-col-size', start: 3, end: 3, size: 9 })
    expect(toSaveStructuralOps(journal)).toEqual([
      { sheetId: 'sheet-1', kind: 'set-row-size', start: 2, end: 2, size: 20 },
      { sheetId: 'sheet-1', kind: 'set-rows-hidden', start: 0, end: 0, hidden: true },
      { sheetId: 'sheet-1', kind: 'set-rows-hidden', start: 1, end: 2, hidden: false },
      { sheetId: 'sheet-1', kind: 'set-rows-hidden', start: 3, end: 4, hidden: true },
      { sheetId: 'sheet-1', kind: 'insert-rows', index: 0, count: 1 },
      { sheetId: 'sheet-1', kind: 'set-row-size', start: 2, end: 3, size: 20 },
      { sheetId: 'sheet-1', kind: 'set-col-size', start: 3, end: 3, size: 9 },
    ])
  })

  it('saves an auto-fitted row with the height the grid fitted', () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 'sheet-1', { kind: 'set-row-size', start: 1, end: 1, size: null })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 0, count: 1 })
    recordStructuralOp(journal, 'sheet-1', { kind: 'set-row-size', start: 4, end: 8, size: null })
    const fitted = (_sheetId: string, row: number): number | undefined =>
      row === 5 || row === 6 ? 20.25 : row === 1 ? 99 : undefined
    expect(toSaveStructuralOps(journal, fitted)).toEqual([
      { sheetId: 'sheet-1', kind: 'set-row-size', start: 1, end: 1, size: null },
      { sheetId: 'sheet-1', kind: 'insert-rows', index: 0, count: 1 },
      { sheetId: 'sheet-1', kind: 'set-row-size', start: 4, end: 4, size: null },
      { sheetId: 'sheet-1', kind: 'set-row-size', start: 5, end: 6, size: 20.25, fitted: true },
      { sheetId: 'sheet-1', kind: 'set-row-size', start: 7, end: 8, size: null },
    ])
  })

  it('saves the fitted height of a row next to many deleted blocks of rows', () => {
    const journal = createEditJournal()
    for (let index = 5_999; index > 1; index -= 2) {
      recordStructuralOp(journal, 'sheet-1', { kind: 'remove-rows', index, count: 1 })
    }
    recordStructuralOp(journal, 'sheet-1', { kind: 'set-row-size', start: 4, end: 4, size: null })
    const ops = toSaveStructuralOps(journal, () => 20.25)
    expect(ops).toHaveLength(3_000)
    expect(ops.at(-1)).toEqual({
      sheetId: 'sheet-1',
      kind: 'set-row-size',
      start: 4,
      end: 4,
      size: 20.25,
      fitted: true,
    })
  })

  it('saves the fitted height of a row next to many heights that the user set', () => {
    const journal = createEditJournal()
    for (let row = 0; row < 1_100; row += 1) {
      const size = 20 + (row % 2)
      recordStructuralOp(journal, 'sheet-1', { kind: 'set-row-size', start: row, end: row, size })
    }
    recordStructuralOp(journal, 'sheet-1', {
      kind: 'set-row-size',
      start: 2_000,
      end: 2_000,
      size: null,
    })
    const ops = toSaveStructuralOps(journal, () => 20.25)
    expect(ops).toHaveLength(1_101)
    expect(ops.at(-1)).toMatchObject({ start: 2_000, size: 20.25, fitted: true })
  })

  it('leaves fitted rows as plain auto rows when there are too many heights', () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 'sheet-1', {
      kind: 'set-row-size',
      start: 0,
      end: 2999,
      size: null,
    })
    expect(toSaveStructuralOps(journal, (_sheetId, row) => 20 + (row % 2))).toEqual([
      { sheetId: 'sheet-1', kind: 'set-row-size', start: 0, end: 2999, size: null },
    ])
  })

  it('records outline ops without shifting cell entries', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 5: { 2: { v: 'keep' } } })
    recordStructuralOp(journal, 'sheet-1', {
      kind: 'set-rows-outline',
      start: 1,
      end: 4,
      level: 1,
    })
    recordStructuralOp(journal, 'sheet-1', {
      kind: 'set-cols-outline',
      start: 5,
      end: 5,
      level: 0,
      collapsed: true,
    })
    expect(journal.cells.get('sheet-1')?.get('5:2')).toEqual({
      row: 5,
      column: 2,
      hasValue: true,
      value: 'keep',
    })
    expect(toSaveStructuralOps(journal)).toEqual([
      { sheetId: 'sheet-1', kind: 'set-rows-outline', start: 1, end: 4, level: 1 },
      { sheetId: 'sheet-1', kind: 'set-cols-outline', start: 5, end: 5, level: 0, collapsed: true },
    ])
  })

  it('records merges without shifting cell entries', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 5: { 0: { v: 'stays' } } })
    recordStructuralOp(journal, 'sheet-1', {
      kind: 'merge-cells',
      range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 },
    })
    expect(journal.cells.get('sheet-1')?.get('5:0')?.value).toBe('stays')
    expect(toSaveStructuralOps(journal)).toEqual([
      {
        sheetId: 'sheet-1',
        kind: 'merge-cells',
        range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 },
      },
    ])
  })

  it('counts ops in journalSize and flattens them per sheet in order', () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 1, count: 1 })
    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-cols', index: 0, count: 2 })
    expect(journalSize(journal)).toBe(2)
    expect(toSaveStructuralOps(journal)).toEqual([
      { sheetId: 'sheet-1', kind: 'insert-rows', index: 1, count: 1 },
      { sheetId: 'sheet-1', kind: 'remove-cols', index: 0, count: 2 },
    ])
  })
})

describe('toSaveEdits', () => {
  it('flattens the journal into IPC-ready edits', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'a' }, 1: { f: '=SUM(A1)' } } })
    recordSetRangeValues(journal, 'sheet-2', { 3: { 4: { s: { bl: 1 } } } })
    const edits = toSaveEdits(journal)
    expect(edits).toHaveLength(3)
    expect(edits).toContainEqual({
      sheetId: 'sheet-1',
      row: 0,
      column: 0,
      writeValue: true,
      value: 'a',
    })
    expect(edits).toContainEqual({
      sheetId: 'sheet-1',
      row: 0,
      column: 1,
      writeValue: true,
      value: null,
      formula: '=SUM(A1)',
    })
    expect(edits).toContainEqual({
      sheetId: 'sheet-2',
      row: 3,
      column: 4,
      writeValue: false,
      value: null,
      style: { bold: true },
    })
  })
})

describe('sheet lifecycle journal', () => {
  it('an added sheet renamed later saves as a single add with the final name', () => {
    const journal = createEditJournal()
    recordSheetInsert(journal, 'u-new', 'Sheet4')
    recordSheetRename(journal, 'u-new', 'Budget', undefined)
    expect(toSaveSheetOps(journal)).toEqual([
      { kind: 'add-sheet', sheetId: 'u-new', name: 'Budget' },
    ])
    expect(journalSize(journal)).toBe(1)
  })

  it('a duplicated sheet renamed later still saves as a duplicate', () => {
    const journal = createEditJournal()
    recordSheetDuplicate(journal, 'u-copy', 'Data (Copy)', 'sheet-1')
    recordSheetRename(journal, 'u-copy', 'DataV2', undefined)
    expect(toSaveSheetOps(journal)).toEqual([
      { kind: 'duplicate-sheet', sheetId: 'u-copy', name: 'DataV2', sourceSheetId: 'sheet-1' },
    ])
  })

  it('adding then removing a sheet cancels out', () => {
    const journal = createEditJournal()
    recordSheetInsert(journal, 'u-new', 'Sheet4')
    recordSetRangeValues(journal, 'u-new', { 0: { 0: { v: 1 } } })
    recordSheetRemove(journal, 'u-new')
    expect(toSaveSheetOps(journal)).toEqual([])
    expect(toSaveEdits(journal)).toEqual([])
    expect(journalSize(journal)).toBe(0)
  })

  it('renaming back to the original name drops the op', () => {
    const journal = createEditJournal()
    recordSheetRename(journal, 'sheet-1', 'Renamed', 'Data')
    expect(toSaveSheetOps(journal)).toEqual([
      { kind: 'rename-sheet', sheetId: 'sheet-1', newName: 'Renamed' },
    ])
    recordSheetRename(journal, 'sheet-1', 'Data', 'Data')
    expect(toSaveSheetOps(journal)).toEqual([])
  })

  it('removing an original sheet keeps its entries but excludes them from the payload', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-2', { 0: { 0: { v: 9 } } })
    recordStructuralOp(journal, 'sheet-2', { kind: 'insert-rows', index: 0, count: 1 })
    recordSheetRename(journal, 'sheet-2', 'Gone', 'Other')
    recordSheetRemove(journal, 'sheet-2')
    expect(toSaveSheetOps(journal)).toEqual([{ kind: 'remove-sheet', sheetId: 'sheet-2' }])
    expect(toSaveEdits(journal)).toEqual([])
    expect(toSaveStructuralOps(journal)).toEqual([])
    // Undo re-inserts the sheet: the mark clears and the entries are live again.
    recordSheetInsert(journal, 'sheet-2', 'Other')
    expect(toSaveSheetOps(journal)).toEqual([
      { kind: 'rename-sheet', sheetId: 'sheet-2', newName: 'Gone' },
    ])
    expect(toSaveEdits(journal)).toHaveLength(1)
    expect(toSaveStructuralOps(journal)).toHaveLength(1)
  })
})

describe('sheet duplicate journal', () => {
  it('copies pending edits and structural ops into the duplicate at copy time', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 1 } } })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 0, count: 1 })
    recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 1,
      endRow: 10,
      startColumn: 2,
      endColumn: 2,
      value: 'default',
    })
    recordSheetDuplicate(journal, 'u-copy', 'Data Copy', 'sheet-1')
    // Edits to the source after the copy must not leak into it.
    recordSetRangeValues(journal, 'sheet-1', { 5: { 5: { v: 2 } } })
    recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 20,
      endRow: 30,
      startColumn: 2,
      endColumn: 2,
      value: 'later',
    })
    expect(toSaveSheetOps(journal)).toEqual([
      { kind: 'duplicate-sheet', sheetId: 'u-copy', name: 'Data Copy', sourceSheetId: 'sheet-1' },
    ])
    const copyEdits = toSaveEdits(journal).filter((edit) => edit.sheetId === 'u-copy')
    expect(copyEdits).toHaveLength(1)
    expect(copyEdits[0]).toMatchObject({ row: 1, column: 0, value: 1 })
    expect(toSaveStructuralOps(journal).filter((op) => op.sheetId === 'u-copy')).toEqual([
      { sheetId: 'u-copy', kind: 'insert-rows', index: 0, count: 1 },
    ])
    expect(toSaveBulkConstantFills(journal).filter((fill) => fill.sheetId === 'u-copy')).toEqual([
      {
        sheetId: 'u-copy',
        startRow: 1,
        endRow: 10,
        startColumn: 2,
        endColumn: 2,
        value: 'default',
      },
    ])
    expect(toSaveEdits(journal).filter((edit) => edit.sheetId === 'sheet-1')).toHaveLength(2)
  })

  it('a duplicate of a session-added sheet saves as a plain add', () => {
    const journal = createEditJournal()
    recordSheetInsert(journal, 'u-new', 'Fresh')
    recordSetRangeValues(journal, 'u-new', { 0: { 0: { v: 'seed' } } })
    recordSheetDuplicate(journal, 'u-copy', 'Fresh Copy', 'u-new')
    expect(toSaveSheetOps(journal)).toEqual([
      { kind: 'add-sheet', sheetId: 'u-new', name: 'Fresh' },
      { kind: 'add-sheet', sheetId: 'u-copy', name: 'Fresh Copy' },
    ])
    expect(toSaveEdits(journal).filter((edit) => edit.sheetId === 'u-copy')).toHaveLength(1)
  })

  it('a duplicate of a duplicate resolves to the original file sheet', () => {
    const journal = createEditJournal()
    recordSheetDuplicate(journal, 'u-copy', 'Data Copy', 'sheet-1')
    recordSheetDuplicate(journal, 'u-copy2', 'Data Copy 2', 'u-copy')
    expect(toSaveSheetOps(journal)).toEqual([
      { kind: 'duplicate-sheet', sheetId: 'u-copy', name: 'Data Copy', sourceSheetId: 'sheet-1' },
      {
        kind: 'duplicate-sheet',
        sheetId: 'u-copy2',
        name: 'Data Copy 2',
        sourceSheetId: 'sheet-1',
      },
    ])
  })

  it('removing a duplicate cancels it; undo restores it with its source intact', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 1 } } })
    recordSheetDuplicate(journal, 'u-copy', 'Data Copy', 'sheet-1')
    recordSheetRemove(journal, 'u-copy')
    expect(toSaveSheetOps(journal)).toEqual([])
    expect(toSaveEdits(journal).filter((edit) => edit.sheetId === 'u-copy')).toEqual([])
    recordSheetDuplicate(journal, 'u-copy', 'Data Copy', 'sheet-1')
    expect(toSaveSheetOps(journal)).toEqual([
      { kind: 'duplicate-sheet', sheetId: 'u-copy', name: 'Data Copy', sourceSheetId: 'sheet-1' },
    ])
    expect(toSaveEdits(journal).filter((edit) => edit.sheetId === 'u-copy')).toHaveLength(1)
  })
})

describe('filter dirty tracking', () => {
  it('counts one pending edit per dirty sheet and skips removed sheets', () => {
    const journal = createEditJournal()
    recordFilterChange(journal, 'sheet-1')
    recordFilterChange(journal, 'sheet-1')
    recordFilterChange(journal, 'sheet-2')
    expect(journalSize(journal)).toBe(2)
    recordSheetRemove(journal, 'sheet-2')
    expect(journalSize(journal)).toBe(2) // sheet-2 filter suppressed, its removal op counted instead
    expect(isSheetRemoved(journal, 'sheet-2')).toBe(true)
  })
})

describe('sheet visibility and order journal', () => {
  it('drops a hide toggled back to its original state and counts ops', () => {
    const journal = createEditJournal()
    recordSheetHidden(journal, 'sheet-1', true, false)
    expect(journalSize(journal)).toBe(1)
    recordSheetHidden(journal, 'sheet-1', false, false)
    expect(journalSize(journal)).toBe(0)
    recordSheetOrderChange(journal)
    expect(journalSize(journal)).toBe(1)
    recordSheetHidden(journal, 'sheet-2', true, false)
    expect(toSaveSheetOps(journal)).toEqual([
      { kind: 'set-sheet-hidden', sheetId: 'sheet-2', hidden: true },
      { kind: 'reorder-sheets' },
    ])
  })

  it('journals tab colors normalized to #RRGGBB and drops a revert', () => {
    const journal = createEditJournal()
    recordSheetTabColor(journal, 'sheet-1', '#92d050', null)
    expect(journalSize(journal)).toBe(1)
    expect(toSaveSheetOps(journal)).toEqual([
      { kind: 'set-sheet-tab-color', sheetId: 'sheet-1', color: '#92D050' },
    ])
    recordSheetTabColor(journal, 'sheet-1', undefined, null)
    expect(journalSize(journal)).toBe(0)
    recordSheetTabColor(journal, 'sheet-2', '', '#FF0000')
    expect(toSaveSheetOps(journal)).toEqual([
      { kind: 'set-sheet-tab-color', sheetId: 'sheet-2', color: null },
    ])
    recordSheetTabColor(journal, 'sheet-2', 'ff0000', '#FF0000')
    expect(journalSize(journal)).toBe(0)
  })

  it('copies a pending tab color onto a duplicate of the sheet', () => {
    const journal = createEditJournal()
    recordSheetTabColor(journal, 'sheet-1', '#92D050', null)
    recordSheetDuplicate(journal, 'u-copy', 'Copy', 'sheet-1')
    expect(toSaveSheetOps(journal)).toContainEqual({
      kind: 'set-sheet-tab-color',
      sheetId: 'u-copy',
      color: '#92D050',
    })
  })
})

describe('rich-text run capture', () => {
  it('captures per-run styling from a rich document mutation', () => {
    const journal = createEditJournal()
    const recorded = recordSetRangeValues(journal, 'sheet-1', {
      0: {
        0: {
          p: {
            body: {
              dataStream: 'Hello World\r\n',
              textRuns: [
                { st: 0, ed: 5, ts: { bl: 1, cl: { rgb: '#FF0000' } } },
                { st: 6, ed: 11, ts: { it: 1, fs: 14 } },
              ],
            },
          },
        },
      },
    })
    expect(recorded).toHaveLength(1)
    expect(recorded[0]?.value).toBe('Hello World')
    expect(recorded[0]?.rich).toEqual([
      {
        text: 'Hello',
        bold: true,
        italic: false,
        underline: false,
        strikethrough: false,
        color: '#FF0000',
      },
      { text: ' ', bold: false, italic: false, underline: false, strikethrough: false },
      {
        text: 'World',
        bold: false,
        italic: true,
        underline: false,
        strikethrough: false,
        size: 14,
      },
    ])
    const edits = toSaveEdits(journal)
    expect(edits[0]?.rich).toHaveLength(3)
  })

  it('drops runs when the cell is overwritten with a plain value', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', {
      0: {
        0: { p: { body: { dataStream: 'Rich\r\n', textRuns: [{ st: 0, ed: 4, ts: { bl: 1 } }] } } },
      },
    })
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'plain' } } })
    const edits = toSaveEdits(journal)
    expect(edits[0]?.value).toBe('plain')
    expect(edits[0]?.rich).toBeUndefined()
  })

  it('treats an unstyled rich document as plain text', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', {
      0: { 0: { p: { body: { dataStream: 'Plain\r\n', textRuns: [{ st: 0, ed: 5, ts: {} }] } } } },
    })
    expect(toSaveEdits(journal)[0]?.rich).toBeUndefined()
  })
})

describe('recordChartEdit', () => {
  it('merges series entries by index across successive edits', () => {
    const journal = createEditJournal()
    recordChartEdit(journal, 'xl/charts/chart1.xml', {
      series: [{ index: 0, values: [1, 2], valuesRef: "'Data'!$B$2:$B$3" }],
    })
    recordChartEdit(journal, 'xl/charts/chart1.xml', {
      title: 'Revenue',
      series: [
        { index: 0, categories: ['a', 'b'], categoriesRef: "'Data'!$A$2:$A$3" },
        { index: 1, name: 'East' },
      ],
    })
    const saved = toSaveChartEdits(journal)
    expect(saved).toHaveLength(1)
    expect(saved[0]?.title).toBe('Revenue')
    expect(saved[0]?.series).toEqual([
      {
        index: 0,
        values: [1, 2],
        valuesRef: "'Data'!$B$2:$B$3",
        categories: ['a', 'b'],
        categoriesRef: "'Data'!$A$2:$A$3",
      },
      { index: 1, name: 'East' },
    ])
  })

  it('later values for the same series win, refs and caches staying paired', () => {
    const journal = createEditJournal()
    recordChartEdit(journal, 'xl/charts/chart1.xml', {
      series: [{ index: 0, values: [1], valuesRef: "'Data'!$B$2:$B$2" }],
    })
    recordChartEdit(journal, 'xl/charts/chart1.xml', {
      series: [{ index: 0, values: [4, 5, 6], valuesRef: "'Data'!$C$2:$C$4" }],
    })
    const saved = toSaveChartEdits(journal)
    expect(saved[0]?.series).toEqual([
      { index: 0, values: [4, 5, 6], valuesRef: "'Data'!$C$2:$C$4" },
    ])
  })
})

describe('recordStructuralOp visual shifting', () => {
  const anchor = {
    fromRow: 10,
    fromColumn: 2,
    fromRowOffset: 5,
    fromColumnOffset: 5,
    toRow: 20,
    toColumn: 8,
    toRowOffset: 5,
    toColumnOffset: 5,
  }
  const chartVisual = {
    id: 'added-1',
    sheetId: 'sheet-1',
    kind: 'chart' as const,
    anchor,
    chart: {
      chartTypes: ['barChart'],
      title: 'T',
      series: [
        {
          name: 'S',
          categories: ['a', 'b'],
          values: [1, 2],
          valuesRef: "'Data'!$B$3:$B$4",
          categoriesRef: "'Data'!$A$3:$A$4",
        },
      ],
    },
  }

  it('undoing a removal brings a chart back to its size and its cells', () => {
    const journal = createEditJournal()
    recordVisualAdd(journal, structuredClone(chartVisual))
    const range = {}
    const removal = { kind: 'remove-rows', index: 1, count: 12 } as const
    recordStructuralOp(journal, 'sheet-1', removal, 'Data', range)
    expect(journal.visualAdds[0]?.anchor.fromRow).toBe(1)
    expect(journal.visualAdds[0]?.chart?.series[0]?.valuesRef).toBeUndefined()
    const undo = { kind: 'insert-rows', index: 1, count: 12 } as const
    recordStructuralOp(journal, 'sheet-1', undo, 'Data', range)
    expect(journal.visualAdds[0]).toEqual(chartVisual)
  })

  it('undoing a removal corrects what the live data sync has recorded since then', () => {
    const journal = createEditJournal()
    const chartPath = 'xl/charts/chart1.xml'
    const inFile = { ...chartVisual, chartPath }
    const range = {}
    const removal = { kind: 'remove-rows', index: 1, count: 2 } as const
    recordStructuralOp(journal, 'sheet-1', removal, 'Data', range)
    const cut = shiftVisualForStructuralOp(inFile, 'sheet-1', 'Data', removal)
    const valuesRef = cut.chart?.series[0]?.valuesRef
    expect(valuesRef).toBe("'Data'!$B$2")
    recordChartEdit(journal, chartPath, {
      series: [{ index: 0, values: [2], ...(valuesRef && { valuesRef }) }],
    })
    const undo = { kind: 'insert-rows', index: 1, count: 2 } as const
    const { undone } = recordStructuralOp(journal, 'sheet-1', undo, 'Data', range)
    expect(journal.chartEdits.get(chartPath)?.series).toEqual([
      { index: 0, values: [2], valuesRef: "'Data'!$B$3:$B$4" },
    ])
    expect(shiftVisualForStructuralOp(cut, 'sheet-1', 'Data', undo, undone)).toEqual(inFile)
  })

  it('shifts session-chart anchors and refs on a row insert', () => {
    const journal = createEditJournal()
    recordVisualAdd(journal, structuredClone(chartVisual))
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 1, count: 3 }, 'Data')
    const visual = journal.visualAdds[0]
    expect(visual?.anchor.fromRow).toBe(13)
    expect(visual?.anchor.toRow).toBe(23)
    expect(visual?.chart?.series[0]?.valuesRef).toBe("'Data'!$B$6:$B$7")
    expect(visual?.chart?.series[0]?.categoriesRef).toBe("'Data'!$A$6:$A$7")
  })

  it('clamps anchors into a removed span and drops destroyed refs', () => {
    const journal = createEditJournal()
    recordVisualAdd(journal, structuredClone(chartVisual))
    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-rows', index: 2, count: 1 }, 'Data')
    let visual = journal.visualAdds[0]
    expect(visual?.anchor.fromRow).toBe(9)
    // Deleting a row inside the range shrinks it.
    expect(visual?.chart?.series[0]?.valuesRef).toBe("'Data'!$B$3")
    // Removing the whole referenced range drops the ref (literal fallback).
    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-rows', index: 1, count: 2 }, 'Data')
    visual = journal.visualAdds[0]
    expect(visual?.chart?.series[0]?.valuesRef).toBeUndefined()
    expect(visual?.chart?.series[0]?.values).toEqual([1, 2])
  })

  it('leaves other sheets alone and shifts pending chart-edit refs', () => {
    const journal = createEditJournal()
    recordVisualAdd(journal, structuredClone({ ...chartVisual, sheetId: 'sheet-2' }))
    recordChartEdit(journal, 'xl/charts/chart1.xml', {
      series: [{ index: 0, values: [1], valuesRef: "'Data'!$B$2:$B$9" }],
    })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-cols', index: 0, count: 2 }, 'Data')
    // Anchor untouched (other sheet), but the by-name ref still shifts.
    expect(journal.visualAdds[0]?.anchor.fromColumn).toBe(2)
    expect(journal.visualAdds[0]?.chart?.series[0]?.valuesRef).toBe("'Data'!$D$3:$D$4")
    expect(toSaveChartEdits(journal)[0]?.series?.[0]?.valuesRef).toBe("'Data'!$D$2:$D$9")
  })

  it('leaves the end of a series for a whole column on the last row', () => {
    const journal = createEditJournal()
    recordChartEdit(journal, 'xl/charts/chart1.xml', {
      series: [{ index: 0, values: [1], valuesRef: "'Data'!$B$2:$B$1048576" }],
    })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 1, count: 2 }, 'Data')
    expect(toSaveChartEdits(journal)[0]?.series?.[0]?.valuesRef).toBe("'Data'!$B$4:$B$1048576")
  })

  it('drops the reference of a series that is pushed off the sheet whole', () => {
    const journal = createEditJournal()
    recordChartEdit(journal, 'xl/charts/chart1.xml', {
      series: [{ index: 0, values: [1], valuesRef: "'Data'!$B$1048576:$D$1048576" }],
    })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 1, count: 2 }, 'Data')
    expect(toSaveChartEdits(journal)[0]?.series?.[0]?.valuesRef).toBeUndefined()
  })
})

describe('toRecalcUserInput', () => {
  it('maps journal entries to recalc user input', () => {
    const base = { row: 0, column: 0, hasValue: true }
    expect(toRecalcUserInput({ ...base, value: null, formula: '=SUM(A1:A2)' })).toBe('=SUM(A1:A2)')
    expect(toRecalcUserInput({ ...base, value: 42 })).toBe('42')
    expect(toRecalcUserInput({ ...base, value: true })).toBe('TRUE')
    expect(toRecalcUserInput({ ...base, value: false })).toBe('FALSE')
    expect(toRecalcUserInput({ ...base, value: null })).toBe('')
    expect(toRecalcUserInput({ ...base, value: 'plain' })).toBe('plain')
  })

  it('escapes text that the engine would reinterpret as a formula', () => {
    const base = { row: 0, column: 0, hasValue: true }
    expect(toRecalcUserInput({ ...base, value: '=not a formula' })).toBe("'=not a formula")
    expect(toRecalcUserInput({ ...base, value: "'quoted" })).toBe("''quoted")
  })
})

describe('recordStructuralOp move-rows', () => {
  it('remaps journaled cells through the swap and cancels the inverse move', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', {
      1: { 0: { v: 'moved' } },
      3: { 0: { v: 'displaced' } },
      7: { 0: { v: 'outside' } },
    })
    recordStructuralOp(journal, 'sheet-1', { kind: 'move-rows', index: 1, count: 1, before: 5 })
    const cells = journal.cells.get('sheet-1')
    expect(cells?.get('4:0')?.value).toBe('moved')
    expect(cells?.get('2:0')?.value).toBe('displaced')
    expect(cells?.get('7:0')?.value).toBe('outside')

    // Undo arrives as the exact inverse move and cancels the pair.
    recordStructuralOp(journal, 'sheet-1', { kind: 'move-rows', index: 4, count: 1, before: 1 })
    expect(journal.structuralOps.get('sheet-1')).toBeUndefined()
    const restored = journal.cells.get('sheet-1')
    expect(restored?.get('1:0')?.value).toBe('moved')
    expect(restored?.get('3:0')?.value).toBe('displaced')
  })
})

describe('workbook protection / theme / protected-range journaling', () => {
  it('workbook protection drops when toggled back to the original', () => {
    const journal = createEditJournal()
    recordWorkbookProtection(journal, true, false)
    expect(journal.workbookProtection.desired).toBe(true)
    expect(journalSize(journal)).toBe(1)
    recordWorkbookProtection(journal, false, false)
    expect(journal.workbookProtection.desired).toBeNull()
    expect(journalSize(journal)).toBe(0)
  })

  it('theme colors and fonts count once each and overwrite on re-pick', () => {
    const journal = createEditJournal()
    recordThemeColors(
      journal,
      'Indigo',
      Array.from({ length: 12 }, () => '#111111'),
    )
    recordThemeFonts(journal, 'Georgia', 'Georgia', 'Georgia')
    expect(journalSize(journal)).toBe(2)
    recordThemeColors(
      journal,
      'Forest',
      Array.from({ length: 12 }, () => '#222222'),
    )
    expect(journal.theme.colors?.name).toBe('Forest')
    expect(journalSize(journal)).toBe(2)
  })

  it('protected-range dirt skips removed sheets in the size count', () => {
    const journal = createEditJournal()
    recordProtectedRangesChange(journal, 'sheet-1')
    recordProtectedRangesChange(journal, 'sheet-2')
    expect(journalSize(journal)).toBe(2)
    recordSheetRemove(journal, 'sheet-2')
    expect(journalSize(journal)).toBe(2) // sheet-2's dirt swaps for the removal op
  })
})

describe('custom page margins in the journal', () => {
  const custom = { left: 0.5, right: 0.6, top: 1.25, bottom: 1.5, header: 0.2, footer: 0.4 }

  it('hands the six values to the save untouched', () => {
    const journal = createEditJournal()
    recordPageSetup(journal, 'sheet-1', { orientation: 'landscape' })
    recordPageSetup(journal, 'sheet-1', { margins: custom })
    expect(toSavePageSetupStates(journal)).toEqual([
      { sheetId: 'sheet-1', orientation: 'landscape', margins: custom },
    ])
    expect(workbookPageSetupStateSchema.safeParse(toSavePageSetupStates(journal)[0]).success).toBe(
      true,
    )
  })

  it('keeps whichever of preset and custom was set last', () => {
    const journal = createEditJournal()
    recordPageSetup(journal, 'sheet-1', { margins: custom })
    recordPageSetup(journal, 'sheet-1', { margins: 'wide' })
    expect(journal.pageSetup.get('sheet-1')?.margins).toBe('wide')
    recordPageSetup(journal, 'sheet-1', { margins: custom })
    expect(journal.pageSetup.get('sheet-1')?.margins).toEqual(custom)
  })

  it('is refused by the save wire when an edge is missing or out of range', () => {
    const { footer: _footer, ...short } = custom
    expect(workbookPageSetupStateSchema.safeParse({ sheetId: 's', margins: short }).success).toBe(
      false,
    )
    expect(
      workbookPageSetupStateSchema.safeParse({ sheetId: 's', margins: { ...custom, top: 3.2 } })
        .success,
    ).toBe(false)
  })
})

describe('recordStructuralOp print ranges', () => {
  it('moves a newly set print area with the table, including its last column, and back on undo', () => {
    const journal = createEditJournal()
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 0, count: 3 })
    recordPageSetup(journal, 'sheet-1', { printArea: 'A1:F4', colBreaks: [3] })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-cols', index: 0, count: 1 })
    expect(toSavePageSetupStates(journal)).toEqual([
      { sheetId: 'sheet-1', printArea: 'B1:G4', colBreaks: [4] },
    ])
    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-cols', index: 0, count: 1 })
    expect(journal.pageSetup.get('sheet-1')).toEqual({ printArea: 'A1:F4', colBreaks: [3] })
  })

  it('keeps repeated headers aligned and clears ranges when all their rows are removed', () => {
    const journal = createEditJournal()
    recordPageSetup(journal, 'sheet-1', { printArea: 'A2:F6', printTitles: '2:3' })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 1, count: 2 })
    expect(journal.pageSetup.get('sheet-1')).toEqual({ printArea: 'A4:F8', printTitles: '4:5' })
    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-rows', index: 3, count: 5 })
    expect(journal.pageSetup.get('sheet-1')).toEqual({ printArea: null, printTitles: null })
  })

  it('drops over-limit title rows without enumerating an entire sheet', () => {
    const journal = createEditJournal()
    recordPageSetup(journal, 'sheet-1', { printTitles: '1:1048576' })
    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-rows', index: 0, count: 1 })
    expect(journal.pageSetup.get('sheet-1')?.printTitles).toBeNull()
  })
})

describe('recordStructuralOp page-break remapping', () => {
  it('shifts journaled breaks through inserts and drops deleted ones', () => {
    const journal = createEditJournal()
    recordPageSetup(journal, 'sheet-1', { rowBreaks: [3, 8], colBreaks: [2] })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 5, count: 2 })
    expect(journal.pageSetup.get('sheet-1')?.rowBreaks).toEqual([3, 10])
    expect(journal.pageSetup.get('sheet-1')?.colBreaks).toEqual([2])
    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-rows', index: 2, count: 3 })
    expect(journal.pageSetup.get('sheet-1')?.rowBreaks).toEqual([7])
  })

  it('undo (the inverse op) restores the shifted break set', () => {
    const journal = createEditJournal()
    recordPageSetup(journal, 'sheet-1', { rowBreaks: [6] })
    recordStructuralOp(journal, 'sheet-1', { kind: 'insert-rows', index: 0, count: 4 })
    expect(journal.pageSetup.get('sheet-1')?.rowBreaks).toEqual([10])
    recordStructuralOp(journal, 'sheet-1', { kind: 'remove-rows', index: 0, count: 4 })
    expect(journal.structuralOps.get('sheet-1')).toBeUndefined()
    expect(journal.pageSetup.get('sheet-1')?.rowBreaks).toEqual([6])
  })
})

describe('right-to-left page-setup journal', () => {
  it('merges the direction flag with other sheet-view state and saves it', () => {
    const journal = createEditJournal()
    recordPageSetup(journal, 'sheet-1', { showGridlines: false })
    recordPageSetup(journal, 'sheet-1', { rightToLeft: true })
    recordPageSetup(journal, 'sheet-2', { rightToLeft: false })
    expect(toSavePageSetupStates(journal)).toEqual([
      { sheetId: 'sheet-1', showGridlines: false, rightToLeft: true },
      { sheetId: 'sheet-2', rightToLeft: false },
    ])
  })
})

describe('cell picture journal', () => {
  const png = 'data:image/png;base64,iVBORw0KGgo='
  it('counts an embedded picture as a pending edit unless its sheet is removed', () => {
    const journal = createEditJournal()
    recordCellImageAdd(journal, {
      sheetId: 's1',
      row: 1,
      column: 1,
      mediaType: 'image/png',
      dataUrl: png,
    })
    recordCellImageAdd(journal, {
      sheetId: 's2',
      row: 1,
      column: 1,
      mediaType: 'image/png',
      dataUrl: png,
    })
    expect(journalSize(journal)).toBe(2)
    recordSheetRemove(journal, 's2')
    expect(journalSize(journal)).toBe(2) // s1 picture + the sheet removal
  })

  it('a second picture in the same cell displaces the first', () => {
    const journal = createEditJournal()
    const first = {
      sheetId: 's1',
      row: 3,
      column: 4,
      mediaType: 'image/png' as const,
      dataUrl: png,
    }
    expect(recordCellImageAdd(journal, first)).toBeUndefined()
    expect(
      recordCellImageAdd(journal, { ...first, dataUrl: 'data:image/gif;base64,R0lGODlh' }),
    ).toEqual(first)
    expect(journal.cellImageAdds).toHaveLength(1)
  })
})
