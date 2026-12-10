import type { ICellData, IRange } from '@univerjs/core'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import {
  panesOfFreeze,
  pinnedPanes,
  pinnedRowBand,
  setSplitPanes,
  unpinnedParts,
  windowLoadsBand,
} from '../src/renderer/pinned-panes'
import { loadFrozenRowStrip, patchWorksheetRangeInner } from '../src/renderer/univer-sync'
import type { LazyWorkbookState } from '../src/renderer/univer-state'

/// A large streamed sheet split at row 2000: Univer draws the split as a
/// freeze whose block (the top pane) is rows 1991..2000 (0-based 1990..1999),
/// not rows 1..n. The window loader must keep those rows when the main pane
/// scrolls far down, and fetch them again when they are not loaded.
const SHEET_ID = 's1'
const SPLIT_AT_2000 = { startRow: 2000, startColumn: -1, ySplit: 10, xSplit: 0 }

function lazyState(): LazyWorkbookState {
  return {
    file: { sessionId: 'session-1', sha256: 'f', sheets: [], styles: [] },
    generation: 1,
    loadedRanges: new Map(),
    streamAliases: new Map(),
    measuredWrapRows: new Map(),
    rowColStyleKeys: new Map(),
    hiddenFileRows: new Map(),
    hiddenRowsCoveredThrough: new Map(),
    restoredFilterSpans: new Map(),
    sheetFilePageSetups: new Map(),
    formulaTextTruncated: new Set(),
    sharedFormulaGroups: new Map(),
    loadingKeys: new Map(),
    retryTimers: new Map(),
    appliedMerges: new Map(),
    appliedRowKeys: new Map(),
    sheetProtections: new Map(),
    sheetPageBreaks: new Map(),
    sheetProtectedRanges: new Map(),
    uninstalledDefinedNames: new Set(),
    appliedCfSheets: new Set(),
    appliedFilterSheets: new Set(),
    appliedDvSheets: new Set(),
    decorationsPendingSheets: new Set(),
    hyperlinkTargets: new Map(),
    frozenStripKeys: new Map(),
    frozenRowStripKeys: new Map(),
    filterOrigins: new Map(),
    showFormulaSheets: new Set(),
    formulaMode: false,
    editJournal: { cells: new Map(), structuralOps: new Map() },
    flags: { preloadComplete: false },
    closure: { status: 'idle', pinned: new Map() },
    formulaText: new Map(),
    cachedFormulaValues: new Map(),
    pivotDefinitions: new Map(),
    outline: new Map(),
    recalc: {
      timer: null,
      generation: 0,
      failures: 0,
      formulaCells: new Map(),
      overlay: new Map(),
    },
  } as unknown as LazyWorkbookState
}

const sheetMeta = {
  id: SHEET_ID,
  name: 'Sheet1',
  rowCount: 100_000,
  columnCount: 10,
  freeze: null,
  tables: [],
  pivotTables: [],
  columnWidths: [],
} as unknown as LazyWorkbookState['file']['sheets'][number]

/** a worksheet that keeps the cells written to it, as Univer's would */
function recordingWorksheet() {
  const cells = new Map<string, ICellData>()
  const worksheet = {
    getSheetId: () => SHEET_ID,
    getRange: (row: number, column: number) => ({
      setValues: (matrix: ICellData[][]) => {
        matrix.forEach((values, rowOffset) =>
          values.forEach((value, columnOffset) => {
            if (Object.keys(value).length === 0) return
            const key = `${row + rowOffset}:${column + columnOffset}`
            cells.set(key, { ...cells.get(key), ...value })
          }),
        )
      },
    }),
  }
  return { worksheet, value: (row: number, column: number) => cells.get(`${row}:${column}`)?.v }
}

function fill(worksheet: ReturnType<typeof recordingWorksheet>['worksheet'], range: IRange) {
  const matrix = Array.from({ length: range.endRow - range.startRow + 1 }, (_r, rowOffset) =>
    Array.from({ length: range.endColumn - range.startColumn + 1 }, () => ({
      v: `row ${range.startRow + rowOffset}`,
    })),
  )
  worksheet.getRange(range.startRow, range.startColumn).setValues(matrix)
}

describe('split panes as pinned rows', () => {
  it('reads the split block where the top pane shows it', () => {
    const panes = panesOfFreeze(SPLIT_AT_2000)
    expect(pinnedRowBand(panes)).toEqual([1990, 1999])
    // a split elsewhere than row 1 is only loaded by a window holding all of it
    expect(windowLoadsBand([1990, 1999], 1950, 2100)).toBe(true)
    expect(windowLoadsBand([1990, 1999], 1995, 2100)).toBe(false)
    expect(windowLoadsBand([1990, 1999], 50_000, 50_100)).toBe(false)
    // a freeze from row 1 keeps its old rule: any window reaching into it
    expect(windowLoadsBand([0, 1], 1, 80)).toBe(true)
  })

  it('evicts around the split block, never inside it', () => {
    const parts = unpinnedParts(
      { startRow: 1950, endRow: 2100, startColumn: 0, endColumn: 9 },
      panesOfFreeze(SPLIT_AT_2000),
    )
    expect(parts.map(({ startRow, endRow }) => [startRow, endRow])).toEqual([
      [1950, 1989],
      [2000, 2100],
    ])
  })

  it('prefers the split over the sheet freeze while split', () => {
    const state = lazyState()
    const frozen = { ...sheetMeta, freeze: { frozenRows: 1, frozenColumns: 0 } }
    expect(pinnedPanes(state, SHEET_ID, frozen)).toEqual({ frozenRows: 1, frozenColumns: 0 })
    setSplitPanes(state, SHEET_ID, panesOfFreeze(SPLIT_AT_2000))
    expect(pinnedRowBand(pinnedPanes(state, SHEET_ID, frozen))).toEqual([1990, 1999])
    setSplitPanes(state, SHEET_ID, null)
    expect(pinnedPanes(state, SHEET_ID, frozen)).toEqual({ frozenRows: 1, frozenColumns: 0 })
  })
})

describe('a streamed sheet split at row 2000', () => {
  const readWorkbookRange = vi.fn(
    async ({ range }: { range: { startRow: number; endRow: number; startColumn: number } }) => ({
      cells: Array.from({ length: range.endRow - range.startRow + 1 }, (_unused, offset) => ({
        row: range.startRow + offset,
        column: range.startColumn,
        value: `row ${range.startRow + offset}`,
      })),
      rows: [],
      merges: [],
      hyperlinks: [],
      conditionalRules: [],
      dataValidations: [],
      indexedThroughRow: Number.MAX_SAFE_INTEGER,
    }),
  )

  beforeEach(() => {
    readWorkbookRange.mockClear()
    vi.stubGlobal('window', { desktopApi: { readWorkbookRange } })
  })

  afterEach(() => {
    vi.unstubAllGlobals()
  })

  it('keeps the rows above the split line when the main pane scrolls far down', () => {
    const state = lazyState()
    setSplitPanes(state, SHEET_ID, panesOfFreeze(SPLIT_AT_2000))
    const { worksheet, value } = recordingWorksheet()
    const window = { startRow: 1950, endRow: 2100, startColumn: 0, endColumn: 9 }
    fill(worksheet, window)

    // the main pane jumps to row 50,000: the window there replaces the old one
    patchWorksheetRangeInner(
      worksheet as never,
      window,
      { startRow: 50_000, endRow: 50_100, startColumn: 0, endColumn: 9 },
      [],
      [],
      [],
      [],
      pinnedPanes(state, SHEET_ID, sheetMeta),
      false,
    )

    // the top pane's rows survive, the rest of the old window is gone
    for (let row = 1990; row <= 1999; row++) expect(value(row, 0)).toBe(`row ${row}`)
    expect(value(1989, 0)).toBeNull()
    expect(value(2000, 0)).toBeNull()
  })

  it('fetches the top pane rows when the window does not hold them', async () => {
    const state = lazyState()
    setSplitPanes(state, SHEET_ID, panesOfFreeze(SPLIT_AT_2000))
    const { worksheet, value } = recordingWorksheet()
    const ref = { current: state }

    await loadFrozenRowStrip(ref, worksheet as never, sheetMeta, {
      startRow: 50_000,
      endRow: 50_100,
      startColumn: 0,
      endColumn: 9,
    })

    expect(readWorkbookRange).toHaveBeenCalledTimes(1)
    expect(readWorkbookRange.mock.calls[0]![0].range).toMatchObject({
      startRow: 1990,
      endRow: 1999,
      startColumn: 0,
      endColumn: 9,
    })
    expect(value(1990, 0)).toBe('row 1990')
    expect(value(1999, 0)).toBe('row 1999')
  })

  it('fetches the rows the top pane scrolls to past the loaded window', async () => {
    const state = lazyState()
    const { worksheet, value } = recordingWorksheet()
    const ref = { current: state }
    const viewport = { startRow: 1950, endRow: 2100, startColumn: 0, endColumn: 9 }

    // the top pane is inside the window: nothing to fetch
    setSplitPanes(state, SHEET_ID, panesOfFreeze(SPLIT_AT_2000))
    await loadFrozenRowStrip(ref, worksheet as never, sheetMeta, viewport)
    expect(readWorkbookRange).not.toHaveBeenCalled()

    // the wheel scrolls the top pane down to rows 7001..7010
    setSplitPanes(state, SHEET_ID, panesOfFreeze({ ...SPLIT_AT_2000, startRow: 7010 }))
    await loadFrozenRowStrip(ref, worksheet as never, sheetMeta, viewport)
    expect(readWorkbookRange).toHaveBeenCalledTimes(1)
    expect(readWorkbookRange.mock.calls[0]![0].range).toMatchObject({
      startRow: 7000,
      endRow: 7009,
    })
    expect(value(7000, 0)).toBe('row 7000')
  })
})
