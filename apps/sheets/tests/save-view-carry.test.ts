import { describe, expect, it } from 'vitest'
import { IContextService } from '@univerjs/core'
import { IRenderManagerService } from '@univerjs/engine-render'
import { SheetsSelectionsService } from '@univerjs/sheets'
import type { ISelectionWithStyle } from '@univerjs/sheets'
import {
  captureWorkbookView,
  installWorkbookView,
  selectionsWithinGrid,
  type WorkbookView,
} from '../src/renderer/save-view-carry'
import { loadWorkbookSkeleton } from '../src/renderer/univer-sync'

function cell(row: number, column: number): ISelectionWithStyle {
  return block(row, column, row, column)
}

function block(
  startRow: number,
  startColumn: number,
  endRow: number,
  endColumn: number,
): ISelectionWithStyle {
  return {
    range: { startRow, startColumn, endRow, endColumn },
    primary: {
      startRow,
      startColumn,
      endRow: startRow,
      endColumn: startColumn,
      actualRow: startRow,
      actualColumn: startColumn,
      isMerged: false,
      isMergedMainCell: false,
    },
    style: null,
  }
}

interface ScrollEntry {
  sheetViewStartRow: number
  sheetViewStartColumn: number
  offsetX: number
  offsetY: number
}

function fakeRuntime(options: {
  unitId: string
  activeSheetId: string
  sheets: Array<{ id: string; freeze?: { xSplit: number; ySplit: number } }>
  selections?: Record<string, ISelectionWithStyle[]>
  scrolls?: Record<string, ScrollEntry>
  noRender?: boolean
}) {
  const selections = new Map(Object.entries(options.selections ?? {}))
  const scrolls = new Map(Object.entries(options.scrolls ?? {}))
  const sheet = (id: string, freeze = { xSplit: 0, ySplit: 0 }) => ({
    getSheetId: () => id,
    getSheet: () => ({ getFreeze: () => freeze }),
  })
  const runtime = {
    univer: {
      __getInjector: () => ({
        get: (token: unknown) => {
          if (token === SheetsSelectionsService) {
            return {
              getWorkbookSelections: () => ({
                getSelectionsOfWorksheet: (id: string) => selections.get(id) ?? [],
                setSelectionsOfWorksheet: (id: string, next: ISelectionWithStyle[]) =>
                  selections.set(id, next),
              }),
            }
          }
          if (token === IRenderManagerService) {
            return {
              getRenderById: () =>
                options.noRender
                  ? undefined
                  : {
                      with: () => ({
                        getScrollStateByParam: ({ sheetId }: { sheetId: string }) =>
                          scrolls.get(sheetId) ?? null,
                        setValidScrollState: ({
                          sheetId,
                          unitId: _unitId,
                          ...state
                        }: ScrollEntry & { sheetId: string; unitId: string }) =>
                          scrolls.set(sheetId, state),
                      }),
                    },
            }
          }
          if (token === IContextService) {
            return { getContextValue: () => false, setContextValue: () => undefined }
          }
          return { clearUndoRedo: () => undefined, focusUnit: () => undefined }
        },
      }),
    },
    univerAPI: {
      getActiveWorkbook: () => ({
        getId: () => options.unitId,
        getActiveSheet: () => sheet(options.activeSheetId),
        getSheets: () => options.sheets.map((entry) => sheet(entry.id, entry.freeze)),
      }),
    },
  }
  return { runtime: runtime as never, selections, scrolls }
}

describe('selectionsWithinGrid', () => {
  it('keeps selections that fit', () => {
    const selections = [block(7, 3, 8, 4)]
    expect(selectionsWithinGrid(selections, 1000, 26)).toEqual(selections)
  })

  it('shortens a range that runs past the reopened grid', () => {
    const column = block(0, 2, 4999, 2)
    expect(selectionsWithinGrid([column], 1000, 26)?.[0]?.range).toMatchObject({
      startRow: 0,
      endRow: 999,
      startColumn: 2,
      endColumn: 2,
    })
  })

  it('gives up when the active cell is outside the reopened grid', () => {
    expect(selectionsWithinGrid([cell(4000, 2)], 1000, 26)).toBeNull()
    expect(selectionsWithinGrid([cell(3, 40)], 1000, 26)).toBeNull()
  })

  it('gives up without an active cell', () => {
    expect(selectionsWithinGrid([], 1000, 26)).toBeNull()
    expect(selectionsWithinGrid([{ ...cell(1, 1), primary: null }], 1000, 26)).toBeNull()
  })
})

describe('the view carried over a save', () => {
  it('takes every sheet, not only the open one', () => {
    const { runtime } = fakeRuntime({
      unitId: 'file-old',
      activeSheetId: 'sheet-1',
      sheets: [{ id: 'sheet-1' }, { id: 'sheet-2', freeze: { xSplit: 1, ySplit: 2 } }],
      selections: { 'sheet-1': [cell(12, 5)], 'sheet-2': [block(7, 3, 8, 4)] },
      scrolls: {
        'sheet-2': { sheetViewStartRow: 30, sheetViewStartColumn: 0, offsetX: 0, offsetY: 4 },
      },
    })
    const view = captureWorkbookView(runtime)
    expect(view?.activeSheetId).toBe('sheet-1')
    expect(view?.sheets.get('sheet-2')).toEqual({
      selections: [block(7, 3, 8, 4)],
      scroll: { sheetViewStartRow: 30, sheetViewStartColumn: 0, offsetX: 0, offsetY: 4 },
      anchor: { row: 32, column: 1 },
    })
    // never scrolled: the view is anchored at the selection
    expect(view?.sheets.get('sheet-1')).toMatchObject({
      scroll: null,
      anchor: { row: 12, column: 5 },
    })
  })

  it('is a copy the old unit can no longer change', () => {
    const live = [cell(2, 2)]
    const { runtime } = fakeRuntime({
      unitId: 'file-old',
      activeSheetId: 'sheet-1',
      sheets: [{ id: 'sheet-1' }],
      selections: { 'sheet-1': live },
    })
    const view = captureWorkbookView(runtime)
    live[0]!.primary = null
    expect(view?.sheets.get('sheet-1')?.selections[0]?.primary).not.toBeNull()
  })

  it('lands in the new unit, sheet by sheet', () => {
    const view: WorkbookView = {
      activeSheetId: 'sheet-1',
      sheets: new Map([
        [
          'sheet-2',
          {
            selections: [block(7, 3, 8, 4)],
            scroll: { sheetViewStartRow: 30, sheetViewStartColumn: 0, offsetX: 0, offsetY: 4 },
            anchor: { row: 30, column: 0 },
          },
        ],
        [
          'narrower',
          {
            selections: [cell(1, 1)],
            scroll: { sheetViewStartRow: 3, sheetViewStartColumn: 40, offsetX: 0, offsetY: 0 },
            anchor: { row: 3, column: 40 },
          },
        ],
        ['gone', { selections: [cell(1, 1)], scroll: null, anchor: { row: 1, column: 1 } }],
        ['shrunk', { selections: [cell(4000, 1)], scroll: null, anchor: { row: 0, column: 0 } }],
      ]),
    }
    const { runtime, selections, scrolls } = fakeRuntime({
      unitId: 'file-new',
      activeSheetId: 'sheet-1',
      sheets: [],
    })
    installWorkbookView(runtime, 'file-new', view, (sheetId) =>
      sheetId === 'gone' ? null : { rows: 1000, columns: 26 },
    )
    expect(selections.get('sheet-2')).toEqual([block(7, 3, 8, 4)])
    expect(scrolls.get('sheet-2')).toMatchObject({ sheetViewStartRow: 30, offsetY: 4 })
    expect(selections.get('narrower')).toEqual([cell(1, 1)])
    expect(scrolls.has('narrower')).toBe(false)
    expect(selections.has('gone')).toBe(false)
    expect(selections.has('shrunk')).toBe(false)
  })

  it('still carries selections while the unit has no scroll state yet', () => {
    const view: WorkbookView = {
      activeSheetId: 'sheet-1',
      sheets: new Map([
        [
          'sheet-1',
          {
            selections: [cell(3, 3)],
            scroll: { sheetViewStartRow: 5, sheetViewStartColumn: 0, offsetX: 0, offsetY: 0 },
            anchor: { row: 5, column: 0 },
          },
        ],
      ]),
    }
    const { runtime, selections } = fakeRuntime({
      unitId: 'file-new',
      activeSheetId: 'sheet-1',
      sheets: [],
      noRender: true,
    })
    installWorkbookView(runtime, 'file-new', view, () => ({ rows: 1000, columns: 26 }))
    expect(selections.get('sheet-1')).toEqual([cell(3, 3)])
  })
})

describe('loadWorkbookSkeleton with a carried view', () => {
  const sheetMeta = (id: string, hidden = false) => ({
    id,
    name: id,
    rowCount: 10,
    columnCount: 5,
    hidden,
    showGridLines: true,
    tabColor: null,
    defaultRowHeight: null,
    defaultColumnWidth: null,
    freeze: null,
    columnWidths: [],
  })

  function reopen(view: WorkbookView | null, hiddenSecond = false) {
    const activated: string[] = []
    const { runtime, selections } = fakeRuntime({
      unitId: 'file-old',
      activeSheetId: 'sheet-1',
      sheets: [],
    })
    const api = (runtime as unknown as { univerAPI: Record<string, unknown> }).univerAPI
    api.getActiveWorkbook = () => null
    api.createWorkbook = () => ({
      getSheetBySheetId: (id: string) => ({
        id,
        getMaxRows: () => 1000,
        getMaxColumns: () => 26,
      }),
      setActiveSheet: (sheet: { id: string }) => activated.push(sheet.id),
    })
    const file = {
      sha256: 'new',
      name: 'Book.xlsx',
      visuals: [],
      activeTab: 2,
      sheets: [sheetMeta('sheet-1'), sheetMeta('sheet-2', hiddenSecond), sheetMeta('sheet-3')],
    }
    loadWorkbookSkeleton(runtime, file as never, view)
    return { activated, selections }
  }

  const carried: WorkbookView = {
    activeSheetId: 'sheet-2',
    sheets: new Map([
      ['sheet-1', { selections: [cell(4, 4)], scroll: null, anchor: { row: 4, column: 4 } }],
    ]),
  }

  it('opens on the file’s active tab without one', () => {
    expect(reopen(null).activated).toEqual(['sheet-3'])
  })

  it('stays on the sheet the reader was on, with the other sheets’ cells', () => {
    const { activated, selections } = reopen(carried)
    expect(activated).toEqual(['sheet-2'])
    expect(selections.get('sheet-1')).toEqual([cell(4, 4)])
  })

  it('falls back to the file’s tab when that sheet is hidden now', () => {
    expect(reopen(carried, true).activated).toEqual(['sheet-3'])
  })
})
