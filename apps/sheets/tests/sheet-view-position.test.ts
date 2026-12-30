import { describe, expect, it } from 'vitest'
import { RANGE_TYPE } from '@univerjs/core'
import type { ISelectionWithStyle } from '@univerjs/sheets'

import type { WorkbookFile } from '../src/shared/desktop-api'
import type { SheetView, WorkbookView } from '../src/renderer/save-view-carry'
import {
  sheetViewFromFile,
  viewPositionExtent,
  viewPositionOf,
  viewPositionStates,
  withViewPositions,
  workbookViewFromFile,
} from '../src/renderer/sheet-view-position'

type SheetMeta = WorkbookFile['sheets'][number]

function meta(fields: Partial<SheetMeta> & { id: string }): SheetMeta {
  return { name: fields.id, freeze: null, hidden: false, ...fields } as SheetMeta
}

function book(sheets: SheetMeta[], activeTab = 0): WorkbookFile {
  return { sheets, activeTab } as WorkbookFile
}

function selected(
  startRow: number,
  startColumn: number,
  endRow = startRow,
  endColumn = startColumn,
  primary = true,
): ISelectionWithStyle {
  return {
    range: { startRow, startColumn, endRow, endColumn },
    primary: primary
      ? {
          startRow,
          startColumn,
          endRow: startRow,
          endColumn: startColumn,
          actualRow: startRow,
          actualColumn: startColumn,
          isMerged: false,
          isMergedMainCell: false,
        }
      : null,
    style: null,
  }
}

function live(selections: ISelectionWithStyle[], row = 0, column = 0, frozen = 0): SheetView {
  return {
    selections,
    scroll: { sheetViewStartRow: row, sheetViewStartColumn: column, offsetX: 0, offsetY: 0 },
    anchor: { row: row + frozen, column },
  }
}

describe('sheetViewFromFile', () => {
  it('turns the top-left cell and the selection into the scroll and selections of the grid', () => {
    const view = sheetViewFromFile(
      meta({ id: 's', viewPosition: { topLeftCell: 'C41', activeCell: 'F46', sqref: 'F46:G48' } }),
    )
    expect(view?.scroll).toEqual({
      sheetViewStartRow: 40,
      sheetViewStartColumn: 2,
      offsetX: 0,
      offsetY: 0,
    })
    expect(view?.anchor).toEqual({ row: 40, column: 2 })
    expect(view?.selections).toHaveLength(1)
    expect(view?.selections[0]?.range).toMatchObject({
      startRow: 45,
      startColumn: 5,
      endRow: 47,
      endColumn: 6,
      rangeType: RANGE_TYPE.NORMAL,
    })
    expect(view?.selections[0]?.primary).toMatchObject({ actualRow: 45, actualColumn: 5 })
  })

  it('counts the scroll of a frozen sheet from its frozen rows and columns', () => {
    const view = sheetViewFromFile(
      meta({
        id: 's',
        freeze: { frozenRows: 2, frozenColumns: 1 },
        viewPosition: { topLeftCell: 'D30', activeCell: 'E35' },
      }),
    )
    expect(view?.scroll).toMatchObject({ sheetViewStartRow: 27, sheetViewStartColumn: 2 })
    expect(view?.anchor).toEqual({ row: 29, column: 3 })
  })

  it('keeps every selected range and puts the active cell on the last one', () => {
    const view = sheetViewFromFile(
      meta({ id: 's', viewPosition: { activeCell: 'B2', sqref: 'B2:C3 E5 A1:A1048576' } }),
    )
    expect(view?.selections.map((selection) => selection.range.startColumn)).toEqual([4, 0, 1])
    expect(view?.selections.map((selection) => selection.primary?.actualRow)).toEqual([
      undefined,
      undefined,
      1,
    ])
    expect(view?.selections[1]?.range.rangeType).toBe(RANGE_TYPE.COLUMN)
    expect(view?.scroll).toMatchObject({ sheetViewStartRow: 0, sheetViewStartColumn: 0 })
  })

  it('falls back to the active cell when the ranges are unreadable or do not hold it', () => {
    for (const sqref of ['nonsense', 'D4:E5', 'A1:XFE9']) {
      const view = sheetViewFromFile(meta({ id: 's', viewPosition: { activeCell: 'B2', sqref } }))
      expect(view?.selections).toHaveLength(1)
      expect(view?.selections[0]?.range).toMatchObject({ startRow: 1, endRow: 1, startColumn: 1 })
    }
  })

  it('opens a mirrored sheet at its own origin but with its selection', () => {
    const view = sheetViewFromFile(
      meta({ id: 's', rightToLeft: true, viewPosition: { topLeftCell: 'C41', activeCell: 'F46' } }),
    )
    expect(view?.scroll).toBeNull()
    expect(view?.anchor).toEqual({ row: 0, column: 0 })
    expect(view?.selections[0]?.primary).toMatchObject({ actualRow: 45, actualColumn: 5 })
  })

  it('says nothing for a sheet the file says nothing about', () => {
    expect(sheetViewFromFile(meta({ id: 's' }))).toBeNull()
  })
})

describe('workbookViewFromFile', () => {
  it('opens on the active tab, or on the first visible sheet when that one is hidden', () => {
    const sheets = [
      meta({ id: 'a', viewPosition: { activeCell: 'B2' } }),
      meta({ id: 'b', hidden: true }),
      meta({ id: 'c' }),
    ]
    expect(workbookViewFromFile(book(sheets, 2))?.activeSheetId).toBe('c')
    expect(workbookViewFromFile(book(sheets, 1))?.activeSheetId).toBe('a')
    expect([...(workbookViewFromFile(book(sheets, 2))?.sheets.keys() ?? [])]).toEqual(['a'])
  })

  it('is null when no sheet kept its place', () => {
    expect(workbookViewFromFile(book([meta({ id: 'a' })]))).toBeNull()
  })
})

describe('viewPositionExtent', () => {
  it('covers the active cell and a viewport from the top-left cell', () => {
    expect(
      viewPositionExtent(
        meta({ id: 's', viewPosition: { topLeftCell: 'B1500', activeCell: 'AZ5000' } }),
      ),
    ).toEqual({ rows: 5000, columns: 52 })
    expect(viewPositionExtent(meta({ id: 's', viewPosition: { topLeftCell: 'B1500' } }))).toEqual({
      rows: 1599,
      columns: 31,
    })
    expect(viewPositionExtent(meta({ id: 's' }))).toEqual({ rows: 0, columns: 0 })
  })

  it('covers the active cell of a whole column', () => {
    expect(
      viewPositionExtent(
        meta({ id: 's', viewPosition: { activeCell: 'AX500', sqref: 'AX1:AY1048576' } }),
      ),
    ).toEqual({ rows: 500, columns: 51 })
  })

  it('covers every selected range, a whole row or column by its start alone', () => {
    expect(
      viewPositionExtent(
        meta({ id: 's', viewPosition: { activeCell: 'B2', sqref: 'B2:C4000 AX9000:AY9001' } }),
      ),
    ).toEqual({ rows: 9001, columns: 51 })
    expect(
      viewPositionExtent(
        meta({ id: 's', viewPosition: { activeCell: 'AX1', sqref: 'AX1:AY1048576' } }),
      ),
    ).toEqual({ rows: 100, columns: 51 })
  })
})

describe('viewPositionOf', () => {
  it('names the corner, the active cell and the selected ranges', () => {
    expect(
      viewPositionOf(live([selected(3, 3, 4, 4, false), selected(45, 5, 47, 6)], 40, 2), false),
    ).toEqual({ topLeftCell: 'C41', selection: { activeCell: 'F46', sqref: 'D4:E5 F46:G48' } })
  })

  it('leaves out what it cannot tell', () => {
    expect(
      viewPositionOf({ selections: [], scroll: null, anchor: { row: 0, column: 0 } }, false),
    ).toEqual({})
    expect(viewPositionOf(live([selected(1, 1)], 40, 2), true)).toEqual({
      selection: { activeCell: 'B2', sqref: 'B2' },
    })
    const open = selected(1, 1)
    open.range.endRow = Number.NaN
    expect(viewPositionOf(live([open]), false)).toEqual({ topLeftCell: 'A1' })
  })

  it('writes the active cell alone when the ranges would not fit', () => {
    const many = Array.from({ length: 800 }, (_, index) =>
      selected(index * 2, 9, index * 2, 9, false),
    )
    many.push(selected(0, 0))
    expect(viewPositionOf(live(many), false).selection).toEqual({ activeCell: 'A1', sqref: 'A1' })
  })
})

describe('viewPositionStates', () => {
  const file = book(
    [
      meta({ id: 'a', viewPosition: { topLeftCell: 'C41', activeCell: 'F46', sqref: 'F46' } }),
      meta({ id: 'b' }),
      meta({ id: 'c', viewPosition: { tabSelected: true } }),
      meta({ id: 'd', freeze: { frozenRows: 2, frozenColumns: 0 } }),
    ],
    2,
  )
  const asOpened = (): WorkbookView => ({
    activeSheetId: 'c',
    sheets: new Map([
      ['a', live([selected(45, 5)], 40, 2)],
      ['b', { selections: [], scroll: null, anchor: { row: 0, column: 0 } }],
      ['c', live([selected(0, 0)])],
      ['d', live([selected(0, 0)], 0, 0, 2)],
    ]),
  })

  it('sends nothing for a workbook left as it was opened', () => {
    expect(viewPositionStates(file, asOpened())).toEqual([])
    expect(viewPositionStates(file, null)).toEqual([])
  })

  it('names the open tab again once tabs were added, removed or moved', () => {
    expect(viewPositionStates(file, asOpened(), new Set(), true)).toEqual([
      { sheetId: 'c', tabSelected: true },
    ])
  })

  it('sends only the sheets that moved, and the tab both ways when another sheet is open', () => {
    const view = asOpened()
    view.activeSheetId = 'b'
    view.sheets.set('b', live([selected(7, 1, 8, 2)], 5))
    view.sheets.set('d', live([selected(0, 0)], 30, 0, 2))
    expect(viewPositionStates(file, view)).toEqual([
      {
        sheetId: 'b',
        topLeftCell: 'A6',
        selection: { activeCell: 'B8', sqref: 'B8:C9' },
        tabSelected: true,
      },
      { sheetId: 'c', tabSelected: false },
      { sheetId: 'd', topLeftCell: 'A33', selection: { activeCell: 'A1', sqref: 'A1' } },
    ])
  })

  it('writes a reshaped sheet in full, a hidden sheet never as the open tab, a huge one not at all', () => {
    expect(viewPositionStates(file, asOpened(), new Set(['a']))).toEqual([
      { sheetId: 'a', topLeftCell: 'C41', selection: { activeCell: 'F46', sqref: 'F46' } },
    ])
    const hidden = book([meta({ id: 'h', hidden: true })])
    expect(
      viewPositionStates(hidden, {
        activeSheetId: 'h',
        sheets: new Map([['h', live([selected(0, 0)])]]),
      }),
    ).toEqual([])
    const huge = book([meta({ id: 'x', sourceXmlBytes: 2 ** 40 })])
    expect(
      viewPositionStates(huge, {
        activeSheetId: 'x',
        sheets: new Map([['x', live([selected(9, 9)], 50)]]),
      }),
    ).toEqual([])
  })

  it('takes a sheet the file does not have yet as never left anywhere', () => {
    expect(
      viewPositionStates(book([meta({ id: 'a' })]), {
        activeSheetId: 'new',
        sheets: new Map([['new', live([selected(0, 0)])]]),
      }),
    ).toEqual([{ sheetId: 'new', tabSelected: true }])
  })
})

describe('withViewPositions', () => {
  it('adds the position to a sheet that already has a state and appends the others', () => {
    expect(
      withViewPositions(
        [
          { sheetId: 'a', zoomScale: 80 },
          { sheetId: 'b', zoomScale: 90 },
        ],
        [
          { sheetId: 'b', topLeftCell: 'A6' },
          { sheetId: 'c', tabSelected: true },
        ],
      ),
    ).toEqual([
      { sheetId: 'a', zoomScale: 80 },
      { sheetId: 'b', zoomScale: 90, topLeftCell: 'A6' },
      { sheetId: 'c', tabSelected: true },
    ])
  })
})
