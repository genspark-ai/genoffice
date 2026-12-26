import {
  BooleanNumber,
  BorderStyleTypes,
  type ICellData,
  type IRange,
  type IStyleData,
} from '@univerjs/core'
import { describe, expect, it } from 'vitest'

import {
  borderPresetOf,
  commonSize,
  type FormatSource,
  summarizeFormat,
} from '../src/renderer/format-summary'

const DEFAULTS = { fontFamily: 'Calibri', fontSize: 11, locked: true, hidden: false }

const range = (
  startRow: number,
  startColumn: number,
  endRow: number,
  endColumn: number,
): IRange => ({
  startRow,
  startColumn,
  endRow,
  endColumn,
})

/// Cells by "row:column"; `composed` counts the styles that were put together.
function sheetOf(
  cells: Record<string, ICellData>,
  extra: { columns?: Record<number, IStyleData>; merges?: IRange[]; data?: IRange } = {},
): FormatSource & { composed: number } {
  const keys = Object.keys(cells).map((key) => key.split(':').map(Number) as [number, number])
  const data =
    extra.data ??
    range(0, 0, Math.max(-1, ...keys.map(([row]) => row)), Math.max(-1, ...keys.map(([, c]) => c)))
  const source = {
    composed: 0,
    getCellRaw: (row: number, column: number) => cells[`${row}:${column}`],
    getComposedCellStyleByCellData: (
      _row: number,
      column: number,
      cell: ICellData | null | undefined,
    ) => {
      source.composed += 1
      return { ...extra.columns?.[column], ...(cell?.s as IStyleData | undefined) }
    },
    getRowStyle: () => null,
    getColumnStyle: (column: number) => extra.columns?.[column] ?? null,
    getMergeData: () => extra.merges ?? [],
    getCellMatrix: () => ({ getDataRange: () => data }),
    getRowManager: () => ({ getRow: () => null }),
    getColumnManager: () => ({ getColumn: () => null }),
  }
  return source
}

describe('summarizeFormat', () => {
  it('gives a cell without a format the workbook default', () => {
    expect(summarizeFormat(sheetOf({}), range(3, 3, 3, 3), DEFAULTS)).toMatchObject({
      fontFamily: 'Calibri',
      fontSize: 11,
      bold: false,
      numberFormat: 'General',
      horizontalAlignment: null,
      verticalAlignment: null,
      fillColor: null,
      locked: true,
      hidden: false,
    })
  })

  it('shows what every cell has and leaves out what differs', () => {
    const bold = { bl: BooleanNumber.TRUE, fs: 14 }
    const summary = summarizeFormat(
      sheetOf({ '0:0': { s: bold }, '1:0': { s: { ...bold, it: BooleanNumber.TRUE } } }),
      range(0, 0, 1, 0),
      DEFAULTS,
    )
    expect(summary).toMatchObject({ bold: true, fontSize: 14, fontFamily: 'Calibri' })
    expect(summary?.italic).toBeUndefined()
  })

  it('counts an empty cell of the range as a cell with the default', () => {
    const cells = { '0:0': { s: { bl: BooleanNumber.TRUE } } }
    expect(summarizeFormat(sheetOf(cells), range(0, 0, 9, 0), DEFAULTS)?.bold).toBeUndefined()
    expect(summarizeFormat(sheetOf(cells), range(0, 0, 0, 9), DEFAULTS)?.bold).toBeUndefined()
    // cells that have not streamed in yet say nothing
    expect(summarizeFormat(sheetOf(cells), range(0, 0, 9, 0), DEFAULTS, false)?.bold).toBe(true)
  })

  it('takes a column style for the empty cells under it', () => {
    const summary = summarizeFormat(
      sheetOf({}, { columns: { 2: { n: { pattern: '0%' } } } }),
      range(0, 2, 1_048_575, 2),
      DEFAULTS,
    )
    expect(summary?.numberFormat).toBe('0%')
  })

  it('stays cheap over a large selection', () => {
    const style = { fs: 12 }
    const cells: Record<string, ICellData> = {}
    for (let row = 0; row < 2_000; row += 1) cells[`${row}:0`] = { s: style }
    const sheet = sheetOf(cells)
    expect(summarizeFormat(sheet, range(0, 0, 1_048_575, 0), DEFAULTS)?.fontSize).toBeUndefined()
    expect(sheet.composed).toBe(2)
  })

  it('reads the protection flags and skips the cells a merge covers', () => {
    const sheet = sheetOf(
      { '0:0': { custom: { xlsxLocked: false } }, '0:1': { s: { bl: BooleanNumber.TRUE } } },
      { merges: [range(0, 0, 0, 1)] },
    )
    expect(summarizeFormat(sheet, range(0, 0, 0, 1), DEFAULTS)).toMatchObject({
      locked: false,
      bold: false,
    })
  })

  it('reads the edges from either side of a line', () => {
    const line = { s: BorderStyleTypes.MEDIUM, cl: { rgb: '#FF0000' } }
    const sheet = sheetOf({
      '0:0': { s: { bd: { t: line, l: line, r: line } } },
      '1:0': { s: { bd: { t: line, l: line, r: line, b: line } } },
    })
    const borders = summarizeFormat(sheet, range(0, 0, 1, 0), DEFAULTS)?.borders
    expect(borders?.middle).toEqual({ style: 'medium', color: '#ff0000' })
    expect(borderPresetOf(borders)).toBe('all')
    expect(borderPresetOf(summarizeFormat(sheetOf({}), range(0, 0, 1, 1), DEFAULTS)?.borders)).toBe(
      'none',
    )
  })
})

describe('commonSize', () => {
  it('is the shared size, or null when the lines differ', () => {
    expect(commonSize(2, 5, () => 20)).toBe(20)
    expect(commonSize(0, 2, (at) => at)).toBeNull()
  })
})
