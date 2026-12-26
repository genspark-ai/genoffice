import {
  BorderStyleTypes,
  type IBorderData,
  type ICellData,
  type IRange,
  type IStyleData,
  type Nullable,
} from '@univerjs/core'

import { normalizeHexColor, type SelectionFormat, toSelectionFormat } from './selection-format'
import { CELL_HIDDEN_KEY, CELL_LOCKED_KEY } from './sheet-protection'

/// The format all cells of a selection share, for the Format Cells dialog. A
/// field the cells disagree on is undefined.
export type FormatSummary = {
  readonly [K in keyof Omit<SelectionFormat, 'link'>]?: SelectionFormat[K] | undefined
} & {
  readonly locked?: boolean | undefined
  readonly hidden?: boolean | undefined
  readonly borders?: BorderSummary | undefined
}

export interface BorderLineEcho {
  /// OOXML ST_BorderStyle name
  readonly style: string
  readonly color: string
}
export type BorderEdgeName = 'top' | 'bottom' | 'left' | 'right' | 'middle' | 'center'
/// The line on each edge of the range; null = no line, absent = not the same all along.
export type BorderSummary = Partial<Record<BorderEdgeName, BorderLineEcho | null>>

/// What a cell without a format of its own has: the workbook's Normal style.
export interface FormatDefaults {
  readonly fontFamily: string
  readonly fontSize: number
  readonly locked: boolean
  readonly hidden: boolean
}

type Custom = Record<string, unknown> | null | undefined
type RawStyle = string | Nullable<IStyleData>

/// The parts of Univer's Worksheet the summary reads.
export interface FormatSource {
  getCellRaw(row: number, column: number): Nullable<ICellData>
  getComposedCellStyleByCellData(
    row: number,
    column: number,
    cell: Nullable<ICellData>,
    rowPriority?: boolean,
  ): IStyleData
  getRowStyle(row: number, keepRaw: true): RawStyle
  getColumnStyle(column: number, keepRaw: true): RawStyle
  getMergeData(): readonly IRange[]
  getCellMatrix(): { getDataRange(): IRange }
  getRowManager(): { getRow(row: number): Nullable<{ custom?: unknown }> }
  getColumnManager(): { getColumn(column: number): Nullable<{ custom?: unknown }> }
}

/// Reading the edges walks every cell once more; past this size the dialog opens without them.
const MAX_BORDER_CELLS = 10_000

const BORDER_STYLE_NAMES: Partial<Record<BorderStyleTypes, string>> = {
  [BorderStyleTypes.THIN]: 'thin',
  [BorderStyleTypes.MEDIUM]: 'medium',
  [BorderStyleTypes.THICK]: 'thick',
  [BorderStyleTypes.DOUBLE]: 'double',
  [BorderStyleTypes.HAIR]: 'hair',
  [BorderStyleTypes.DASHED]: 'dashed',
  [BorderStyleTypes.DOTTED]: 'dotted',
  [BorderStyleTypes.DASH_DOT]: 'dashDot',
  [BorderStyleTypes.DASH_DOT_DOT]: 'dashDotDot',
  [BorderStyleTypes.MEDIUM_DASHED]: 'mediumDashed',
  [BorderStyleTypes.MEDIUM_DASH_DOT]: 'mediumDashDot',
  [BorderStyleTypes.MEDIUM_DASH_DOT_DOT]: 'mediumDashDotDot',
  [BorderStyleTypes.SLANT_DASH_DOT]: 'slantDashDot',
}

const contains = (range: IRange, row: number, column: number): boolean =>
  row >= range.startRow &&
  row <= range.endRow &&
  column >= range.startColumn &&
  column <= range.endColumn

const intersects = (a: IRange, b: IRange): boolean =>
  a.startRow <= b.endRow &&
  b.startRow <= a.endRow &&
  a.startColumn <= b.endColumn &&
  b.startColumn <= a.endColumn

const flagOf = (custom: Custom, key: string): boolean | undefined => {
  const flag = custom?.[key]
  return typeof flag === 'boolean' ? flag : undefined
}

/// `complete`: the sheet's cells are all in the model. While a file still
/// streams in, only the cells that are there count.
export function summarizeFormat(
  sheet: FormatSource,
  range: IRange,
  defaults: FormatDefaults,
  complete = true,
): FormatSummary | null {
  const merges = sheet.getMergeData().filter((merge) => intersects(merge, range))
  const covered = (row: number, column: number): boolean =>
    merges.some(
      (merge) =>
        contains(merge, row, column) &&
        (row !== merge.startRow || column !== merge.startColumn) &&
        contains(range, merge.startRow, merge.startColumn),
    )

  const ids = new Map<unknown, number>()
  const idOf = (style: RawStyle | undefined): number => {
    if (style == null) return 0
    let id = ids.get(style)
    if (id === undefined) ids.set(style, (id = ids.size + 1))
    return id
  }
  const flagId = (custom: Custom): number => {
    const locked = flagOf(custom, CELL_LOCKED_KEY)
    const hidden = flagOf(custom, CELL_HIDDEN_KEY)
    return (locked === undefined ? 0 : locked ? 1 : 2) + (hidden === undefined ? 0 : hidden ? 3 : 6)
  }
  const lineIds = new Map<string, number>()
  const lineId = (style: RawStyle | undefined, custom: Custom): number => {
    const key = `${idOf(style)}:${flagId(custom)}`
    let id = lineIds.get(key)
    if (id === undefined) lineIds.set(key, (id = lineIds.size))
    return id
  }
  const customOf = (data: Nullable<{ custom?: unknown }>): Custom => data?.custom as Custom

  const columns = new Map<number, { id: number; custom: Custom }>()
  const columnOf = (column: number): { id: number; custom: Custom } => {
    let entry = columns.get(column)
    if (!entry) {
      const custom = customOf(sheet.getColumnManager().getColumn(column))
      entry = { id: lineId(sheet.getColumnStyle(column, true), custom), custom }
      columns.set(column, entry)
    }
    return entry
  }

  let summary: Record<string, unknown> | null = null
  let open: string[] = []
  // a style that was already taken in is not composed again
  const seen = new Set<string>()

  const visit = (row: number, column: number, rowId: number, rowCustom: Custom): void => {
    const cell = sheet.getCellRaw(row, column)
    const cellCustom = customOf(cell)
    const line = columnOf(column)
    const key = `${rowId}|${line.id}|${idOf(cell?.s)}|${flagId(cellCustom)}`
    if (seen.has(key)) return
    if (merges.length > 0 && covered(row, column)) return
    seen.add(key)
    const style = sheet.getComposedCellStyleByCellData(row, column, cell, true)
    const { link: _link, ...format } = toSelectionFormat(style, style.n?.pattern ?? '')
    const flag = (name: string): boolean | undefined =>
      flagOf(cellCustom, name) ?? flagOf(rowCustom, name) ?? flagOf(line.custom, name)
    const next: Record<string, unknown> = {
      ...format,
      fontFamily: format.fontFamily ?? defaults.fontFamily,
      fontSize: format.fontSize ?? defaults.fontSize,
      locked: flag(CELL_LOCKED_KEY) ?? defaults.locked,
      hidden: flag(CELL_HIDDEN_KEY) ?? defaults.hidden,
    }
    if (!summary) {
      summary = next
      open = Object.keys(next)
      return
    }
    const known = summary
    open = open.filter((name) => {
      if (known[name] === next[name]) return true
      known[name] = undefined
      return false
    })
  }

  const data = sheet.getCellMatrix().getDataRange()
  const lastRow = Math.min(range.endRow, data.endRow)
  const lastColumn = Math.min(range.endColumn, data.endColumn)
  const visitRow = (row: number, from: number, to: number): void => {
    const custom = customOf(sheet.getRowManager().getRow(row))
    const id = lineId(sheet.getRowStyle(row, true), custom)
    for (let column = from; column <= to && (open.length > 0 || !summary); column += 1) {
      visit(row, column, id, custom)
    }
  }
  for (let row = range.startRow; row <= lastRow && (open.length > 0 || !summary); row += 1) {
    visitRow(row, range.startColumn, lastColumn)
    // the cells right of the data differ from one another by their column only
    if (complete && row === range.startRow)
      visitRow(row, Math.max(range.startColumn, lastColumn + 1), range.endColumn)
    else if (complete && lastColumn < range.endColumn) {
      const next = Math.max(range.startColumn, lastColumn + 1)
      visitRow(row, next, next)
    }
  }
  // one row stands for all the empty ones below the data
  if (complete && lastRow < range.endRow) {
    visitRow(Math.max(range.startRow, lastRow + 1), range.startColumn, range.endColumn)
  }
  if (!summary) return null
  return { ...(summary as FormatSummary), borders: summarizeBorders(sheet, range, merges) }
}

function summarizeBorders(
  sheet: FormatSource,
  range: IRange,
  merges: readonly IRange[],
): BorderSummary | undefined {
  const rows = range.endRow - range.startRow + 1
  const columns = range.endColumn - range.startColumn + 1
  if (rows * columns > MAX_BORDER_CELLS) return undefined
  const bordersOf = (row: number, column: number): Nullable<IBorderData> =>
    sheet.getComposedCellStyleByCellData(row, column, sheet.getCellRaw(row, column), true).bd
  const lineOf = (line: IBorderData[keyof IBorderData]): BorderLineEcho | null =>
    line && line.s !== BorderStyleTypes.NONE
      ? {
          style: BORDER_STYLE_NAMES[line.s] ?? 'thin',
          color: (normalizeHexColor(line.cl?.rgb ?? null) ?? '#000000').toLowerCase(),
        }
      : null
  const edges: BorderSummary = {}
  const mixed = new Set<BorderEdgeName>()
  const add = (edge: BorderEdgeName, line: BorderLineEcho | null): void => {
    if (mixed.has(edge)) return
    const known = edges[edge]
    if (known === undefined) edges[edge] = line
    else if (known?.style !== line?.style || known?.color !== line?.color) {
      mixed.add(edge)
      delete edges[edge]
    }
  }
  const joined = (row: number, column: number, nextRow: number, nextColumn: number): boolean =>
    merges.some((merge) => contains(merge, row, column) && contains(merge, nextRow, nextColumn))
  for (let row = range.startRow; row <= range.endRow; row += 1) {
    for (let column = range.startColumn; column <= range.endColumn; column += 1) {
      const own = bordersOf(row, column)
      if (row === range.startRow) add('top', lineOf(own?.t))
      if (column === range.startColumn) add('left', lineOf(own?.l))
      // a line between two cells may be stored on either of them
      if (row === range.endRow) add('bottom', lineOf(own?.b))
      else if (!joined(row, column, row + 1, column))
        add('middle', lineOf(own?.b) ?? lineOf(bordersOf(row + 1, column)?.t))
      if (column === range.endColumn) add('right', lineOf(own?.r))
      else if (!joined(row, column, row, column + 1))
        add('center', lineOf(own?.r) ?? lineOf(bordersOf(row, column + 1)?.l))
    }
  }
  return edges
}

/// The preset whose lines the range has now; '' when none matches.
export function borderPresetOf(borders: BorderSummary | undefined): string {
  if (!borders) return ''
  const outer = [borders.top, borders.bottom, borders.left, borders.right]
  if (outer.some((line) => line === undefined)) return ''
  const inner = (['middle', 'center'] as const).filter((edge) => edge in borders)
  const same = (line: BorderLineEcho | null | undefined): boolean =>
    line?.style === outer[0]?.style && line?.color === outer[0]?.color
  if (!outer.every(same)) return ''
  if (outer[0] === null) return inner.every((edge) => borders[edge] === null) ? 'none' : ''
  if (inner.every((edge) => borders[edge] === null)) return 'outer'
  return inner.every((edge) => same(borders[edge])) ? 'all' : ''
}

/// The size every row or column of a span shares; null when they differ.
export function commonSize(
  first: number,
  last: number,
  sizeOf: (at: number) => number,
): number | null {
  const size = sizeOf(first)
  for (let at = first + 1; at <= last; at += 1) if (sizeOf(at) !== size) return null
  return size
}
