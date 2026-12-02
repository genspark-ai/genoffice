/**
 * The cells selected inside a selected table: an anchor cell and a focus cell
 * spanning a rectangle, as a spreadsheet selection. Rows and columns are the
 * render model's (col is the tc index); a merged cell counts as its anchor.
 */
import type { TableCellRender } from '@genoffice/pptx-render'

export interface CellRef {
  row: number
  col: number
}

export interface TableRange {
  sourceId: string
  anchor: CellRef
  focus: CellRef
}

export interface RangeBounds {
  row1: number
  col1: number
  row2: number
  col2: number
}

type Cell = Pick<TableCellRender, 'row' | 'col' | 'gridSpan' | 'rowSpan'>

const lastRow = (c: Cell) => c.row + (c.rowSpan ?? 1) - 1
const lastCol = (c: Cell) => c.col + (c.gridSpan ?? 1) - 1

/** The cell drawn at a grid position: itself, or the merge that covers it. */
export function cellAt<C extends Cell>(cells: readonly C[], ref: CellRef): C | undefined {
  return cells.find(
    (c) => ref.row >= c.row && ref.row <= lastRow(c) && ref.col >= c.col && ref.col <= lastCol(c),
  )
}

/** The rectangle of a range, grown until no merge crosses its edge. */
export function rangeBounds(cells: readonly Cell[], range: Pick<TableRange, 'anchor' | 'focus'>) {
  const b: RangeBounds = {
    row1: Math.min(range.anchor.row, range.focus.row),
    col1: Math.min(range.anchor.col, range.focus.col),
    row2: Math.max(range.anchor.row, range.focus.row),
    col2: Math.max(range.anchor.col, range.focus.col),
  }
  for (let grown = true; grown;) {
    grown = false
    for (const c of cells) {
      const touches =
        c.row <= b.row2 && lastRow(c) >= b.row1 && c.col <= b.col2 && lastCol(c) >= b.col1
      if (!touches) continue
      if (c.row < b.row1 || lastRow(c) > b.row2 || c.col < b.col1 || lastCol(c) > b.col2) {
        b.row1 = Math.min(b.row1, c.row)
        b.col1 = Math.min(b.col1, c.col)
        b.row2 = Math.max(b.row2, lastRow(c))
        b.col2 = Math.max(b.col2, lastCol(c))
        grown = true
      }
    }
  }
  return b
}

/** The drawn cells inside a range, in reading order. */
export function cellsInRange<C extends Cell>(
  cells: readonly C[],
  range: Pick<TableRange, 'anchor' | 'focus'>,
): C[] {
  const b = rangeBounds(cells, range)
  return cells
    .filter((c) => c.row >= b.row1 && c.row <= b.row2 && c.col >= b.col1 && c.col <= b.col2)
    .sort((x, y) => x.row - y.row || x.col - y.col)
}

export function tableExtent(cells: readonly Cell[]): { rows: number; cols: number } {
  return {
    rows: Math.max(0, ...cells.map((c) => lastRow(c) + 1)),
    cols: Math.max(0, ...cells.map((c) => lastCol(c) + 1)),
  }
}

export function wholeTable(sourceId: string, cells: readonly Cell[]): TableRange {
  const { rows, cols } = tableExtent(cells)
  return { sourceId, anchor: { row: 0, col: 0 }, focus: { row: rows - 1, col: cols - 1 } }
}

/** The whole rows (or columns) a range crosses. */
export function expandRange(
  cells: readonly Cell[],
  range: TableRange,
  axis: 'rows' | 'cols',
): TableRange {
  const b = rangeBounds(cells, range)
  const { rows, cols } = tableExtent(cells)
  return axis === 'rows'
    ? {
        sourceId: range.sourceId,
        anchor: { row: b.row1, col: 0 },
        focus: { row: b.row2, col: cols - 1 },
      }
    : {
        sourceId: range.sourceId,
        anchor: { row: 0, col: b.col1 },
        focus: { row: rows - 1, col: b.col2 },
      }
}

export type RangeStep = 'left' | 'right' | 'up' | 'down'

/**
 * An arrow key: the active cell moves one cell over, past the far edge of a
 * merge; with `extend` the anchor stays and only the focus moves.
 */
export function stepRange(
  cells: readonly Cell[],
  range: TableRange,
  step: RangeStep,
  extend: boolean,
): TableRange {
  const { rows, cols } = tableExtent(cells)
  const from = cellAt(cells, range.focus) ?? { ...range.focus }
  const next = { ...range.focus }
  if (step === 'left') next.col = from.col - 1
  else if (step === 'right') next.col = lastCol(from) + 1
  else if (step === 'up') next.row = from.row - 1
  else next.row = lastRow(from) + 1
  if (next.row < 0 || next.col < 0 || next.row >= rows || next.col >= cols) return range
  const target = cellAt(cells, next)
  const focus = target ? { row: target.row, col: target.col } : next
  return { sourceId: range.sourceId, anchor: extend ? range.anchor : focus, focus }
}

/** Tab / Shift+Tab: the next or previous cell in reading order; stays put at either end. */
export function tabRange(cells: readonly Cell[], range: TableRange, dir: 1 | -1): TableRange {
  const ordered = [...cells].sort((a, b) => a.row - b.row || a.col - b.col)
  const here = cellAt(ordered, range.focus)
  const next = ordered[(here ? ordered.indexOf(here) : -1) + dir]
  if (!next) return range
  const ref = { row: next.row, col: next.col }
  return { sourceId: range.sourceId, anchor: ref, focus: ref }
}

/** Whether Merge Cells applies: more than one drawn cell in the range. */
export function canMergeRange(cells: readonly Cell[], range: TableRange): boolean {
  return cellsInRange(cells, range).length > 1
}
