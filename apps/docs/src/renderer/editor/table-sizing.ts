import { Mark, type Node as PmNode } from '@tiptap/pm/model'
import type { Command, EditorState, Transaction } from '@tiptap/pm/state'
import { AttrStep } from '@tiptap/pm/transform'
import { TableMap, isInTable, selectedRect } from '@tiptap/pm/tables'
import { sameLayoutValue } from '../pagination-value'

export const MIN_TABLE_COLUMN_PX = 40

function finiteWidth(value: unknown, fallback: number): number {
  const width = Number(value)
  return Number.isFinite(width) && width > 0 ? width : fallback
}

/**
 * Fit a table grid into the section content box. Requested columns keep their
 * requested size where possible; unselected columns give up space first.
 */
export function fitColumnWidths(
  current: number[],
  requested: ReadonlyMap<number, number>,
  maxWidth: number,
  minimum = MIN_TABLE_COLUMN_PX,
): number[] {
  if (current.length === 0) return []
  const limit = Math.max(1, finiteWidth(maxWidth, 1))
  const floor = Math.min(Math.max(1, minimum), limit / current.length)
  const widths = current.map((width, index) =>
    Math.max(floor, finiteWidth(requested.get(index), finiteWidth(width, floor))),
  )

  let excess = widths.reduce((sum, width) => sum + width, 0) - limit
  const shrink = (indexes: number[]) => {
    if (excess <= 0.01 || indexes.length === 0) return
    const capacity = indexes.reduce((sum, index) => sum + Math.max(0, widths[index] - floor), 0)
    if (capacity <= 0.01) return
    const take = Math.min(excess, capacity)
    for (const index of indexes) {
      const available = Math.max(0, widths[index] - floor)
      widths[index] -= take * (available / capacity)
    }
    excess -= take
  }

  const untouched = widths.map((_, index) => index).filter((index) => !requested.has(index))
  const changed = widths.map((_, index) => index).filter((index) => requested.has(index))
  shrink(untouched)
  shrink(changed)

  // Floating point drift must never write an oversized OOXML grid.
  const total = widths.reduce((sum, width) => sum + width, 0)
  if (total > limit)
    widths[widths.length - 1] = Math.max(floor, widths[widths.length - 1] - (total - limit))
  const rounded = widths.map((width) => Math.max(1, Math.round(width * 100) / 100))
  const roundedTotal = rounded.reduce((sum, width) => sum + width, 0)
  if (roundedTotal > limit) {
    rounded[rounded.length - 1] = Math.max(
      1,
      Math.round((rounded[rounded.length - 1] - (roundedTotal - limit)) * 100) / 100,
    )
  }
  return rounded
}

interface GridTarget {
  table: PmNode
  tableStart: number
  map: TableMap
  /** requested column range [left, right); empty for whole-grid constraints */
  left: number
  right: number
}

function targetFromSelection(state: EditorState): GridTarget | null {
  if (!isInTable(state)) return null
  const rect = selectedRect(state)
  return {
    table: rect.table,
    tableStart: rect.tableStart,
    map: rect.map,
    left: rect.left,
    right: rect.right,
  }
}

/** Resize handles never set a selection; locate the table from the dragged cell's pos instead. */
function targetFromCellPos(state: EditorState, cellPos: number): GridTarget | null {
  if (cellPos < 0 || cellPos > state.doc.content.size) return null
  const $cell = state.doc.resolve(cellPos)
  if ($cell.parent.type.spec.tableRole !== 'row' || !$cell.nodeAfter) return null
  const table = $cell.node(-1)
  if (table.type.spec.tableRole !== 'table') return null
  return { table, tableStart: $cell.start(-1), map: TableMap.get(table), left: 0, right: 0 }
}

function tableGridWidths(
  state: { doc: PmNode },
  target: GridTarget,
  maxWidth: number,
): number[] | null {
  const { map, table, tableStart } = target
  const columns = map.width
  if (columns <= 0) return null
  const pct = (table.attrs.colWidthsPct as number[] | null) ?? []
  const fallback = maxWidth / columns
  const widths: number[] = []
  for (let col = 0; col < columns; col++) {
    const cellPos = map.map[col]
    const cell = state.doc.nodeAt(tableStart + cellPos)
    const cellRect = map.findCell(cellPos)
    const slot = col - cellRect.left
    const declared = (cell?.attrs.colwidth as number[] | null)?.[slot]
    widths.push(finiteWidth(declared, finiteWidth((pct[col] / 100) * maxWidth, fallback)))
  }
  return widths
}

function writeGridWidths(tr: Transaction, target: GridTarget, widths: number[]): Transaction {
  const { map, table, tableStart } = target
  const seen = new Set<number>()
  for (let row = 0; row < map.height; row++) {
    const rowStart = row * map.width
    for (let col = 0; col < map.width; col++) {
      const cellPos = map.map[rowStart + col]
      if (seen.has(cellPos)) continue
      seen.add(cellPos)
      // The first occurrence of a cell already gives the left edge of its
      // span. Read its run in this row without scanning all preceding cells.
      let right = col + 1
      while (right < map.width && map.map[rowStart + right] === cellPos) right++
      const pos = tableStart + cellPos
      const next = widths.slice(col, right)
      const current = table.nodeAt(cellPos)?.attrs.colwidth as number[] | null | undefined
      if (current?.length === next.length && next.every((width, i) => width === current[i]))
        continue
      tr.setNodeAttribute(pos, 'colwidth', next)
    }
  }
  const total = widths.reduce((sum, width) => sum + width, 0)
  // Word turns an AutoFit table into a fixed grid the moment a border is
  // dragged; leaving 'window' would keep rendering it at the full content width
  // Attribute steps keep the table's range and its mixed-section placement
  // decoration intact until the next pagination pass.
  const pos = tableStart - 1
  if (table.attrs.tblAutoFit !== 'fixed') tr.setNodeAttribute(pos, 'tblAutoFit', 'fixed')
  // Even an already-fixed table needs its absolute w:tblW updated with its grid.
  if (!table.attrs.tblAutoFitEdited) tr.setNodeAttribute(pos, 'tblAutoFitEdited', true)
  return tr
    .setNodeAttribute(pos, 'widthPx', total)
    .setNodeAttribute(pos, 'widthPct', null)
    .setNodeAttribute(
      pos,
      'colWidthsPct',
      widths.map((width) => (width / total) * 100),
    )
}

function resizeColumns(
  state: EditorState,
  dispatch: ((tr: Transaction) => void) | undefined,
  desiredPx: number | null,
  maxWidthPx: number,
  target: GridTarget | null,
): boolean {
  if (!target) return false
  const current = tableGridWidths(state, target, maxWidthPx)
  if (!current) return false
  const requested = new Map<number, number>()
  if (desiredPx !== null) {
    for (let col = target.left; col < target.right; col++) requested.set(col, desiredPx)
  }
  const widths = fitColumnWidths(current, requested, maxWidthPx)
  const changed = widths.some((width, index) => Math.abs(width - current[index]) > 0.01)
  if (!changed && desiredPx !== null) return true
  dispatch?.(writeGridWidths(state.tr, target, widths))
  return true
}

/** Ribbon command: resize selected columns and redistribute the remaining grid. */
export function setSelectedColumnWidth(desiredPx: number, maxWidthPx: number): Command {
  return (state, dispatch) =>
    resizeColumns(state, dispatch, desiredPx, maxWidthPx, targetFromSelection(state))
}

/** Drag-resize cleanup: proportionally clamp an overflowing grid to the content box. */
export function constrainSelectedTableWidth(maxWidthPx: number): Command {
  return (state, dispatch) =>
    resizeColumns(state, dispatch, null, maxWidthPx, targetFromSelection(state))
}

/** Same clamp keyed off the drag handle's cell pos, for drags that start without a selection. */
export function constrainTableWidthAtCell(cellPos: number, maxWidthPx: number): Command {
  return (state, dispatch) =>
    resizeColumns(state, dispatch, null, maxWidthPx, targetFromCellPos(state, cellPos))
}

/** Distribute Columns Evenly: the selected columns (or all) share their total width equally */
export function distributeSelectedColumns(maxWidthPx: number): Command {
  return (state, dispatch) => {
    const target = targetFromSelection(state)
    if (!target) return false
    const current = tableGridWidths(state, target, maxWidthPx)
    if (!current) return false
    const multi = target.right - target.left > 1
    const from = multi ? target.left : 0
    const to = multi ? target.right : current.length
    const avg = current.slice(from, to).reduce((sum, w) => sum + w, 0) / Math.max(1, to - from)
    const requested = new Map<number, number>()
    for (let col = from; col < to; col++) requested.set(col, avg)
    dispatch?.(writeGridWidths(state.tr, target, fitColumnWidths(current, requested, maxWidthPx)))
    return true
  }
}

/** Column grid of the table around a resize handle's cell, as the drag starts from it. */
export interface TableGridAtCell {
  /** model px per grid column */
  widths: number[]
  /** grid column whose right edge the handle sits on */
  col: number
}

/**
 * Model grid for a border drag. Columns follow the rendered colgroup percentages
 * when they describe the whole grid (that is what the user sees), scaled to the
 * table's model width, so the drag starts from exactly the displayed layout.
 */
export function tableGridAtCell(
  state: EditorState,
  cellPos: number,
  maxWidthPx: number,
  renderedGridPx?: number,
): TableGridAtCell | null {
  const target = targetFromCellPos(state, cellPos)
  if (!target) return null
  const current = tableGridWidths(state, target, maxWidthPx)
  if (!current) return null
  const cell = state.doc.nodeAt(cellPos)
  if (!cell) return null
  const col =
    target.map.colCount(cellPos - target.tableStart) + (Number(cell.attrs.colspan) || 1) - 1
  const attrs = target.table.attrs
  const declaredTotal = current.reduce((sum, width) => sum + width, 0)
  const total =
    finiteWidth(renderedGridPx, 0) ||
    finiteWidth(attrs.widthPx, 0) ||
    (attrs.widthPct ? (Number(attrs.widthPct) / 100) * maxWidthPx : 0) ||
    declaredTotal
  const pct = attrs.colWidthsPct as number[] | null
  const shares =
    pct && pct.length === current.length && pct.every((p) => Number.isFinite(p) && p > 0)
      ? pct
      : current
  const shareTotal = shares.reduce((sum, share) => sum + share, 0)
  if (!(shareTotal > 0) || !(total > 0)) return null
  return { widths: shares.map((share) => (share / shareTotal) * total), col }
}

/** Commit a dragged grid: every cell gets its slice, the table its new total and percentages. */
export function setTableGridAtCell(cellPos: number, widths: number[]): Command {
  return (state, dispatch) => {
    const target = targetFromCellPos(state, cellPos)
    if (!target || widths.length !== target.map.width) return false
    if (!widths.every((width) => Number.isFinite(width) && width > 0)) return false
    const rounded = widths.map((width) => Math.max(1, Math.round(width * 100) / 100))
    dispatch?.(writeGridWidths(state.tr, target, rounded))
    return true
  }
}

/** Drag commits, undo and redo all carry the grid attribute step. */
export function changesTableGrid(tr: Transaction): boolean {
  return tr.steps.some((step) => step instanceof AttrStep && step.attr === 'colWidthsPct')
}

const tableGridFields = new Set([
  'colWidthsPct',
  'widthPx',
  'widthPct',
  'tblAutoFit',
  'tblAutoFitEdited',
])
const cellGridFields = new Set(['colwidth'])
const rowHeightFields = new Set(['heightTwips', 'heightRule'])
function sameAttrsApartFrom(left: PmNode, right: PmNode, fields: ReadonlySet<string>) {
  return (
    Mark.sameSet(left.marks, right.marks) &&
    Object.keys(left.attrs).every(
      (name) => fields.has(name) || sameLayoutValue(left.attrs[name], right.attrs[name]),
    )
  )
}

/** A table resize retains its authored structure and all cell content. */
export function onlyTableSizeChanged(before: PmNode, after: PmNode) {
  if (
    before.type !== after.type ||
    before.type.spec.tableRole !== 'table' ||
    before.childCount !== after.childCount ||
    !sameAttrsApartFrom(before, after, tableGridFields)
  )
    return false
  return before.content.content.every((row, index) => {
    const next = after.child(index)
    return (
      row === next ||
      (row.type === next.type &&
        sameAttrsApartFrom(row, next, rowHeightFields) &&
        row.childCount === next.childCount &&
        row.content.content.every((cell, i) => {
          const updated = next.child(i)
          return (
            cell === updated ||
            (cell.type === updated.type &&
              sameAttrsApartFrom(cell, updated, cellGridFields) &&
              cell.content.eq(updated.content))
          )
        }))
    )
  })
}
