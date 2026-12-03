/**
 * Table editing actions extracted from App.tsx: row/column
 * structure, merge/split, resize, cell text commit and Tab navigation.
 * Functions read the latest App state through ActionCtx.
 */
import type { EditParagraph } from '../shared/ipc'
import type { ActionCtx } from './action-context'
import { FIT_WIDTH } from './app-constants'
import { t } from './i18n/locale'
import {
  cellsInRange,
  rangeBounds,
  tableExtent,
  wholeTable,
  type CellRef,
  type TableRange,
  tabRange,
} from './table-range'
import type { TableRenderNode } from '@genoffice/pptx-render'

/** The cells a table command acts on: the cell being edited, else the selected cells. */
export function tableTarget(ctx: ActionCtx): TableRange | null {
  const cell = ctx.editingCell
  if (cell) {
    const ref = { row: cell.row, col: cell.col }
    return { sourceId: cell.sourceId, anchor: ref, focus: ref }
  }
  return ctx.tableRange
}

const tableNode = (ctx: ActionCtx, sourceId: string): TableRenderNode | null => {
  const node = ctx.slide?.nodes.find((n) => n.sourceId === sourceId)
  return node?.type === 'table' ? node : null
}

/** A selected table with no cells picked stands for all of its cells, as in PowerPoint. */
export function tableTargetOrAll(ctx: ActionCtx): TableRange | null {
  const target = tableTarget(ctx)
  if (target) return target
  const node = ctx.selectedNode
  return node?.type === 'table' ? wholeTable(node.sourceId, node.cells) : null
}

/** The picked cells of the selected table, for an edit that takes a cell list; null = the whole table. */
export function targetCellRefs(ctx: ActionCtx): CellRef[] | null {
  const target = tableTarget(ctx)
  const node = target && tableNode(ctx, target.sourceId)
  if (!target || !node) return null
  return cellsInRange(node.cells, target).map((c) => ({ row: c.row, col: c.col }))
}

/** After a reparse the table has a new id: keep the same cell picked. */
function keepCell(ctx: ActionCtx, sourceId: string, ref: CellRef): void {
  ctx.setSelectedIds([sourceId])
  ctx.setEditingCell(null)
  ctx.setTableRange({ sourceId, anchor: ref, focus: ref })
}

export async function insertAtTarget(
  ctx: ActionCtx,
  where: 'above' | 'below' | 'left' | 'right',
): Promise<void> {
  const target = tableTarget(ctx)
  const node = target && tableNode(ctx, target.sourceId)
  if (!target || !node) return
  const b = rangeBounds(node.cells, target)
  const row = where === 'above' || where === 'below'
  const index =
    where === 'above' ? b.row1 : where === 'below' ? b.row2 : where === 'left' ? b.col1 : b.col2
  const before = where === 'above' || where === 'left'
  const r = await window.slidesApi.tableStructure({
    slideIndex: ctx.current,
    sourceId: target.sourceId,
    kind: row ? 'insert-row' : 'insert-col',
    index,
    ...(before ? { before: true } : {}),
    // as many as the pick spans (PowerPoint)
    count: row ? b.row2 - b.row1 + 1 : b.col2 - b.col1 + 1,
  })
  if (!r) {
    ctx.setStatus(t('appStatusTableInsertFailed'))
    return
  }
  ctx.applySlide(ctx.current, r.slide)
  const at = before ? index : index + 1
  keepCell(ctx, r.sourceId, row ? { row: at, col: b.col1 } : { row: b.row1, col: at })
}

export async function deleteAtTarget(ctx: ActionCtx, axis: 'row' | 'col'): Promise<void> {
  const target = tableTarget(ctx)
  const node = target && tableNode(ctx, target.sourceId)
  if (!target || !node) return
  const b = rangeBounds(node.cells, target)
  const r = await window.slidesApi.tableStructure({
    slideIndex: ctx.current,
    sourceId: target.sourceId,
    kind: axis === 'row' ? 'delete-row' : 'delete-col',
    index: axis === 'row' ? b.row1 : b.col1,
    count: axis === 'row' ? b.row2 - b.row1 + 1 : b.col2 - b.col1 + 1,
  })
  if (!r) {
    ctx.setStatus(t('appStatusTableDeleteLimit'))
    return
  }
  ctx.applySlide(ctx.current, r.slide)
  const { rows, cols } = tableExtent(node.cells)
  const gone = axis === 'row' ? b.row2 - b.row1 + 1 : b.col2 - b.col1 + 1
  keepCell(ctx, r.sourceId, {
    row: Math.min(b.row1, rows - 1 - (axis === 'row' ? gone : 0)),
    col: Math.min(b.col1, cols - 1 - (axis === 'col' ? gone : 0)),
  })
}

export async function mergeTarget(ctx: ActionCtx): Promise<void> {
  const target = tableTarget(ctx)
  const node = target && tableNode(ctx, target.sourceId)
  if (!target || !node) return
  const b = rangeBounds(node.cells, target)
  const r = await window.slidesApi.tableMerge({
    slideIndex: ctx.current,
    sourceId: target.sourceId,
    kind: 'merge-range',
    row: b.row1,
    col: b.col1,
    row2: b.row2,
    col2: b.col2,
  })
  if (!r) {
    ctx.setStatus(t('appStatusMergeFailed'))
    return
  }
  ctx.applySlide(ctx.current, r.slide)
  keepCell(ctx, r.sourceId, { row: b.row1, col: b.col1 })
}

/** Split Cells: every picked cell becomes `cols` × `rows` cells; the pick stays on the first. */
export async function splitTarget(ctx: ActionCtx, cols: number, rows: number): Promise<void> {
  const target = tableTarget(ctx)
  const node = target && tableNode(ctx, target.sourceId)
  if (!target || !node) return
  const cells = cellsInRange(node.cells, target).map((c) => ({ row: c.row, col: c.col }))
  if (!cells.length) return
  const r = await window.slidesApi.tableMerge({
    slideIndex: ctx.current,
    sourceId: target.sourceId,
    kind: 'split',
    row: cells[0]!.row,
    col: cells[0]!.col,
    cells,
    cols,
    rows,
  })
  if (!r) {
    ctx.setStatus(t('appStatusMergeFailed'))
    return
  }
  ctx.applySlide(ctx.current, r.slide)
  keepCell(ctx, r.sourceId, cells[0]!)
}

export async function anchorTarget(
  ctx: ActionCtx,
  anchor: 'top' | 'middle' | 'bottom',
  centered?: boolean,
): Promise<void> {
  const target = tableTargetOrAll(ctx)
  const node = target && tableNode(ctx, target.sourceId)
  if (!target || !node) return
  const cells = cellsInRange(node.cells, target).map((c) => ({ row: c.row, col: c.col }))
  if (!cells.length) return
  const r = await window.slidesApi.setTableCellAnchor({
    slideIndex: ctx.current,
    sourceId: target.sourceId,
    row: cells[0]!.row,
    col: cells[0]!.col,
    cells,
    anchor,
    ...(centered !== undefined ? { centered } : {}),
  })
  if (r) ctx.applySlide(ctx.current, r)
}

type CellMargins = { l: number; r: number; t: number; b: number }
const IN = 914400
const all = (v: number): CellMargins => ({ l: v, r: v, t: v, b: v })

/** PowerPoint's Cell Margins presets; Normal is the margins a cell has when the file states none */
export const CELL_MARGIN_PRESETS: ReadonlyArray<{
  key: 'normal' | 'none' | 'narrow' | 'wide'
  margins: CellMargins | null
}> = [
  { key: 'normal', margins: null },
  { key: 'none', margins: all(0) },
  { key: 'narrow', margins: all(0.05 * IN) },
  { key: 'wide', margins: all(0.15 * IN) },
]

/** The preset every targeted cell is on, by its drawn insets (view px); null when they differ or match none */
export function cellMarginPresetOf(
  cells: ReadonlyArray<{ text?: { insets: CellMargins } }>,
  scale: number,
): (typeof CELL_MARGIN_PRESETS)[number]['key'] | null {
  const pxPerEmu = (96 / IN) * scale
  const normal: CellMargins = { l: 0.1 * IN, r: 0.1 * IN, t: 0.05 * IN, b: 0.05 * IN }
  const near = (a: number, emu: number) => Math.abs(a - emu * pxPerEmu) < 0.5
  const hit = CELL_MARGIN_PRESETS.find((p) => {
    const m = p.margins ?? normal
    return cells.every(
      (c) =>
        !!c.text &&
        near(c.text.insets.l, m.l) &&
        near(c.text.insets.r, m.r) &&
        near(c.text.insets.t, m.t) &&
        near(c.text.insets.b, m.b),
    )
  })
  return cells.length && hit ? hit.key : null
}

/** Each side's margin in EMU where every targeted cell agrees on it, else null (view px in) */
export function cellMarginsOf(
  cells: ReadonlyArray<{ text?: { insets: CellMargins } }>,
  scale: number,
): Record<keyof CellMargins, number | null> {
  const emuPerPx = IN / 96 / scale
  const side = (k: keyof CellMargins): number | null => {
    const values = cells.map((c) => (c.text ? Math.round(c.text.insets[k] * emuPerPx) : null))
    const first = values[0] ?? null
    // a px value comes back within an EMU or two of what the file states
    return first !== null && values.every((v) => v !== null && Math.abs(v - first) <= 2)
      ? first
      : null
  }
  return { l: side('l'), r: side('r'), t: side('t'), b: side('b') }
}

export async function marginsTarget(
  ctx: ActionCtx,
  margins: Partial<CellMargins> | null,
): Promise<void> {
  const target = tableTargetOrAll(ctx)
  const node = target && tableNode(ctx, target.sourceId)
  if (!target || !node) return
  const cells = cellsInRange(node.cells, target).map((c) => ({ row: c.row, col: c.col }))
  if (!cells.length) return
  const r = await window.slidesApi.setTableCellMargins({
    slideIndex: ctx.current,
    sourceId: target.sourceId,
    cells,
    margins,
  })
  if (r) ctx.applySlide(ctx.current, r)
}

/** Distribute Rows / Columns: the picked rows (columns) share their total size equally. */
export async function distributeTarget(ctx: ActionCtx, axis: 'rows' | 'cols'): Promise<void> {
  const target = tableTargetOrAll(ctx)
  const node = target && tableNode(ctx, target.sourceId)
  if (!target || !node) return
  const b = rangeBounds(node.cells, target)
  const single = axis === 'rows' ? b.row1 === b.row2 : b.col1 === b.col2
  const { rows, cols } = tableExtent(node.cells)
  // one row (column) picked: PowerPoint evens out the whole table
  const from = single ? 0 : axis === 'rows' ? b.row1 : b.col1
  const to = single ? (axis === 'rows' ? rows : cols) - 1 : axis === 'rows' ? b.row2 : b.col2
  const r = await window.slidesApi.distributeTable({
    slideIndex: ctx.current,
    sourceId: target.sourceId,
    axis,
    from,
    to,
  })
  if (r) ctx.applySlide(ctx.current, r)
}

/** The Height / Width fields: every picked row (column) takes the size. */
export async function sizeTarget(ctx: ActionCtx, axis: 'rows' | 'cols', px: number): Promise<void> {
  const target = tableTargetOrAll(ctx)
  const node = target && tableNode(ctx, target.sourceId)
  if (!target || !node || !(px > 0)) return
  const b = rangeBounds(node.cells, target)
  const span = (a: number, z: number) => Array.from({ length: z - a + 1 }, (_x, i) => a + i)
  const base = { slideIndex: ctx.current, sourceId: target.sourceId, fitWidthPx: FIT_WIDTH }
  const r =
    axis === 'rows'
      ? await window.slidesApi.setTableRowHeight({
          ...base,
          row: b.row1,
          rows: span(b.row1, b.row2),
          hPx: px,
        })
      : await window.slidesApi.setTableColWidth({
          ...base,
          col: b.col1,
          cols: span(b.col1, b.col2),
          wPx: px,
        })
  if (r) ctx.applySlide(ctx.current, r)
}

/** The size the Height / Width fields show: the picked rows' (columns') common size, or null when they differ. */
export function targetSize(
  node: Pick<TableRenderNode, 'cells' | 'gridX' | 'gridY'>,
  range: Pick<TableRange, 'anchor' | 'focus'>,
): { rowHeightPx: number | null; colWidthPx: number | null } {
  const b = rangeBounds(node.cells, range)
  const common = (grid: number[], from: number, to: number) => {
    const sizes = Array.from(
      { length: to - from + 1 },
      (_x, i) => grid[from + i + 1]! - grid[from + i]!,
    )
    return sizes.every((s) => Math.abs(s - sizes[0]!) < 0.5) ? sizes[0]! : null
  }
  return {
    rowHeightPx: common(node.gridY, b.row1, b.row2),
    colWidthPx: common(node.gridX, b.col1, b.col2),
  }
}

export async function onTableColResize(
  ctx: ActionCtx,
  sourceId: string,
  col: number,
  wPx: number,
): Promise<void> {
  const updated = await window.slidesApi.setTableColWidth({
    slideIndex: ctx.current,
    sourceId,
    col,
    wPx,
    fitWidthPx: FIT_WIDTH,
  })
  if (updated) ctx.applySlide(ctx.current, updated)
}

export async function onTableRowResize(
  ctx: ActionCtx,
  sourceId: string,
  row: number,
  hPx: number,
): Promise<void> {
  const updated = await window.slidesApi.setTableRowHeight({
    slideIndex: ctx.current,
    sourceId,
    row,
    hPx,
    fitWidthPx: FIT_WIDTH,
  })
  if (updated) ctx.applySlide(ctx.current, updated)
}

export async function commitCellEdit(ctx: ActionCtx, paragraphs: EditParagraph[]): Promise<void> {
  if (!ctx.editingCell) return
  const updated = await window.slidesApi.editTableCell({
    slideIndex: ctx.current,
    sourceId: ctx.editingCell.sourceId,
    row: ctx.editingCell.row,
    col: ctx.editingCell.col,
    paragraphs,
  })
  if (updated) ctx.applySlide(ctx.current, updated)
  ctx.setEditingCell(null)
}

/** Where a Tab left the pick or the caret, and the cells of the table as that Tab left it */
interface TabLanding {
  range: TableRange
  cells: TableRenderNode['cells']
}
let tabQueue: Promise<TabLanding | null> = Promise.resolve(null)
let tabsInFlight = 0

/**
 * Tab presses in a table are taken one after another, whether a cell is picked or typed in:
 * one that arrives while another is still landing (its row being added, its text being
 * committed) starts from where that one lands, not from the state the key was pressed in.
 */
function queueTab(step: (before: TabLanding | null) => Promise<TabLanding | null>): Promise<void> {
  const queued = tabsInFlight > 0
  tabsInFlight++
  const run = tabQueue
    .then((before) => step(queued ? before : null))
    .finally(() => {
      tabsInFlight--
    })
  tabQueue = run.catch(() => null)
  return run.then(() => undefined)
}

const landing = (
  sourceId: string,
  ref: { row: number; col: number },
  cells: TableRenderNode['cells'],
): TabLanding => ({ range: { sourceId, anchor: ref, focus: ref }, cells })

/** Cell Tab/Shift+Tab: commit the current cell (if content changed) and jump to the next/previous cell;
 * Tab on the last cell auto-adds a row and enters its first cell. */
export function navigateCell(
  ctx: ActionCtx,
  paragraphs: EditParagraph[] | null,
  dir: 1 | -1,
): Promise<void> {
  return queueTab((before) => cellTabStep(ctx, paragraphs, dir, before))
}

async function cellTabStep(
  ctx: ActionCtx,
  paragraphs: EditParagraph[] | null,
  dir: 1 | -1,
  before: TabLanding | null,
): Promise<TabLanding | null> {
  const { current } = ctx
  const at = before ? { sourceId: before.range.sourceId, ...before.range.focus } : ctx.editingCell
  const own = at ? ctx.slide?.nodes.find((n) => n.sourceId === at.sourceId) : undefined
  const unsorted = before?.cells ?? (own?.type === 'table' ? own.cells : undefined)
  if (!at || !unsorted) return null
  // a press queued behind another comes from the same editor: its text is already committed
  if (paragraphs && !before) {
    const updated = await window.slidesApi.editTableCell({
      slideIndex: current,
      sourceId: at.sourceId,
      row: at.row,
      col: at.col,
      paragraphs,
    })
    if (updated) ctx.applySlide(current, updated)
  }
  const cells = [...unsorted].sort((a, b) => a.row - b.row || a.col - b.col)
  const idx = cells.findIndex((c) => c.row === at.row && c.col === at.col)
  const next = cells[idx + dir]
  if (next) {
    ctx.setEditingCell({ sourceId: at.sourceId, row: next.row, col: next.col })
    return landing(at.sourceId, { row: next.row, col: next.col }, unsorted)
  }
  // Shift+Tab on the first cell: stay in place
  if (dir < 0) return landing(at.sourceId, at, unsorted)
  // Tab on the last cell: add a row and enter its first cell
  const lastRow = Math.max(...cells.map((c) => c.row))
  const r = await window.slidesApi.tableStructure({
    slideIndex: current,
    sourceId: at.sourceId,
    kind: 'insert-row',
    index: lastRow,
  })
  if (!r) return landing(at.sourceId, at, unsorted)
  ctx.applySlide(current, r.slide)
  ctx.setSelectedIds([r.sourceId])
  const firstCol = Math.min(...cells.filter((c) => c.row === lastRow).map((c) => c.col))
  const ref = { row: lastRow + 1, col: firstCol }
  ctx.setEditingCell({ sourceId: r.sourceId, ...ref })
  const grown = r.slide.nodes.find((n) => n.sourceId === r.sourceId)
  return landing(r.sourceId, ref, grown?.type === 'table' ? grown.cells : unsorted)
}

/**
 * Tab on a picked cell: the pick moves to the next cell (Shift+Tab the one before), and
 * from the last cell of the table Tab adds a row and picks its first cell.
 */
export function tabPick(ctx: ActionCtx, dir: 1 | -1): Promise<void> {
  return queueTab((before) => tabStep(ctx, dir, before))
}

async function tabStep(
  ctx: ActionCtx,
  dir: 1 | -1,
  before: TabLanding | null,
): Promise<TabLanding | null> {
  const range = before?.range ?? ctx.tableRange
  const cells = before?.cells ?? (range ? tableNode(ctx, range.sourceId)?.cells : undefined)
  if (!range || !cells) return null
  const moved = tabRange(cells, range, dir)
  if (moved !== range || dir < 0) {
    ctx.setTableRange(moved)
    return { range: moved, cells }
  }
  const lastRow = Math.max(...cells.map((c) => c.row))
  const r = await window.slidesApi.tableStructure({
    slideIndex: ctx.current,
    sourceId: range.sourceId,
    kind: 'insert-row',
    index: lastRow,
  })
  if (!r) return { range, cells }
  ctx.applySlide(ctx.current, r.slide)
  const firstCol = Math.min(...cells.filter((c) => c.row === lastRow).map((c) => c.col))
  const ref = { row: lastRow + 1, col: firstCol }
  keepCell(ctx, r.sourceId, ref)
  const grown = r.slide.nodes.find((n) => n.sourceId === r.sourceId)
  return {
    range: { sourceId: r.sourceId, anchor: ref, focus: ref },
    cells: grown?.type === 'table' ? grown.cells : cells,
  }
}

/** Delete on picked cells empties them (PowerPoint); the table itself stays. */
export async function clearTarget(ctx: ActionCtx): Promise<void> {
  const cells = targetCellRefs(ctx)
  const target = tableTarget(ctx)
  if (!target || !cells?.length) return
  const r = await window.slidesApi.editTableCell({
    slideIndex: ctx.current,
    sourceId: target.sourceId,
    row: cells[0]!.row,
    col: cells[0]!.col,
    cells,
    paragraphs: [{ runs: [] }],
  })
  if (r) ctx.applySlide(ctx.current, r)
}
