/**
 * Page Break Preview overlay (View tab): page boundaries drawn as float DOM
 * layers anchored to cell ranges, so they scroll and zoom with the grid.
 * Manual breaks are solid blue, automatic ones dashed; each page carries a
 * centered watermark label; a boundary line drags to a new row/column the way
 * Excel's does. Boundaries are computed from the session's page
 * setup (paper, margins, orientation, scale) against current row heights and
 * column widths — the same pt math the PDF export uses.
 */
import type { PageSetupJournalState } from './edit-journal'
import { t } from './i18n/locale'
import type { LazyWorkbookState, UniverRuntime, UniverWorksheet } from './univer-state'
import { fileToScreen } from './view-transform'

interface Disposable {
  dispose(): void
}

/// A page boundary: the break sits before this row/column index.
export interface PageBoundary {
  readonly index: number
  readonly manual: boolean
}

/// Printable page size in points for the session's page setup, mirroring the
/// export pipeline's paper/margin tables.
const PAPER_INCHES: Record<number, { width: number; height: number }> = {
  1: { width: 8.5, height: 11 },
  3: { width: 11, height: 17 },
  5: { width: 8.5, height: 14 },
  7: { width: 7.25, height: 10.5 },
  8: { width: 11.69, height: 16.54 },
  9: { width: 8.27, height: 11.69 },
  11: { width: 5.83, height: 8.27 },
}

const MARGIN_PRESETS = {
  normal: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75 },
  wide: { left: 1, right: 1, top: 1, bottom: 1 },
  narrow: { left: 0.25, right: 0.25, top: 0.75, bottom: 0.75 },
} as const

export function printablePagePt(pageSetup: PageSetupJournalState): {
  width: number
  height: number
} {
  const paper = PAPER_INCHES[pageSetup.paperSize ?? 9] ?? PAPER_INCHES[9]!
  const margins = MARGIN_PRESETS[pageSetup.margins ?? 'normal']
  const landscape = pageSetup.orientation === 'landscape'
  const width = (landscape ? paper.height : paper.width) - margins.left - margins.right
  const height = (landscape ? paper.width : paper.height) - margins.top - margins.bottom
  return { width: Math.max(width, 1) * 72, height: Math.max(height, 1) * 72 }
}

/// Walks one axis accumulating scaled pt sizes; a boundary lands where the
/// next row/column would overflow the printable size, or at a manual break.
export function computePageBoundaries(
  sizeOf: (index: number) => number,
  count: number,
  printableSizePt: number,
  scale: number,
  manual: readonly number[],
): PageBoundary[] {
  const manualSet = new Set(manual.filter((index) => index > 0 && index < count))
  const boundaries: PageBoundary[] = []
  let used = 0
  for (let index = 0; index < count; index += 1) {
    if (manualSet.has(index)) {
      boundaries.push({ index, manual: true })
      used = 0
    }
    const size = sizeOf(index) * 0.75 * scale
    if (used > 0 && used + size > printableSizePt) {
      if (!manualSet.has(index)) boundaries.push({ index, manual: false })
      used = 0
    }
    used += size
  }
  return boundaries
}

/// The row/column edge nearest to a drag of `deltaPx` (sheet pixels) away
/// from the edge before `from`; 0 and `count` are the sheet's own edges.
export function snapBoundaryIndex(
  sizeOf: (index: number) => number,
  count: number,
  from: number,
  deltaPx: number,
): number {
  let index = from
  let remaining = Math.abs(deltaPx)
  if (deltaPx > 0) {
    while (index < count) {
      const size = sizeOf(index)
      if (remaining < size / 2) break
      remaining -= size
      index += 1
    }
  } else {
    while (index > 0) {
      const size = sizeOf(index - 1)
      if (remaining < size / 2) break
      remaining -= size
      index -= 1
    }
  }
  return index
}

export interface PageBreakMove {
  readonly sizeOf: (index: number) => number
  readonly count: number
  readonly printableSizePt: number
  readonly scale: number
  readonly manual: readonly number[]
  readonly boundaries: readonly PageBoundary[]
  readonly from: number
  readonly to: number
}

/// Excel's drag rule: the dragged boundary becomes a manual break where it
/// is dropped, and dropped on the sheet edge a manual break is removed. A
/// page stretched past the printable size shrinks the print scale until it
/// fits, since an automatic break would otherwise reappear inside it.
export function movePageBreak(
  move: PageBreakMove,
): { breaks: number[]; scale?: number; removed: boolean } | null {
  const { from, to, count, manual } = move
  if (to === from) return null
  if (to <= 0 || to >= count) {
    if (!manual.includes(from)) return null
    return { breaks: manual.filter((index) => index !== from), removed: true }
  }
  const low = Math.min(from, to)
  const high = Math.max(from, to)
  const kept = manual
    .filter((index) => index <= low || index >= high)
    .filter((index) => index !== from)
  const breaks = [...new Set([...kept, to])].sort((a, b) => a - b)
  if (to < from) return { breaks, removed: false }
  const pageStart = Math.max(
    0,
    ...move.boundaries.map((boundary) => boundary.index).filter((index) => index < from),
  )
  let pageSizePt = 0
  for (let index = pageStart; index < to; index += 1) pageSizePt += move.sizeOf(index) * 0.75
  const fit = pageSizePt > 0 ? move.printableSizePt / pageSizePt : move.scale
  if (fit >= move.scale) return { breaks, removed: false }
  return { breaks, scale: Math.max(0.1, Math.floor(fit * 100 - 1e-6) / 100), removed: false }
}

/// Effective print scale: explicit scale, or fit-to-width against the
/// content's total width (fit-to-height is approximated the same way the
/// export pipeline does — width only).
function effectiveScale(
  pageSetup: PageSetupJournalState,
  contentWidthPt: number,
  printableWidthPt: number,
): number {
  const fitPages = pageSetup.fitToPage === true ? (pageSetup.fitToWidth ?? 0) : 0
  if (fitPages > 0 && contentWidthPt > 0) {
    return Math.min(Math.max((printableWidthPt * fitPages) / contentWidthPt, 0.1), 1)
  }
  if (pageSetup.fitToPage !== true && pageSetup.scale !== undefined) {
    return Math.min(Math.max(pageSetup.scale / 100, 0.1), 2)
  }
  return 1
}

/// The sheet's manual break set in screen coordinates: the journal's
/// replacement set when present, else the file's breaks shifted through this
/// session's structural ops. null until the sheet finishes indexing (the
/// file set is unknown before that).
export function effectivePageBreaks(
  state: LazyWorkbookState,
  sheetId: string,
): { rowBreaks: number[]; colBreaks: number[] } | null {
  const journal = state.editJournal.pageSetup.get(sheetId)
  const file = state.sheetPageBreaks.get(sheetId)
  const isAdded = state.editJournal.sheets.added.has(sheetId)
  if (journal?.rowBreaks === undefined && journal?.colBreaks === undefined && !file && !isAdded) {
    return null
  }
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  const mapped = (axis: 'row' | 'column', ids: readonly number[]): number[] =>
    ids.map((id) => fileToScreen(ops, axis, id)).filter((id): id is number => id !== null && id > 0)
  return {
    rowBreaks: journal?.rowBreaks ?? mapped('row', file?.rowBreaks ?? []),
    colBreaks: journal?.colBreaks ?? mapped('column', file?.colBreaks ?? []),
  }
}

const MAX_PAGE_LABELS = 60
/// Float-DOM layers are not free: cap the walked extent and the number of
/// boundary lines so a million-row sheet cannot freeze the grid — the
/// preview truncates instead (Excel grays that region out too).
const MAX_EXTENT_ROWS = 20_000
const MAX_EXTENT_COLUMNS = 2_000
const MAX_BOUNDARY_LINES = 200

function BreakLine(props: {
  axis: 'row' | 'col'
  manual: boolean
  onDrag: ((deltaPx: number) => void) | undefined
}): React.JSX.Element {
  const { axis, onDrag } = props
  const startDrag = (event: React.PointerEvent<HTMLDivElement>): void => {
    if (event.button !== 0 || !onDrag) return
    // Univer's layer wrapper forwards pointer events to the grid canvas.
    event.stopPropagation()
    event.preventDefault()
    const handle = event.currentTarget
    const { pointerId } = event
    const start = axis === 'col' ? event.clientX : event.clientY
    const rect = handle.getBoundingClientRect()
    const guide = document.createElement('div')
    guide.className = `page-break-drag-guide ${axis}`
    const place = (position: number): void => {
      if (axis === 'col') {
        guide.style.left = `${position}px`
        guide.style.top = `${rect.top}px`
        guide.style.height = `${rect.height}px`
      } else {
        guide.style.top = `${position}px`
        guide.style.left = `${rect.left}px`
        guide.style.width = `${rect.width}px`
      }
    }
    place(start)
    document.body.append(guide)
    handle.setPointerCapture(pointerId)
    const onMove = (moveEvent: PointerEvent): void => {
      moveEvent.stopPropagation()
      place(axis === 'col' ? moveEvent.clientX : moveEvent.clientY)
    }
    const finish = (endEvent: PointerEvent): void => {
      endEvent.stopPropagation()
      handle.removeEventListener('pointermove', onMove)
      handle.removeEventListener('pointerup', finish)
      handle.removeEventListener('pointercancel', finish)
      guide.remove()
      if (handle.hasPointerCapture(pointerId)) handle.releasePointerCapture(pointerId)
      if (endEvent.type !== 'pointerup') return
      onDrag((axis === 'col' ? endEvent.clientX : endEvent.clientY) - start)
    }
    handle.addEventListener('pointermove', onMove)
    handle.addEventListener('pointerup', finish)
    handle.addEventListener('pointercancel', finish)
  }
  return (
    <div className={`page-break-line page-break-${axis}${props.manual ? ' manual' : ''}`}>
      {onDrag ? <div className={`page-break-handle ${axis}`} onPointerDown={startDrag} /> : null}
    </div>
  )
}

export function installPageBreakPreview(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  pageSetup: PageSetupJournalState,
  breaks: { rowBreaks: readonly number[]; colBreaks: readonly number[] },
  /// File-declared sheet extent in screen space: under lazy streaming
  /// getLastRow/getLastColumn only see the rows already loaded into Univer.
  extent: { rows: number; columns: number },
  idPrefix: string,
  /// Receives the page-setup patch a dragged boundary produces.
  onBreaksChange?: (patch: PageSetupJournalState, removed: boolean) => void,
): Disposable[] {
  const rows = Math.min(Math.max(worksheet.getLastRow() + 1, extent.rows, 1), MAX_EXTENT_ROWS)
  const columns = Math.min(
    Math.max(worksheet.getLastColumn() + 1, extent.columns, 1),
    MAX_EXTENT_COLUMNS,
  )
  const page = printablePagePt(pageSetup)
  let contentWidthPt = 0
  for (let column = 0; column < columns; column += 1) {
    contentWidthPt += worksheet.getColumnWidth(column) * 0.75
  }
  const scale = effectiveScale(pageSetup, contentWidthPt, page.width)
  const rowHeight = (index: number): number => worksheet.getRowHeight(index)
  const columnWidth = (index: number): number => worksheet.getColumnWidth(index)
  const rowBoundaries = computePageBoundaries(
    rowHeight,
    rows,
    page.height,
    scale,
    breaks.rowBreaks,
  ).slice(0, MAX_BOUNDARY_LINES)
  const colBoundaries = computePageBoundaries(
    columnWidth,
    columns,
    page.width,
    scale,
    breaks.colBreaks,
  ).slice(0, MAX_BOUNDARY_LINES)
  const dragHandler = (
    axis: 'row' | 'col',
    from: number,
  ): ((deltaPx: number) => void) | undefined => {
    if (!onBreaksChange) return undefined
    const sizeOf = axis === 'row' ? rowHeight : columnWidth
    const count = axis === 'row' ? rows : columns
    return (deltaPx) => {
      const moved = movePageBreak({
        sizeOf,
        count,
        printableSizePt: axis === 'row' ? page.height : page.width,
        scale,
        manual: axis === 'row' ? breaks.rowBreaks : breaks.colBreaks,
        boundaries: axis === 'row' ? rowBoundaries : colBoundaries,
        from,
        to: snapBoundaryIndex(sizeOf, count, from, deltaPx / (worksheet.getZoom() || 1)),
      })
      if (!moved) return
      onBreaksChange(
        {
          ...(axis === 'row' ? { rowBreaks: moved.breaks } : { colBreaks: moved.breaks }),
          ...(moved.scale !== undefined
            ? { scale: Math.round(moved.scale * 100), fitToPage: false }
            : {}),
        },
        moved.removed,
      )
    }
  }

  const disposables: Disposable[] = []
  const layer = (
    key: string,
    startRow: number,
    startColumn: number,
    rowCount: number,
    columnCount: number,
    render: () => React.JSX.Element,
  ): void => {
    disposables.push(runtime.univerAPI.registerComponent(key, render))
    const floating = worksheet.addFloatDomToRange(
      worksheet.getRange(startRow, startColumn, rowCount, columnCount),
      { componentKey: key, allowTransform: false, eventPassThrough: true },
      {},
      key,
    )
    if (floating) disposables.push(floating)
  }

  layer(`${idPrefix}-outline`, 0, 0, rows, columns, () => (
    <div className="page-break-line page-break-outline" />
  ))
  // Page watermarks, numbered down-then-over like Excel's default page order.
  const rowEdges = [0, ...rowBoundaries.map((boundary) => boundary.index), rows]
  const colEdges = [0, ...colBoundaries.map((boundary) => boundary.index), columns]
  let pageNumber = 0
  for (
    let colPage = 0;
    colPage < colEdges.length - 1 && pageNumber < MAX_PAGE_LABELS;
    colPage += 1
  ) {
    for (
      let rowPage = 0;
      rowPage < rowEdges.length - 1 && pageNumber < MAX_PAGE_LABELS;
      rowPage += 1
    ) {
      pageNumber += 1
      const label = t('appPageWatermark', { page: pageNumber })
      layer(
        `${idPrefix}-page-${pageNumber}`,
        rowEdges[rowPage] ?? 0,
        colEdges[colPage] ?? 0,
        (rowEdges[rowPage + 1] ?? rows) - (rowEdges[rowPage] ?? 0),
        (colEdges[colPage + 1] ?? columns) - (colEdges[colPage] ?? 0),
        () => <div className="page-break-watermark">{label}</div>,
      )
    }
  }
  // Lines go in last: a later layer sits on top, and a watermark layer over a
  // line would swallow the drag.
  rowBoundaries.forEach((boundary, index) => {
    const onDrag = dragHandler('row', boundary.index)
    layer(`${idPrefix}-row-${index}`, boundary.index, 0, 1, columns, () => (
      <BreakLine axis="row" manual={boundary.manual} onDrag={onDrag} />
    ))
  })
  colBoundaries.forEach((boundary, index) => {
    const onDrag = dragHandler('col', boundary.index)
    layer(`${idPrefix}-col-${index}`, 0, boundary.index, rows, 1, () => (
      <BreakLine axis="col" manual={boundary.manual} onDrag={onDrag} />
    ))
  })
  return disposables
}
