import { rowFillAttrs } from './editor/pagination-gaps'
import type { ModelBlockPaint } from './editor/model-paint-facts'
import type { RowTrack, RowTrackInk } from './pagination-lines'
import { hasRetainedTableAnchor } from './editor/page-lead-anchor'
import type { EditorView } from '@tiptap/pm/view'
import type { BlockBox, RowFillPatch, TableLineSample } from './pagination-types'
import type { Node as PmNode } from '@tiptap/pm/model'
import { rebaseBlockPaint } from './pagination-measurement-records'
import { sameLayoutValue } from './pagination-value'

/** A table's intrinsic tracks and line coordinates are independent of the
 * blank height inserted by pagination. Always solve from the natural tracks:
 * an output presentation can never become the next pass's sizing input. */
interface TableMetrics {
  natural: TableLineSample
  tracks: readonly RowTrack[]
  height: number
  position: number
  ink?: readonly TrackInk[]
  paint?: ModelBlockPaint
  coupledRows: ReadonlySet<number>
  painted?: { fills: readonly Fill[]; position: number; layout: TrackLayout }
}

const metrics = new WeakMap<TableLineSample, TableMetrics>()

export function hasRetainedTableTracks(block: BlockBox) {
  return !!block.tableLines && metrics.has(block.tableLines)
}

const exactRowGrid = new WeakMap<Document, boolean>()

/** The fill protocol writes heights in 1/64 CSS px. Treat the browser as
 * an intrinsic-metric provider when its native row grid uses those units. */
function supportsTrackGrid(doc: Document) {
  const measured = exactRowGrid.get(doc)
  if (measured !== undefined) return measured
  const table = doc.createElement('table')
  table.style.cssText =
    'all:initial;display:table;position:absolute;visibility:hidden;inset:0 auto auto 0;' +
    'border-collapse:separate;border-spacing:0;table-layout:fixed;width:1px;'
  const body = table.createTBody()
  body.style.cssText = 'all:initial;display:table-row-group;'
  const heights = [11 + 1 / 64, 11 + 3 / 64, 11 + 7 / 64, 11 + 31 / 64]
  const rows = heights.map((height) => {
    const row = body.insertRow()
    row.style.cssText = 'all:initial;display:table-row;height:' + height + 'px;'
    row.insertCell().style.cssText = 'all:initial;display:table-cell;'
    return row
  })
  doc.body.append(table)
  try {
    const valid = rows.every((row, i) => row.getBoundingClientRect().height === heights[i])
    exactRowGrid.set(doc, valid)
    return valid
  } finally {
    table.remove()
  }
}

/** Fixed column tracks with independent top-aligned rows. Coupled tracks
 * (row spans, nested layouts or vertically aligned content) stay in the native
 * geometry provider until their own track model can reproduce the browser. */
export function hasIndependentTableTracks(table: HTMLElement): boolean {
  return (
    table instanceof HTMLTableElement &&
    table.classList.contains('doc-table') &&
    !table.caption &&
    !table.style.height &&
    !table.style.minHeight &&
    !table.style.maxHeight &&
    supportsTrackGrid(table.ownerDocument) &&
    getComputedStyle(table).tableLayout === 'fixed' &&
    !table.querySelector(
      'table, col[style*="height"], ' +
        '[style*="height:" i][style*="%"], .cell-vert, .cell-clip, .page-gap-inline, ' +
        '[style*="position:" i], [style*="float:" i], .doc-inline-img--wrap-square-left, ' +
        '.doc-inline-img--wrap-square-right, .doc-img-float-line',
    )
  )
}

interface TrackInk {
  row: number
  top: number
  bottom: number
  text: boolean
  mapped: boolean
}

export function retainTableTracks(
  block: BlockBox,
  view: EditorView,
  table: HTMLTableElement,
  tracks: readonly RowTrack[],
  ink?: readonly RowTrackInk[],
  paint?: ModelBlockPaint,
) {
  const natural = block.tableLines
  if (
    !natural ||
    block.domHeight === undefined ||
    block.sourcePos === undefined ||
    block.noteBands ||
    natural.rows.length !== tracks.length
  )
    return

  // Chromium can report glyph boxes that overhang a row. Keep row ownership
  // until the track geometry is settled, then regroup visible line anchors.
  const anchors = new Map<Node, boolean>()
  const retained =
    ink &&
    paint?.table &&
    ink.map(({ node, ...box }) => {
      let mapped = anchors.get(node)
      if (mapped === undefined) {
        mapped = hasRetainedTableAnchor(view, node)
        anchors.set(node, mapped)
      }
      return { ...box, text: node.nodeType === Node.TEXT_NODE, mapped }
    })
  // Growing a track inside a spanning cell or a non-top-aligned row
  // moves that ink relative to its track. An unrelated row can still grow.
  const coupledRows = new Set<number>()
  const domRows = table.rows
  if (domRows.length !== tracks.length) return
  for (let i = 0; i < domRows.length; i++) {
    for (const cell of domRows[i].cells) {
      if (cell.style.verticalAlign && cell.style.verticalAlign !== 'top') coupledRows.add(i)
      const span = cell.rowSpan || domRows.length - i
      if (span <= 1) continue
      for (let j = i; j < Math.min(i + span, domRows.length); j++) coupledRows.add(j)
    }
  }
  metrics.set(natural, {
    natural,
    tracks,
    height: block.domHeight,
    position: block.sourcePos,
    ink: retained || undefined,
    paint,
    coupledRows,
  })
}

export function projectedTableAnchors(ink: readonly TrackInk[], shifts: readonly number[]) {
  const sorted = ink
    .map((line) => ({
      ...line,
      top: line.top + shifts[line.row],
      bottom: line.bottom + shifts[line.row],
    }))
    .sort((a, b) => a.top - b.top || Number(b.text) - Number(a.text))
  const lines: { offset: number; mapped: boolean }[] = []
  let lastText = false
  let lastBottom = -Infinity
  for (const { top, bottom, text, mapped } of sorted) {
    const overlap = lastBottom - top
    if (overlap <= 1 || overlap < (bottom - top) / 2) {
      lines.push({ offset: top, mapped })
      lastText = text
      lastBottom = bottom
    } else {
      lastBottom = Math.max(lastBottom, bottom)
      if (!lastText && text) {
        lines[lines.length - 1].mapped = mapped
        lastText = true
      }
    }
  }
  return lines
}

type Fill = Omit<RowFillPatch, 'blockTop'>

interface TrackLayout {
  domHeight: number
  lines: TableLineSample
  projectPaint?: ModelBlockPaint
}

export function layoutTableTracks(
  table: BlockBox,
  fills: readonly Fill[],
  node: PmNode,
  includePaint = false,
) {
  const record = table.tableLines && metrics.get(table.tableLines)
  if (!record || table.sourcePos === undefined || table.noteBands || table.domHeight === undefined)
    return
  const previous = record.painted
  if (previous && sameLayoutValue(previous.fills, fills)) {
    // Same intrinsic table and same output constraints. A preceding edit
    // can move authored positions but does not change these row coordinates.
    const paint = previous.layout.projectPaint
    return {
      ...previous.layout,
      projectPaint:
        includePaint && paint
          ? rebaseBlockPaint(paint, table.sourcePos - previous.position)
          : undefined,
    }
  }
  const byRow = new Map(fills.map((fill) => [fill.row, fill]))
  if (
    byRow.size !== fills.length ||
    fills.some(
      (fill) =>
        !record.tracks[fill.row] ||
        record.coupledRows.has(fill.row) ||
        fill.outsideRowPx === undefined ||
        !Number.isFinite(fill.targetPx),
    )
  )
    return
  const shifts: number[] = []
  const attributes = new Map<number, ReturnType<typeof rowFillAttrs>>()
  let delta = 0
  const rows = record.natural.rows.map((row, index) => {
    shifts.push(delta)
    const fill = byRow.get(index)
    if (!fill) return row
    const attrs = rowFillAttrs(fill.targetPx, fill.extraPx, fill.outsideRowPx)
    attributes.set(index, attrs)
    const intrinsic = record.tracks[index]
    const declared = Number.parseFloat(attrs.style.slice('height:'.length))
    const gain = Math.max(0, declared - intrinsic.borderHeight)
    delta += gain
    const height = row.height + gain
    const cuts = intrinsic.cuts.filter((y) => y < height - 2)
    const next = { ...row, height }
    if (cuts.length) next.cutYs = cuts
    else delete next.cutYs
    const splitExtra = Number(attrs['data-split-extra'])
    if (splitExtra > 0) next.splitExtra = splitExtra
    else delete next.splitExtra
    return next
  })
  const lines: TableLineSample = {
    ...record.natural,
    textHeight: record.natural.textHeight + delta,
    rows,
  }
  const domHeight = record.height + delta
  const result: TrackLayout = { domHeight, lines }
  metrics.set(lines, record)

  // Model paint is optional. The native painter still receives the same fill
  // directives if the retained anchors can't describe this table.
  const paint = record.paint
  if (
    includePaint &&
    paint?.table &&
    record.ink &&
    paint.table.rowLeads.length === node.childCount
  ) {
    const position = table.sourcePos - record.position
    const ranges = paint.spans.map((span) => ({
      ...span,
      from: span.from + position,
      to: span.to + position,
      through: span.through + position,
    }))
    for (const [index, attrs] of attributes) {
      const lead = paint.table.rowLeads[index]
      if (lead === undefined) return result
      const from = lead + position
      const to = from + node.child(index).nodeSize
      ranges.push({ from, to, through: to, inline: false, attrs })
    }
    // Node decorations precede their descendants; the maximum through offset
    // is the index used when intersecting a page with this span list.
    ranges.sort((a, b) => a.from - b.from)
    for (let i = 0; i < ranges.length; i++)
      ranges[i].through = Math.max(ranges[i].to, ranges[i - 1]?.through ?? ranges[i].to)
    const header = paint.table.header
    result.projectPaint = {
      ...paint,
      box: { ...paint.box, height: domHeight },
      spans: ranges,
      table: {
        rows: paint.table.rows.map((row) =>
          row.map((cell) =>
            cell.map((range) => range && { from: range.from + position, to: range.to + position }),
          ),
        ),
        rowLeads: paint.table.rowLeads.map((pos) => (pos === undefined ? pos : pos + position)),
        rowBounds: paint.table.rowBounds?.map((bounds, i) => ({
          ...bounds,
          top: bounds.top + shifts[i],
          bottom: bounds.bottom + shifts[i] + rows[i].height - record.natural.rows[i].height,
          extra: rows[i].splitExtra ?? bounds.extra,
        })),
        lines: projectedTableAnchors(record.ink, shifts),
        header:
          header && !fills.some(({ row }) => row < header.heights.length) ? header : undefined,
      },
    }
  }
  if (includePaint) record.painted = { fills, position: table.sourcePos, layout: result }
  return result
}
