import type { Node as PmNode } from '@tiptap/pm/model'
import type { MountedModelWindow } from './editor/model-measure-window'
import { modelBlockOffsets, modelBlockOrdinal } from './editor/model-measure-window'
import {
  rowFillDecorations,
  rowFillKey,
  rowFillSignature,
  type RowFillTarget,
} from './editor/pagination-gaps'
import type { PageCut } from './pagination-cuts'
import { BlockIndex } from './pagination-index'
import { outerTableRows, retainNativeTableLines, type DomLineRect } from './pagination-lines'
import { noteRefOffsets } from './pagination-measure'
import type { measureModelFlow, ModelFlowSource } from './pagination-model'
import { captureModelBlockPaint, type ModelBlockPaint } from './editor/model-paint-facts'
import type { BlockBox, RowFillPatch } from './pagination-types'
import { canRetainMeasurement, rebaseBlockPaint } from './pagination-measurement-records'
import { layoutTableTracks } from './pagination-table-tracks'

type ModelRowFill = Omit<RowFillPatch, 'blockTop'>
/** Table positions belong to one immutable source document revision. */
export type ModelRowFills = ReadonlyMap<number, readonly ModelRowFill[]>

/** Resolve solver Y coordinates before a row height change moves later tables. */
export function modelRowFills(blocks: BlockBox[], patches: readonly RowFillPatch[]): ModelRowFills {
  const tables = new Map<number, ModelRowFill[]>()
  if (!patches.length) return tables
  const index = new BlockIndex(blocks)
  for (const { blockTop, ...fill } of patches) {
    const block = blocks[index.firstAtTop(blockTop, (b) => !!b.tableRows)]
    if (block?.sourcePos === undefined || !block.tableRows?.[fill.row])
      throw new Error(`Split-row patch has no source row at Y ${blockTop}, row ${fill.row}`)
    const rows = tables.get(block.sourcePos) ?? []
    rows.push(fill)
    tables.set(block.sourcePos, rows)
  }
  for (const rows of tables.values()) rows.sort((a, b) => a.row - b.row)
  return tables
}

/** Removing a fill also requires a new natural row measurement. */
export function changedRowFillTables(previous: ModelRowFills, next: ModelRowFills): number[] {
  const changed = []
  for (const pos of new Set([...previous.keys(), ...next.keys()])) {
    const a = previous.get(pos)
    const b = next.get(pos)
    if (
      !a ||
      !b ||
      a.length !== b.length ||
      a.some((f, i) => rowFillSignature(f) !== rowFillSignature(b[i]))
    )
      changed.push(pos)
  }
  return changed
}

/** A full DOM's global coordinates quantize more coarsely than bounded window
 * coordinates. Only accept subpixel noise with the same row and cut topology. */
export function sameOutputRowGeometry(
  previous: { fills: ModelRowFills; cuts: readonly PageCut[] },
  current: { fills: ModelRowFills; cuts: readonly PageCut[] },
) {
  const tolerance = 0.25 // less than the solver's 0.5 CSS-pixel row seam tolerance
  const near = (a: number, b: number) => Math.abs(a - b) <= tolerance
  if (previous.fills.size !== current.fills.size || previous.cuts.length !== current.cuts.length)
    return false
  for (const [pos, rows] of previous.fills) {
    const next = current.fills.get(pos)
    if (
      !next ||
      next.length !== rows.length ||
      rows.some(
        (row, i) =>
          row.row !== next[i].row ||
          !near(row.targetPx, next[i].targetPx) ||
          !near(row.extraPx ?? 0, next[i].extraPx ?? 0) ||
          !near(row.outsideRowPx ?? 0, next[i].outsideRowPx ?? 0),
      )
    )
      return false
  }
  return previous.cuts.every((cut, i) => {
    const next = current.cuts[i]
    return (
      !cut.regions &&
      !next.regions &&
      !cut.floats.length &&
      !next.floats.length &&
      cut.section === next.section &&
      cut.blank === next.blank &&
      cut.pageNo === next.pageNo &&
      cut.lead.kind === next.lead.kind &&
      cut.lead.block === next.lead.block &&
      cut.lead.row === next.lead.row &&
      (cut.lead.lineOffset === undefined) === (next.lead.lineOffset === undefined) &&
      near(cut.lead.lineOffset ?? 0, next.lead.lineOffset ?? 0) &&
      near(cut.usedPx, next.usedPx) &&
      near(cut.physUsedPx, next.physUsedPx) &&
      (cut.repeatHeader === undefined) === (next.repeatHeader === undefined) &&
      near(cut.repeatHeader?.height ?? 0, next.repeatHeader?.height ?? 0)
    )
  })
}

function windowRowTargets(window: MountedModelWindow, tables: ModelRowFills): RowFillTarget[] {
  const { view, sourceFrom } = window
  const targets: RowFillTarget[] = []
  view.state.doc.forEach((_node, pos) => {
    const fills = tables.get(sourceFrom + pos)
    if (!fills) return
    const table = view.nodeDOM(pos)
    if (!(table instanceof HTMLElement)) throw new Error('Missing table in model window')
    const rows = outerTableRows(table)
    for (const fill of fills) {
      const el = rows[fill.row]
      if (!el)
        throw new Error(`Missing row ${fill.row} of table at source position ${sourceFrom + pos}`)
      targets.push({ el, ...fill })
    }
  })
  return targets
}

/** Replace all fills in this window, including clearing inherited fills. The
 * shared PM row resolver skips DOM-only rows just as it does in the editor. */
export function applyModelRowFills(window: MountedModelWindow, tables: ModelRowFills): void {
  const { view } = window
  const next = rowFillDecorations(view, windowRowTargets(window, tables))
  if (next) view.updateState(view.state.apply(view.state.tr.setMeta(rowFillKey, next)))
}

type Geometry = Awaited<ReturnType<typeof measureModelFlow>>

export interface RowFillLayout {
  document: PmNode
  blocks: readonly BlockBox[]
  rowFills: ModelRowFills
  paint?: ReadonlyMap<number, ModelBlockPaint>
}

function sameMeasuredFills(a?: readonly ModelRowFill[], b?: readonly ModelRowFill[]): boolean {
  if (a === b) return true
  return (
    !!a &&
    !!b &&
    a.length === b.length &&
    a.every((row, i) => {
      const other = b[i]
      return (
        row.row === other.row &&
        row.targetPx === other.targetPx &&
        row.extraPx === other.extraPx &&
        row.outsideRowPx === other.outsideRowPx
      )
    })
  )
}

function sameRowFillWindow(
  source: ModelFlowSource,
  layout: RowFillLayout,
  first: number,
  end: number,
): boolean {
  const offsets = modelBlockOffsets(source.doc)
  const previousOffsets = modelBlockOffsets(layout.document)
  for (let index = first; index < end; index++) {
    const node = source.doc.child(index)
    // The measurement view contains both immediate neighbors. Their nodes
    // and exact decorations must agree, not just the edited table's row key.
    if (
      layout.document.maybeChild(index) !== node ||
      !sameMeasuredFills(
        source.rowFills?.get(offsets[index]),
        layout.rowFills.get(previousOffsets[index]),
      )
    )
      return false
  }
  return true
}

function tableWithMeasuredHeight(table: BlockBox, domHeight: number): BlockBox {
  const updated = { ...table, height: table.height + (domHeight - table.domHeight!), domHeight }
  // The solver must re-evaluate the row geometry at the new page capacity.
  delete updated.tableRows
  delete updated.lineLeadPx
  return updated
}

function tableLineHeight(table: BlockBox): number {
  return (
    table.height -
    (table.spaceAfterPx ?? 0) -
    (table.spaceBeforePx ?? 0) -
    (table.footnoteExtraPx ?? 0)
  )
}

/** Re-read changed native tables. In normal block flow a row height delta
 * translates following blocks without changing their internal layout. A table
 * sharing float/join geometry needs the ordinary bounded measurement pass. */
export async function remeasureModelRowFillTables(
  source: ModelFlowSource,
  previous: Geometry,
  changedPositions: readonly number[],
  previousFills?: ModelRowFills,
  previousLayout?: RowFillLayout,
  provider: 'model' | 'native' = 'native',
): Promise<Geometry | null> {
  source.signal.throwIfAborted()
  if (!changedPositions.length) return previous
  const changed = new Set(changedPositions)
  const targets = previous.blocks.filter(
    (b) => b.sourcePos !== undefined && changed.has(b.sourcePos),
  )
  if (
    targets.length !== changed.size ||
    previous.blocks.some((b) => b.sourcePos === undefined || b.domHeight === undefined) ||
    targets.some((b) => b.sourceKind !== 'table' || b.floated || b.floatTable || b.measureSpan) ||
    previous.floats.some((f) => changed.has(f.sourcePos))
  )
    return null

  const previousOffsets = previousLayout && modelBlockOffsets(previousLayout.document)
  const changedTables = targets.map((table) => {
    const index = modelBlockOrdinal(source.doc, table.sourcePos!)
    if (index === undefined) throw new Error('Table does not belong to the measured document')
    return { table, index, previousPosition: previousOffsets?.[index] }
  })
  const previousTargets = new Set(changedTables.map(({ previousPosition }) => previousPosition))
  const savedTables = new Map(
    previousLayout?.blocks.flatMap((block) =>
      block.sourcePos !== undefined && previousTargets.has(block.sourcePos)
        ? [[block.sourcePos, block] as const]
        : [],
    ),
  )
  const updates = new Map<number, BlockBox>()
  let mounted = false
  try {
    for (const { table, index, previousPosition } of changedTables) {
      source.signal.throwIfAborted()
      const pos = table.sourcePos!
      const projected = layoutTableTracks(
        table,
        source.rowFills?.get(pos) ?? [],
        source.doc.child(index),
        !!source.paint,
      )
      if (projected) {
        const updated = tableWithMeasuredHeight(table, projected.domHeight)
        if (Math.abs(tableLineHeight(updated) - projected.lines.textHeight) < 0.01) {
          updates.set(pos, { ...updated, tableLines: projected.lines })
          if (source.paint) {
            if (projected.projectPaint) source.paint.set(pos, projected.projectPaint)
            else source.paint.delete(pos)
          }
          continue
        }
      }
      if (provider === 'model') return null
      const first = Math.max(0, index - 1)
      const end = Math.min(source.doc.childCount, index + 2)
      const native = source.records?.filledAt(source, index, first, end)
      if (
        native?.block.tableLines &&
        native.block.domHeight !== undefined &&
        native.block.fixedWidthPx === table.fixedWidthPx &&
        !native.block.noteBands &&
        !table.noteBands
      ) {
        const updated = tableWithMeasuredHeight(table, native.block.domHeight)
        if (Math.abs(tableLineHeight(updated) - native.block.tableLines.textHeight) < 0.01) {
          updates.set(pos, { ...updated, tableLines: native.block.tableLines })
          if (source.paint) {
            if (native.paint)
              source.paint.set(pos, rebaseBlockPaint(native.paint, pos - native.position))
            else source.paint.delete(pos)
          }
          continue
        }
      }
      const saved = previousPosition === undefined ? undefined : savedTables.get(previousPosition)
      if (
        previousLayout &&
        previousPosition !== undefined &&
        saved?.tableLines &&
        saved.domHeight !== undefined &&
        saved.fixedWidthPx === table.fixedWidthPx &&
        !saved.noteBands &&
        !table.noteBands &&
        sameRowFillWindow(source, previousLayout, first, end)
      ) {
        const updated = tableWithMeasuredHeight(table, saved.domHeight)
        if (Math.abs(tableLineHeight(updated) - saved.tableLines.textHeight) < 0.01) {
          // Reuse only local DOM geometry. Flow positions below are translated,
          // and the pagination solver still recomputes cuts for this revision.
          if (source.paint) {
            const paint = previousLayout.paint?.get(previousPosition)
            if (paint) source.paint.set(pos, rebaseBlockPaint(paint, pos - previousPosition))
            else source.paint.delete(pos)
          }
          updates.set(pos, { ...updated, tableLines: saved.tableLines })
          continue
        }
      }
      mounted = true
      const window = source.window.render(first, end)
      await source.prepare(window, source.rowFills)
      source.signal.throwIfAborted()
      if (
        previousFills &&
        !rowFillDecorations(window.view, windowRowTargets(window, previousFills))
      )
        continue
      const el = window.view.nodeDOM(pos - window.sourceFrom)
      if (!(el instanceof HTMLElement) || !el.matches('table')) return null
      const bounds = el.getBoundingClientRect()
      const { height: domHeight, width } = bounds
      if (table.fixedWidthPx !== undefined && Math.abs(width - table.fixedWidthPx) > 0.01)
        return null
      const updated = tableWithMeasuredHeight(table, domHeight)
      if (table.noteBands) {
        const offsets = noteRefOffsets(el, 1)
        if (offsets.length !== table.noteBands.length) return null
        updated.noteBands = table.noteBands.map((band, i) => ({ ...band, offset: offsets[i] }))
      }
      let tableInk: readonly DomLineRect[] | undefined
      updated.tableLines = retainNativeTableLines(
        updated,
        el,
        tableLineHeight(updated),
        source.metaOf,
        source.paint && ((ink) => (tableInk = ink)),
      )
      // The filled table replaces the natural table's presentation.
      if (source.paint) {
        const paint = captureModelBlockPaint(window, pos, undefined, bounds, tableInk)
        if (paint) source.paint.set(pos, paint)
        else source.paint.delete(pos)
      }
      updates.set(pos, updated)
      if (source.records && canRetainMeasurement(window.view.dom))
        source.records.rememberFilled(source, index, first, end, {
          position: pos,
          block: updated,
          paint: source.paint?.get(pos),
        })
    }
  } finally {
    if (mounted) source.window.destroy()
  }
  if (!updates.size) return previous

  let shift = 0
  let totalHeight = 0
  let oldHeight = 0
  const shifts: { pos: number; after: number }[] = []
  const blocks = previous.blocks.map((b) => {
    const pos = b.sourcePos!
    const next = updates.get(pos) ?? b
    // Group-independent floats later in the document move with their anchors.
    const block = { ...next, top: b.top + shift }
    if (b.floatBottom !== undefined) block.floatBottom = b.floatBottom + shift
    const padding = (b.leadFoldPx ?? 0) + (b.floatShiftPx ?? 0)
    oldHeight = Math.max(oldHeight, b.top + padding + b.domHeight!)
    totalHeight = Math.max(totalHeight, block.top + padding + next.domHeight!)
    if (next.domHeight !== b.domHeight) {
      shift += next.domHeight! - b.domHeight!
      shifts.push({ pos, after: shift })
    }
    return block
  })
  if (Math.abs(oldHeight - previous.totalHeight) > 0.01) return null
  // The source traversal emits floats in document order, including zero-height
  // wrappers that own no BlockBox.
  let i = 0
  const floats = previous.floats.map((f) => {
    while (i < shifts.length && shifts[i].pos < f.sourcePos) i++
    const dy = i ? shifts[i - 1].after : 0
    return { ...f, top: f.top + (f.pinned ? 0 : dy), anchorTop: f.anchorTop + dy }
  })
  return { ...previous, blocks, totalHeight, floats }
}
