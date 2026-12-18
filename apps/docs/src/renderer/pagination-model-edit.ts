import type { Node as PmNode } from '@tiptap/pm/model'
import { onlyTableSizeChanged } from './editor/table-sizing'
import { modelBlockOffsets } from './editor/model-measure-window'
import type { ModelBlockPaint } from './editor/model-paint-facts'
import { rebaseBlockPaint } from './pagination-measurement-records'
import { measureModelFlow, type ModelFlowSource } from './pagination-model'
import type { BlockPlan } from './pagination-plan'
import type { BlockBox } from './pagination-types'
import { sameLayoutValue } from './pagination-value'
export { sameLayoutValue } from './pagination-value'

type Geometry = Awaited<ReturnType<typeof measureModelFlow>>

/** Unfilled, unsliced natural geometry. Valid only while the same paper,
 * typography and document-wide presentation settings remain in effect. */
export interface ModelLayoutSeed {
  document: PmNode
  flow: Geometry
  paint?: ReadonlyMap<number, ModelBlockPaint>
  /** All row fills were measured on independent tables with translated neighbors. */
  independentTableFills?: true
}

export type LocalFlowInputs = Pick<
  ModelFlowSource,
  'doc' | 'plans' | 'metaOf' | 'hasVertical' | 'marginTopPx'
>

/** Positions rebase after a text edit. Contextual spacing, breaks and metadata must not. */
export function sameLocalFlowInputs(previous: LocalFlowInputs, current: LocalFlowInputs) {
  if (
    previous.doc.childCount !== current.doc.childCount ||
    previous.hasVertical !== current.hasVertical ||
    previous.marginTopPx !== current.marginTopPx ||
    !previous.plans ||
    !current.plans
  )
    return false
  const facts = (source: LocalFlowInputs, node: PmNode) => {
    const plan = source.plans?.get(node)
    if (!plan) return undefined
    const { pos: _pos, node: _node, ...geometry } = plan
    const meta = plan.docxIndex === undefined ? undefined : source.metaOf?.(plan.docxIndex)
    return { geometry, meta }
  }
  for (let i = 0; i < current.doc.childCount; i++) {
    const before = previous.doc.child(i)
    const after = current.doc.child(i)
    const old = facts(previous, before)
    const next = facts(current, after)
    if (
      !sameLayoutValue(old?.meta, next?.meta) ||
      !sameRemeasurePlan(before, after, old?.geometry, next?.geometry)
    )
      return false
  }
  return true
}

type GeometryPlan = Omit<BlockPlan, 'node' | 'pos'>

export function sameRemeasurePlan(
  before: PmNode,
  after: PmNode,
  old: GeometryPlan | undefined,
  next: GeometryPlan | undefined,
): boolean {
  if (sameLayoutValue(old, next)) return true
  if (!old || !next || !onlyTableSizeChanged(before, after)) return false
  const { rowPlan: oldRows, ...oldGeometry } = old
  const { rowPlan: nextRows, ...nextGeometry } = next
  // The edited table is measured again. Row sizing changes its minimum height
  // in the plan; all other inputs, including row break policy, still agree.
  const policy = (rows: GeometryPlan['rowPlan']) => rows?.map(({ minHPt: _minHPt, ...row }) => row)
  return (
    sameLayoutValue(oldGeometry, nextGeometry) && sameLayoutValue(policy(oldRows), policy(nextRows))
  )
}

function textOnly(node: PmNode) {
  let plain = true
  node.forEach((child) => {
    if (!child.isText) plain = false
  })
  return plain
}

function isLocalTableTextEdit(
  old: PmNode,
  doc: PmNode,
  start: number,
  end: { a: number; b: number },
) {
  const before = old.resolve(start)
  const after = doc.resolve(start)
  return (
    before.depth >= 4 &&
    before.depth === after.depth &&
    before.parent.isTextblock &&
    before.parent.sameMarkup(after.parent) &&
    textOnly(before.parent) &&
    textOnly(after.parent) &&
    end.a <= before.end() &&
    end.b <= after.end()
  )
}

function independent(block: BlockBox) {
  return (
    block.domHeight !== undefined &&
    !block.measureSpan &&
    !block.floated &&
    !block.floatTable &&
    block.floatBottom === undefined &&
    block.pageRelVyPx === undefined
  )
}

function sameTocLineApartFromPage(before: PmNode, after: PmNode) {
  if (before.type !== after.type || before.type.name !== 'docProtected') return false
  const old = before.attrs.fieldDisplay
  const next = after.attrs.fieldDisplay
  return (
    old?.kind === 'tocLine' &&
    next?.kind === 'tocLine' &&
    before.eq(
      after.type.create(
        { ...after.attrs, fieldDisplay: { ...next, right: old.right } },
        after.content,
        after.marks,
      ),
    )
  )
}

const near = (a: number, b: number) => Math.abs(a - b) < 0.015

/** Remeasure the changed flow with two complete neighboring blocks per side.
 * The inner witnesses must still agree after translating by the edit's height delta. */
export async function remeasureModelEdit(
  source: ModelFlowSource,
  seed: ModelLayoutSeed,
  grid?: { index: number; pos: number; measuredRows?: number },
) {
  const { doc } = source
  const old = seed.document
  if (doc.childCount !== old.childCount || source.hasVertical || source.rowFills?.size) return
  const start = grid?.pos ?? old.content.findDiffStart(doc.content)
  if (start === null) return undefined
  const index = grid?.index ?? old.resolve(start).index(0)
  const before = old.maybeChild(index)
  const after = doc.maybeChild(index)
  if (!before || !after) return
  const paragraph =
    ['docParagraph', 'paragraph', 'docHeading', 'heading'].includes(before.type.name) &&
    before.sameMarkup(after) &&
    textOnly(before) &&
    textOnly(after)
  const measuredRows = grid?.measuredRows
  const tableResize =
    !paragraph &&
    (measuredRows === undefined
      ? onlyTableSizeChanged(before, after)
      : after.childCount === measuredRows &&
        before.type === after.type &&
        after.content.content.every((row, i) => row === before.child(i)))
  const pos = grid?.pos ?? old.resolve(start).posAtIndex(index, 0)
  let last = index
  let tableTextEdit = false
  if (grid) {
    if (!tableResize || (measuredRows === undefined && before.nodeSize !== after.nodeSize)) return
  } else {
    const tail = old.content.findDiffEnd(doc.content)
    if (!tail) return
    tableTextEdit =
      before.type.spec.tableRole === 'table' &&
      before.sameMarkup(after) &&
      isLocalTableTextEdit(old, doc, start, tail)
    if (paragraph || tableResize || tableTextEdit) {
      if (tail.a > pos + before.nodeSize || tail.b > pos + after.nodeSize) return
    } else {
      if (tail.a !== tail.b || tail.a <= pos) return
      last = old.resolve(tail.a - 1).index(0)
      for (let i = index; i <= last; i++) {
        const previous = old.child(i)
        const next = doc.child(i)
        if (!previous.eq(next) && !sameTocLineApartFromPage(previous, next)) return
      }
    }
  }
  const first = Math.max(0, index - 2)
  const end = Math.min(doc.childCount, last + 3)
  const offsets = modelBlockOffsets(doc)
  const from = offsets[first]
  const to = offsets[end]
  const sizeDelta = doc.content.size - old.content.size
  const editEnd = offsets[last + 1] - sizeDelta
  const prevWindow = seed.flow.blocks.filter(
    (b) => b.sourcePos !== undefined && b.sourcePos >= from && b.sourcePos < to - sizeDelta,
  )
  if (
    prevWindow.length !== end - first ||
    prevWindow.some((b) => !independent(b)) ||
    seed.flow.floats.some((f) => f.sourcePos >= from && f.sourcePos < to - sizeDelta)
  )
    return
  const paint = source.paint && new Map<number, ModelBlockPaint>()
  const sample = await measureModelFlow({
    ...source,
    doc: doc.cut(from, to),
    records: undefined,
    paint,
    window: {
      render: (a, b) => source.window.render(first + a, first + b),
      destroy: () => source.window.destroy(),
    },
  })
  const measured = sample.blocks
  if (
    measured.length !== prevWindow.length ||
    sample.floats.length ||
    measured.some((b) => !independent(b))
  )
    return
  const local = index - first
  const lastLocal = last - first
  const original = prevWindow[local]
  const edited = measured[local]
  if (
    edited.sourcePos !== pos ||
    original.sourcePos !== pos ||
    (paragraph &&
      (!edited.paragraphLines ||
        original.sourceKind !== 'body' ||
        edited.widthPx !== original.widthPx)) ||
    ((tableResize || tableTextEdit) && (!edited.tableLines || original.sourceKind !== 'table'))
  )
    return
  const offset = first === 0 ? 0 : prevWindow[local - 1].top - measured[local - 1].top
  const oldLast = prevWindow[lastLocal]
  const newLast = measured[lastLocal]
  const dy = newLast.top + offset + newLast.domHeight! - oldLast.top - oldLast.domHeight!
  if (
    !near(edited.top + offset, original.top) ||
    !near(newLast.height - oldLast.height, newLast.domHeight! - oldLast.domHeight!)
  )
    return
  for (const i of [local - 1, lastLocal + 1]) {
    if (i < 0 || i >= measured.length) continue
    const previous = prevWindow[i],
      next = measured[i]
    if (
      next.sourcePos !== previous.sourcePos! + (i > local ? sizeDelta : 0) ||
      !near(next.domHeight!, previous.domHeight!) ||
      previous.widthPx !== next.widthPx ||
      previous.fixedWidthPx !== next.fixedWidthPx ||
      !near(next.top + offset, previous.top + (i > local ? dy : 0))
    )
      return
  }
  const replacements = new Map<number, BlockBox>()
  for (let i = local; i <= lastLocal; i++) {
    const previous = prevWindow[i]
    const next = measured[i]
    if (next.sourcePos !== previous.sourcePos) return
    replacements.set(previous.sourcePos!, { ...next, top: next.top + offset })
  }
  let oldHeight = 0
  let totalHeight = 0
  const blocks: BlockBox[] = []
  for (const b of seed.flow.blocks) {
    if (b.sourcePos === undefined || b.domHeight === undefined) return
    const block =
      replacements.get(b.sourcePos) ??
      (b.sourcePos >= editEnd && (dy !== 0 || sizeDelta !== 0)
        ? {
            ...b,
            top: b.top + dy,
            sourcePos: b.sourcePos + sizeDelta,
            ...(b.floatBottom !== undefined && { floatBottom: b.floatBottom + dy }),
          }
        : b)
    oldHeight = Math.max(
      oldHeight,
      b.top + (b.leadFoldPx ?? 0) + (b.floatShiftPx ?? 0) + b.domHeight,
    )
    totalHeight = Math.max(
      totalHeight,
      block.top + (block.leadFoldPx ?? 0) + (block.floatShiftPx ?? 0) + block.domHeight!,
    )
    blocks.push(block)
  }
  if (!near(oldHeight, seed.flow.totalHeight)) return
  const floats = seed.flow.floats.map((f) =>
    f.sourcePos < editEnd
      ? f
      : {
          ...f,
          sourcePos: f.sourcePos + sizeDelta,
          anchorTop: f.anchorTop + dy,
          top: f.top + (f.pinned ? 0 : dy),
        },
  )
  // Solver inputs use block-local ink, including a lone line's top, bottom and
  // replaced-element status. Changed run markup can also affect decorations.
  const matching =
    paragraph &&
    dy === 0 &&
    before.childCount === after.childCount &&
    before.content.content.every((run, i) => run.sameMarkup(after.child(i))) &&
    sameLayoutValue(original, { ...edited, top: original.top })
  if (source.paint && paint) {
    for (const [position, facts] of seed.paint ?? []) {
      if (position < from) source.paint.set(position, facts)
      else if (position >= to - sizeDelta)
        source.paint.set(position + sizeDelta, rebaseBlockPaint(facts, sizeDelta))
    }
    for (const [position, facts] of paint) source.paint.set(position, facts)
  }
  return {
    flow: { ...seed.flow, blocks, floats, totalHeight },
    pos,
    sizeDelta,
    matching,
  }
}
