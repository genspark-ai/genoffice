import type { Node as PmNode } from '@tiptap/pm/model'
import { onlyTableGridChanged } from './editor/table-sizing'
import type { ModelBlockPaint } from './editor/model-paint-facts'
import { rebaseBlockPaint } from './pagination-measurement-records'
import { measureModelFlow, type ModelFlowSource } from './pagination-model'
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
    !current.plans ||
    previous.plans.size !== current.plans.size
  )
    return false
  const facts = (source: LocalFlowInputs, node: PmNode) => {
    const plan = source.plans?.get(node)
    if (!plan) return undefined
    const { pos: _pos, node: _node, ...geometry } = plan
    const meta = plan.docxIndex === undefined ? undefined : source.metaOf?.(plan.docxIndex)
    return [geometry, meta]
  }
  for (let i = 0; i < current.doc.childCount; i++) {
    if (
      !sameLayoutValue(facts(previous, previous.doc.child(i)), facts(current, current.doc.child(i)))
    )
      return false
  }
  return true
}

function textOnly(node: PmNode) {
  let plain = true
  node.forEach((child) => {
    if (!child.isText) plain = false
  })
  return plain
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

const near = (a: number, b: number) => Math.abs(a - b) < 0.015

/** Remeasure one changed block with two complete neighboring blocks per side.
 * The inner witnesses must still agree after translating by the edit's height
 * delta. Only a matching text edit may reuse the already-solved page cuts. */
export async function remeasureModelEdit(source: ModelFlowSource, seed: ModelLayoutSeed) {
  const { doc } = source
  const old = seed.document
  if (doc.childCount !== old.childCount || source.hasVertical || source.rowFills?.size) return
  const start = old.content.findDiffStart(doc.content)
  if (start === null) return undefined
  const index = old.resolve(start).index(0)
  const before = old.maybeChild(index)
  const after = doc.maybeChild(index)
  if (!before || !after) return
  const paragraph =
    ['docParagraph', 'paragraph', 'docHeading', 'heading'].includes(before.type.name) &&
    before.sameMarkup(after) &&
    textOnly(before) &&
    textOnly(after)
  const tableGrid = !paragraph && onlyTableGridChanged(before, after)
  if (!paragraph && !tableGrid) return
  const pos = old.resolve(start).posAtIndex(index, 0)
  const tail = old.content.findDiffEnd(doc.content)
  if (!tail || tail.a > pos + before.nodeSize || tail.b > pos + after.nodeSize) return
  const first = Math.max(0, index - 2)
  const end = Math.min(doc.childCount, index + 3)
  const root = doc.resolve(0)
  const from = root.posAtIndex(first, 0)
  const to = root.posAtIndex(end, 0)
  const sizeDelta = after.nodeSize - before.nodeSize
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
  const original = prevWindow[local]
  const edited = measured[local]
  if (
    edited.sourcePos !== pos ||
    original.sourcePos !== pos ||
    (paragraph &&
      (!edited.paragraphLines ||
        original.sourceKind !== 'body' ||
        edited.widthPx !== original.widthPx)) ||
    (tableGrid && (!edited.tableLines || original.sourceKind !== 'table'))
  )
    return
  const dy = edited.domHeight! - original.domHeight!
  const offset = first === 0 ? 0 : prevWindow[local - 1].top - measured[local - 1].top
  if (!near(edited.top + offset, original.top) || !near(edited.height - original.height, dy)) return
  for (let i = Math.max(0, local - 1); i <= Math.min(measured.length - 1, local + 1); i++) {
    if (i === local) continue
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
  let oldHeight = 0
  let totalHeight = 0
  const blocks: BlockBox[] = []
  for (const b of seed.flow.blocks) {
    if (b.sourcePos === undefined || b.domHeight === undefined) return
    const shifted = b.sourcePos > pos
    const block =
      b === original
        ? { ...edited, top: original.top }
        : shifted
          ? {
              ...b,
              top: b.top + dy,
              sourcePos: b.sourcePos + sizeDelta,
              ...(b.floatBottom !== undefined && { floatBottom: b.floatBottom + dy }),
            }
          : b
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
    f.sourcePos <= pos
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
    tableGrid,
  }
}
