import type { Node as PmNode } from '@tiptap/pm/model'
import type { MountedModelWindow, createModelMeasureWindow } from './editor/model-measure-window'
import { modelBlockOffsets, modelBlockOrdinal } from './editor/model-measure-window'
import { numberedLineRects } from './editor/line-numbers'
import {
  captureModelBlockPaint,
  naturalLeftOf,
  type ModelBlockPaint,
} from './editor/model-paint-facts'
import { CROSS_BLOCK_WRAP, UNBOUNDED_WRAP_SELECTOR } from './editor/settled-measure'
import {
  colWrapRequestsOf,
  fillColWraps,
  prepareLineSampling,
  retainNativeTableLines,
  measureParagraphLines,
  lineSplitPasses,
  sameWraps,
  type DomLineRect,
  type RowTrack,
  type RowTrackInk,
} from './pagination-lines'
import {
  alignJoinedParagraphs,
  applyBlockMeta,
  foldMeasuredSpacing,
  measureBlocks,
} from './pagination-measure'
import type { BlockPlan } from './pagination-plan'
import { blockInlineExtraPx } from './pagination-sections'
import type { ModelRowFills } from './pagination-model-tables'
import { hasIndependentTableTracks, retainTableTracks } from './pagination-table-tracks'
import {
  canRetainMeasurement,
  rebaseBlockPaint,
  type MeasurementRecords,
  type NativeWindowRecord,
} from './pagination-measurement-records'
import {
  retainBlockGeometry,
  type BlockBox,
  type BlockMetaOf,
  type FloatBox,
  type SectionGeom,
  type SliceOutputs,
} from './pagination-types'

/** Inclusive of the two adjacent blocks used for natural margin collapse. */
const MAX_WINDOW_BLOCKS = 66
/** A smaller first window gives a real paper to the viewport before the
 * remaining pagination work. It is part of the same natural flow. */
const OPENING_BLOCKS = 32

export interface ModelFlowSource {
  doc: PmNode
  window: Omit<ReturnType<typeof createModelMeasureWindow>, 'presentation'> &
    Partial<Pick<ReturnType<typeof createModelMeasureWindow>, 'presentation'>>
  records?: MeasurementRecords
  /** Compose page-dependent row heights from retained intrinsic metrics. */
  tableTracks?: boolean
  signal: AbortSignal
  /** Apply this revision's typography, section width and natural measuring state
   * at 100% scale, and wait for any outstanding layout-affecting resources. */
  prepare: ((window: MountedModelWindow, rowFills?: ModelRowFills) => Promise<void>) & {
    sectionAt?(pos: number): number | undefined
  }
  rowFills?: ModelRowFills
  marginTopPx: number
  hasVertical?: boolean
  lineNumbers?: boolean
  plans?: Pick<ReadonlyMap<PmNode, BlockPlan>, 'get'>
  metaOf?: BlockMetaOf
  /** Sink for the revision's natural page projection, not used by output passes. */
  paint?: Map<number, ModelBlockPaint>
}

async function mount(source: ModelFlowSource, first: number, end: number, opening = false) {
  source.signal.throwIfAborted()
  if (!opening) await yieldModelTask()
  source.signal.throwIfAborted()
  const window = source.window.render(
    Math.max(0, first - 1),
    Math.min(source.doc.childCount, end + 1),
  )
  await source.prepare(window, source.rowFills)
  source.signal.throwIfAborted()
  alignJoinedParagraphs(window.view.dom, 1, window.view)
  return window
}

/** Fonts and decoded images may already be ready. Give input and paint a new
 * browser task before mounting the next range of this background measurement. */
async function yieldModelTask() {
  const scheduler = (globalThis as { scheduler?: { yield(): Promise<void> } }).scheduler
  if (scheduler?.yield) return scheduler.yield()
  if (typeof MessageChannel === 'undefined')
    return new Promise<void>((resolve) => setTimeout(resolve, 0))
  return new Promise<void>((resolve) => {
    const channel = new MessageChannel()
    channel.port1.onmessage = () => {
      channel.port1.close()
      channel.port2.close()
      resolve()
    }
    channel.port2.postMessage(null)
  })
}

/** A source position maps to its immediate child of this measurement root, even
 * when a custom node view owns the representation of the model node. */
function windowElements(window: MountedModelWindow, first: number) {
  const nodes = new Map<
    HTMLElement,
    {
      node: PmNode
      pos: number
      index: number
      style: CSSStyleDeclaration
      rect: DOMRect
      visible: boolean
    }
  >()
  window.view.state.doc.forEach((node, pos, index) => {
    const el = window.view.nodeDOM(pos)
    if (!(el instanceof HTMLElement)) return
    const style = getComputedStyle(el)
    nodes.set(el, {
      node,
      pos: window.sourceFrom + pos,
      index: first + index,
      style,
      rect: el.getBoundingClientRect(),
      visible: style.display !== 'none' && el.getClientRects().length > 0,
    })
  })
  return nodes
}

type MeasureSpan = NonNullable<BlockBox['measureSpan']>

function createsFormattingContext(css: CSSStyleDeclaration): boolean {
  return (
    (!!css.cssFloat && css.cssFloat !== 'none') ||
    /^(absolute|fixed)$/.test(css.position) ||
    /flow-root|inline-block|flex|grid|table/.test(css.display) ||
    [css.overflowX, css.overflowY].some((value) => /^(auto|scroll|hidden)$/.test(value)) ||
    /(?:^|\s)(?:layout|paint|content|strict)(?:\s|$)/.test(css.contain)
  )
}

/** A floated ::first-letter has no DOM box. Let the browser clear its actual
 * margin edge, then remove the probe before measuring any source block. */
function clearedFloatBottom(el: HTMLElement): number {
  const probe = el.ownerDocument.createElement('div')
  probe.style.cssText = 'all:initial;display:block;clear:both;visibility:hidden;height:0'
  el.after(probe)
  try {
    return probe.getBoundingClientRect().top
  } finally {
    probe.remove()
  }
}

/** Consecutive source blocks that must share a browser formatting context.
 * CSS floats narrow line boxes to their bottom margin edge (CSS 2.2 §9.5).
 * A tracked paragraph-mark deletion can join across fully deleted paragraphs. */
function measurementSpans(nodes: ReturnType<typeof windowElements>, windowEnd: number) {
  const spans: MeasureSpan[] = []
  let active: MeasureSpan | undefined
  let floatBottom = -Infinity
  let joinPending = false
  for (const [el, { index, style, visible, rect }] of nodes) {
    const clears = visible && style.clear === 'both'
    const joined = joinPending && (!visible || el.classList.contains('doc-para-join-tail'))
    const beside =
      active &&
      (!visible ||
        rect.top < floatBottom ||
        (rect.top === floatBottom && (clears || createsFormattingContext(style))))
    if (active && (joined || beside)) active.end = index + 1
    else {
      active = undefined
      floatBottom = -Infinity
    }
    if (clears) floatBottom = -Infinity
    if (visible) joinPending = el.classList.contains('doc-para-join-head')
    let bottom = -Infinity
    const recordFloat = (box: Element, css: CSSStyleDeclaration) => {
      if (!css.cssFloat || css.cssFloat === 'none' || css.display === 'none') return
      const bounds = box === el ? rect : box.getBoundingClientRect()
      if (bounds.height > 0)
        bottom = Math.max(bottom, bounds.bottom + (parseFloat(css.marginBottom) || 0))
    }
    if (visible) {
      recordFloat(el, style)
      // A cell and a band host contain their own float. Neither affects a later body block.
      for (const box of el.querySelectorAll(
        `${CROSS_BLOCK_WRAP}, .doc-inline-img--band-offset, [style*="float:" i]`,
      )) {
        if (box.closest('td, th, .doc-band-host')) continue
        let parent = box.parentElement
        while (parent) {
          const css = parent === el ? style : getComputedStyle(parent)
          // These ancestors establish a separate block formatting context.
          if (createsFormattingContext(css)) break
          if (parent === el) {
            recordFloat(box, getComputedStyle(box))
            break
          }
          parent = parent.parentElement
        }
      }
      if (el.matches(UNBOUNDED_WRAP_SELECTOR)) bottom = Math.max(bottom, clearedFloatBottom(el))
    }
    if (bottom > -Infinity || joinPending) {
      if (!active) {
        active = { first: index, end: index + 1 }
        spans.push(active)
      }
      floatBottom = Math.max(floatBottom, bottom)
    }
  }
  if (active && joinPending) active.end = windowEnd
  return spans.filter((span) => span.end > span.first + 1)
}

export interface MeasuredModelFlow {
  blocks: BlockBox[]
  totalHeight: number
  floats: Array<Omit<FloatBox, 'el'> & { sourcePos: number }>
  sectBreaks: Set<number>
}

function finishSpacing(blocks: BlockBox[], firstIsTable: boolean) {
  foldMeasuredSpacing(blocks, firstIsTable)
  for (const block of blocks) block.height += block.footnoteExtraPx ?? 0
}

/** A contiguous natural-flow range with complete float and joined-paragraph
 * dependencies at its trailing boundary. Used by pagination and standalone HTML. */
export async function readNaturalModelWindow(
  source: ModelFlowSource,
  first: number,
  extendCoupledRange = false,
  opening = false,
  resumeAt?: number,
) {
  const size = source.doc.childCount
  const standardCapacity = opening ? OPENING_BLOCKS : MAX_WINDOW_BLOCKS - 2
  let capacity = resumeAt === undefined ? standardCapacity : resumeAt - first
  if (capacity < 1 || capacity > standardCapacity + (first === 0 && !opening ? 1 : 0))
    capacity = standardCapacity
  while (true) {
    let end = Math.min(size, first + capacity)
    if (end + 1 === size && (resumeAt === undefined || capacity === standardCapacity)) end = size
    const window = await mount(source, first, end, opening)
    const mountedFirst = Math.max(0, first - 1)
    const nodes = windowElements(window, mountedFirst)
    const spans = measurementSpans(nodes, mountedFirst + window.view.state.doc.childCount)
    const crossing = spans.find((span) => span.first < end && span.end > end)
    if (crossing) {
      if (capacity < standardCapacity && resumeAt !== undefined) {
        capacity = standardCapacity
        continue
      }
      if (opening && crossing.first === first && capacity < MAX_WINDOW_BLOCKS - 2) {
        capacity = MAX_WINDOW_BLOCKS - 2
        continue
      }
      if (first === 0 && crossing.first === first && capacity === MAX_WINDOW_BLOCKS - 2) {
        capacity++
        continue
      }
      if (extendCoupledRange && crossing.first <= first) {
        capacity += MAX_WINDOW_BLOCKS - 2
        continue
      }
      if (crossing.first <= first)
        throw new Error(
          `No independent boundary for the float or joined paragraph at source block ${crossing.first} within the ${MAX_WINDOW_BLOCKS}-block measurement window`,
        )
      end = crossing.first
    }
    return { window, end, mountedFirst, nodes, spans }
  }
}

/** Borrowed only while the measurement checkpoint is awaited. */
export interface PreparedModelWindow {
  first: number
  mounted: MountedModelWindow
}

type WindowRead = Awaited<ReturnType<typeof readNaturalModelWindow>>

/** Capture each native window in its own coordinate space. Composition owns
 * flow offsets and the current PM positions, never the window's DOM. */
function measureNativeWindow(
  source: ModelFlowSource,
  read: WindowRead,
  first: number,
  hasPrior: boolean,
) {
  const { window, end, mountedFirst, nodes, spans } = read
  const pm = window.view.dom
  const naturalLeft = source.paint && naturalLeftOf(window)
  const origin = pm.getBoundingClientRect().top + source.marginTopPx
  const measured = measureBlocks(
    pm,
    origin,
    1,
    (el) => {
      const entry = nodes.get(el)
      return entry && source.plans?.get(entry.node)
    },
    false,
    undefined,
    'window',
  )
  const positions: number[] = []
  window.view.state.doc.forEach((_node, pos) => positions.push(window.sourceFrom + pos))
  const from = positions[first - mountedFirst]
  const to = positions[end - mountedFirst] ?? window.sourceTo
  const edge = new Map<number, number>()
  const trailingEdge = new Map<number, number>()
  for (const { pos, visible, rect } of nodes.values()) if (visible) edge.set(pos, rect.top - origin)
  for (const pos of positions.slice(Math.max(0, end - mountedFirst - 1), end - mountedFirst + 1)) {
    const top = edge.get(pos)
    if (top !== undefined) trailingEdge.set(pos, top)
  }

  const live: BlockBox[] = []
  let extent = -Infinity
  let firstIsTable = false
  for (const block of measured.blocks) {
    const el = block.el!
    const entry = nodes.get(el)
    if (!entry && el.matches('.doc-anchor-line.ProseMirror-widget')) {
      // The line belongs to the floating picture preceding the widget. Its
      // box affects flow, but it has no authored position of its own.
      const end = window.view.posAtDOM(el, 0)
      const owner = window.view.state.doc.resolve(end).nodeBefore
      if (owner?.type.name === 'docProtected' && owner.attrs.anchorLine) {
        const ownerPos = window.sourceFrom + end - owner.nodeSize
        if (ownerPos >= from && ownerPos < to) extent = Math.max(extent, block.top + block.height)
        continue
      }
    }
    if (!entry) throw new Error('Measured block has no source position')
    const { pos, style, index: ordinal } = entry
    if (pos < from || pos >= to) continue
    block.marginAfterPx = parseFloat(style.marginBottom) || 0
    if (source.hasVertical && !block.floated) block.inlineExtraPx = blockInlineExtraPx(el)
    if (!hasPrior && !live.length) firstIsTable = el.matches('table') || !!el.querySelector('table')
    else block.marginBeforePx ??= parseFloat(style.marginTop) || 0
    block.sourcePos = pos
    const span = spans.find((candidate) => candidate.first <= ordinal && candidate.end > ordinal)
    if (span) block.measureSpan = span
    extent = Math.max(extent, block.top + (block.floatShiftPx ?? 0) + block.height)
    live.push(block)
  }
  const floats: MeasuredModelFlow['floats'] = []
  for (const { el, ...box } of measured.floats) {
    let owner: HTMLElement | null = el
    while (owner && !nodes.has(owner)) owner = owner.parentElement
    const pos = owner && nodes.get(owner)?.pos
    if (pos != null && pos >= from && pos < to) floats.push({ ...box, sourcePos: pos })
  }
  applyBlockMeta(live, source.metaOf, 1)
  const paint = source.paint && new Map<number, ModelBlockPaint>()
  const blocks = live.map((block) => {
    const record = retainBlockGeometry(block)
    let tableInk: readonly DomLineRect[] | undefined
    let tracks: readonly RowTrack[] | undefined
    let trackInk: readonly RowTrackInk[] | undefined
    if (
      record.sourceKind === 'body' &&
      record.lineSampleKind !== 'atomic' &&
      !block.el!.querySelector('tr')
    ) {
      const { node, pos } = nodes.get(block.el!)!
      record.paragraphLines = measureParagraphLines(
        block.el!,
        1,
        undefined,
        node.isTextblock
          ? (anchor) =>
              window.view.posAtDOM(anchor.node, anchor.charOffset, -1) + window.sourceFrom - pos
          : undefined,
      )
      if (source.lineNumbers && node.isTextblock && !block.floated) {
        const el = block.el!
        const top = nodes.get(el)!.rect.top
        const meta = block.docxIndex === undefined ? undefined : source.metaOf?.(block.docxIndex)
        record.numberedLines = numberedLineRects(el, meta).map((line) => [
          line.top - top,
          line.bottom - top,
        ])
      }
    }
    record.height -= record.footnoteExtraPx ?? 0
    if (
      record.sourceKind === 'table' &&
      !record.measureSpan &&
      !record.floatTable &&
      block.el!.matches('table')
    ) {
      record.tableLines = retainNativeTableLines(
        record,
        block.el!,
        record.height,
        source.metaOf,
        paint &&
          ((ink) => {
            tableInk = ink
          }),
        source.tableTracks && !source.rowFills?.size && hasIndependentTableTracks(block.el!)
          ? (value, ink) => {
              trackInk = ink
              tracks = value
            }
          : undefined,
      )
    }
    let facts: ModelBlockPaint | undefined
    if (paint && naturalLeft !== undefined && !record.measureSpan && !record.floated) {
      const entry = nodes.get(block.el!)!
      facts = captureModelBlockPaint(window, entry.pos, naturalLeft, entry.rect, tableInk)
      if (facts) paint.set(entry.pos, facts)
    }
    if (tracks)
      retainTableTracks(record, window.view, block.el as HTMLTableElement, tracks, trackInk, facts)
    return record
  })
  const record: NativeWindowRecord = {
    from,
    to,
    originIndex: first,
    nextIndex: end,
    mountedCount: positions.length,
    edge,
    trailingEdge,
    blocks,
    breakIndexes: measured.sectBreaks,
    extent,
    firstIsTable,
    paint,
  }
  return {
    record,
    floats,
    independent:
      !spans.length &&
      !measured.floats.length &&
      !!blocks.length &&
      !blocks.some((b) => b.floated || b.floatTable) &&
      canRetainMeasurement(pm),
  }
}

export async function measureModelFlow(
  source: ModelFlowSource,
  checkpoint?: (
    flow: MeasuredModelFlow,
    sourceTo: number,
    prepared?: PreparedModelWindow,
  ) => Promise<void>,
  { opening = false }: { opening?: boolean } = {},
): Promise<MeasuredModelFlow> {
  const blocks: BlockBox[] = []
  const floats: MeasuredModelFlow['floats'] = []
  const sectBreaks = new Set<number>()
  const size = source.doc.childCount
  const cache = !source.rowFills?.size ? source.records : undefined
  const positions = modelBlockOffsets(source.doc)
  let previousEdge = new Map<number, number>()
  let totalHeight = 0
  let firstIsTable = false
  let nextCheckpoint = 2 * (MAX_WINDOW_BLOCKS - 2)
  try {
    for (let first = 0; first < size;) {
      source.signal.throwIfAborted()
      const firstPaper = !!checkpoint && opening && first === 0 && size > MAX_WINDOW_BLOCKS - 2
      let record = !firstPaper ? cache?.naturalAt(source, first) : undefined
      let read: WindowRead | undefined
      let readFloats: MeasuredModelFlow['floats'] = []
      if (!record) {
        let resumeAt: number | undefined
        if (cache && !firstPaper) {
          // Keep a valid downstream window aligned to its unchanged children
          // instead of shifting every boundary after an insertion or deletion.
          for (
            let next = first + 1;
            next <= Math.min(first + MAX_WINDOW_BLOCKS - (first === 0 ? 1 : 2), size - 1);
            next++
          ) {
            if (cache.naturalAt(source, next)) {
              resumeAt = next
              break
            }
          }
        }
        read = await readNaturalModelWindow(source, first, false, firstPaper, resumeAt)
        const fresh = measureNativeWindow(source, read, first, blocks.length > 0)
        record = fresh.record
        readFloats = fresh.floats
        if (cache && fresh.independent && (first === 0 || blocks.length > 0))
          cache.rememberNatural(
            source,
            read.mountedFirst,
            read.mountedFirst + record.mountedCount,
            record,
          )
      }
      const from = read ? record.from : positions[first]
      const posDelta = from - record.from
      const end = first + record.nextIndex - record.originIndex
      const to = record.to + posDelta
      let offset: number | undefined = first === 0 ? 0 : undefined
      // A hidden section mark has no client rect and cannot be a flow origin.
      for (const [pos, top] of record.edge) {
        const here = pos + posDelta
        const previous = previousEdge.get(here)
        if (previous !== undefined && (offset === undefined || here === from))
          offset = previous - top
      }
      if (offset === undefined)
        throw new Error('No common layout position between measurement windows')
      previousEdge = new Map(
        [...record.trailingEdge].map(([pos, top]) => [pos + posDelta, top + offset]),
      )
      for (const index of record.breakIndexes) sectBreaks.add(index)
      if (!blocks.length && record.blocks.length) firstIsTable = record.firstIsTable
      if (record.blocks.length) totalHeight = Math.max(totalHeight, record.extent + offset)
      for (const b of record.blocks) {
        blocks.push({
          ...b,
          top: b.top + offset,
          sourcePos: b.sourcePos! + posDelta,
          ...(b.floatBottom !== undefined && { floatBottom: b.floatBottom + offset }),
        })
      }
      for (const f of readFloats)
        floats.push({
          ...f,
          top: f.top + (f.pinned ? 0 : offset),
          anchorTop: f.anchorTop + offset,
        })
      if (source.paint && record.paint)
        for (const [pos, facts] of record.paint)
          source.paint.set(pos + posDelta, rebaseBlockPaint(facts, posDelta))
      first = end
      if (checkpoint && (firstPaper || end >= nextCheckpoint) && end < size) {
        if (!firstPaper || end >= nextCheckpoint) nextCheckpoint = end * 2
        const snapshot = blocks.map((block) => ({ ...block }))
        finishSpacing(snapshot, firstIsTable)
        await checkpoint(
          {
            blocks: snapshot,
            totalHeight,
            floats: floats.map((f) => ({ ...f })),
            sectBreaks: new Set(sectBreaks),
          },
          to,
          read && { first: read.mountedFirst, mounted: read.window },
        )
        source.signal.throwIfAborted()
      }
    }
  } finally {
    source.window.destroy()
  }
  finishSpacing(blocks, firstIsTable)
  return { blocks, totalHeight, floats, sectBreaks }
}

/** Only requested source blocks are remounted. Adjacent requests share a view;
 * the authoritative records never retain the element after sampling. */
export async function sliceModelFlow(
  source: ModelFlowSource,
  blocks: BlockBox[],
  geoms: SectionGeom[],
  totalHeight: number,
  out: SliceOutputs,
  range?: Parameters<typeof lineSplitPasses>[5],
) {
  const passes = lineSplitPasses(blocks, geoms, totalHeight, out, undefined, range)
  const sampledAtCapacity = new Map<BlockBox, number>()
  let mounted = false
  try {
    let pass = passes.next()
    while (!pass.done) {
      source.signal.throwIfAborted()
      const { slices } = pass.value
      const sampling = prepareLineSampling(
        out.stoppedAtSection ? blocks.slice(0, range?.stopBefore) : blocks,
        geoms,
        slices,
        out.lineRequests,
        sampledAtCapacity,
        !!range?.start,
      )
      let changed = sampling.fillRetained()
      const targets = new Set(sampling.candidateIndexes())
      const wraps = colWrapRequestsOf(blocks, slices, geoms, out)
      const byIndex = new Map<number, typeof wraps>()
      for (const request of wraps) {
        const i = blocks.findIndex(
          (b) => b.sourcePos !== undefined && Math.abs(b.top - request.blockTop) < 0.5,
        )
        if (i < 0 || blocks[i].colWraps?.some((table) => sameWraps(table, request))) continue
        const requests = byIndex.get(i) ?? []
        requests.push(request)
        byIndex.set(i, requests)
        targets.add(i)
      }
      const indexes = [...targets].sort((a, b) => a - b)
      for (let start = 0; start < indexes.length;) {
        const sourceIndex = (i: number) => {
          const pos = blocks[indexes[i]].sourcePos
          const index = pos === undefined ? undefined : modelBlockOrdinal(source.doc, pos)
          if (index === undefined) throw new Error('Pagination block has no position in this model')
          return index
        }
        const spanOf = (i: number) => {
          const index = sourceIndex(i)
          return blocks[indexes[i]].measureSpan ?? { first: index, end: index + 1 }
        }
        let { first, end: sourceEnd } = spanOf(start)
        let end = start + 1
        // Do not remount long gaps just to fill a nominal batch.
        while (end < indexes.length) {
          const next = spanOf(end)
          if (next.first > sourceEnd + 1) break
          const unionFirst = Math.min(first, next.first)
          const unionEnd = Math.max(sourceEnd, next.end)
          if (
            Math.min(source.doc.childCount, unionEnd + 1) - Math.max(0, unionFirst - 1) >
            MAX_WINDOW_BLOCKS
          )
            break
          first = unionFirst
          sourceEnd = unionEnd
          end++
        }
        mounted = true
        const window = await mount(source, first, sourceEnd)
        const selected = new Set(indexes.slice(start, end))
        try {
          for (const i of selected) {
            const el = window.view.nodeDOM(blocks[i].sourcePos! - window.sourceFrom)
            if (!(el instanceof HTMLElement))
              throw new Error('Missing model block during pagination sampling')
            blocks[i].el = el
          }
          if (sampling.fill(1, source.metaOf, selected)) changed = true
          const requests = [...selected].flatMap((i) => byIndex.get(i) ?? [])
          if (fillColWraps(blocks, requests, 1)) changed = true
        } finally {
          for (const i of selected) delete blocks[i].el
        }
        start = end
      }
      pass = passes.next(changed)
    }
    return pass.value
  } finally {
    if (mounted) source.window.destroy()
  }
}
