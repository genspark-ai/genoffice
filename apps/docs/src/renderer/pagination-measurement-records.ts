import type { Node as PmNode } from '@tiptap/pm/model'
import type { ModelBlockPaint } from './editor/model-paint-facts'
import type { ModelFlowSource } from './pagination-model'
import { sameLayoutValue } from './pagination-value'
import type { BlockBox } from './pagination-types'

interface Identity {
  nodes: readonly PmNode[]
  facts: unknown
}

export interface NativeWindowRecord {
  /** Indices and PM coordinates describe the window that supplied the record. */
  from: number
  to: number
  originIndex: number
  nextIndex: number
  mountedCount: number
  edge: ReadonlyMap<number, number>
  trailingEdge: ReadonlyMap<number, number>
  blocks: readonly BlockBox[]
  breakIndexes: ReadonlySet<number>
  extent: number
  firstIsTable: boolean
  paint?: ReadonlyMap<number, ModelBlockPaint>
}

export interface FilledTableRecord {
  position: number
  block: BlockBox
  paint?: ModelBlockPaint
}

interface Entry<T> {
  identity: Identity
  value: T
}

/** Native measurements live with the measurement environment, not the
 * publishing revision. Weak keys do not retain discarded document histories.
 * Cache attempts require the entire original mounted context to agree. */
export class MeasurementRecords {
  constructor(private readonly epoch: () => number | undefined = () => 0) {}

  private readonly natural = new WeakMap<PmNode, Entry<NativeWindowRecord>>()
  private readonly filled = new WeakMap<PmNode, Entry<FilledTableRecord>>()

  private identify(source: ModelFlowSource, first: number, end: number): Identity | undefined {
    const epoch = this.epoch()
    if (epoch === undefined) return
    const present = source.window.presentation?.(first, end)
    if (!present || !source.prepare.sectionAt) return
    const nodes: PmNode[] = []
    const inputs: unknown[] = []
    let pos = source.doc.resolve(0).posAtIndex(first, 0)
    for (let i = first; i < end; i++) {
      const node = source.doc.child(i)
      const plan = source.plans?.get(node)
      const { pos: _pos, node: _node, ...local } = plan ?? {}
      const meta = plan?.docxIndex === undefined ? undefined : source.metaOf?.(plan.docxIndex)
      nodes.push(node)
      inputs.push([local, meta, source.prepare.sectionAt(pos), source.rowFills?.get(pos)])
      pos += node.nodeSize
    }
    return {
      nodes,
      facts: [present, inputs, source.marginTopPx, source.hasVertical, !!source.paint, epoch],
    }
  }

  private get<T>(
    map: WeakMap<PmNode, Entry<T>>,
    source: ModelFlowSource,
    index: number,
    first: number,
    end: number,
  ): T | undefined {
    const entry = map.get(source.doc.child(index))
    if (!entry || entry.identity.nodes.length !== end - first) return
    // Compare child identities before resolving presentation or position.
    if (entry.identity.nodes.some((node, i) => source.doc.maybeChild(first + i) !== node)) return
    const current = this.identify(source, first, end)
    if (current && sameLayoutValue(current.facts, entry.identity.facts)) return entry.value
  }

  private set<T>(
    map: WeakMap<PmNode, Entry<T>>,
    source: ModelFlowSource,
    index: number,
    first: number,
    end: number,
    value: T,
  ) {
    const identity = this.identify(source, first, end)
    if (identity) map.set(source.doc.child(index), { identity, value })
  }

  naturalAt(source: ModelFlowSource, index: number) {
    const entry = this.natural.get(source.doc.child(index))
    if (!entry) return
    const record = entry.value
    const leading = record.originIndex === 0 ? 0 : 1
    const trailing = record.mountedCount - (record.nextIndex - record.originIndex) - leading
    const first = index - leading
    const end = first + record.mountedCount
    if (
      first < 0 ||
      end > source.doc.childCount ||
      (first === 0 && index === 0) !== (leading === 0)
    )
      return
    if (!trailing && end !== source.doc.childCount) return
    return this.get(this.natural, source, index, first, end)
  }

  rememberNatural(source: ModelFlowSource, first: number, end: number, value: NativeWindowRecord) {
    this.set(this.natural, source, value.originIndex, first, end, value)
  }

  filledAt(source: ModelFlowSource, index: number, first: number, end: number) {
    return this.get(this.filled, source, index, first, end)
  }

  rememberFilled(
    source: ModelFlowSource,
    index: number,
    first: number,
    end: number,
    value: FilledTableRecord,
  ) {
    this.set(this.filled, source, index, first, end, value)
  }
}

export function canRetainMeasurement(root: HTMLElement): boolean {
  // Resource state, third-party widgets, and active layout transitions cannot
  // be proved from PM content and CSS decoration input identity.
  return (
    !root.querySelector('canvas,video,iframe,object,embed,picture,img[srcset]') &&
    !root.getAnimations?.({ subtree: true }).length &&
    Array.from(root.querySelectorAll('img')).every(
      (image) =>
        image.complete &&
        image.naturalWidth > 0 &&
        image.naturalHeight > 0 &&
        /^(?:data:image\/(?:png|jpeg|gif|webp|avif);|blob:)/i.test(image.currentSrc),
    )
  )
}

export function rebaseBlockPaint(paint: ModelBlockPaint, delta: number): ModelBlockPaint {
  if (!delta) return paint
  return {
    ...paint,
    spans: paint.spans.map((span) => ({
      ...span,
      from: span.from + delta,
      to: span.to + delta,
      through: span.through + delta,
    })),
    table: paint.table && {
      ...paint.table,
      rows: paint.table.rows.map((row) =>
        row.map((cell) =>
          cell.map(
            (range) =>
              range && {
                from: range.from + delta,
                to: range.to + delta,
              },
          ),
        ),
      ),
      rowLeads: paint.table.rowLeads.map((pos) => (pos === undefined ? pos : pos + delta)),
    },
  }
}
