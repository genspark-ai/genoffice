import { Extension } from '@tiptap/core'
import { Plugin, PluginKey, type EditorState, type Transaction } from '@tiptap/pm/state'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import type { EditorView } from '@tiptap/pm/view'
import type { LineAnchor } from '../pagination'
import type { RowFillPatch } from '../pagination-types'
import { rangeSlot } from '../dom-range'
import { stripResizeChrome } from './table-resize-cursor'
import { additiveParagraphSpacing, autoLineMultOf } from '../line-metrics'
import type { PlanOf } from '../pagination-plan'
import {
  flowOffsetAt,
  learnGapFlowTops,
  pagePaperEdges,
  pageReaderShadow,
  topPushAt,
  type FlowCarry,
  type GapLedgerEntry,
  type PageCut,
} from '../pagination-cuts'
import { pageOfY as pageOfCut } from '../pagination-slices'
import { TopLevelPositions } from './top-level-pos'
import { unobserved } from './unobserved'
import { sectionNoteSlot } from './section-endnotes'
import { appliedFloatShift, floatShiftTarget, layoutHealth, writeFloatShift } from './layout-health'

const anchorRange = rangeSlot()

const key = new PluginKey<DecorationSet>('paginationGaps')

/** where the page gaps stand in the document, ascending */
export function pageGapPositions(state: EditorState): number[] {
  const gaps = key.getState(state)?.find(undefined, undefined, (spec) => spec.gapKind != null)
  return (gaps ?? []).map((d) => d.from).sort((x, y) => x - y)
}

/**
 * The decoration metas of one pagination pass, dispatched as a single
 * transaction. Each dispatch is a view update whose next DOM read forces a
 * whole-document layout, so four dispatches per pass cost four layouts.
 */
export class LayoutBatch {
  private readonly metas: Array<[PluginKey | string, unknown]> = []
  private readonly after: Array<() => void> = []

  constructor(private readonly view: EditorView) {}

  set(key: PluginKey | string, value: unknown): void {
    this.metas.push([key, value])
  }

  /** DOM-only work that must follow the dispatch */
  then(fn: () => void): void {
    this.after.push(fn)
  }

  commit(): void {
    // ---- diagnostic (GOAL 22): commit stage attribution ----
    const t0 = performance.now()
    let buildMs = 0
    let dispatchMs = 0
    const afterList: number[] = []
    if (this.metas.length > 0) {
      let tr = this.view.state.tr.setMeta('addToHistory', false)
      for (const [k, v] of this.metas) tr = tr.setMeta(k, v)
      const tBuild = performance.now()
      buildMs = Math.round(tBuild - t0)
      this.view.dispatch(tr)
      const tDispatch = performance.now()
      dispatchMs = Math.round(tDispatch - tBuild)
      for (const fn of this.after) {
        const ta = performance.now()
        fn()
        afterList.push(Math.round(performance.now() - ta))
      }
    } else {
      for (const fn of this.after) {
        const ta = performance.now()
        fn()
        afterList.push(Math.round(performance.now() - ta))
      }
    }
    if (typeof window !== 'undefined') {
      const d = ((window as unknown as { __lbDiag?: Array<Record<string, unknown>> }).__lbDiag ??=
        [])
      d.push({
        buildMs,
        dispatchMs,
        afterList,
        metas: this.metas.map(([k]) =>
          typeof k === 'string'
            ? k
            : String((k as { name?: unknown }).name ?? (k as { key?: unknown }).key ?? k),
        ),
      })
    }
    // ---------------------------------------------------------------------------
  }
}

/**
 * Always-on pagination in the canvas: renders a "page gap" widget before each
 * page-leading block (previous page's bottom margin + gray inter-page band +
 * next page's top margin). Decorations are visual only; document content and
 * saving are unaffected. Positions are driven by App's pagination measurement;
 * gaps map along transactions while editing and are rebuilt wholesale after a debounce.
 */
export const PaginationGapsExtension = Extension.create({
  name: 'paginationGaps',

  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, set) {
            const next = tr.getMeta(key) as DecorationSet | undefined
            if (next) return next
            let removed: Set<unknown> | null = null
            const mapped = set.map(tr.mapping, tr.doc, {
              onRemove: (spec) => (removed ??= new Set()).add(spec),
            })
            if (!removed) return mapped
            const kept = keptGaps(set, mapped, removed, tr)
            return kept.length > 0 ? mapped.add(tr.doc, kept) : mapped
          },
        },
        props: {
          decorations(state) {
            return key.getState(state)
          },
        },
      }),
    ]
  },
})

/** a page gap widget's spec: what keptGaps needs to put it back */
interface GapWidgetSpec {
  side: number
  key: string
  gapKind: GapKind
  toDOM: () => HTMLElement
  /** a block gap drawn mid-paragraph (its page-leading paragraph was joined
   *  into the one before) */
  inlineDOM?: () => HTMLElement
  stopEvent: (event: Event) => boolean
}

/**
 * An open header or footer is an editor inside the gap. What it leaves to the browser, like
 * Backspace, must not reach the body, which would act on its own selection.
 */
const inOpenStrip = (event: Event): boolean =>
  !!(event.target as Element | null)?.closest?.('.page-hf-editor')

/** deleted characters around a break beyond which it is left to the next pass */
const KEEP_GAP_MAX_DELETED = 200

/**
 * The page gaps a transaction's mapping dropped that stay, at their mapped
 * position, until the next pass places them. A widget goes when the character
 * on its side is deleted: a backspace at the start of a page dropped the break
 * and ran the two pages' text together until the pass ~300 ms later. A break
 * whose surrounding text is cut by only a few lines still stands; a longer
 * cut moves whole pages and drops it as before. A block gap whose paragraph
 * was joined into the one before stays at the join as a mid-paragraph gap.
 */
function keptGaps(
  old: DecorationSet,
  mapped: DecorationSet,
  removed: Set<unknown>,
  tr: Transaction,
): Decoration[] {
  const taken = new Set(
    mapped.find(undefined, undefined, (spec) => spec.gapKind != null).map((d) => d.from),
  )
  const out: Decoration[] = []
  for (const d of old.find(undefined, undefined, (spec) => removed.has(spec))) {
    const spec = d.spec as Partial<GapWidgetSpec>
    if ((spec.gapKind !== 'block' && spec.gapKind !== 'inline') || !spec.toDOM) continue
    let p = d.from
    let deleted = 0
    for (const map of tr.mapping.maps) {
      map.forEach((oldStart, oldEnd) => {
        if (oldStart <= p && p <= oldEnd) deleted += oldEnd - oldStart
      })
      p = map.map(p, -1)
    }
    if (deleted > KEEP_GAP_MAX_DELETED || taken.has(p)) continue
    const $p = tr.doc.resolve(p)
    let widget: Decoration | null = null
    if ($p.depth === 0) {
      if (spec.gapKind === 'block') widget = Decoration.widget(p, spec.toDOM, spec)
    } else if ($p.parent.inlineContent) {
      if (spec.gapKind === 'inline') widget = Decoration.widget(p, spec.toDOM, spec)
      else if (spec.inlineDOM) {
        // a distinct key: the block gap's DOM must not be reused inside the text
        const joined: GapWidgetSpec = {
          side: -1,
          key: `${spec.key}-joined`,
          gapKind: 'inline',
          toDOM: spec.inlineDOM,
          stopEvent: inOpenStrip,
        }
        widget = Decoration.widget(p, joined.toDOM, joined)
      }
    }
    if (!widget) continue
    taken.add(p)
    out.push(widget)
  }
  return out
}

const rowFillKey = new PluginKey<DecorationSet>('paginationRowFills')

/**
 * Split declared-height table rows: node decorations stretching the tr to the
 * engine's target height (Word re-honors an atLeast trHeight on the continuation
 * page fragment). Separate from the page-gap set: the pagination preview clears
 * the gaps while measuring, but these heights are real layout that must persist.
 */
export const RowFillsExtension = Extension.create({
  name: 'paginationRowFills',
  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key: rowFillKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, set) {
            const next = tr.getMeta(rowFillKey) as DecorationSet | undefined
            if (next) return next
            return set.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return rowFillKey.getState(state)
          },
        },
      }),
    ]
  },
})

/** The fill renders an integer CSS height, so the stored extra is measured
 *  against that rounded height: the next pass recovers the natural height
 *  exactly instead of drifting by the rounding remainder every remeasure. */
export function rowFillAttrs(
  targetPx: number,
  extraPx = 0,
  gapPx = 0,
  padPx?: number,
): {
  style: string
  'data-row-fill': '1'
  'data-split-extra'?: string
  'data-split-pad'?: string
} {
  // the target is a row pitch (tr top to tr top, table edge for an edge row): the
  // part outside the tr box would otherwise be added once per pass
  const h = Math.round(targetPx - gapPx)
  const extra = extraPx > 0 ? h + gapPx - (targetPx - extraPx) : 0
  // data-row-fill: the fill belongs to the row's last fragment, so its cells
  // align to the top (styles.css) instead of centering the whole row's content
  return {
    style: `height:${h}px`,
    'data-row-fill': '1',
    ...(extra > 0 ? { 'data-split-extra': extra.toFixed(1) } : {}),
    ...(extra > 0 && padPx !== undefined ? { 'data-split-pad': padPx.toFixed(1) } : {}),
  }
}

/** the canvas zoom as applied to the `.doc-zoom` host (its inline `zoom`), not
 *  the React state a closure captured: a pass that measures the DOM at factor 1
 *  while the host is still zoomed lands every split-row fill in zoomed px */
export function canvasZoomOf(zoomEl: { style: { zoom: string } } | null, fallback: number): number {
  if (!zoomEl) return fallback
  const z = parseFloat(zoomEl.style.zoom || '1')
  return Number.isFinite(z) && z > 0 ? z : 1
}

/** the part of a row's measured pitch its tr box does not hold: the vertical
 *  border-spacing of a separate-borders table, or, in a collapsed one, the outer
 *  half border between an edge row and the table box */
export function rowGapPx(tr: Element, zoomFactor = 1): number {
  const table = tr.closest('table')
  if (!table) return 0
  const cs = getComputedStyle(table)
  if (cs.borderCollapse === 'separate') {
    const parts = cs.borderSpacing.split(' ')
    return parseFloat(parts[1] ?? parts[0]) || 0
  }
  const rows = Array.from(table.querySelectorAll('tr')).filter(
    (r) =>
      r.closest('table') === table &&
      !r.classList.contains('page-gap') &&
      !r.classList.contains('page-repeat-header'),
  )
  const box = table.getBoundingClientRect()
  const row = tr.getBoundingClientRect()
  let gap = 0
  if (rows[0] === tr) gap += row.top - box.top
  if (rows[rows.length - 1] === tr) gap += box.bottom - row.bottom
  return Math.max(0, gap) / zoomFactor
}

/** Identity of a pass's applied row fills: a change re-lays out the table (the
 *  filled tr grows), so the slices computed from the pre-fill DOM are stale and
 *  the pass must run once more; equal signatures end the chain. `tableKeyOf`
 *  names the owning table stably (its element), so a fill that only moved
 *  with the flow above it (blockTop changed, same row and target) is not a
 *  change: the applied decoration already holds the same correction on the
 *  same row. Without it the block's virtual top stands in for the identity. */
export function rowFillsSig(
  fills: readonly RowFillPatch[],
  tableKeyOf?: (fill: RowFillPatch) => string | number | undefined,
): string {
  return fills
    .map((f) => {
      const key = tableKeyOf?.(f)
      const id = key === undefined ? Math.round(f.blockTop) : `t${key}`
      return `${id}:${f.row}:${Math.round(f.targetPx)}:${Math.round(f.extraPx ?? 0)}`
    })
    .join(',')
}

/** Apply/replace the split-row height patches (an empty list clears them). */
export function setRowFills(
  view: EditorView,
  fills: Array<{ el: Element; targetPx: number; extraPx?: number; padPx?: number }>,
  batch?: LayoutBatch,
  zoomFactor = 1,
): void {
  const decos: Decoration[] = []
  for (const [i, fill] of fills.entries()) {
    const attrs = rowFillAttrs(
      fill.targetPx,
      fill.extraPx,
      rowGapPx(fill.el, zoomFactor),
      fill.padPx,
    )
    try {
      const $inside = view.state.doc.resolve(view.posAtDOM(fill.el, 0))
      for (let d = $inside.depth; d > 0; d--) {
        if ($inside.node(d).type.name !== 'docTableRow') continue
        decos.push(
          Decoration.node($inside.before(d), $inside.after(d), attrs, {
            key: `row-fill-${i}-${attrs.style}-${attrs['data-split-extra'] ?? ''}-${attrs['data-split-pad'] ?? ''}`,
          }),
        )
        break
      }
    } catch {
      // unmapped DOM (nested-table NodeView etc.): skip, the row keeps its natural height
    }
  }
  const next = DecorationSet.create(view.state.doc, decos)
  const prev = rowFillKey.getState(view.state)
  if (!prev || !sameGaps(prev, next)) {
    if (batch) batch.set(rowFillKey, next)
    else view.dispatch(view.state.tr.setMeta(rowFillKey, next).setMeta('addToHistory', false))
  }
}

/**
 * Blocks whose sole line exceeds the column capacity (oversized inline
 * pictures): clip the block to the engine's landing-column capacity (Word
 * overflow-clips such a line at the page bottom instead of painting into later
 * pages). The targets are protected-block NodeViews, which don't apply node
 * decorations — patch their DOM directly with the observer paused (the
 * column-layout technique); re-applied by every remeasure pass, and the
 * data-oversize-clip marker lets fillLineBoxes re-derive the flag from the
 * unclipped ink so the layout can't oscillate. Real layout, like the row
 * fills: preview clones and print inherit it. An empty list clears all clips.
 */
let oversizeClipsPresent = false
export function setOversizeClips(
  view: EditorView,
  clips: Array<{ el: HTMLElement; clipPx: number }>,
): void {
  // no clip was ever placed: the whole-document attribute scan could find
  // nothing (once placed, a gap-free pass still runs to remove the old ones)
  if (clips.length === 0 && !oversizeClipsPresent) return
  oversizeClipsPresent = clips.length > 0
  const obs = (view as unknown as { domObserver?: { stop(): void; start(): void } }).domObserver
  obs?.stop()
  try {
    const want = new Map(clips.map((c) => [c.el, c.clipPx]))
    for (const el of Array.from(view.dom.querySelectorAll<HTMLElement>('[data-oversize-clip]'))) {
      if (want.has(el)) continue
      el.removeAttribute('data-oversize-clip')
      el.classList.remove('doc-oversize-clip')
      el.style.removeProperty('max-height')
    }
    for (const [el, clipPx] of want) {
      const px = clipPx.toFixed(1)
      if (el.dataset.oversizeClip === px) continue
      el.dataset.oversizeClip = px
      el.classList.add('doc-oversize-clip')
      el.style.maxHeight = `${px}px`
    }
  } finally {
    obs?.start()
  }
}

const floatVKey = new PluginKey<DecorationSet>('paginationFloatVShifts')

/**
 * Page/margin-anchored floated tables (w:tblpPr vertAnchor page|margin): node
 * decorations carrying the engine's downward shift to the tblpY target as the
 * --tblp-dy margin. Like the row fills, these are real layout (not page-gap
 * decoration) and must persist through the preview's gap clearing.
 */
export const FloatVShiftsExtension = Extension.create({
  name: 'paginationFloatVShifts',
  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key: floatVKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, set) {
            const next = tr.getMeta(floatVKey) as DecorationSet | undefined
            if (next) return next
            return set.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return floatVKey.getState(state)
          },
        },
      }),
    ]
  },
})

export interface FloatShiftState {
  /** applied --tblp-dy (px, signed); 0 for a flowed table */
  dyPx: number
  flow: boolean
}

/** the engine's float shifts in `state` by top-level node position: the plan's
 *  model-side twin of `dataset.tblpDy` / the doc-table-float-flow class */
export function floatShiftsOf(state: EditorState): (pos: number) => FloatShiftState | undefined {
  const set = floatVKey.getState(state)
  if (!set) return () => undefined
  const byPos = new Map<number, FloatShiftState>()
  for (const d of set.find()) {
    const spec = d.spec as { flow?: boolean; dy?: number }
    if (spec.flow) byPos.set(d.from, { dyPx: 0, flow: true })
    else if (typeof spec.dy === 'number') byPos.set(d.from, { dyPx: spec.dy, flow: false })
  }
  return (pos) => byPos.get(pos)
}

/** the engine's float-carry spacers in `state` by the position they precede:
 *  the model-side twin of the .page-float-carry element's height */
export function floatCarriesOf(state: EditorState): (pos: number) => number | undefined {
  const set = floatVKey.getState(state)
  if (!set) return () => undefined
  const byPos = new Map<number, number>()
  for (const d of set.find(undefined, undefined, (spec) => typeof spec.carry === 'number'))
    byPos.set(d.from, (byPos.get(d.from) ?? 0) + (d.spec as { carry: number }).carry)
  return (pos) => byPos.get(pos)
}

/** transaction meta set when the set of flowed floating tables changed: the
 *  reflow moves real layout, so the pagination pass must run again */
export const floatFlowChangedMeta = 'paginationFloatFlowChanged'

/** element inside a CSS-floated (not flowed) w:tblpPr table */
export function insideFloatTable(el: Element): boolean {
  const t = el.parentElement?.closest('.doc-table-float-left, .doc-table-float-right')
  return !!t && !t.classList.contains('doc-table-float-flow')
}

/** Apply/replace the anchored-table shifts, the over-page float flows and the
 *  float-carry spacers (an empty list clears them). A `flow` entry renders the
 *  floating table in normal flow (doc-table-float-flow) instead of shifting it.
 *  A `carryPx` entry puts a flow spacer of that height before `el` (the anchor
 *  paragraph of a split floating table starts beside the table's last portion;
 *  the spacer is real flow space, unlike a page gap). */
export function setFloatVShifts(
  view: EditorView,
  shifts: Array<{ el: Element; dyPx: number; flow?: boolean; carryPx?: number; pull?: boolean }>,
  batch?: LayoutBatch,
): void {
  const decos: Decoration[] = []
  const flowKeys: string[] = []
  const positions = new TopLevelPositions(view)
  for (const [i, shift] of shifts.entries()) {
    if (shift.carryPx !== undefined) {
      const carry = Math.round(shift.carryPx * 10) / 10
      if (carry < 0.5) continue
      try {
        const pos =
          positions.of(shift.el)?.from ??
          view.state.doc.resolve(view.posAtDOM(shift.el, 0)).before(1)
        decos.push(
          Decoration.widget(
            pos,
            () => {
              const div = document.createElement('div')
              div.className = 'page-float-carry'
              div.contentEditable = 'false'
              div.style.height = `${carry}px`
              return div
            },
            { side: -1, key: `tblp-carry-${i}-${carry}`, carry },
          ),
        )
      } catch {
        /* stale element: skip this round */
      }
      continue
    }
    const dy = Math.round(shift.dyPx * 10) / 10
    if (!shift.flow && Math.abs(dy) < 0.5) continue
    try {
      // a top-level table / protected block resolves from the walk; nested ones (cell content) still scan
      const top = shift.el.parentElement === view.dom ? positions.of(shift.el) : null
      let range: [number, number] | null = null
      // a top-level protected picture is a leaf: no inside position to walk up from
      const leaf = top ? view.state.doc.nodeAt(top.from) : null
      if (leaf && leaf.type.name === 'docProtected' && leaf.content.size === 0) {
        range = [top!.from, top!.from + leaf.nodeSize]
      } else {
        const $inside = view.state.doc.resolve(top ? top.from + 1 : view.posAtDOM(shift.el, 0))
        for (let d = $inside.depth; d > 0; d--) {
          const name = $inside.node(d).type.name
          if (name !== 'docTable' && name !== 'docProtected') continue
          range = [$inside.before(d), $inside.after(d)]
          break
        }
      }
      if (range) {
        const [from, to] = range
        if (shift.flow) {
          flowKeys.push(String(from))
          decos.push(
            Decoration.node(
              from,
              to,
              { class: 'doc-table-float-flow' },
              { key: `tblp-flow-${i}`, flow: true },
            ),
          )
        } else if (shift.pull) {
          // display-only lift of a side-wrapped picture (styles.css --float-pull-dy)
          decos.push(
            Decoration.node(
              from,
              to,
              { style: `--float-pull-dy:${dy}px` },
              { key: `float-pull-${i}-${dy}`, pull: dy },
            ),
          )
        } else {
          decos.push(
            Decoration.node(
              from,
              to,
              { style: `--tblp-dy:${dy}px`, 'data-tblp-dy': String(dy) },
              { key: `tblp-dy-${i}-${dy}`, dy },
            ),
          )
        }
      }
    } catch {
      // unmapped DOM: skip, the table keeps its flow position
    }
  }
  const next = DecorationSet.create(view.state.doc, decos)
  const prev = floatVKey.getState(view.state)
  if (!prev || !sameGaps(prev, next)) {
    const prevFlow = (prev?.find(undefined, undefined, (spec) => spec.flow === true) ?? [])
      .map((d) => String(d.from))
      .sort()
    const flowChanged = prevFlow.join(',') !== flowKeys.sort().join(',')
    layoutHealth.count('floatFlow', setDelta(prevFlow, flowKeys))
    const isCarry = (spec: { carry?: number }) => typeof spec.carry === 'number'
    const isDy = (spec: { flow?: boolean; carry?: number }) => spec.flow !== true && !isCarry(spec)
    layoutHealth.count(
      'tblpDy',
      setDelta(
        (prev?.find(undefined, undefined, isDy) ?? []).map(decoKey),
        next.find(undefined, undefined, isDy).map(decoKey),
      ),
    )
    layoutHealth.count(
      'carry',
      setDelta(
        (prev?.find(undefined, undefined, isCarry) ?? []).map(decoKey),
        next.find(undefined, undefined, isCarry).map(decoKey),
      ),
    )
    if (batch) {
      batch.set(floatVKey, next)
      batch.set(floatFlowChangedMeta, flowChanged)
    } else {
      view.dispatch(
        view.state.tr
          .setMeta(floatVKey, next)
          .setMeta(floatFlowChangedMeta, flowChanged)
          .setMeta('addToHistory', false),
      )
    }
  }
}

export interface GapMetrics {
  marginTop: number
  marginBottom: number
  /** bleed the gap needs to reach the paper edges: the next page's side margins for
   *  block gaps, the host block's / cell's offset from the paper for inline and
   *  in-cell gaps (that offset includes paragraph indents) */
  marginLeft: number
  marginRight: number
  /** the next page's section side margins regardless of gap kind: where its
   *  header/footer strips belong (alignGapHfStrips); defaults to marginLeft/Right */
  sectionMarginLeft?: number
  sectionMarginRight?: number
  sectionMarginTop?: number
  /** the next page's left edge and width on the shared paper (differing-width
   *  documents center narrower pages); absent = the page spans the paper */
  pageLeft?: number
  pageWidth?: number
  /** unused body height of the page the gap closes (px, inside marginBottom): its
   *  text area ends this far below the gap's top (a dropped picture is anchored
   *  to fit above it, imageDropPages) */
  bodyPad?: number
  /** the closing page's own bottom margin (px): marginBottom minus the unused
   *  body remainder and footnote area, where the bottom text boundary sits */
  bodyMarginBottom?: number
  /** text-area height of the page the gap closes (px, footnotes excluded): with
   *  the previous gap's bottom it places that page's body bottom even when the
   *  page's content ran past it */
  bodyHeight?: number
}

/** height of the gray inter-page band inside a page gap */
export const GAP_BAND = 28

export type GapKind = 'block' | 'inline' | 'table' | 'cut' | 'cell'

/**
 * The one meaning of "page turn" on the canvas: a page-gap widget that opens a
 * page (top-level, mid-paragraph, in-cell and in-table gaps, the latter also
 * inside a split floating table). The float-carry spacers (`page-gap-carry`,
 * `page-float-carry`) are flow space on the last portion's page, not a turn;
 * zero-height `page-gap-cut` markers are boundaries without a band and are
 * matched separately where a caller wants them.
 */
export const PAGE_TURN_SEL = '.page-gap:not(.page-gap-carry)'

export function isPageTurn(el: Element): boolean {
  return el.classList.contains('page-gap') && !el.classList.contains('page-gap-carry')
}

export function gapWidgetTops(pm: HTMLElement, origin: number, factor: number): number[] {
  return Array.from(pm.querySelectorAll<HTMLElement>(PAGE_TURN_SEL)).map(
    (el) => (el.getBoundingClientRect().top - origin) / factor,
  )
}

/** one read after setPageGaps: where the page-turn widgets landed, in flow px
 *  from `origin` (the first page's content top on screen) */
export function stampGapFlowTops(
  pm: HTMLElement,
  cuts: readonly PageCut[],
  origin: number,
  factor: number,
): void {
  const tops = gapWidgetTops(pm, origin, factor)
  if (!learnGapFlowTops(cuts, tops))
    pageReaderShadow.report('gapCount', tops.length, cuts.filter((c) => c.gap).length)
}

/**
 * The space a page lead loses on screen once its margin-top is zeroed: its
 * margin less the part the previous block's own space after already covers,
 * which stays above the gap. `flowSpacePx` is the space between the two as
 * measured in the single natural flow (BlockBox.flowSpaceAfterPx); where the
 * pass has none, the two margins collapse to the larger. The margins are read
 * while the natural measuring state keeps the lead's declared one.
 */
export function droppedLeadSpacePx(
  el: HTMLElement,
  prev: HTMLElement | undefined,
  flowSpacePx: number | undefined,
): number {
  const mt = parseFloat(getComputedStyle(el).marginTop) || 0
  if (mt <= 0.5 || !prev) return 0
  const kept = Math.max(0, parseFloat(getComputedStyle(prev).marginBottom) || 0)
  const drop = Math.min(mt, (flowSpacePx ?? Math.max(mt, kept)) - kept)
  return drop > 0.5 ? drop : 0
}

/** gap builder output → PageCut gap facts (applyGapLedger); carry spacers have no page */
export function gapLedgerOf(
  gaps: readonly PageGapSpec[],
  overlayPages: readonly number[],
): GapLedgerEntry[] {
  const out: GapLedgerEntry[] = []
  for (const gap of gaps) {
    if (gap.page === undefined || gap.peer || ('el' in gap && gap.carryPx !== undefined)) continue
    const m = gap.metrics
    const kind: GapKind = 'el' in gap ? 'block' : (gap.kind ?? 'inline')
    const cut = kind === 'cut'
    out.push({
      page: gap.page,
      kind,
      heightPx: cut ? 0 : m.marginBottom + GAP_BAND + m.marginTop,
      marginBottomPx: cut ? 0 : m.marginBottom,
      marginTopPx: cut ? 0 : m.marginTop,
      marginLeftPx: cut ? 0 : (m.sectionMarginLeft ?? m.marginLeft),
      ...(!cut && m.sectionMarginTop !== undefined
        ? { topPushPx: Math.max(0, m.marginTop - m.sectionMarginTop) }
        : {}),
      pullUpPx: cut || (kind === 'table' && gap.columnTopPx === undefined) ? 0 : (gap.pullUp ?? 0),
      repeatHeaderPx: gap.repeatHeaderPx ?? 0,
      ...(!cut && gap.leadDropPx ? { leadDropPx: gap.leadDropPx } : {}),
      ...(gap.floatGap ? { floatGap: true } : {}),
      ...(m.pageLeft !== undefined && m.pageWidth !== undefined
        ? { pageBox: { left: m.pageLeft, width: m.pageWidth } }
        : {}),
    })
  }
  for (const page of overlayPages)
    out.push({
      page,
      kind: 'cut',
      heightPx: 0,
      marginBottomPx: 0,
      marginTopPx: 0,
      marginLeftPx: 0,
      pullUpPx: 0,
      repeatHeaderPx: 0,
    })
  return out
}

export function makeGapEl(m: GapMetrics, kind: GapKind, cols?: number): HTMLElement {
  const gap = document.createElement(kind === 'table' ? 'tr' : 'div')
  gap.contentEditable = 'false'
  if (m.pageLeft !== undefined && m.pageWidth !== undefined) {
    gap.style.setProperty('--gap-page-x', `${m.pageLeft}px`)
    gap.style.setProperty('--gap-page-w', `${m.pageWidth}px`)
  }
  if (kind === 'cut') {
    // in-row table break cut point: zero-height dashed marker (takes no layout height, coordinate bookkeeping unchanged)
    gap.className = 'page-gap-cut'
    return gap
  }
  gap.style.height = `${m.marginBottom + GAP_BAND + m.marginTop}px`
  gap.style.setProperty('--gap-mb', `${m.marginBottom}px`)
  gap.style.setProperty('--gap-body-mb', `${m.bodyMarginBottom ?? m.marginBottom}px`)
  if (m.bodyPad) gap.dataset.bodyPad = m.bodyPad.toFixed(1)
  if (m.bodyHeight) gap.dataset.bodyHeight = m.bodyHeight.toFixed(1)
  gap.style.setProperty('--gap-mt', `${m.marginTop}px`)
  // the next page's own section side margins: a section whose margins differ from
  // the canvas' first section gets its header/footer strips placed on ITS text
  // column (alignGapHfStrips), not the cover's margin-less one. Every gap kind
  // carries them — inline/cell gaps' marginLeft is the host block's paper offset
  // (indent included), which is the wrong place for a strip
  gap.style.setProperty('--gap-ml', `${m.sectionMarginLeft ?? m.marginLeft}px`)
  gap.style.setProperty('--gap-mr', `${m.sectionMarginRight ?? m.marginRight}px`)
  if (kind === 'table') {
    // A real spanning cell is required here. Chromium's collapsed-border table
    // painting can leak the neighboring row's border/fill through a cell-less
    // display:table-row, leaving a colored remnant in the gray page gutter.
    gap.className = 'page-gap page-gap-inline page-gap-table'
    // a row that is not a header row, for the table styles' header-run selector
    gap.setAttribute('data-gap-row', '')
    const cell = document.createElement('td')
    cell.className = 'page-gap-table-cell'
    // colSpan must equal the table's real column count: a larger span widens the
    // column grid, and in a fixed-layout table WITHOUT a <colgroup> (AI-inserted
    // tables carry no colWidthsPct) Chromium then splits width:100% across all
    // phantom columns, collapsing every real cell to ~1px — which changes the
    // measured heights and sets off an endless remeasure/re-gap flicker loop
    cell.colSpan = Math.max(1, Math.round(cols ?? 1))
    cell.contentEditable = 'false'
    const fill = document.createElement('div')
    fill.className = 'page-gap-table-fill page-gap-paper'
    cell.appendChild(fill)
    gap.appendChild(cell)
    return gap
  }
  gap.className =
    kind === 'cell'
      ? // in-cell gap (single-column in-row table cut): inline gap + opaque bands covering the cell's fill/borders
        'page-gap page-gap-paper page-gap-inline page-gap-cell'
      : kind === 'inline'
        ? 'page-gap page-gap-paper page-gap-inline'
        : 'page-gap page-gap-paper'
  gap.style.marginLeft = `-${m.marginLeft}px`
  gap.style.marginRight = `-${m.marginRight}px`
  // inline-block (not block-level): avoids block-in-inline anonymous-box splitting,
  // which would re-apply text-indent/alignment on continuation lines and drift line
  // breaks; negative margins don't widen an inline-block, so width explicitly adds the bleed
  if (kind !== 'block') gap.style.width = `calc(100% + ${m.marginLeft + m.marginRight}px)`
  return gap
}

/** Page gap anchor: el = top-level page-leading block (inserted before it); pos = document position at a mid-paragraph/mid-table break */
export type PageGapSpec = {
  metrics: GapMetrics
  /** Previous page's bottom footnote area (a ready-made positioned/sized element) and its content signature (change triggers rebuild) */
  notes?: HTMLElement
  notesKey?: string
  /** Previous page's footer / next page's header (ready-made positioned .page-gap-hf elements) and their content signature */
  hfEls?: HTMLElement[]
  hfKey?: string
  /** w:tblHeader repetition: cloned header rows rendered right after a table gap
   *  (the slicing engine already reserved their height on the new page) */
  repeatHeaderEls?: HTMLElement[]
  repeatHeaderKey?: string
  /** page forced by an explicit break (w:br page / pageBreakBefore): Word drops the
   *  lead block's space-before, so a node decoration zeroes its margin-top */
  suppressLeadMt?: boolean
  /** how far suppressLeadMt lifts the flow below the gap (px, droppedLeadSpacePx) */
  leadDropPx?: number
  /** page forced by the lead's own break that keeps part of its space before:
   *  a node decoration sets its margin-top to this (px) */
  leadMtPx?: number
  /** mixed-column page above: pull the gap (and everything below) up over the
   *  vacated stacked-column space (negative margin-top, neutralized while measuring) */
  pullUp?: number
  /** mid-paragraph gap of a paragraph turned from the page's last column to
   *  the next page's first (column-layout turn shape): the pull it takes on the
   *  canvas instead of pullUp (px; the head's lift less), while pullUp stays
   *  what the page readers convert screen positions with */
  turnPull?: number
  /** slice boundary (gapless flow px) this gap opens: part of the widget key,
   *  so a reused widget never keeps a stale boundary */
  boundaryY?: number
  /** index of the page this gap opens (gap ledger, applyGapLedger) */
  page?: number
  /** rendered height of the repeated header clones below a table gap */
  repeatHeaderPx?: number
  /** in-table gap of a table painted through several columns (ColumnTableShape):
   *  the gap's top from the top of the table's container */
  columnTopPx?: number
  /** in-table gap of a split floating table: moves the float, not the flow */
  floatGap?: true
  /** table gaps: the host table's real column count (the spanning cell's colSpan
   *  must not widen the column grid — see makeGapEl) */
  cols?: number
  /** in-cell gap of a row split over cells: how far the cell's next line sits
   *  above the page turn, and the space-before it keeps below the page top (px).
   *  Both are margins, so every cell's band covers the same strip */
  liftPx?: number
  beforePx?: number
  /** another cell's gap of the same page turn: drawn, but no page of its own */
  peer?: true
  /** the widget sits after its position (a gap closing the paragraph before
   *  the one the page opens with, whose first line keeps its indent and marker) */
  after?: true
  /** in-cell gap of a split row in a table that repeats header rows: the height
   *  their clones take below the gap in every cell (px); the turn's own gap
   *  draws them (repeatHeaderEls) on the table's column grid (repeatCols) */
  repeatPx?: number
  repeatCols?: Element | null
  /** in-cell gap: the split row's extent from the gap's left edge (px) and the
   *  borders closing it at the page foot and reopening it at the next head */
  rowEdge?: { left: number; width: number; foot: string; head: string }
} & (
  | {
      el: HTMLElement
      /** invisible spacer of this height instead of a page gap: the anchor
       *  paragraph of a split floating table skips the table's in-table gaps */
      carryPx?: number
    }
  | { pos: number; kind?: Exclude<GapKind, 'block'> }
)

/** Everything baked into a gap's DOM: a gap under the same key can be reused as is */
function gapContentKey(gap: PageGapSpec): string {
  const m = gap.metrics
  // boundaryY in the key: a reused widget must not keep a stale boundary
  // (cols too: a table-structure edit must rebuild the spanning cell).
  // A/B 2026-12-26: removing boundaryY from the key changed nothing measurable
  // (pass commit 1264-1362 vs 1212 ms - noise): after an edit the gaps' anchor
  // slots move anyway; the lever is the keyed overlay layer (audit report M-1/L-1)
  const mKey = `${m.marginTop},${m.marginBottom},${m.bodyMarginBottom ?? -1},${m.marginLeft},${m.marginRight},${Math.round(gap.pullUp ?? 0)},${gap.turnPull === undefined ? '' : Math.round(gap.turnPull)},${Math.round(gap.boundaryY ?? -1)},${gap.cols ?? 0},${Math.round(m.pageLeft ?? -1)},${(gap.leadDropPx ?? 0).toFixed(1)}${gap.columnTopPx === undefined ? '' : `,c${gap.columnTopPx.toFixed(1)}`}`
  const split =
    gap.liftPx === undefined
      ? ''
      : `,${gap.liftPx.toFixed(1)},${(gap.beforePx ?? 0).toFixed(1)}${gap.peer ? 'p' : ''}${gap.after ? 'a' : ''}`
  const e = gap.rowEdge
  const edge = e ? `,${Math.round(e.left)},${Math.round(e.width)},${e.foot},${e.head}` : ''
  const repeat =
    gap.repeatPx === undefined ? '' : `,r${gap.repeatPx.toFixed(1)}-${gap.repeatHeaderKey ?? ''}`
  return `${mKey}${split}${edge}${repeat}${gap.notesKey ? `-${gap.notesKey}` : ''}${gap.hfKey ? `-${gap.hfKey}` : ''}`
}

/** A gap's element: the band plus its footnote area and header/footer strips */
function buildGapEl(gap: PageGapSpec, as: GapKind): HTMLElement {
  const el = makeGapEl(gap.metrics, as, gap.cols)
  // margins don't apply to table-rows and cuts are zero-height markers; a table
  // running on through columns takes its rows' pull into its own flow height
  if (gap.pullUp && as !== 'cut' && as !== 'table') el.style.marginTop = `-${gap.pullUp}px`
  if (gap.leadDropPx) el.dataset.leadDrop = gap.leadDropPx.toFixed(1)
  if (gap.columnTopPx !== undefined && as === 'table') {
    el.classList.add('page-gap-coltable')
    el.style.setProperty('--ct-gap-y', `${Math.round(gap.columnTopPx * 100) / 100}px`)
  }
  if (gap.liftPx !== undefined && as === 'cell') {
    el.classList.add('page-gap-split')
    el.style.setProperty('--gap-lift', `${gap.liftPx.toFixed(1)}px`)
    // below the repeated header when there is one (the spacer carries it)
    const before = gap.repeatPx === undefined ? (gap.beforePx ?? 0) : 0
    el.style.setProperty('--gap-before', `${before.toFixed(1)}px`)
    // a peer draws the band in its own cell but is no page turn: every reader
    // of `.page-gap` counts one gap per page
    if (gap.peer) el.classList.replace('page-gap', 'page-gap-peer')
  }
  if (gap.rowEdge && as === 'cell') {
    const { left, width, foot, head } = gap.rowEdge
    const headerRows = gap.repeatPx !== undefined ? gap.repeatHeaderEls : undefined
    if (headerRows?.length) {
      // not a <table>: its rows must not read as rows of a table of their own
      const grid = document.createElement('div')
      grid.className = 'page-repeat-grid'
      grid.style.left = `${left.toFixed(1)}px`
      grid.style.width = `${width.toFixed(1)}px`
      if (gap.repeatCols) grid.appendChild(gap.repeatCols.cloneNode(true))
      // a hidden last row, so the header's own last row keeps its inside border
      const tail = document.createElement('tr')
      tail.className = 'page-repeat-header'
      tail.hidden = true
      grid.append(...headerRows, tail)
      el.appendChild(grid)
    }
    for (const [side, border] of [
      ['foot', foot],
      // the repeated header opens the next page with its own top border
      ['head', headerRows?.length ? '' : head],
    ] as const) {
      if (!border) continue
      const line = document.createElement('div')
      line.className = `page-gap-row-edge page-gap-row-${side}`
      line.style.left = `${left.toFixed(1)}px`
      line.style.width = `${width.toFixed(1)}px`
      line.style.setProperty('--row-edge', border)
      el.appendChild(line)
    }
  }
  if (gap.turnPull !== undefined && as === 'inline') {
    el.classList.add('page-gap-turn')
    el.style.setProperty('--gap-turn-mt', `${Math.round(-gap.turnPull * 100) / 100 || 0}px`)
  }
  // notes and header/footer strips live on the gap's paper box; a zero-height
  // cut marker has none and carries neither
  const paper = el.classList.contains('page-gap-paper') ? el : el.querySelector('.page-gap-paper')
  if (paper) {
    if (gap.notes) paper.appendChild(gap.notes)
    for (const hf of gap.hfEls ?? []) paper.appendChild(hf)
  }
  return el
}

/** Rebuild all page gaps (an empty list clears them); each gap carries its own margins (sections differ) */
export function setPageGaps(
  view: EditorView,
  gaps: PageGapSpec[],
  /** first page's floating header images (later pages get theirs via their gap):
   *  a zero-height page-float-host widget that measurement/clones ignore
   *  (not page-gap: page-boundary consumers must not count it as a page) */
  firstPageEls?: { els: HTMLElement[]; key: string },
  batch?: LayoutBatch,
  /** the last page's floating footer pictures (earlier pages get theirs via the
   *  gap under them): a zero-height page-float-host widget at the document end */
  lastPageEls?: { els: HTMLElement[]; key: string },
): void {
  const positions = new TopLevelPositions(view)
  const decos: Decoration[] = []
  if (firstPageEls?.els.length) {
    decos.push(
      Decoration.widget(
        0,
        () => {
          const wrap = document.createElement('div')
          wrap.className = 'page-float-host page-first-floats'
          wrap.contentEditable = 'false'
          for (const el of firstPageEls.els) wrap.appendChild(el)
          return wrap
        },
        { side: -1, key: `page-first-floats-${firstPageEls.key}` },
      ),
    )
  }
  if (lastPageEls?.els.length) {
    decos.push(
      Decoration.widget(
        view.state.doc.content.size,
        () => {
          const wrap = document.createElement('div')
          wrap.className = 'page-float-host page-last-floats'
          wrap.contentEditable = 'false'
          for (const el of lastPageEls.els) wrap.appendChild(el)
          return wrap
        },
        { side: 1, key: `page-last-floats-${lastPageEls.key}` },
      ),
    )
  }
  let ordinal = -1
  for (const gap of gaps) {
    ordinal++
    let pos: number
    let kind: GapKind
    let side = -1
    const noteSlot = 'el' in gap ? sectionNoteSlot(view, gap.el) : null
    if (noteSlot) {
      // a page opening at a section-end endnote row: the gap goes right before that row's widget
      kind = 'block'
      ;({ pos, side } = noteSlot)
    } else if ('el' in gap) {
      kind = 'block'
      try {
        let after: number
        const range = positions.of(gap.el)
        if (range) ({ from: pos, to: after } = range)
        else {
          const $inside = view.state.doc.resolve(view.posAtDOM(gap.el, 0))
          pos = $inside.before(1)
          after = $inside.after(1)
        }
        if (gap.carryPx !== undefined) {
          const carry = Math.round(gap.carryPx)
          decos.push(
            Decoration.widget(
              pos,
              () => {
                const div = document.createElement('div')
                div.className = 'page-gap page-gap-carry'
                div.contentEditable = 'false'
                div.style.height = `${carry}px`
                return div
              },
              { side: -1, key: `page-gap-carry-${ordinal}-${carry}` },
            ),
          )
          continue
        }
        if (gap.suppressLeadMt)
          decos.push(
            Decoration.node(
              pos,
              after,
              { class: 'page-break-lead' },
              { key: `page-lead-${ordinal}` },
            ),
          )
        else if (gap.leadMtPx !== undefined) {
          const mt = Math.round(gap.leadMtPx * 100) / 100
          decos.push(
            Decoration.node(
              pos,
              after,
              { class: 'page-break-lead-trim', style: `--lead-mt: ${mt}px` },
              { key: `page-lead-trim-${ordinal}-${mt}` },
            ),
          )
        }
      } catch {
        continue
      }
    } else {
      pos = gap.pos
      kind = gap.kind ?? 'inline'
      if (gap.after) side = 1
    }
    const toDOM = () => buildGapEl(gap, kind)
    const spec: GapWidgetSpec = {
      side,
      // keyed by page ordinal, NOT pos: edits above a gap shift its mapped
      // position without changing the page, so an ordinal key lets sameGaps
      // skip the dispatch entirely and lets PM reuse the widget DOM when a
      // dispatch does happen
      // full kind, not kind[0]: 'cut' and 'cell' would collide and skip the rebuild
      key: `page-gap-${kind}-${ordinal}-${gapContentKey(gap)}`,
      gapKind: kind,
      toDOM,
      inlineDOM: kind === 'block' ? () => buildGapEl(gap, 'inline') : undefined,
      stopEvent: inOpenStrip,
    }
    decos.push(Decoration.widget(pos, toDOM, spec))
    if (kind === 'cell' && gap.repeatPx !== undefined) {
      const { repeatPx, beforePx = 0, peer } = gap
      decos.push(
        Decoration.widget(
          pos,
          () => {
            // the room the repeated header rows take in this cell; a peer's is
            // drawn only, like its gap
            const spacer = document.createElement('div')
            spacer.className = `page-gap-inline page-repeat-spacer${peer ? ' page-gap-peer' : ''}`
            spacer.contentEditable = 'false'
            spacer.style.height = `${repeatPx.toFixed(1)}px`
            spacer.style.marginBottom = `${beforePx.toFixed(1)}px`
            return spacer
          },
          {
            side,
            key: `page-gap-rs-${ordinal}-${repeatPx.toFixed(1)}-${beforePx.toFixed(1)}-${peer ? 'p' : ''}`,
          },
        ),
      )
    }
    // repeated header rows (w:tblHeader) directly after the table gap: one widget per
    // cloned tr, side 0 so they land between the gap (side -1) and the split row
    if (kind === 'table' && gap.repeatHeaderEls?.length) {
      gap.repeatHeaderEls.forEach((rowEl, i) => {
        decos.push(
          Decoration.widget(pos, () => rowEl, {
            side: 0,
            key: `page-gap-rh-${pos}-${i}-${gap.repeatHeaderKey ?? ''}`,
          }),
        )
      })
    }
  }
  const next = DecorationSet.create(view.state.doc, decos)
  const prev = key.getState(view.state)
  const gapsChanged = !prev || !sameGaps(prev, next)
  if (gapsChanged) {
    if (batch) batch.set(key, next)
    else view.dispatch(view.state.tr.setMeta(key, next).setMeta('addToHistory', false))
  }
  // DOM-only rowspan bridging; observer paused so PM never re-parses the mutated
  // cells (a reparse would wipe cell attrs that don't round-trip through DOM)
  const bridge = () => {
    // ---- GOAL 22: the bridge syncs what the gap widgets and the document
    // shape decide. With neither changed since the last bridge its output
    // cannot differ (rowFills/columnLayout metas touch heights and columns,
    // not the phantom rows' occupancy), so an idle pass skips the whole scan
    const doc = view.state.doc
    if (!gapsChanged && doc === lastBridgedDoc) return
    lastBridgedDoc = doc
    const obs = (view as unknown as { domObserver?: { stop(): void; start(): void } }).domObserver
    obs?.stop()
    try {
      syncPhantomRowspans(view.dom as HTMLElement)
    } finally {
      obs?.start()
    }
  }
  if (batch) batch.then(bridge)
  else bridge()
}

/** the document the last bridge ran against (module state: one editor) */
let lastBridgedDoc: ProseMirrorNode | null = null

/** Line top of a cut anchor (screen px); falls back to the parent element's top. */
function anchorTop(a: LineAnchor): number | null {
  if (a.node instanceof Element) return a.node.getBoundingClientRect().top
  if (a.node.length > 0) {
    const range = anchorRange()
    range.setStart(a.node, Math.min(a.charOffset, a.node.length - 1))
    range.setEnd(a.node, Math.min(a.charOffset + 1, a.node.length))
    for (const r of range.getClientRects()) if (r.height > 0) return r.top
  }
  return a.node.parentElement?.getBoundingClientRect().top ?? null
}

/**
 * Cut markers whose anchor lives in a non-PM-addressable subtree (the read-only
 * nested-table NodeView renders arbitrarily deep tables as one PM node): a widget
 * decoration would collapse to the node's start position, stacking every page gap
 * at one spot. Draw them as zero-height absolute overlays on the page wrap instead
 * (no layout height, matching the multi-cell in-row cut markers).
 */
export function syncCutOverlays(
  wrap: HTMLElement,
  anchors: LineAnchor[],
  zoomFactor: number,
): void {
  let layer = wrap.querySelector(':scope > .page-cut-overlays') as HTMLElement | null
  if (anchors.length === 0) {
    layer?.remove()
    return
  }
  if (!layer) {
    layer = document.createElement('div')
    layer.className = 'page-cut-overlays'
    wrap.appendChild(layer)
  }
  layer.textContent = ''
  const wrapTop = wrap.getBoundingClientRect().top
  for (const a of anchors) {
    const top = anchorTop(a)
    if (top == null) continue
    const el = document.createElement('div')
    el.className = 'page-gap-cut page-cut-overlay'
    el.style.top = `${(top - wrapTop) / zoomFactor}px`
    layer.appendChild(el)
  }
}

/**
 * The nested-table row a page turn opens, when the turn falls between two of
 * its rows: the anchor's line is the row's first, and no content of the row
 * starts above it. Only rows of the nested view's own table qualify; a gap row
 * deeper down would leave its neighbors' content running through the band.
 * Null for a turn between a row's lines (Word splits the row there; that stays
 * a cut marker).
 */
export function nestedRowAtCut(anchor: LineAnchor, tolPx: number): HTMLTableRowElement | null {
  const el = anchor.node instanceof Element ? anchor.node : anchor.node.parentElement
  const root = el?.closest('.doc-nested-table')?.querySelector('table')
  if (!el || !root) return null
  let row = el.closest('tr')
  while (row && row.closest('table') !== root) row = row.parentElement?.closest('tr') ?? null
  if (!row || row.classList.contains('page-gap')) return null
  const top = anchorTop(anchor)
  if (top == null) return null
  const range = anchorRange()
  const walk = document.createTreeWalker(row, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  for (let n = walk.nextNode(); n; n = walk.nextNode()) {
    let at: number | undefined
    if (n instanceof Text) {
      if (!n.data.trim()) continue
      range.selectNodeContents(n)
      at = range.getClientRects()[0]?.top
    } else if (n instanceof Element && n.matches('img, svg, canvas')) {
      at = n.getBoundingClientRect().top
    }
    if (at !== undefined && at < top - tolPx) return null
  }
  return row
}

/**
 * A table's real column count, for the spanning cell of an in-table gap row: a
 * wider colSpan adds phantom columns, which collapses colgroup-less fixed-layout
 * tables to ~1px columns (makeGapEl). Gap rows and repeated headers don't count.
 */
export function tableGridCols(table: HTMLTableElement | null): number {
  const rows = Array.from(
    table?.querySelectorAll<HTMLTableRowElement>(':scope > tbody > tr') ?? [],
  ).filter((r) => !r.classList.contains('page-gap') && !r.classList.contains('page-repeat-header'))
  return Math.max(1, ...rows.map((r) => Array.from(r.cells).reduce((s, c) => s + c.colSpan, 0)))
}

/** How far (CSS px at zoom 1) a row's content may start above the page turn's
 *  line and still count as the row's first line (mixed font sizes in one line) */
export const NESTED_ROW_TOL_PX = 6

/** Where a line starts inside a nested cell, independent of how the cell's text
 *  nodes are split: the picture itself on a picture line, else the character
 *  offset into the cell's text (gap widgets' own text excluded) */
export type CellLineMark = { cell: HTMLTableCellElement } & ({ el: Element } | { text: number })

function cellTextNodes(cell: HTMLElement): Text[] {
  const out: Text[] = []
  const walk = document.createTreeWalker(cell, NodeFilter.SHOW_TEXT)
  for (let n = walk.nextNode(); n; n = walk.nextNode())
    if (!n.parentElement?.closest('.page-gap')) out.push(n as Text)
  return out
}

function markOfLine(cell: HTMLTableCellElement, a: LineAnchor): CellLineMark | null {
  if (a.node instanceof Element) return { cell, el: a.node }
  let at = 0
  for (const t of cellTextNodes(cell)) {
    if (t === a.node) return { cell, text: at + a.charOffset }
    at += t.length
  }
  return null
}

/** One cell's share of a nested-table row split across a page turn */
export interface NestedCellCut {
  /** first line of the cell's part on the next page */
  mark: CellLineMark
  /** how far (px at zoom 1) that line starts above the turn's own line: the
   *  cell's gap is that much taller, so every cell resumes on the same line */
  liftPx: number
  /** the cell's block holding that line (the gap bleeds from its edges to the paper's) */
  block: Element
}

/**
 * A page turn between the lines of a nested-table row (Word splits the row:
 * each cell carries on at the next page's top). The row must belong to the
 * nested view's own table, as in nestedRowAtCut. Each cell whose content runs
 * past the turn gets its first line at or below the turn's line (less tolPx);
 * cells that end above the turn get nothing. With widow control (Word 2013+
 * cells, as planRowSplit), a cell's paragraph keeps at least two lines on each
 * side or moves whole: Word splits a 4-line cell 2+2 where 3 lines would fit.
 * Null when the row can't be found.
 */
export function nestedRowSplit(
  anchor: LineAnchor,
  zoomFactor: number,
  tolPx: number,
  nextLine: (cell: HTMLElement, offsetInCell: number) => LineAnchor | null,
  widow = false,
): { row: HTMLTableRowElement; cells: NestedCellCut[] } | null {
  const el = anchor.node instanceof Element ? anchor.node : anchor.node.parentElement
  const root = el?.closest('.doc-nested-table')?.querySelector('table')
  if (!el || !root) return null
  let row = el.closest('tr')
  while (row && row.closest('table') !== root) row = row.parentElement?.closest('tr') ?? null
  const top = anchorTop(anchor)
  if (!row || row.classList.contains('page-gap') || top == null) return null
  const cells: NestedCellCut[] = []
  for (const cell of Array.from(row.cells)) {
    const cellTop = cell.getBoundingClientRect().top
    let a = nextLine(cell, (top - cellTop) / zoomFactor - tolPx)
    if (a && widow) {
      const keep = widowLineTop(a)
      if (keep !== null) a = nextLine(cell, (keep - cellTop) / zoomFactor)
    }
    const at = a ? anchorTop(a) : null
    const mark = a ? markOfLine(cell, a) : null
    if (!a || !mark || at == null) continue
    const line = a.node instanceof Element ? a.node : a.node.parentElement
    const block = line?.closest('td > *, th > *') ?? cell
    cells.push({ mark, liftPx: Math.max(0, (top - at) / zoomFactor), block })
  }
  return cells.length > 0 ? { row, cells } : null
}

/** Text line tops (screen px) of the cell paragraph holding a line */
function paragraphLineTops(para: Element): number[] {
  const range = anchorRange()
  const tops: number[] = []
  const walk = document.createTreeWalker(para, NodeFilter.SHOW_TEXT)
  for (let n = walk.nextNode(); n; n = walk.nextNode()) {
    if (!(n as Text).data.trim() || n.parentElement?.closest('.page-gap')) continue
    range.selectNodeContents(n)
    for (const r of Array.from(range.getClientRects())) {
      if (r.height <= 0) continue
      if (!tops.some((t) => Math.abs(t - r.top) < 3)) tops.push(r.top)
    }
  }
  return tops.sort((x, y) => x - y)
}

/**
 * Widow/orphan control for a cell paragraph a page turn splits: the top of the
 * line the next page should start at instead, or null to keep the anchor's.
 * A lone last line pulls one more along; a lone first line moves the whole
 * paragraph.
 */
function widowLineTop(a: LineAnchor): number | null {
  const line = a.node instanceof Element ? a.node : a.node.parentElement
  const para = line?.closest('.doc-cell-para, p')
  const top = anchorTop(a)
  if (!para || top == null) return null
  const tops = paragraphLineTops(para)
  let k = tops.findIndex((t) => Math.abs(t - top) < 3)
  if (k <= 0) return null
  const was = k
  if (tops.length - k < 2) k = tops.length - 2
  if (k < 2) k = 0
  return k === was ? null : tops[k]!
}

export interface NestedTableGap {
  /** nested-table row the page turn opens, or the row it splits */
  row: HTMLTableRowElement
  /** the page turn as an in-table gap ('table' kind, cols = the row's grid);
   *  for a split row, the ledger's view of it (the turn's own cell) */
  gap: PageGapSpec
  /** a split row: one in-cell gap per cell, at that cell's first line on the
   *  next page (no gap row then) */
  cells?: Array<{ mark: CellLineMark; gap: PageGapSpec; liftPx?: number }>
}

/** Put an in-cell gap at a marked line start, splitting the text node when the
 *  line starts inside it (removeNestedGap rejoins it) */
function insertAtMark(mark: CellLineMark, el: HTMLElement): boolean {
  if ('el' in mark) {
    if (!mark.el.isConnected) return false
    mark.el.before(el)
    return true
  }
  let at = 0
  for (const t of cellTextNodes(mark.cell)) {
    if (mark.text < at + t.length) {
      const off = mark.text - at
      if (off > 0) {
        el.dataset.splitText = '1'
        t.splitText(off).before(el)
      } else t.before(el)
      return true
    }
    at += t.length
  }
  return false
}

function removeNestedGap(el: Element): void {
  const parent = el.parentElement
  el.remove()
  if ((el as HTMLElement).dataset.splitText) parent?.normalize()
}

/** Content signature of a nested gap: its widgets' keys plus where each goes */
function nestedGapKey(g: NestedTableGap): string {
  if (!g.cells) return `row:${gapContentKey(g.gap)}`
  return g.cells
    .map(({ mark, gap }) => {
      const where =
        'el' in mark
          ? `el${Array.from(mark.cell.querySelectorAll('img, svg, canvas'))
              // a gap's own header/footer pictures come and go with the gap
              .filter((el) => !el.closest('.page-gap'))
              .indexOf(mark.el)}`
          : `t${mark.text}`
      return `${mark.cell.cellIndex}:${where}:${gapContentKey(gap)}`
    })
    .join('|')
}

/**
 * Page turns inside nested tables, as real page gaps. The nested table is one
 * read-only PM node, so no decoration can reach inside it: the gaps go straight
 * into the view's DOM (its NodeView ignores its own mutations and renders afresh
 * whenever the node changes, which re-paginates). A turn between rows is an
 * in-table gap row; a turn inside a row puts an in-cell gap at each cell's first
 * line on the next page. Gaps already in place under the same key are kept, so
 * a settled pass leaves the layout alone. Like every page-gap-inline, they
 * collapse while measuring.
 */
let nestedGapsPresent = false
export function syncNestedTableGaps(view: EditorView, gaps: readonly NestedTableGap[]): void {
  // no nested-table gap has ever been placed: the whole-document class scan
  // could only find nothing (a document that had them still scans until the
  // first gap-free pass clean them up)
  if (gaps.length === 0 && !nestedGapsPresent) return
  nestedGapsPresent = gaps.length > 0
  const root = view.dom as HTMLElement
  const obs = (view as unknown as { domObserver?: { stop(): void; start(): void } }).domObserver
  obs?.stop()
  try {
    const existing = Array.from(root.querySelectorAll<HTMLElement>('.page-gap-nested'))
    const keep = new Set<Element>()
    const todo: Array<{ g: NestedTableGap; key: string }> = []
    for (const g of gaps) {
      if (!g.row.isConnected) continue
      const key = nestedGapKey(g)
      const mine = existing.filter(
        (el) =>
          el.dataset.gapKey === key &&
          (g.cells ? el.closest('tr') === g.row : el.nextElementSibling === g.row),
      )
      if (mine.length === (g.cells?.length ?? 1)) mine.forEach((el) => keep.add(el))
      else todo.push({ g, key })
    }
    // out first: rejoining split text must happen before new marks resolve
    const stale = existing.filter((el) => !keep.has(el))
    stale.forEach(removeNestedGap)
    for (const { g, key } of todo) {
      if (!g.cells) {
        const el = buildGapEl(g.gap, 'table')
        el.classList.add('page-gap-nested')
        el.dataset.gapKey = key
        g.row.before(el)
        continue
      }
      for (const c of g.cells) {
        const el = buildGapEl(c.gap, 'cell')
        el.classList.add('page-gap-nested')
        // a cell resuming a line higher than the turn: the gap's top part sits
        // beside the other cells' last lines, so it stays see-through there
        if (c.liftPx) {
          el.style.setProperty('--gap-lift', `${c.liftPx.toFixed(1)}px`)
          // its own column stays paper there (the gap bleeds to the paper edges)
          el.style.setProperty('--gap-own-l', `${c.gap.metrics.marginLeft.toFixed(1)}px`)
          el.style.setProperty('--gap-own-r', `${c.gap.metrics.marginRight.toFixed(1)}px`)
        }
        el.dataset.gapKey = key
        insertAtMark(c.mark, el)
      }
    }
    if (todo.length > 0 || stale.length > 0) syncPhantomRowspans(root)
  } finally {
    obs?.start()
  }
}

export type PageBorderSideName = 'top' | 'right' | 'bottom' | 'left'

export interface PageBorderSide {
  /** CSS border shorthand for this side (absent for tiled art patterns) */
  css?: string
  /** tiled art-border approximation: background of a strip along this side */
  art?: PageBorderArtStrip
  /** border inset from the paper edge (CSS px, unzoomed) */
  insetPx: number
}

export interface PageBorderArtStrip {
  /** pattern height (CSS px, unzoomed) = the strip's thickness */
  sizePx: number
  backgroundImage: string
  backgroundSize: string
  backgroundRepeat: string
}

export interface PageBorderStyle {
  /** pages the border applies to (w:pgBorders w:display); undefined = all pages */
  display?: 'firstPage' | 'notFirstPage'
  /** w:zOrder="back": paint behind the page text */
  zOrder?: 'back'
  sides: Partial<Record<PageBorderSideName, PageBorderSide>>
  /** w:shadow on the sides: Word's Shadow setting, a drop shadow at the bottom-right */
  boxShadow?: string
}

/** Two/three-line OOXML border styles: CSS `double` is the closest match. */
const DOUBLE_BORDER_VALS = new Set([
  'double',
  'triple',
  'doubleWave',
  'thinThickSmallGap',
  'thickThinSmallGap',
  'thinThickThinSmallGap',
  'thinThickMediumGap',
  'thickThinMediumGap',
  'thinThickThinMediumGap',
  'thinThickLargeGap',
  'thickThinLargeGap',
  'thinThickThinLargeGap',
])

const DASHED_BORDER_VALS = new Set(['dashed', 'dashSmallGap', 'dotDash', 'dotDotDash'])

/** OOXML page-border line → CSS border shorthand. */
export function pageBorderLineCss(
  val: string,
  widthPt: number,
  color: string,
  frame?: boolean,
): string {
  const px = Math.max(1, Math.round((widthPt * 96) / 72))
  if (DASHED_BORDER_VALS.has(val)) return `${px}px dashed ${color}`
  if (val === 'dotted' || val === 'dotDashSlanted') return `${px}px dotted ${color}`
  // w:sz is the individual line width; CSS double splits the total, so widen it
  if (DOUBLE_BORDER_VALS.has(val)) return `${Math.max(3, px * 2)}px double ${color}`
  if (val === 'threeDEmboss' || val === 'outset') return `${Math.max(3, px)}px outset ${color}`
  if (val === 'threeDEngrave' || val === 'inset') return `${Math.max(3, px)}px inset ${color}`
  // Word's 3-D setting bevels plain lines like a raised frame
  if (frame) return `${Math.max(3, px)}px ridge ${color}`
  return `${px}px solid ${color}`
}

/** Word offsets the shadow by the line width, at least a couple of points. */
export function pageBorderShadowCss(widthPt: number, color: string): string {
  const px = Math.max(3, Math.round((widthPt * 96) / 72) * 2)
  return `${px}px ${px}px 0 ${color}`
}

/**
 * Word's art borders are bitmaps shipped with Office, tiled along the side at
 * w:sz points of height. Approximation by pattern family: stitches/teeth → a
 * zigzag line, pictogram rows (flowers, gems, people, food, …) → a dot row in
 * the bitmap's main colour, dash/block rows → CSS dashed, line-work → CSS
 * double, and single-rule bitmaps → a solid rule.
 */
type ArtFamily = 'zigzag' | 'dots' | 'dashes' | 'double' | 'solid'

const ART_ZIGZAG = new Set([
  'zigZag',
  'zigZagStitch',
  'crossStitch',
  'sawtooth',
  'sawtoothGray',
  'sharksTeeth',
  'waveline',
  'classicalWave',
  'lightning1',
  'lightning2',
  'triangles',
  'triangle1',
  'triangle2',
  'triangleParty',
  'zanyTriangles',
  'pyramids',
  'pyramidsAbove',
  'heebieJeebies',
  'marqueeToothed',
])

const ART_DASHES = new Set([
  'basicBlackDashes',
  'basicWhiteDashes',
  'basicBlackSquares',
  'basicWhiteSquares',
  'couponCutoutDashes',
  'checkedBarBlack',
  'checkedBarColor',
  'checkered',
  'film',
  'decoBlocks',
  'mosaic',
  'quadrants',
  'shadowedSquares',
  'eclipsingSquares1',
  'eclipsingSquares2',
  'circlesRectangles',
  'postageStamp',
  'marquee',
])

const ART_DOUBLE = new Set([
  'handmade1',
  'handmade2',
  'twistedLines1',
  'twistedLines2',
  'basicThinLines',
  'basicWideInline',
  'basicWideMidline',
  'basicWideOutline',
  'weavingAngles',
  'weavingBraid',
  'weavingRibbon',
  'weavingStrips',
  'chainLink',
  'doubleD',
  'papyrus',
  'tornPaper',
  'tornPaperBlack',
  'woodwork',
  'xIllusions',
  'hypnotic',
  'crazyMaze',
  'celticKnotwork',
  'vine',
  'gradient',
  'decoArch',
  'decoArchColor',
  'fans',
  'northwest',
  'southwest',
  'seattle',
  'safari',
  'swirligig',
  'cornerTriangles',
  'certificateBanner',
])

const ART_SOLID = new Set(['whiteFlowers'])

/** Main colour (and outline ink) of the coloured bitmaps; monochrome ones take w:color / black. */
const ART_COLORS: Record<string, { fill: string; ink?: string }> = {
  zigZagStitch: { fill: '#E2E2E2' },
  gems: { fill: '#BFBFBF', ink: '#000000' },
  cakeSlice: { fill: '#FEEDC9', ink: '#000000' },
  peopleHats: { fill: '#FEFE7F', ink: '#BFBFBF' },
}

function artFamilyOf(val: string): ArtFamily {
  if (ART_ZIGZAG.has(val)) return 'zigzag'
  if (ART_DASHES.has(val)) return 'dashes'
  if (ART_DOUBLE.has(val)) return 'double'
  if (ART_SOLID.has(val)) return 'solid'
  return 'dots'
}

function svgTile(size: number, body: string): string {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 ${size} ${size}">${body}</svg>`
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}")`
}

/** Art side → CSS: a strip pattern for zigzag/dot rows, a border shorthand otherwise. */
function pageBorderArtCss(
  side: PageBorderSideName,
  val: string,
  heightPt: number,
  color: string | undefined,
): Pick<PageBorderSide, 'css' | 'art'> {
  const size = Math.max(2, Math.round((heightPt * 96) / 72))
  const known = ART_COLORS[val]
  const fill = color ?? known?.fill ?? (/Gray/.test(val) ? '#BFBFBF' : '#000000')
  const ink = color ? undefined : known?.ink
  const family = artFamilyOf(val)
  const horizontal = side === 'top' || side === 'bottom'
  if (family === 'dashes') return { css: `${size}px dashed ${fill}` }
  if (family === 'double') return { css: `${Math.max(3, Math.round(size / 2))}px double ${fill}` }
  if (family === 'solid') return { css: `${Math.max(1, Math.round(size / 8))}px solid ${fill}` }
  let body: string
  if (family === 'zigzag') {
    const lo = (size * 0.15).toFixed(2)
    const hi = (size * 0.85).toFixed(2)
    const mid = (size / 2).toFixed(2)
    const points = horizontal
      ? `0,${hi} ${mid},${lo} ${size},${hi}`
      : `${hi},0 ${lo},${mid} ${hi},${size}`
    body = `<polyline points="${points}" fill="none" stroke="${fill}" stroke-width="1.5"/>`
  } else {
    const r = (size * 0.32).toFixed(2)
    const stroke = ink ? ` stroke="${ink}" stroke-width="1"` : ''
    body = `<circle cx="${size / 2}" cy="${size / 2}" r="${r}" fill="${fill}"${stroke}/>`
  }
  return {
    art: {
      sizePx: size,
      backgroundImage: svgTile(size, body),
      backgroundSize: `${size}px ${size}px`,
      backgroundRepeat: horizontal ? 'repeat-x' : 'repeat-y',
    },
  }
}

/** Inline style of the art strip hugging `side` inside the page-border box. */
export function pageBorderArtStripStyle(
  side: PageBorderSideName,
  art: PageBorderArtStrip,
): Record<string, string> {
  const thickness = `${art.sizePx}px`
  const place: Record<string, string> =
    side === 'top' || side === 'bottom'
      ? { left: '0', right: '0', height: thickness, [side]: '0' }
      : { top: '0', bottom: '0', width: thickness, [side]: '0' }
  return {
    ...place,
    backgroundImage: art.backgroundImage,
    backgroundSize: art.backgroundSize,
    backgroundRepeat: art.backgroundRepeat,
  }
}

interface PageBorderSection {
  pageBorder: boolean
  pageBorderProps?: {
    display?: 'firstPage' | 'notFirstPage'
    offsetFrom?: 'page' | 'text'
    zOrder?: 'back'
    spacePt: number
    widthPt: number
    color?: string
    sides?: Partial<
      Record<
        PageBorderSideName,
        {
          val: string
          widthPt: number
          spacePt: number
          color?: string
          art?: true
          shadow?: true
          frame?: true
        }
      >
    >
  }
  marginTop: number
  marginRight: number
  marginBottom: number
  marginLeft: number
}

/**
 * Per-side page border box (w:pgBorders) for one section, in unzoomed CSS px.
 * offsetFrom='page': w:space measures from the paper edge; 'text': from the
 * text area inward margin edge.
 */
export function pageBorderStyleOf(section: PageBorderSection): PageBorderStyle | null {
  if (!section.pageBorder) return null
  const p = section.pageBorderProps
  const inset = (marginTwips: number, spacePt: number) => {
    const spacePx = (spacePt * 96) / 72
    return !p || p.offsetFrom === 'page'
      ? spacePx
      : Math.max(0, (marginTwips / 1440) * 96 - spacePx)
  }
  const margins = {
    top: section.marginTop,
    right: section.marginRight,
    bottom: section.marginBottom,
    left: section.marginLeft,
  }
  const sides: PageBorderStyle['sides'] = {}
  let boxShadow: string | undefined
  // legacy single-box fallback: pageBorder set without parse-side details
  const fallback: NonNullable<NonNullable<typeof p>['sides']>['top'] = {
    val: 'single',
    widthPt: p?.widthPt ?? 0.75,
    spacePt: p?.spacePt ?? 24,
    ...(p?.color ? { color: p.color } : {}),
  }
  const declared = p?.sides && Object.keys(p.sides).length > 0 ? p.sides : null
  for (const name of ['top', 'right', 'bottom', 'left'] as const) {
    const line = declared ? declared[name] : fallback
    if (!line) continue
    const insetPx = inset(margins[name], line.spacePt)
    if (line.art) {
      const color = line.color ? `#${line.color}` : undefined
      sides[name] = { ...pageBorderArtCss(name, line.val, line.widthPt, color), insetPx }
      if (line.shadow) boxShadow ??= pageBorderShadowCss(line.widthPt / 4, color ?? '#000000')
      continue
    }
    // w:color absent/auto on a parsed side = automatic (black), never a sibling side's color
    const color = `#${line.color ?? '000000'}`
    sides[name] = { css: pageBorderLineCss(line.val, line.widthPt, color, line.frame), insetPx }
    if (line.shadow) boxShadow ??= pageBorderShadowCss(line.widthPt, color)
  }
  return {
    ...(p?.display ? { display: p.display } : {}),
    ...(p?.zOrder ? { zOrder: p.zOrder } : {}),
    sides,
    ...(boxShadow ? { boxShadow } : {}),
  }
}

export interface PageFrame {
  top: number
  bottom: number
  /** horizontal extent on the page wrap (differing-width documents center narrower pages) */
  left: number
  width: number
}

/**
 * Page frames on the canvas: vertical bounds span between gap decorations (gap =
 * prev bottom margin + band + next top margin; zero-height cut markers are
 * boundaries too). The first page takes `first`, every later page the geometry
 * its gap carries (--gap-page-x/w) or, for markers without one, its predecessor's.
 */
export function pageFramesFromGaps(
  wrap: HTMLElement,
  zoomFactor: number,
  first?: { left: number; width: number },
  cuts?: readonly PageCut[],
): PageFrame[] {
  const wr = wrap.getBoundingClientRect()
  const paper = wrap.querySelector<HTMLElement>('.doc-page')
  const paperRect = paper?.getBoundingClientRect()
  const paperX = paperRect ? (paperRect.left - wr.left) / zoomFactor : 0
  first ??= { left: 0, width: (paperRect?.width ?? wr.width) / zoomFactor }
  type GapGeom = {
    top: number
    height: number
    mb: number
    mt: number
    page: { left: number; width: number } | null
  }
  // the carry spacer of a split floating table displaces the flow like a gap
  // but is no page turn (the table's own in-table gap at the same Y is)
  const fromDom = (): GapGeom[] =>
    Array.from(wrap.querySelectorAll<HTMLElement>(`${PAGE_TURN_SEL}, .page-gap-cut`))
      .map((g) => {
        const r = g.getBoundingClientRect()
        const cs = getComputedStyle(g)
        const mb = parseFloat(cs.getPropertyValue('--gap-mb')) || 0
        const mt = parseFloat(cs.getPropertyValue('--gap-mt')) || 0
        const x = parseFloat(g.style.getPropertyValue('--gap-page-x'))
        const w = parseFloat(g.style.getPropertyValue('--gap-page-w'))
        return {
          top: (r.top - wr.top) / zoomFactor,
          height: r.height / zoomFactor,
          mb,
          mt,
          page: Number.isFinite(x) && Number.isFinite(w) ? { left: x, width: w } : null,
        }
      })
      .sort((a, b) => a.top - b.top)
  const pm = wrap.querySelector<HTMLElement>('.ProseMirror.doc-page')
  const fromCuts = (): GapGeom[] | null => {
    if (!cuts || !pm) return null
    const off = (pm.getBoundingClientRect().top - wr.top) / zoomFactor
    const firstMt = parseFloat(getComputedStyle(pm).paddingTop) || 0
    return pagePaperEdges(cuts, firstMt).map((e) => ({
      top: off + e.gapTop,
      height: e.gap.heightPx,
      mb: e.gap.marginBottomPx,
      mt: e.gap.marginTopPx,
      page: e.gap.pageBox ?? null,
    }))
  }
  const build = (gaps: GapGeom[]): PageFrame[] => {
    const frames: PageFrame[] = []
    let geom = first!
    let top = 0
    for (const g of gaps) {
      frames.push({ top, bottom: g.top + g.mb, left: paperX + geom.left, width: geom.width })
      geom = g.page ?? geom
      top = g.top + g.height - g.mt
    }
    frames.push({
      top,
      bottom: wr.height / zoomFactor,
      left: paperX + geom.left,
      width: geom.width,
    })
    return frames
  }
  const cutGaps = fromCuts()
  if (!cutGaps) return build(fromDom())
  const frames = build(cutGaps)
  if (pageReaderShadow.enabled) {
    const dom = build(fromDom())
    const off =
      dom.length !== frames.length
        ? `count ${dom.length} vs ${frames.length}`
        : dom
            .map((f, i) =>
              Math.abs(f.top - frames[i].top) > 1 || Math.abs(f.bottom - frames[i].bottom) > 1
                ? `frame ${i} ${f.top.toFixed(1)}-${f.bottom.toFixed(1)} vs ${frames[i].top.toFixed(1)}-${frames[i].bottom.toFixed(1)}`
                : '',
            )
            .find(Boolean)
    if (off) pageReaderShadow.report('pageFrames', dom.length, frames.length, off)
  }
  return frames
}

/**
 * Page borders (w:pgBorders) as absolute per-page overlays on the page wrap.
 * The continuous canvas can't carry a real border per page, and w:display
 * needs pages skipped; page rects come from the gap widgets, like the
 * per-page screenshot slicing does.
 */
export function syncPageBorders(
  wrap: HTMLElement,
  style: PageBorderStyle | null,
  zoomFactor: number,
  first?: { left: number; width: number },
  cuts?: readonly PageCut[],
): void {
  let layer = wrap.querySelector(':scope > .page-border-overlays') as HTMLElement | null
  if (!style) {
    layer?.remove()
    return
  }
  if (!layer) {
    layer = document.createElement('div')
    layer.className = 'page-border-overlays'
    wrap.appendChild(layer)
  }
  // zOrder=back: the paper (.doc-page) is the editor root and owns its DOM, so
  // the layer stays a sibling and blends under the text instead (CSS)
  layer.classList.toggle('page-border-overlays-back', style.zOrder === 'back')
  layer.textContent = ''
  const { sides } = style
  let page = 0
  for (const f of pageFramesFromGaps(wrap, zoomFactor, first, cuts)) {
    if (f.bottom - f.top <= 10) continue
    const pageIdx = page++
    if (style.display === 'firstPage' && pageIdx > 0) continue
    if (style.display === 'notFirstPage' && pageIdx === 0) continue
    const el = document.createElement('div')
    el.className = 'page-border-overlay'
    const insetTop = sides.top?.insetPx ?? 0
    const insetBottom = sides.bottom?.insetPx ?? 0
    const insetLeft = sides.left?.insetPx ?? 0
    const insetRight = sides.right?.insetPx ?? 0
    el.style.top = `${f.top + insetTop}px`
    el.style.left = `${f.left + insetLeft}px`
    el.style.width = `${f.width - insetLeft - insetRight}px`
    el.style.height = `${f.bottom - f.top - insetTop - insetBottom}px`
    if (style.boxShadow) el.style.boxShadow = style.boxShadow
    for (const name of ['top', 'right', 'bottom', 'left'] as const) {
      const side = sides[name]
      if (!side) continue
      if (side.css)
        el.style[`border${name[0].toUpperCase()}${name.slice(1)}` as 'borderTop'] = side.css
      if (side.art) {
        const strip = document.createElement('div')
        strip.className = 'page-border-art'
        Object.assign(strip.style, pageBorderArtStripStyle(name, side.art))
        el.appendChild(strip)
      }
    }
    layer.appendChild(el)
  }
}

/**
 * Differing-width documents: the shared .doc-page paper goes transparent and each
 * page paints its own sheet (paper color + shadow) at its centered position, so a
 * portrait page next to a landscape one keeps its real width. null clears the layer.
 */
export function syncPageSheets(
  wrap: HTMLElement,
  zoomFactor: number,
  first: { left: number; width: number } | null,
  cuts?: readonly PageCut[],
): void {
  let layer = wrap.querySelector(':scope > .page-sheets') as HTMLElement | null
  if (!first) {
    layer?.remove()
    return
  }
  if (!layer) {
    layer = document.createElement('div')
    layer.className = 'page-sheets'
    wrap.appendChild(layer)
  }
  layer.textContent = ''
  for (const f of pageFramesFromGaps(wrap, zoomFactor, first, cuts)) {
    if (f.bottom - f.top <= 10) continue
    const el = document.createElement('div')
    el.className = 'page-sheet'
    el.style.top = `${f.top}px`
    el.style.height = `${f.bottom - f.top}px`
    el.style.left = `${f.left}px`
    el.style.width = `${f.width}px`
    layer.appendChild(el)
  }
}

/**
 * A phantom row inside a grown rowspan keeps to the columns the crossing cells
 * leave free. Laid over an occupied column, its cells are pushed right into
 * columns the table does not have; those take width from the real ones, the
 * cells re-wrap, the row heights change and the next pass cuts elsewhere.
 * A cell shrinks to its first free run. A header clone cell with no free
 * column is hidden and a copy of it is painted over the crossing cell at its
 * own column, as the page shows it; the copy hangs inside a cell that stayed
 * in the grid (an out-of-flow child of the row itself would be wrapped in an
 * anonymous cell and push a column again). A gap row keeps its one cell: the
 * fill hangs on it. Idempotent.
 */
function fitPhantomRows(
  table: HTMLTableElement,
  isPhantom: (tr: HTMLTableRowElement) => boolean,
): void {
  /** rows a cell above still takes in each column */
  const carry: number[] = []
  /** the same for the phantom rows' own cells (a header clone of several rows
   *  with a merge of its own), in the grid they were cloned from */
  let own: number[] = []
  const realCells: Array<[HTMLTableCellElement, number]> = []
  const lifted: Array<{
    host: HTMLTableCellElement
    hostCol: number
    cells: Array<[HTMLTableCellElement, number, number]>
  }> = []
  for (const tr of Array.from(table.rows)) {
    if (tr.classList.contains('doc-col-seam-turn')) continue
    if (isPhantom(tr)) {
      const isGap = tr.matches('.page-gap, .doc-col-seam')
      let col = 0
      let host: HTMLTableCellElement | null = null
      let hostCol = 0
      const cells: Array<[HTMLTableCellElement, number, number]> = []
      for (const td of Array.from(tr.cells)) {
        const base = Number(td.getAttribute('data-base-colspan')) || td.colSpan
        while ((own[col] ?? 0) > 0) col++
        for (let k = 0; k < base; k++) own[col + k] = td.rowSpan
        let run = 0
        let first = col
        while (first < col + base && (carry[first] ?? 0) > 0) first++
        while (first + run < col + base && !((carry[first + run] ?? 0) > 0)) run++
        const span = Math.max(run, isGap ? 1 : 0)
        const hide = span === 0
        if (hide) cells.push([td, col, col + base])
        else if (!host && !isGap) {
          host = td
          hostCol = first
        }
        col += base
        if (td.hidden !== hide) td.hidden = hide
        if (span === base || hide) {
          if (!hide) {
            if (td.colSpan !== base) td.colSpan = base
            td.removeAttribute('data-base-colspan')
          }
          continue
        }
        if (td.getAttribute('data-base-colspan') !== String(base))
          td.setAttribute('data-base-colspan', String(base))
        if (td.colSpan !== span) td.colSpan = span
      }
      for (let c = 0; c < own.length; c++) if ((own[c] ?? 0) > 0) own[c]--
      // copies of an earlier pass that no longer apply
      const keep = new Set(host ? cells.map(([, from, to]) => `${from}-${to}`) : [])
      for (const old of Array.from(tr.querySelectorAll<HTMLElement>('.page-rh-over'))) {
        if (old.parentElement !== host || !keep.has(old.dataset.rhCols ?? '')) old.remove()
      }
      for (const td of Array.from(tr.cells)) {
        const on = td === host && cells.length > 0
        if (td.classList.contains('page-rh-host') !== on) td.classList.toggle('page-rh-host', on)
      }
      if (host && cells.length > 0) lifted.push({ host, hostCol, cells })
    } else {
      own = []
      let col = 0
      for (const td of Array.from(tr.cells)) {
        while ((carry[col] ?? 0) > 0) col++
        for (let k = 0; k < td.colSpan; k++) carry[col + k] = td.rowSpan
        realCells.push([td, col])
        col += td.colSpan
      }
    }
    for (let c = 0; c < carry.length; c++) if ((carry[c] ?? 0) > 0) carry[c]--
  }
  if (lifted.length === 0) return
  // column edges from the real cells, measured before the first style write
  const box = table.getBoundingClientRect()
  const zoom = table.offsetWidth > 0 ? box.width / table.offsetWidth || 1 : 1
  const edges = new Map<number, number>()
  const wanted = new Set(
    lifted.flatMap((l) => [l.hostCol, ...l.cells.flatMap(([, from, to]) => [from, to])]),
  )
  for (const [td, col] of realCells) {
    if ([...wanted].every((c) => edges.has(c))) break
    if (!wanted.has(col) && !wanted.has(col + td.colSpan)) continue
    const r = td.getBoundingClientRect()
    if (!edges.has(col)) edges.set(col, (r.left - box.left) / zoom)
    if (!edges.has(col + td.colSpan)) edges.set(col + td.colSpan, (r.right - box.left) / zoom)
  }
  const px = (v: number) => `${Math.round(v * 10) / 10}px`
  for (const { host, hostCol, cells } of lifted) {
    const origin = edges.get(hostCol) ?? 0
    for (const [td, from, to] of cells) {
      const key = `${from}-${to}`
      let copy = Array.from(host.children).find(
        (c): c is HTMLElement => c instanceof HTMLElement && c.dataset.rhCols === key,
      )
      if (!copy) {
        copy = td.cloneNode(true) as HTMLElement
        stripResizeChrome(copy)
        copy.hidden = false
        copy.removeAttribute('id')
        copy.classList.add('page-rh-over')
        copy.dataset.rhCols = key
        host.appendChild(copy)
      }
      const left = px((edges.get(from) ?? 0) - origin)
      const width = px((edges.get(to) ?? 0) - (edges.get(from) ?? 0))
      if (copy.style.left !== left) copy.style.left = left
      if (copy.style.width !== width) copy.style.width = width
    }
  }
}

/**
 * Phantom table rows (page-gap rows, repeated-header clones) occupy grid row
 * slots, so a vMerge cell spanning across them exhausts its rowspan early and
 * every later cell in the row shifts one column left. Bridge: grow each
 * crossing cell's rowspan by the phantom rows inside its span, keeping the
 * source value in data-base-rowspan (clone/export paths drop phantom rows and
 * restore from it). Idempotent; with no phantom rows left it restores all cells.
 */
export function syncPhantomRowspans(root: HTMLElement): void {
  // ---- diagnostic (GOAL 22): phase attribution of the bridge ----
  const bT0 = performance.now()
  // ---------------------------------------------------------------------------
  const isPhantom = (tr: HTMLTableRowElement) =>
    tr.classList.contains('page-gap') || tr.classList.contains('page-repeat-header')
  const grown = new Set<HTMLTableCellElement>()
  const cutSpans: Array<[HTMLTableCellElement, HTMLTableRowElement, HTMLTableRowElement]> = []
  const withPhantoms: HTMLTableElement[] = []
  for (const table of Array.from(root.querySelectorAll('table'))) {
    const real: HTMLTableRowElement[] = []
    /** phantom rows between real[i-1] and real[i] */
    const phantomsBefore: number[] = []
    let pending = 0
    let hasPhantom = false
    for (const tr of Array.from(table.rows)) {
      // it stands in for the gap row beside it, never next to it in the grid
      if (tr.classList.contains('doc-col-seam-turn')) continue
      if (isPhantom(tr)) {
        pending++
        hasPhantom = true
        continue
      }
      phantomsBefore.push(pending)
      pending = 0
      real.push(tr)
    }
    if (!hasPhantom) continue
    real.forEach((tr, start) => {
      for (const td of Array.from(tr.cells)) {
        const base = Number(td.getAttribute('data-base-rowspan')) || td.rowSpan
        if (base <= 1) continue
        // phantoms strictly inside the span [start, start+base): each boundary counts once
        let extra = 0
        let resume = -1
        for (let r = start + 1; r < Math.min(start + base, real.length); r++) {
          if (resume < 0 && phantomsBefore[r] > 0 && hasGapBefore(real[r])) resume = r
          extra += phantomsBefore[r]
        }
        if (extra === 0) continue
        if (resume >= 0 && !table.classList.contains('doc-col-table'))
          cutSpans.push([td, tr, real[resume]])
        if (td.getAttribute('data-base-rowspan') !== String(base))
          td.setAttribute('data-base-rowspan', String(base))
        if (td.rowSpan !== base + extra) td.rowSpan = base + extra
        grown.add(td)
      }
    })
    withPhantoms.push(table)
  }
  for (const td of Array.from(
    root.querySelectorAll<HTMLTableCellElement>('td[data-base-rowspan], th[data-base-rowspan]'),
  )) {
    if (grown.has(td)) continue
    td.rowSpan = Number(td.getAttribute('data-base-rowspan')) || 1
    td.removeAttribute('data-base-rowspan')
  }
  const bScanMs = Math.round(performance.now() - bT0)
  // after the restore: the occupancy below reads the final rowspans
  const tFit0 = performance.now()
  for (const table of withPhantoms) fitPhantomRows(table, isPhantom)
  const bFitMs = Math.round(performance.now() - tFit0)
  // collapsed gap rows have no height to read
  if (root.classList.contains('measuring-natural')) {
    bFlushDiag(bT0, bScanMs, bFitMs, 0, withPhantoms.length, cutSpans.length)
    return
  }
  const placed = new Set<HTMLTableCellElement>()
  const tCut0 = performance.now()
  for (const [td, tr, resume] of cutSpans) if (placeCutSpan(td, tr, resume)) placed.add(td)
  for (const td of Array.from(root.querySelectorAll<HTMLTableCellElement>('[data-vm-cut]')))
    if (!placed.has(td)) clearCutSpan(td)
  const bCutMs = Math.round(performance.now() - tCut0)
  bFlushDiag(bT0, bScanMs, bFitMs, bCutMs, withPhantoms.length, cutSpans.length)
}

function bFlushDiag(
  t0: number,
  scanMs: number,
  fitMs: number,
  cutMs: number,
  tables: number,
  cuts: number,
): void {
  if (typeof window === 'undefined') return
  const d = ((
    window as unknown as { __bridgeDiag?: Array<Record<string, unknown>> }
  ).__bridgeDiag ??= [])
  d.push({ scanMs, fitMs, cutMs, totalMs: Math.round(performance.now() - t0), tables, cuts })
}

function hasGapBefore(tr: HTMLTableRowElement): boolean {
  for (let p = tr.previousElementSibling; p; p = p.previousElementSibling) {
    if (p.classList.contains('page-gap')) return true
    if (!p.classList.contains('page-repeat-header')) return false
  }
  return false
}

/** Word aligns a merged cell inside its part above the page cut (`room`); blocks that do not fit open the next part */
export function cutSpanPlacement(
  align: 'top' | 'middle' | 'bottom',
  room: number,
  blocks: ReadonlyArray<{ top: number; bottom: number }>,
): { fit: number; lead: number } {
  let fit = 0
  while (fit < blocks.length && blocks[fit].bottom <= room + 0.5) fit++
  const slack = Math.max(0, room - (fit > 0 ? blocks[fit - 1].bottom : 0))
  return { fit, lead: align === 'middle' ? slack / 2 : align === 'bottom' ? slack : 0 }
}

function clearCutSpan(td: HTMLElement): void {
  td.removeAttribute('data-vm-cut')
  for (const v of ['--vm-lead', '--vm-over', '--vm-gap']) td.style.removeProperty(v)
  for (const el of Array.from(td.querySelectorAll(':scope > [data-vm-part]')))
    el.removeAttribute('data-vm-part')
}

function placeCutSpan(
  td: HTMLTableCellElement,
  row: HTMLTableRowElement,
  resume: HTMLTableRowElement,
): boolean {
  let gapTop: HTMLElement = resume
  for (let p = resume.previousElementSibling; p instanceof HTMLTableRowElement;) {
    if (!p.classList.contains('page-gap') && !p.classList.contains('page-repeat-header')) break
    gapTop = p
    p = p.previousElementSibling
  }
  const zoom = td.offsetHeight > 0 ? td.getBoundingClientRect().height / td.offsetHeight : 0
  if (!(zoom > 0)) return false
  const y = gapTop.getBoundingClientRect().top
  return stampCutSpan(
    td,
    (y - row.getBoundingClientRect().top) / zoom,
    (resume.getBoundingClientRect().top - y) / zoom,
  )
}

/** `above`: cell top to the cut; `gap`: what the canvas draws between the two parts */
function stampCutSpan(td: HTMLTableCellElement, above: number, gap: number): boolean {
  const win = td.ownerDocument.defaultView
  if (!win || above <= 0 || td.querySelector('.page-gap')) return false
  const flow = Array.from(td.children).filter((el): el is HTMLElement => {
    if (!(el instanceof HTMLElement) || el.offsetHeight <= 0) return false
    const pos = win.getComputedStyle(el).position
    return pos !== 'absolute' && pos !== 'fixed'
  })
  if (flow.length === 0) return false
  const cs = win.getComputedStyle(td)
  const origin = flow[0].offsetTop - (parseFloat(win.getComputedStyle(flow[0]).marginTop) || 0)
  const blocks = flow.map((el) => ({
    top: el.offsetTop - origin,
    bottom: el.offsetTop - origin + el.offsetHeight,
  }))
  const va = td.style.verticalAlign
  const align = va === 'middle' || va === 'bottom' ? va : 'top'
  const room = above - (parseFloat(cs.paddingTop) || 0) - (parseFloat(cs.paddingBottom) || 0)
  const { fit, lead } = cutSpanPlacement(align, room, blocks)
  if (fit === blocks.length && lead < 0.05) return false
  const setVar = (name: string, px: number) => {
    const v = `${px.toFixed(1)}px`
    if (td.style.getPropertyValue(name) !== v) td.style.setProperty(name, v)
  }
  if (!td.hasAttribute('data-vm-cut')) td.setAttribute('data-vm-cut', '')
  setVar('--vm-lead', lead)
  setVar('--vm-over', fit < blocks.length ? above - blocks[fit].top : 0)
  setVar('--vm-gap', gap)
  for (const el of Array.from(td.querySelectorAll(':scope > [data-vm-part]')))
    if (!flow.includes(el as HTMLElement)) el.removeAttribute('data-vm-part')
  flow.forEach((el, i) => {
    const part = i < fit ? 'fit' : 'over'
    if (el.getAttribute('data-vm-part') !== part) el.setAttribute('data-vm-part', part)
  })
  return true
}

/** the print preview's canvas has no gap rows: cells a page start crosses between rows are stamped before cloning */
export function stampCutSpansAt(
  root: HTMLElement,
  pageStarts: readonly number[],
  yOf: (clientY: number) => number,
): void {
  unobserved(root, () => stampCutSpans(root, pageStarts, yOf))
}

function stampCutSpans(
  root: HTMLElement,
  pageStarts: readonly number[],
  yOf: (clientY: number) => number,
): void {
  const placed = new Set<HTMLElement>()
  const cells = pageStarts.length
    ? Array.from(root.querySelectorAll<HTMLTableCellElement>('td[rowspan], th[rowspan]'))
    : []
  for (const td of cells) {
    const tr = td.parentElement
    if (td.rowSpan <= 1 || !(tr instanceof HTMLTableRowElement)) continue
    const rect = td.getBoundingClientRect()
    const top = yOf(rect.top)
    const bottom = yOf(rect.bottom)
    const cut = pageStarts.find((y) => y > top + 1 && y < bottom - 1)
    if (cut === undefined) continue
    let row: Element | null = tr.nextElementSibling
    for (let n = 1; n < td.rowSpan && row; n++, row = row.nextElementSibling) {
      const rowTop = yOf(row.getBoundingClientRect().top)
      if (Math.abs(rowTop - cut) > 2) continue
      if (stampCutSpan(td, rowTop - top, 0)) placed.add(td)
      break
    }
  }
  for (const td of Array.from(root.querySelectorAll<HTMLTableCellElement>('[data-vm-cut]')))
    if (!placed.has(td)) clearCutSpan(td)
}

const decoKey = (d: Decoration) => `${d.from}:${(d.spec as { key?: string }).key ?? ''}`

/** entries that changed between two key lists (a replaced value counts once) */
function setDelta(prev: string[], next: string[]): number {
  const a = new Set(prev)
  const b = new Set(next)
  return Math.max(next.filter((k) => !a.has(k)).length, prev.filter((k) => !b.has(k)).length)
}

function sameGaps(a: DecorationSet, b: DecorationSet): boolean {
  const keyOf = (d: Decoration) => (d.spec as { key?: string }).key ?? ''
  const af = a.find()
  const bf = b.find()
  return (
    af.length === bf.length &&
    af.every((d, i) => d.from === bf[i].from && keyOf(d) === keyOf(bf[i]))
  )
}

/**
 * Canvas display correction for floating boxes: a box is absolutely positioned
 * from its anchor's flow position, so page-gap bands inserted between the anchor
 * and the box's virtual Y are not reflected in its offset — the box would overlap
 * the gray gap / next page header area. Translate each box by the gap height
 * above its virtual position (idempotent; runs after setPageGaps).
 */
export function syncFloatShifts(
  pm: HTMLElement,
  floats: Array<{
    el: HTMLElement
    top: number
    height?: number
    anchorTop?: number
    pinned?: boolean
    pageRelV?: boolean
    pageRelFromPage?: boolean
    noSpill?: boolean
  }>,
  origin: number,
  factor: number,
  firstPagePush = 0,
  /** the pass's cuts and carry spacers; without them the gap widgets are walked */
  layout?: { cuts: readonly PageCut[]; carries: readonly FlowCarry[] },
): void {
  if (floats.length === 0) return
  type Place = { above: number; pageStart: number; pagePush: number; widgetTop?: number }
  // in-table gap rows / repeated-header clones displace the DOM below them just
  // like top-level gap widgets: a float anchored after a multi-page table would
  // otherwise resolve one page too high (its virtual top already excludes them).
  // Gap rows inside a floating table grow only the float's own box.
  const domGaps = () => {
    const gaps: Array<{ v: number; h: number }> = []
    let acc = 0
    for (const el of Array.from(
      pm.querySelectorAll<HTMLElement>('.page-gap, .page-float-host, .page-repeat-header'),
    )) {
      if (insideFloatTable(el)) continue
      const r = el.getBoundingClientRect()
      const h = r.height - (parseFloat(el.dataset.leadDrop ?? '') || 0) * factor
      gaps.push({ v: (r.top - origin - acc) / factor, h })
      acc += h
    }
    return gaps
  }
  const gaps = !layout || pageReaderShadow.enabled ? domGaps() : null
  // a box sitting exactly on a widget's top edge reads a hair below it once its
  // rounded shift is subtracted
  const fromDom = (ref: number, abs: boolean): Place => {
    let above = 0
    let pageStart = 0
    for (const g of gaps!) {
      if (g.v <= ref + 0.1) {
        above += g.h
        if (abs && g.v >= pageStart) pageStart = g.v
      }
    }
    return { above, pageStart, pagePush: firstPagePush }
  }
  // the page starts at the slice boundary (the retired data-boundary-y); the
  // widget itself lands at flowTopPx, which is what the DOM walk sees
  const fromCuts = (ref: number, abs: boolean): Place => {
    const { cuts, carries } = layout!
    const p = cuts.length > 0 ? pageOfCut(cuts, ref, 0) : 0
    const turn = abs && p > 0
    return {
      above: flowOffsetAt(cuts, carries, ref) * factor,
      pageStart: turn ? cuts[p].start : 0,
      widgetTop: turn ? (cuts[p].gap?.flowTopPx ?? cuts[p].start) : 0,
      pagePush: abs ? (topPushAt(cuts, p) ?? firstPagePush) : firstPagePush,
    }
  }
  // reads first: a style write between two getBoundingClientRect calls forces
  // a whole-document layout per float (thousands of anchored pictures hung
  // the renderer for minutes)
  // Word draws an anchored object on its anchor's page. A flow box whose
  // virtual Y lies past a cut that follows its anchor (a cover paragraph
  // ending in a section break, its title boxes offset below it) still sits in
  // that page's blank remainder: counting the cut's gap would carry it onto
  // the next page over the body text. Boxes the anchor's page cannot hold
  // keep the virtual-Y walk (the spill block opened pages for them).
  const anchorPageHolds = (f: (typeof floats)[number]): boolean => {
    if (f.anchorTop === undefined) return false
    if (f.noSpill) return true
    if (!layout || layout.cuts.length === 0) return false
    const cut = layout.cuts[pageOfCut(layout.cuts, f.anchorTop + 0.5, 0)]
    if (!cut || cut.regions) return false
    return f.top + (f.height ?? 0) <= cut.end + cut.padPx + 1
  }
  const curTops = floats.map((f) => f.el.getBoundingClientRect().top)
  // tops are measured in the single flow: a box that follows its paragraph
  // moves with the column block that carries it
  const columnShiftOf = (el: HTMLElement): number => {
    const block = el.closest<HTMLElement>('.doc-col-block')
    return block ? parseFloat(getComputedStyle(block).getPropertyValue('--col-dy')) || 0 : 0
  }
  // A floating frame is an editable paragraph. Observed style writes to
  // its DOM would reparse it and undo the page shift.
  unobserved(pm, () =>
    floats.forEach((f, i) => {
      // page-absolute V boxes render on their ANCHOR's page at the page-relative
      // Y (Word): pinned tops already are page coords, pageRelV tops carry the
      // anchor position. Flow-positioned boxes keep their virtual Y, offset by
      // the gaps above their anchor (or above the box itself once it spills).
      const abs = !!(f.pinned || f.pageRelV)
      const ref = abs || anchorPageHolds(f) ? (f.anchorTop ?? f.top) + 0.5 : f.top
      const place = layout ? fromCuts(ref, abs) : fromDom(ref, abs)
      if (layout && gaps) {
        const dom = fromDom(ref, abs)
        const widgetTop = place.widgetTop ?? place.pageStart
        if (Math.abs(dom.pageStart - widgetTop) >= 0.5 || Math.abs(dom.above - place.above) > 1)
          pageReaderShadow.report(
            'floatShift',
            `${dom.pageStart.toFixed(1)}+${dom.above.toFixed(1)}`,
            `${widgetTop.toFixed(1)}+${place.above.toFixed(1)}`,
            `ref ${ref.toFixed(1)}`,
          )
      }
      const { above, pageStart, pagePush } = place
      // page-edge V offsets count from the pgMar top, not the header-pushed flow start
      const rel = f.pageRelV
        ? f.top - (f.anchorTop ?? 0) - (f.pageRelFromPage ? pagePush : 0)
        : f.top
      const desired = origin + (pageStart + rel + (abs ? 0 : columnShiftOf(f.el))) * factor + above
      writeFloatShift(f.el, appliedFloatShift(f.el) + (desired - curTops[i]) / factor)
    }),
  )
}

/**
 * Word resumes body text below the union of wrapTopAndBottom bands: consecutive
 * anchor paragraphs (photo walls) stack their own lines, not their bands, so a
 * later anchor's origin sits one line below the previous anchor — not below its
 * whole band. Collapse each non-last wrapper to its anchor line and extend the
 * run's last wrapper so following text still resumes below the band union.
 * Layout-affecting, so it runs before measurement; idempotent (inputs are the
 * static data-band values and the anchor-line heights).
 */
const SIDE_FLOAT_RE = /(?:^|\s)img-wrap-(?:square|tight|through)-(?:left|right)(?:\s|$)/

export function syncAnchorBands(pm: HTMLElement, factor: number, modernLayout = false): void {
  let run: HTMLElement[] = []
  // the inputs are static band data and anchor-line heights, so the writes
  // can wait until the walk has read everything (no layout per anchor run)
  const writes: Array<[HTMLElement, number]> = []
  const drops: Array<[HTMLElement, number]> = []
  const apply = (el: HTMLElement, minHeight: number): void => {
    writes.push([el, minHeight])
  }
  const lineOf = (el: HTMLElement): HTMLElement | null =>
    el.querySelector<HTMLElement>(':scope > .doc-anchor-strut, :scope > .doc-textbox-stray')
  // a previously applied drop pads the strut: not part of the line
  const lineHeightOf = (el: HTMLElement): number => {
    const strut = lineOf(el)
    if (!strut) return 0
    return strut.getBoundingClientRect().height / factor - (parseFloat(strut.style.paddingTop) || 0)
  }
  // Word lays a lone anchor paragraph's own line out against its own bands too:
  // a wrapTopAndBottom box cutting into the line pushes the line below the box
  // (probe: 1.5pt rules at 0..20pt of a 20.7pt line all drop it, at 25pt not).
  // Word 2013+ tests the box against the text box of the line (single spacing,
  // top-aligned), Word 2010 against the whole line. Runs keep their photo-wall
  // layout: a member's own drop is cleared.
  const ownDrop = (el: HTMLElement, line: number, inRun: boolean): number => {
    const strut = lineOf(el)
    if (!strut) return 0
    if (inRun || line <= 0 || el.dataset.bandBeside === '1' || el.dataset.bandKeep === '1') {
      drops.push([strut, 0])
      return 0
    }
    const lineTop = (strut.getBoundingClientRect().top - el.getBoundingClientRect().top) / factor
    const bands = bandsOf(el)
    const textH = modernLayout && bands.length ? line / autoLineMultOf(strut) : line
    let top = lineTop
    for (let guard = 0; guard < 64; guard++) {
      const hit = bands.filter(([a, b]) => a < top + textH && b > top)
      if (hit.length === 0) break
      top = Math.max(...hit.map(([, b]) => b))
    }
    const drop = Math.max(0, Math.round(top - lineTop))
    drops.push([strut, drop])
    return drop
  }
  const commit = (el: HTMLElement, minHeight: number): void => {
    const own = Math.round(parseFloat(el.dataset.band ?? '0') || 0)
    if (minHeight === own) {
      if (el.dataset.bandAdj === undefined) return
      delete el.dataset.bandAdj
      // what the wrapper's own markup reserves: its band, else its inline drawing
      const rest = own || parseFloat(el.dataset.inlineH ?? '') || 0
      el.style.minHeight = rest > 0 ? `${rest}px` : ''
      return
    }
    if (el.dataset.bandAdj === String(minHeight)) return
    el.dataset.bandAdj = String(minHeight)
    el.style.minHeight = minHeight > 0 ? `${minHeight}px` : ''
  }
  const bandsOf = (el: HTMLElement): Array<[number, number]> =>
    (el.dataset.bands ?? '')
      .split(' ')
      .map((s) => s.split(':').map(Number) as [number, number])
      .filter(([a, b]) => Number.isFinite(a) && Number.isFinite(b) && b > a)
  // union of the accumulated band intervals (photos in one row overlap; their
  // coverage must not double-count)
  const mergedOf = (intervals: Array<[number, number]>): Array<[number, number]> => {
    const sorted = [...intervals].sort((a, b) => a[0] - b[0])
    const out: Array<[number, number]> = []
    for (const [a, b] of sorted) {
      const last = out[out.length - 1]
      if (last && a <= last[1]) last[1] = Math.max(last[1], b)
      else out.push([a, b])
    }
    return out
  }
  // Word hangs the next anchor paragraph's picture from that paragraph's
  // undisplaced top: one line below where the previous anchor's own line
  // lands once its side-wrapped boxes stop blocking it on both sides (whole
  // line steps), not below the band (photo grid: the fourth picture beside
  // the third on the same page)
  const liftIntoBand = (wrapper: HTMLElement, float: HTMLElement): void => {
    if (wrapper.dataset.bandBeside === '1' || wrapper.dataset.bandKeep === '1') return
    const band = Math.round(parseFloat(wrapper.dataset.band ?? '0') || 0)
    const step = lineHeightOf(wrapper)
    if (band <= 0 || step <= 0) return
    if (float.dataset.anchorLiftBase === undefined) {
      float.dataset.anchorLiftBase = String(parseFloat(float.style.marginTop) || 0)
    }
    const base = parseFloat(float.dataset.anchorLiftBase) || 0
    const wr = wrapper.getBoundingClientRect()
    const rel = (r: DOMRect): [number, number, number, number] => [
      (r.left - wr.left) / factor,
      (r.right - wr.left) / factor,
      (r.top - wr.top) / factor,
      (r.bottom - wr.top) / factor,
    ]
    const boxes = Array.from(
      wrapper.querySelectorAll<HTMLElement>(
        // a single shape's box rides the chrome rotator (see shapeRotatorSpec)
        ':scope > .doc-textbox, :scope > .box-rotator > .doc-textbox, :scope > .doc-img-wrap',
      ),
    )
      .map((b) => rel(b.getBoundingClientRect()))
      .filter((b) => b[3] > b[2])
    const colW = wr.width / factor
    const blocked = (y: number): boolean => {
      const hit = boxes
        .filter((b) => b[2] < y + step && b[3] > y)
        .map((b): [number, number] => [b[0], b[1]])
      let gap = 0
      let end = 0
      for (const [a, b] of mergedOf(hit)) {
        gap = Math.max(gap, a - end)
        end = Math.max(end, b)
      }
      return Math.max(gap, colW - end) < 36
    }
    let y = 0
    while (y < band - 0.5 && blocked(y)) y += step
    y += step
    const target = base - (y < band - 0.5 ? band - y : 0)
    if (Math.abs((parseFloat(float.style.marginTop) || 0) - target) > 0.5) {
      float.style.marginTop = `${target.toFixed(1)}px`
    }
  }
  // a table-pushed band (data-band-beside) leaves side room: the empty
  // paragraphs between the anchor and the table lay their lines beside the
  // boxes in Word, so their heights come off the band instead of adding below
  let besideBand: HTMLElement | null = null
  let besideEmpties = 0
  const isEmptyParagraph = (el: HTMLElement): boolean =>
    el.tagName === 'P' && !(el.textContent ?? '').trim() && !el.querySelector('img, table')
  const settleBeside = (next: HTMLElement | null): void => {
    if (
      besideBand &&
      besideEmpties > 0 &&
      next &&
      (next.tagName === 'TABLE' || next.querySelector('table'))
    ) {
      const own = Math.round(parseFloat(besideBand.dataset.band ?? '0') || 0)
      const line = lineHeightOf(besideBand)
      apply(besideBand, Math.max(Math.round(line), Math.round(own - besideEmpties)))
    }
    besideBand = null
    besideEmpties = 0
  }
  const flush = (): void => {
    if (run.length > 1) {
      const intervals: Array<[number, number]> = []
      const tops: number[] = []
      let t = 0
      let bottom = 0
      // an anchor line that a band pushes down lands below every band it has
      // passed, never in a gap between two rows of an earlier wrapper (Word's
      // text position only moves down past a wrapTopAndBottom band). Side-room
      // bands (data-band-beside) are excluded: their paragraphs do lay out
      // next to the boxes.
      let floor = 0
      for (const el of run) {
        // an inline drawing is on the line: the line is as tall as the drawing
        const line = Math.max(lineHeightOf(el), parseFloat(el.dataset.inlineH ?? '') || 0)
        // the anchor's own line stays put when earlier bands barely graze it
        // (Word excludes text lines from wrap bands; the half-line tolerance
        // absorbs our taller-than-Word line boxes) and otherwise drops below
        // every band passed so far
        const merged = mergedOf(intervals)
        let cand = t
        for (let guard = 0; guard < 64 && line > 0; guard++) {
          const hit = merged.filter(([a, b]) => a < cand + line && b > cand)
          const covered = hit.reduce(
            (s, [a, b]) => s + Math.min(b, cand + line) - Math.max(a, cand),
            0,
          )
          if (covered <= line / 2) break
          cand = Math.max(floor, Math.min(...hit.map(([, b]) => b)))
        }
        tops.push(cand)
        const beside = el.dataset.bandBeside === '1'
        for (const [a, b] of bandsOf(el)) {
          intervals.push([cand + a, cand + b])
          bottom = Math.max(bottom, cand + b)
          if (!beside) floor = Math.max(floor, cand + b)
        }
        ownDrop(el, line, true)
        t = cand + line
        bottom = Math.max(bottom, t)
      }
      run.forEach((el, i) => {
        const h = i === run.length - 1 ? bottom - tops[i] : tops[i + 1] - tops[i]
        apply(el, Math.max(0, Math.round(h)))
      })
    } else if (run.length === 1) {
      apply(run[0], Math.round(parseFloat(run[0].dataset.band ?? '0') || 0))
      ownDrop(run[0], lineHeightOf(run[0]), false)
    }
    const last = run[run.length - 1]
    if (last?.dataset.bandBeside === '1') besideBand = last
    run = []
  }
  for (const el of Array.from(pm.children) as HTMLElement[]) {
    if (
      el.classList.contains('page-gap') ||
      el.classList.contains('page-float-host') ||
      el.classList.contains('page-float-carry') ||
      el.classList.contains('page-repeat-header')
    ) {
      continue
    }
    if (
      el.classList.contains('doc-protected-floating') &&
      !el.classList.contains('doc-protected-pagepinned')
    ) {
      settleBeside(null)
      run.push(el)
      continue
    }
    if (run.length === 1 && SIDE_FLOAT_RE.test(el.className)) liftIntoBand(run[0], el)
    flush()
    if (besideBand && isEmptyParagraph(el)) {
      const cs = getComputedStyle(el)
      besideEmpties +=
        el.getBoundingClientRect().height / factor +
        (parseFloat(cs.marginTop) || 0) +
        (parseFloat(cs.marginBottom) || 0)
      continue
    }
    settleBeside(el)
  }
  flush()
  settleBeside(null)
  for (const [el, minHeight] of writes) commit(el, minHeight)
  for (const [strut, drop] of drops) {
    const next = drop > 0 ? `${drop}px` : ''
    if (strut.style.paddingTop !== next) strut.style.paddingTop = next
    // the pad is now this layout's: the wrap pass must not take it for its own
    if (drop > 0) delete strut.dataset.obsDrop
  }
}

/**
 * Word keeps anchored objects on the page: a cell-anchored box whose negative
 * offset lifts it above the paper top (0219: a glossary title box -82pt above
 * a first-row cell paragraph rendered clipped off the paper) is pushed back
 * down to the paper edge. Cell boxes are overlay-only (zero flow footprint),
 * so the shift has no layout feedback. Idempotent via the same
 * --page-float-dy channel as syncFloatShifts.
 */
export function clampCellBoxTops(pm: HTMLElement, paperTop: number, factor: number): void {
  const boxes = Array.from(
    pm.querySelectorAll<HTMLElement>(
      '.doc-cell-boxes > .doc-textbox:not([data-cell-page]), .doc-cell-boxes > div:not([data-cell-page])',
    ),
  )
  const rects = boxes.map((box) => box.getBoundingClientRect())
  boxes.forEach((box, i) => {
    const r = rects[i]
    if (r.height <= 0) return
    const naturalTop = r.top - appliedFloatShift(box) * factor
    writeFloatShift(box, Math.max(0, (paperTop - naturalTop) / factor))
  })
}

/**
 * layoutInCell="0" boxes with a page/margin-relative offset (data-cell-page,
 * rendered from the cell origin like every cell box): Word positions them on
 * the anchor's page — a resume template's avatar and header bar anchored in
 * the first cell of a page-anchored floating table sit at the paper top, not
 * at the table. Translate each box from its cell-origin position to the page
 * position via --cell-page-dx/dy (the preview clones the inline vars; its
 * un-positioned strut resolves the same raw offsets against the page box) and
 * stamp the owning page so the preview hides the ride-along copies.
 * Idempotent: the applied shift is subtracted before measuring.
 */
/** screen-space paper top, top margin and section left margin of every page a
 *  gap opens: from the pass's cuts, else from the page-turn widgets */
export interface PaperTop {
  top: number
  mt: number
  ml: number
}

export function paperTopsOf(
  pm: HTMLElement,
  factor: number,
  cuts?: readonly PageCut[],
): PaperTop[] {
  const pmRect = pm.getBoundingClientRect()
  const fromDom = (): PaperTop[] =>
    Array.from(pm.querySelectorAll<HTMLElement>(PAGE_TURN_SEL)).map((el) => ({
      top:
        el.getBoundingClientRect().bottom -
        (parseFloat(el.style.getPropertyValue('--gap-mt')) || 0) * factor,
      mt: parseFloat(el.style.getPropertyValue('--gap-mt')) || 0,
      ml: parseFloat(el.style.getPropertyValue('--gap-ml')) || 0,
    }))
  if (!cuts) return fromDom()
  const firstMt = parseFloat(getComputedStyle(pm).paddingTop) || 0
  const tops = pagePaperEdges(cuts, firstMt)
    .filter((e) => e.gap.kind !== 'cut')
    .map((e) => ({
      top: pmRect.top + e.top * factor,
      mt: e.gap.marginTopPx,
      ml: e.gap.marginLeftPx,
    }))
  if (pageReaderShadow.enabled) {
    const dom = fromDom()
    const off =
      dom.length !== tops.length
        ? `count ${dom.length} vs ${tops.length}`
        : dom
            .map((d, i) =>
              Math.abs(d.top - tops[i].top) > 1
                ? `page ${i + 1} ${d.top.toFixed(1)} vs ${tops[i].top.toFixed(1)}`
                : '',
            )
            .find(Boolean)
    if (off) pageReaderShadow.report('paperTops', dom.length, tops.length, off)
  }
  return tops
}

/** index into `pages` of the page whose paper holds screen y (-1 = first page) */
function paperPageAt(pages: readonly PaperTop[], y: number): number {
  let page = -1
  for (const g of pages) {
    if (g.top > y + 0.5) break
    page++
  }
  return page
}

export function pinCellBoxesToPage(
  pm: HTMLElement,
  factor: number,
  cuts?: readonly PageCut[],
): void {
  const boxes = Array.from(
    pm.querySelectorAll<HTMLElement>('.doc-cell-boxes-page > .doc-textbox[data-cell-page]'),
  )
  if (boxes.length === 0) return
  const pmRect = pm.getBoundingClientRect()
  const pmCs = getComputedStyle(pm)
  const firstMt = parseFloat(pmCs.paddingTop) || 0
  const firstMl = parseFloat(pmCs.paddingLeft) || 0
  const pages = paperTopsOf(pm, factor, cuts)
  // a narrower section's page is centered on the shared paper: its blocks carry
  // the page's left edge as --page-cx (column-layout), which the target must add
  const pageLeftOf = (box: HTMLElement): number => {
    let block: HTMLElement | null = box
    while (block && block.parentElement !== pm) block = block.parentElement
    return block ? parseFloat(getComputedStyle(block).getPropertyValue('--page-cx')) || 0 : 0
  }
  const rects = boxes.map((box) => box.getBoundingClientRect())
  boxes.forEach((box, i) => {
    const r = rects[i]
    if (r.height <= 0) return
    const appliedX = parseFloat(box.dataset.cellPageDx ?? '') || 0
    const appliedY = parseFloat(box.dataset.cellPageDy ?? '') || 0
    const naturalTop = r.top - appliedY * factor
    const naturalLeft = r.left - appliedX * factor
    const idx = paperPageAt(pages, naturalTop)
    const page = idx + 1
    const paperTop = idx < 0 ? pmRect.top : pages[idx].top
    const mt = idx < 0 ? firstMt : pages[idx].mt
    const ml = idx < 0 ? firstMl : pages[idx].ml
    const offX = parseFloat(box.dataset.cellPageX ?? '') || 0
    const offY = parseFloat(box.dataset.cellPageY ?? '') || 0
    const fromPage = box.dataset.pageRelFrom === 'page'
    const targetTop = paperTop + (fromPage ? offY : mt + offY) * factor
    // only a paper-edge X (relativeFrom="page") skips the margin: margin-relative
    // and column-resolved offsets measure from the column start
    const fromPaperEdge = box.dataset.pageRelXFrom === 'page'
    const targetLeft = pmRect.left + (pageLeftOf(box) + (fromPaperEdge ? offX : ml + offX)) * factor
    const dy = (targetTop - naturalTop) / factor
    const dx = (targetLeft - naturalLeft) / factor
    if (Math.abs(dy - appliedY) > 0.5 || !box.dataset.cellPageDy) {
      box.style.setProperty('--cell-page-dy', `${dy.toFixed(1)}px`)
      box.dataset.cellPageDy = String(dy)
    }
    if (Math.abs(dx - appliedX) > 0.5 || !box.dataset.cellPageDx) {
      box.style.setProperty('--cell-page-dx', `${dx.toFixed(1)}px`)
      box.dataset.cellPageDx = String(dx)
    }
    if (box.dataset.pinPage !== String(page)) box.dataset.pinPage = String(page)
  })
}

/**
 * Run-anchored front/behind pictures with a page/margin-relative X
 * (data-page-rel-x): Word measures the offset from the paper edge or the body
 * left, but the picture renders from its anchor paragraph's box — one column
 * shift and one paragraph indent away from that origin. Measure the landing
 * and store the correction in --page-rel-x-pin (the canvas rule folds it into
 * the inline transform; preview clones ignore it and keep the column maths).
 * Idempotent: the applied undo is added back before measuring.
 */
export function pinPageRelXPictures(
  pm: HTMLElement,
  factor: number,
  cuts?: readonly PageCut[],
): void {
  const imgs = Array.from(
    pm.querySelectorAll<HTMLElement>(
      '.doc-anchor-origin .doc-inline-img-anchor > img[data-page-rel-x]',
    ),
  ).filter((img) => !img.closest('td'))
  if (imgs.length === 0) return
  const pmRect = pm.getBoundingClientRect()
  const pmCs = getComputedStyle(pm)
  const firstMl = parseFloat(pmCs.paddingLeft) || 0
  const pages = paperTopsOf(pm, factor, cuts)
  const pageLeftOf = (img: HTMLElement): number => {
    let block: HTMLElement | null = img
    while (block && block.parentElement !== pm) block = block.parentElement
    return block ? parseFloat(getComputedStyle(block).getPropertyValue('--page-cx')) || 0 : 0
  }
  const measured = imgs.map((img) => {
    const r = img.getBoundingClientRect()
    const undo = parseFloat(getComputedStyle(img).getPropertyValue('--page-rel-x-undo')) || 0
    return { left: r.left + undo * factor, top: r.top, height: r.height, pageLeft: pageLeftOf(img) }
  })
  imgs.forEach((img, i) => {
    const m = measured[i]
    if (m.height <= 0) return
    const idx = paperPageAt(pages, m.top)
    const ml = idx < 0 ? firstMl : pages[idx].ml
    const offX = parseFloat(img.dataset.pageRelXPx ?? '') || 0
    const fromPaperEdge = img.dataset.pageRelXFrom === 'page'
    const targetLeft = pmRect.left + (m.pageLeft + (fromPaperEdge ? offX : ml + offX)) * factor
    const pin = (m.left - targetLeft) / factor
    if (
      Math.abs(pin - (parseFloat(img.dataset.pageRelXPin ?? '') || 0)) > 0.5 ||
      !img.dataset.pageRelXPin
    ) {
      img.style.setProperty('--page-rel-x-pin', `${pin.toFixed(1)}px`)
      img.dataset.pageRelXPin = String(pin)
    }
  })
}

/** left edge (px from the text area's left) of a side-wrapped block picture lying wholly in a page margin */
export function marginStripPictureX(el: HTMLElement, textWidthPx: number): number | null {
  const x = parseFloat(el.dataset.pagePinX ?? '')
  const w = parseFloat(el.dataset.pagePinW ?? '')
  if (!Number.isFinite(x) || !(w > 0)) return null
  const ml =
    el.dataset.pagePinFrom === 'page'
      ? parseFloat(getComputedStyle(el).getPropertyValue('--doc-margin-left')) || 0
      : 0
  const left = x - ml
  return left + w <= 0.5 || left >= textWidthPx - 0.5 ? left : null
}

/**
 * A margin picture floats from its anchor's column, a column offset away from
 * its page position: store the measured difference in --page-pin-dx.
 * Idempotent: the applied shift is added back before measuring.
 */
export function pinMarginStripPictures(
  pm: HTMLElement,
  factor: number,
  cuts?: readonly PageCut[],
): void {
  const els = Array.from(
    pm.querySelectorAll<HTMLElement>(':scope > .doc-protected-image[data-page-pin-x]'),
  )
  if (els.length === 0) return
  const pmRect = pm.getBoundingClientRect()
  const firstMl = parseFloat(getComputedStyle(pm).paddingLeft) || 0
  const pages = paperTopsOf(pm, factor, cuts)
  const measured = els.map((el) => {
    const r = el.querySelector(':scope > .doc-img-wrap')?.getBoundingClientRect()
    const applied = parseFloat(el.dataset.pagePinDx ?? '') || 0
    return r && r.height > 0 ? { left: r.left + applied * factor, top: r.top, applied } : null
  })
  els.forEach((el, i) => {
    const m = measured[i]
    if (!m) return
    const idx = paperPageAt(pages, m.top)
    const mr = parseFloat(getComputedStyle(el).getPropertyValue('--doc-margin-right')) || 0
    // a narrower page is centred on the shared paper by --page-cx; a later
    // page's gap margin already counts it, the canvas padding does not
    const cx = parseFloat(getComputedStyle(el).getPropertyValue('--page-cx')) || 0
    const bodyLeft = idx < 0 ? firstMl + cx : pages[idx].ml
    const x = marginStripPictureX(el, pm.offsetWidth - bodyLeft - mr - cx)
    const pin = x === null ? 0 : (m.left - pmRect.left) / factor - bodyLeft - x
    if (Math.abs(pin) <= 0.5) {
      if (el.dataset.pagePinDx) {
        delete el.dataset.pagePinDx
        el.style.removeProperty('--page-pin-dx')
      }
    } else if (Math.abs(pin - m.applied) > 0.5 || !el.dataset.pagePinDx) {
      el.style.setProperty('--page-pin-dx', `${pin.toFixed(1)}px`)
      el.dataset.pagePinDx = String(pin)
    }
  })
}

/**
 * Run-anchored front/behind pictures with a paragraph-relative Y: Word measures
 * wp:posOffset from the paragraph top including w:spacing before, but the host
 * paragraph's margin-top sits outside the positioning box, so the picture lands
 * one spacing-before too low. Hand the host's space before to the picture: the
 * BlockPlan's for a planned paragraph (0 where the page lead dropped it or the
 * additive-spacing padding carries it), the computed margin for the rest.
 */
export function pinParagraphRelVPictures(
  pm: HTMLElement,
  planOf?: PlanOf,
  leadDropped?: ReadonlySet<HTMLElement>,
): void {
  const imgs = pm.querySelectorAll<HTMLElement>(
    '.doc-anchor-origin .doc-inline-img-anchor > img:not([data-page-rel-v])',
  )
  const additive = additiveParagraphSpacing()
  for (const img of imgs) {
    const host = img.closest<HTMLElement>('.doc-anchor-origin')
    if (!host) continue
    const plan = planOf?.(host)
    const planned =
      plan && plan.kind === 'para' && !plan.spaceBeforeInner && plan.spaceBeforePt !== undefined
        ? leadDropped?.has(host) || additive
          ? 0
          : (plan.spaceBeforePt * 96) / 72
        : undefined
    const before = Math.max(0, planned ?? (parseFloat(getComputedStyle(host).marginTop) || 0))
    const prev = parseFloat(img.style.getPropertyValue('--anchor-before')) || 0
    if (Math.abs(before - prev) > 0.1) {
      img.style.setProperty('--anchor-before', `${before.toFixed(1)}px`)
    }
  }
}

/** Word confines a layoutInCell picture to its cell: a negative anchor offset
 *  lifting it past the cell top is pushed back down (--cell-lift margin term). */
export function clampCellImageTops(pm: HTMLElement, factor: number): void {
  const imgs = Array.from(pm.querySelectorAll<HTMLElement>('td img[data-cell-lift]'))
  const rects = imgs.map((img) => {
    const cell = img.closest('td')
    if (!cell) return null
    const cs = getComputedStyle(cell)
    const inset = (parseFloat(cs.borderTopWidth) || 0) + (parseFloat(cs.paddingTop) || 0)
    return {
      top: img.getBoundingClientRect().top,
      cellTop: cell.getBoundingClientRect().top + inset * factor,
    }
  })
  imgs.forEach((img, i) => {
    const r = rects[i]
    if (!r) return
    const applied = parseFloat(img.dataset.cellLiftDy ?? '') || 0
    const next = Math.max(0, (r.cellTop - (r.top - applied * factor)) / factor)
    if (next < 0.5) {
      if (applied) {
        img.style.removeProperty('--cell-lift')
        delete img.dataset.cellLiftDy
      }
    } else if (Math.abs(next - applied) > 0.5) {
      img.style.setProperty('--cell-lift', `${next.toFixed(1)}px`)
      img.dataset.cellLiftDy = String(next)
    }
  })
}

/**
 * In-table page gaps paint their bands inside the spanning cell's
 * .page-gap-table-fill, whose containing block is the cell — origin at the
 * table's left edge, width the table's. An indented, margin-spilling, or
 * narrower-than-paper table therefore shifted the whole footer + gray band +
 * header strip off the paper (public issue #174: a full-width w:tblInd table
 * pushed the band 32px right of the page). Re-anchor each fill to the paper
 * box by measurement (idempotent — the absolute fill has no layout feedback;
 * runs after setPageGaps/setColumnLayout while the widgets' rects are final).
 * Strips and floating images inside the fill then live in paper coordinates,
 * same as block/inline gap boxes.
 */
export function alignTableGapFills(pm: HTMLElement, factor: number): void {
  const fills = pm.querySelectorAll<HTMLElement>('.page-gap-table-fill')
  if (fills.length === 0) return
  // 0.1px-rounded without forced decimals: serialized style values round-trip
  // ('-32.0px' would read back as '-32px' and defeat the dirty checks)
  const px = (v: number) => `${Math.round(v * 10) / 10}px`
  const pmRect = pm.getBoundingClientRect()
  // measure every cell before the first style write (one layout, not one per fill)
  const cellLefts = Array.from(fills, (fill) => fill.parentElement?.getBoundingClientRect().left)
  Array.from(fills).forEach((fill, i) => {
    const cellLeft = cellLefts[i]
    if (cellLeft === undefined) return
    // differing-width documents: the fill covers the table's own page, not the paper
    const gap = fill.closest<HTMLElement>('.page-gap')
    const pageX = parseFloat(gap?.style.getPropertyValue('--gap-page-x') ?? '')
    const pageW = parseFloat(gap?.style.getPropertyValue('--gap-page-w') ?? '')
    const onPage = Number.isFinite(pageX) && Number.isFinite(pageW)
    const left = px((pmRect.left - cellLeft) / factor + (onPage ? pageX : 0))
    const width = px(onPage ? pageW : pmRect.width / factor)
    if (fill.style.left !== left) fill.style.left = left
    if (fill.style.width !== width) fill.style.width = width
    // inset:0 from the stylesheet would over-constrain against the explicit width
    if (fill.style.right !== 'auto') fill.style.right = 'auto'
  })
}

/**
 * Differing-width documents: gap header/footer strips live inside gap boxes whose
 * origin shifts with the next section's margins (and, for in-table gaps, with the
 * spanning cell's grid position), so no static left fits every gap kind. Align
 * each strip to the body blocks' left edge by measurement (idempotent; runs after
 * setPageGaps while the widgets' rects are final).
 */
export function alignGapHfStrips(pm: HTMLElement, bodyLeftPx: number, factor: number): void {
  const pmLeft = pm.getBoundingClientRect().left
  const canvasTarget = pmLeft + bodyLeftPx * factor
  const strips = Array.from(pm.querySelectorAll<HTMLElement>('.page-gap-hf'))
  // widget DOM reused from an equal-width era still carries the stylesheet
  // centering (left:50% + translateX(-50%)): pin every strip before measuring,
  // or the increment is applied against the wrong base. Pins, then one round
  // of measurement, then the shifts: a write between two measurements forces
  // a whole-document layout per strip
  for (const el of strips) {
    if (el.style.transform !== 'none') el.style.transform = 'none'
    if (!el.style.left) el.style.left = '0px'
  }
  const stripLefts = strips.map((el) => el.getBoundingClientRect().left)
  strips.forEach((el, i) => {
    // prefer the strip's own section inset (--hf-ml: the footer above a section
    // break belongs to the PREVIOUS section, the header below it to the next one),
    // then the gap's next-section inset (--gap-ml, makeGapEl): mixed-margin
    // documents must not pin every strip to the first section's column; strips
    // with neither (legacy widget DOM) keep the canvas target
    const own =
      el.style.getPropertyValue('--hf-ml') ||
      el.closest<HTMLElement>('.page-gap')?.style.getPropertyValue('--gap-ml')
    const ownPx = own ? parseFloat(own) : NaN
    const target = Number.isFinite(ownPx) ? pmLeft + ownPx * factor : canvasTarget
    const delta = (target - stripLefts[i]) / factor
    if (Math.abs(delta) < 0.5) return
    el.style.left = `${((parseFloat(el.style.left) || 0) + delta).toFixed(1)}px`
  })
  // floating header images and footnote areas carry their paper x; an image's own
  // rect includes the anchor translate, so re-anchor from the positioned host's origin
  const anchored = Array.from(pm.querySelectorAll<HTMLElement>('.page-gap [data-paper-x]'))
  const hostLefts = anchored.map((el) => el.offsetParent?.getBoundingClientRect().left)
  anchored.forEach((el, i) => {
    const hostLeft = hostLefts[i]
    if (hostLeft === undefined) return
    const left = (parseFloat(el.dataset.paperX!) - (hostLeft - pmLeft) / factor).toFixed(1)
    if (el.style.left !== `${left}px`) el.style.left = `${left}px`
  })
}

/** remove all float display shifts (leaving print view) */
export function clearFloatShifts(pm: HTMLElement): void {
  unobserved(pm.querySelector('.ProseMirror') ?? pm, () => {
    for (const el of Array.from(pm.querySelectorAll<HTMLElement>('[data-page-float-dy]'))) {
      floatShiftTarget(el).style.removeProperty('--page-float-dy')
      delete el.dataset.pageFloatDy
    }
  })
}
