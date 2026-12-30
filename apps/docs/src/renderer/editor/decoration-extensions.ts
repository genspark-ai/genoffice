import { SEG_BREAKABLE_RE } from '../text-layout/script-rules'
import { dropCapGapOf, dropCapLinesOf } from './drop-cap'
import { Extension, type Editor } from '@tiptap/core'
import { Plugin, PluginKey, type EditorState, type Transaction } from '@tiptap/pm/state'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { isInTable } from '@tiptap/pm/tables'
import { t } from '../i18n/locale'
import { type StyleInfo, type TabStop } from '@genoffice/docx-engine'

/**
 * Custom schema mirroring the docx-engine Block model 1:1.
 * Every top-level node carries `docxIndex` (patch anchor, null = new) and
 * `aiChanged` (diff highlighting for AI edits).
 */

import { SearchHighlight, type ListNumberingStorage } from './extensions'
import { revisionDisplayState, runFillDecls } from './marks'
import { parseReflectionAttr } from './text-effects'
import {
  noteReflection,
  paragraphReflection,
  reflectionAttr,
  type RunReflection,
} from './text-reflection'
import type { RevisionDisplayMode } from './revision-view'
import {
  affectsBorderGroup,
  borderGroupKey,
  borderMergeFlags,
  type ParaBorderAttrs,
  type StyleBorderLookup,
} from './para-border-merge'
import { rangeSlot } from '../dom-range'
import { PHASED_CONTENT_SETTLED_EVENT, isPhasedContentPending } from '../phased-content'
import { TOC_PAGE_REFRESH_META } from './toc-refresh'
import {
  DOC_CSS_COMMITTED_EVENT,
  WRAP_WIDTHS_COMMITTED_EVENT,
  wrapWidthBlocksOf,
} from './cjk-punct-shrink'
import { appendsAtEnd, touchedTopLevelBlocks } from './touched-blocks'
import {
  DeferredMeasure,
  SETTLED_MEASURE_DELAY_MS,
  SettledParagraphCache,
  editedTextblocks,
  noteFloatTransaction,
  noteLateRewrap,
  structureGeneration,
} from './settled-measure'
import { blockDecorationPlugin } from './local-edit'
import { pageGapPositions } from './pagination-gaps'

const alignRange = rangeSlot()

export const searchPluginKey = new PluginKey<DecorationSet>('docSearch')

const hasKeptHits = (set: DecorationSet | undefined): boolean =>
  !!set &&
  set !== DecorationSet.empty &&
  set.find(undefined, undefined, (spec) => spec.kept === true).length > 0

function dropKeptHits(view: EditorView): boolean {
  if (hasKeptHits(searchPluginKey.getState(view.state)))
    view.dispatch(view.state.tr.setMeta(searchPluginKey, { ranges: [], activeIndex: 0 }))
  return false
}

/** decorates search hits; FindPanel pushes ranges via setMeta(searchPluginKey) */
export const SearchHighlightExtension = Extension.create({
  name: 'docSearch',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: searchPluginKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, old) {
            const meta = tr.getMeta(searchPluginKey) as SearchHighlight | undefined
            if (meta) {
              return DecorationSet.create(
                tr.doc,
                meta.ranges.map((r, i) =>
                  // inline-rules: allow — search highlight
                  Decoration.inline(
                    r.from,
                    r.to,
                    {
                      class: i === meta.activeIndex ? 'search-hit search-hit-active' : 'search-hit',
                    },
                    { kept: meta.kept === true },
                  ),
                ),
              )
            }
            if (tr.docChanged && hasKeptHits(old)) return DecorationSet.empty
            return old.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)
          },
          handleDOMEvents: {
            mousedown: (view) => dropKeptHits(view),
            // a key that belongs to an input method composition must not meet a transaction
            keydown: (view, event) =>
              event.isComposing || event.keyCode === 229 ? false : dropKeptHits(view),
          },
        },
      }),
    ]
  },
})

export const pendingCommentPluginKey = new PluginKey<DecorationSet>('pendingComment')

/**
 * keeps the to-be-commented range visibly highlighted while the comment
 * composer holds focus (the native selection highlight disappears on blur)
 */
export const PendingCommentHighlightExtension = Extension.create({
  name: 'pendingComment',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: pendingCommentPluginKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, old) {
            const meta = tr.getMeta(pendingCommentPluginKey) as
              { from: number; to: number } | null | undefined
            if (meta === null) return DecorationSet.empty
            if (meta) {
              return DecorationSet.create(tr.doc, [
                // inline-rules: allow — pending comment range
                Decoration.inline(meta.from, meta.to, { class: 'comment-pending' }),
              ])
            }
            return old.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)
          },
        },
      }),
    ]
  },
})

export const resolvedCommentsPluginKey = new PluginKey<Set<string>>('resolvedComments')

/**
 * Word hides the in-text shading of resolved comment threads. App pushes the
 * resolved id set via meta; spans whose ids are all resolved get un-highlighted.
 */
export const ResolvedCommentsExtension = Extension.create({
  name: 'resolvedComments',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: resolvedCommentsPluginKey,
        state: {
          init: () => new Set<string>(),
          apply(tr, old) {
            const meta = tr.getMeta(resolvedCommentsPluginKey) as Set<string> | undefined
            return meta ?? old
          },
        },
        props: {
          decorations(state) {
            const done = resolvedCommentsPluginKey.getState(state)
            if (!done || done.size === 0) return null
            const markType = state.schema.marks.comment
            const decos: Decoration[] = []
            state.doc.descendants((node, pos) => {
              if (!node.isText) return
              const mark = node.marks.find((m) => m.type === markType)
              if (!mark) return
              const ids = String(mark.attrs.ids ?? '')
                .split(' ')
                .filter(Boolean)
              if (ids.length === 0 || !ids.every((id) => done.has(id))) return
              decos.push(
                // inline-rules: allow — resolved comment range
                Decoration.inline(pos, pos + node.nodeSize, { class: 'doc-comment-resolved' }),
              )
            })
            return DecorationSet.create(state.doc, decos)
          },
        },
      }),
    ]
  },
})

/**
 * Plugin state for inline decorations that are a pure function of each text
 * node: a full scan at init, then only the top-level blocks a transaction
 * touched recompute (a `decorations` prop rescanned the whole document on
 * every view update — tens of ms per keystroke on a 10k-paragraph file).
 */
function textDecorationState(
  key: PluginKey<DecorationSet>,
  decosOf: (
    node: ProseMirrorNode,
    pos: number,
    out: Decoration[],
    parent: ProseMirrorNode | null,
    index: number,
  ) => void,
) {
  const scan = (root: ProseMirrorNode, base: number, out: Decoration[]) =>
    root.descendants((node, pos, parent, index) => {
      if (node.isText) decosOf(node, base + pos, out, parent, index)
    })
  const full = (doc: ProseMirrorNode) => {
    const decos: Decoration[] = []
    scan(doc, 0, decos)
    return decos.length > 0 ? DecorationSet.create(doc, decos) : DecorationSet.empty
  }
  return {
    key,
    state: {
      init: (_config: unknown, state: EditorState) => full(state.doc),
      apply(tr: Transaction, old: DecorationSet) {
        if (!tr.docChanged) return old
        const touched = touchedTopLevelBlocks(tr)
        if (!touched) return full(tr.doc)
        let set = appendsAtEnd(tr) ? old : old.map(tr.mapping, tr.doc)
        const decos: Decoration[] = []
        for (const offset of touched) {
          const node = tr.doc.nodeAt(offset)
          if (!node) continue
          const end = offset + node.nodeSize
          const stale = set.find(offset, end).filter((d) => d.from >= offset && d.to <= end)
          if (stale.length) set = set.remove(stale)
          scan(node, offset + 1, decos)
        }
        return decos.length ? set.add(tr.doc, decos) : set
      },
    },
    props: {
      decorations(state: EditorState) {
        return key.getState(state)
      },
    },
  }
}

// ---- tab stop rendering extension ----

export const tabStopPluginKey = new PluginKey<DecorationSet>('tabStops')
/** transaction meta: the lowest doc position whose paragraph changed height
 *  after a tab decoration landed; the paginator resumes a pass from there */
export const tabReflowMeta = 'tabReflow'

/** first paragraph whose height moved since the heights were taken, if any */
export function tabReflowStart(
  before: ReadonlyMap<number, number>,
  heightOf: (pos: number) => number | null,
): number | null {
  let from: number | null = null
  for (const [pos, h] of before) {
    const now = heightOf(pos)
    if (now !== null && Math.abs(now - h) > 0.5 && (from === null || pos < from)) from = pos
  }
  return from
}

const TWIPS_PER_PX = 15
/** fallback when the document's settings.xml declares no w:defaultTabStop (Word: 0.5") */
const DEFAULT_TAB_TWIPS = 720
/** the document's default tab stop was changed: every default tab is measured again */
export const DEFAULT_TAB_STOP_CHANGED_EVENT = 'genoffice:default-tab-stop'

export interface TabStopStorage {
  /** settings.xml w:defaultTabStop (twips); 0 = zero-width default tabs (Word barely advances) */
  defaultTabStopTwips: number | null
}

declare module '@tiptap/core' {
  interface Storage {
    tabStops: TabStopStorage
  }
}

interface MeasuredTab {
  pos: number
  /** CSS tab-size (px) for this tab's decoration span */
  cssSize: number
  leader?: string
  /** run carries the underline mark: browsers do not draw text-decoration
   *  across a tab advance, so the gap gets a border-bottom line instead */
  underlined?: boolean
  /** no room left on the line: render at half a space (the smallest advance
   *  Chromium honours without skipping to the next stop) */
  collapsed?: boolean
  /** right/center/decimal tab whose short segment fits at the stop:
   *  white-space:pre glues the tab to the word after it so a rounding
   *  overflow cannot strand the segment on the next line */
  glue?: boolean
  /** rendered as a box of this width (layout px) because no tab-size can
   *  express the advance: a first-line tab inside the hanging area, or a stop
   *  closer than Chromium's minimum tab advance (see measureParagraph) */
  fixed?: number
  /** stop past the right edge with only whitespace behind it: the tab opens a
   *  new (blank) line and advances to its first stop there */
  wrap?: boolean
  rtl?: boolean
}

export interface TabTargetInput {
  /** tab position in tab-origin space (layout px) */
  x: number
  minAdv: number
  segWidth: number
  /** this tab's segment plus everything after it up to a hard break */
  restWidth: number
  paraW: number
  stops: Array<{ x: number; val: TabStop['val']; leader?: string }>
  /** default tab grid (layout px); 0 = zero-width default tabs */
  gridPx: number
  /** left indent (tab-origin px) of a paragraph whose first line starts before
   *  it (w:hanging); only passed for tabs on that first line */
  hangingX?: number
  /** the segment can wrap on its own (spaces / CJK): Word keeps the stop and
   *  wraps a segment overflowing the edge by more than a space (probe 2026-09-17) */
  segBreakable?: boolean
  /** nothing but whitespace follows this tab up to the line end */
  restBlank?: boolean
}

export interface TabTarget {
  target: number
  /** where the text after the tab logically starts: the stop itself for a
   *  collapsed tab short of its stop (the rendered advance is only a
   *  Chromium-safe approximation), so a following tab chains from the stop */
  start: number
  val: TabStop['val']
  leader?: string
  collapsed: boolean
  /** stop closer than Chromium's minimum tab advance: rendered as a box of the
   *  exact advance (tab-size would skip to the following stop) */
  boxed: boolean
  glue: boolean
  /** left stop past the edge with a blank rest: Word wraps the tab on to a
   *  new line instead of packing it against the edge (corpus 2026-10-21) */
  wrap: boolean
}

// Word takes any stop strictly ahead of the tab, however close (probe
// 2026-10-22: one twip short of a default or custom stop still lands on it;
// exactly on it goes to the next). The slack only absorbs LayoutUnit (1/64 px)
// measurement noise for text ending exactly on a stop.
const STOP_SLACK = 1 / 32

/**
 * Where a tab at `x` lands: the next custom stop, else the default grid.
 * On the first line of a hanging indent Word treats the left indent as an
 * implicit stop: a tab before it lands there unless a custom stop sits in
 * between, and custom stops beyond it are not considered for that tab.
 * Right/decimal/center stops place the segment's end/middle at the stop.
 * A stop that would push the segment past the paragraph width pins it flush
 * to the right edge (Word never wraps such TOC-style lines; Chromium would).
 * In-column left stops advance to the stop and let a segment too wide for
 * the trailing space wrap naturally — but a left stop past the right edge
 * pins too (TOC page numbers), and so does a short segment that still fits
 * flush right of the tab: wrapping it makes non-last lines justify-stretch,
 * whose inflated measurements feed back into ever-larger targets
 * (three-column signature rows). Pinning reserves room for everything after
 * this tab (restWidth), so a run of trailing tabs packs against the edge
 * instead of spilling over. The 1px slack keeps the 0.5px cssSize round-up
 * from re-triggering wrap.
 *
 * Chromium breaks a line after a tab like after a space, so a right-ish tab
 * whose short segment fits at the stop is glued to it (white-space:pre on the
 * tab span: the boundary from a pre tab to the following text is not a break
 * opportunity) and the segment cannot be stranded on the next line by a
 * rounding overflow. A segment that no longer fits before its stop is not
 * glued: Word collapses the tab to zero width and lets the text flow on from
 * the tab's position, wrapping only at the margin — it never pulls the word
 * before the tab down to keep the segment at the stop. Tabs whose remaining
 * line content exceeds half the column keep Chromium's own wrapping.
 */
export function resolveTabTarget(input: TabTargetInput): TabTarget {
  const { x, minAdv, segWidth, restWidth, paraW, gridPx, hangingX } = input
  // a stop nearer than the minimum advance collapses below instead of being skipped
  let next = input.stops.find((s) => s.x > x + STOP_SLACK)
  const inHang = hangingX !== undefined && x < hangingX
  if (inHang && !(next && next.x <= hangingX)) next = { x: hangingX, val: 'left' }
  let target: number
  let val: TabStop['val'] = 'left'
  let leader: string | undefined
  if (next) {
    target = next.x
    val = next.val
    leader = next.leader
  } else if (gridPx > 0) {
    // same rule for the default grid: a stop barely ahead is taken, not skipped
    target = (Math.floor((x + STOP_SLACK) / gridPx) + 1) * gridPx
  } else {
    // defaultTabStop 0: Word advances the caret imperceptibly (tdf#168607)
    target = x + minAdv
  }
  // decimal is approximated as right (no '.'-splitting)
  if (val === 'right' || val === 'decimal') target -= segWidth
  else if (val === 'center') target -= segWidth / 2
  // no flush-right pin inside the hanging area: Word wraps the first-line
  // text on to the left indent rather than stranding the label
  const overflow = target + segWidth - (paraW - 1)
  // a custom stop set on the edge itself is reached on the line; a default one there wraps
  const onEdge = !!next && target <= paraW + 0.5
  if (val === 'left' && target > paraW - 1 && input.restBlank && !onEdge)
    return {
      target,
      start: target,
      val,
      leader,
      collapsed: false,
      boxed: false,
      glue: false,
      wrap: true,
    }
  if (
    overflow > 0 &&
    (val !== 'left' ||
      target > paraW - 1 ||
      (!inHang && paraW - segWidth - 1 > x && !(input.segBreakable && overflow > minAdv)))
  )
    target = paraW - 1 - restWidth
  let collapsed = false
  let boxed = false
  const start = Math.max(x, target)
  if (target < x + minAdv) {
    // Chromium skips a tab whose distance to its stop is under half the
    // paragraph font's space width to the *next* stop (a whole tab-size,
    // pushing the segment onto the next line). A stop barely ahead is Word's
    // landing point, so it becomes a box of the exact advance; with no room
    // before the edge Word collapses the tab to zero width, approximated by
    // the smallest advance Chromium honours (minAdv = space + 1)
    if (target > x) boxed = true
    else {
      collapsed = true
      target = x + minAdv / 2 + 0.5
    }
  }
  const glue =
    !collapsed && val !== 'left' && val !== 'bar' && segWidth > 0 && restWidth <= paraW / 2
  return { target, start, val, leader, collapsed, boxed, glue, wrap: false }
}

/**
 * Measures every tab character (in any textblock, including table cells) and
 * turns it into a tab-stop jump: the paragraph gets `tab-size: 0` (class
 * has-tab-stops) and each tab char gets an inline decoration with a per-span
 * `tab-size: <length>`. Chromium ignores letter-/word-spacing on tab chars,
 * but honors a length tab-size: the tab advances to the next multiple of it
 * counted from the paragraph's content edge — with size = stop position and
 * the tab left of the stop, it lands exactly on the stop. The tab stays a
 * plain text character, so an ancestor <u>'s underline is drawn across the
 * gap — signature blanks like "By: ____" depend on this.
 *
 * Word measures stops from the text column edge (page margin / cell content
 * edge) while CSS measures from the paragraph content edge, so the paragraph
 * indent (margin/padding-left) is subtracted when converting.
 *
 * Measure → decorate → re-measure converges (a tab's target is absolute, not
 * cumulative) and is guarded by a signature check to avoid dispatch loops.
 */
/** nodes are immutable, so the has-tab verdict per textblock never goes stale */
const paraHasTabCache = new WeakMap<ProseMirrorNode, boolean>()
function paraHasTab(node: ProseMirrorNode): boolean {
  let hasTab = paraHasTabCache.get(node)
  if (hasTab === undefined) {
    hasTab = node.textContent.includes('\t')
    paraHasTabCache.set(node, hasTab)
  }
  return hasTab
}
// tabs are laid out once the tail has settled
noteLateRewrap(paraHasTab)

let spaceMeasureCtx: CanvasRenderingContext2D | null | undefined
/** width of a space glyph in the paragraph's computed font (px, layout space) */
type LineCoords = { left: number; top: number; bottom: number }

/**
 * Width of the text after a tab up to the next tab / paragraph end, for the
 * pin decision below. A segment whose end sits on a later line has wrapped: the
 * endpoints no longer measure it, and being at least the column wide it can
 * never be pinned flush right (prod 013: a claim whose last line ended near the
 * right edge measured a bogus 522px "segment" and pinned its tab to a space).
 */
export function tabSegmentWidth(
  start: LineCoords,
  end: LineCoords,
  paraW: number,
  zoom: number,
): number {
  if (!sameVisualLine(start, end)) return paraW
  return Math.max(0, (end.left - start.left) / zoom)
}

/**
 * Two caret rects sit on one line when either's vertical middle falls inside
 * the other: a plain overlap test also matched consecutive lines whose boxes
 * overlap under a tight line rule (line=177 auto: 20px boxes 15px apart), which
 * read the next line's tab as a same-line continuation.
 */
export function sameVisualLine(
  a: { top: number; bottom: number },
  b: { top: number; bottom: number },
): boolean {
  const midA = (a.top + a.bottom) / 2
  const midB = (b.top + b.bottom) / 2
  return (midA > b.top && midA < b.bottom) || (midB > a.top && midB < a.bottom)
}

function spaceWidthPx(cs: CSSStyleDeclaration): number {
  if (spaceMeasureCtx === undefined)
    spaceMeasureCtx = document.createElement('canvas').getContext('2d')
  if (!spaceMeasureCtx) return 4
  spaceMeasureCtx.font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`
  const w = spaceMeasureCtx.measureText(' ').width + (parseFloat(cs.letterSpacing) || 0)
  // 20% headroom: run-level fonts/sizes inside the paragraph may shape wider
  return Math.max(1, w * 1.2)
}

type InkRect = { left: number; right: number; top: number; bottom: number }

/** bidi reorders an RTL segment's runs, so its two end carets do not span it: its boxes do */
export function tabSegmentRectsWidth(
  rects: ReadonlyArray<InkRect>,
  paraW: number,
  zoom: number,
): number {
  const ink = rects.filter((r) => r.right > r.left)
  if (ink.length === 0) return 0
  if (ink.some((r) => !sameVisualLine(r, ink[0]))) return paraW
  const left = Math.min(...ink.map((r) => r.left))
  const right = Math.max(...ink.map((r) => r.right))
  return (right - left) / zoom
}

/** tab position from the tab origin: Word counts an RTL paragraph's stops from the right column edge */
export function tabInlineX(
  edge: number,
  origin: number,
  alignShift: number,
  zoom: number,
  rtl: boolean,
): number {
  return rtl ? (origin - edge - alignShift) / zoom : (edge - alignShift - origin) / zoom
}

function tabGlyphRect(view: EditorView, pos: number): DOMRect | null {
  const { node, offset } = view.domAtPos(pos, 1)
  if (node.nodeType !== Node.TEXT_NODE || node.nodeValue?.[offset] !== '\t') return null
  const range = document.createRange()
  range.setStart(node, offset)
  range.setEnd(node, offset + 1)
  return range.getClientRects()[0] ?? null
}

function segmentRects(view: EditorView, from: number, to: number): DOMRect[] {
  const start = view.domAtPos(from, 1)
  const end = view.domAtPos(to, -1)
  const range = document.createRange()
  range.setStart(start.node, start.offset)
  range.setEnd(end.node, end.offset)
  return Array.from(range.getClientRects())
}

/**
 * Leader width (layout px): the free width of the title's last line when the
 * page number fits before the right tab stop; else the "leader + page" unit
 * drops to the next line, bare when the title stopped short of the stop (Word
 * wraps only the number) or filling that line up to the stop when the title
 * ran past it (Word wraps the tab itself and lays its leader there).
 */
export function tocLeaderGap(
  titleLastRight: number,
  lineLeft: number,
  stopRight: number,
  pageWidth: number,
  minGap: number,
): number {
  const free = stopRight - titleLastRight - pageWidth
  if (free >= minGap) return free
  if (titleLastRight < stopRight) return 0
  return Math.max(0, stopRight - lineLeft - pageWidth)
}

export interface TocLineGeometry {
  rtl: boolean
  /** padding box of the entry body and its inline paddings (client px) */
  body: { left: number; right: number; padLeft: number; padRight: number }
  /** the title's last line fragment nearest the line end */
  titleLast: { left: number; right: number }
  /** the column: the wrapper's margin box edge on the paragraph's start side */
  columnStart: number | null
  /** right tab stop from that edge (client px); null = the body's end edge */
  stop: number | null
  pageWidth: number
  minGap: number
}

/**
 * tocLeaderGap on the inline axis of the entry: an RTL entry starts at the
 * right edge, its stop is measured leftwards from there and the page number
 * closes the line on the left.
 */
export function tocLineFreeGap(g: TocLineGeometry): number {
  const sign = g.rtl ? -1 : 1
  const left = g.body.left + g.body.padLeft
  const right = g.body.right - g.body.padRight
  const start = sign * (g.rtl ? right : left)
  const end = sign * (g.rtl ? left : right)
  const stop =
    g.stop !== null && g.columnStart !== null ? Math.min(end, sign * g.columnStart + g.stop) : end
  const titleEnd = sign * (g.rtl ? g.titleLast.left : g.titleLast.right)
  return tocLeaderGap(titleEnd, start, stop, g.pageWidth, g.minGap)
}

/**
 * Refit a cached TOC leader gap after the page number's width changed without
 * any other layout input moving (the TOC page refresh rewrites the number span
 * in place). The new, wider number can wrap the tail before the writer runs,
 * and the justified title then measures to the column edge; carrying the fit
 * over by the page-width delta keeps a line that fitted on one line, shrinking
 * the leader by the same width (dropping bare when it no longer fits). Null
 * when the cached entry cannot be adapted (first measure, other inputs moved).
 */
export function tocGapAfterPageWidthChange(
  cached: { px: number; pageW: number; bodyW: number; zoom: number },
  next: { pageW: number; bodyW: number; zoom: number },
): number | null {
  if (cached.px <= 0) return null
  if (Math.abs(cached.zoom - next.zoom) >= 1e-4) return null
  if (Math.abs(cached.bodyW - next.bodyW) >= 0.01) return null
  if (Math.abs(next.pageW - cached.pageW) <= 0.05) return null
  const fit = cached.px - (next.pageW - cached.pageW) / next.zoom
  return fit > 0 ? fit : 0
}

/** last client rect of a node's contents, taking a wrapped line's trailing fragment */
function lastLineRect(el: HTMLElement, rtl: boolean): DOMRect | null {
  const range = alignRange()
  range.selectNodeContents(el)
  const rects = Array.from(range.getClientRects()).filter((r) => r.width > 0 || r.height > 0)
  if (rects.length === 0) return null
  let last = rects[0]
  for (const r of rects)
    if (
      r.bottom > last.bottom + 0.5 ||
      (Math.abs(r.bottom - last.bottom) <= 0.5 && (rtl ? r.left < last.left : r.right > last.right))
    )
      last = r
  return last
}

const MEASURE_RETRY_MAX = 10
const TOC_GAP_SLACK_PX = 1
/**
 * Distinct decoration signatures tolerated between external invalidations
 * (edit / resize / font load). A convergent measure→decorate→re-measure
 * settles within a couple of dispatches; seeing a signature twice (or an
 * ever-drifting stream of new ones) means decorating keeps changing the very
 * layout being measured. Each dispatch re-enters update() synchronously, so
 * an unguarded oscillation recurses until the stack overflows (observed on
 * tab-heavy government forms: the renderer hangs at 100% CPU).
 */
const MEASURE_SIGS_MAX = 8

/** times the tab measurer gave up converging (read by the pagination debug snapshot) */
export const tabLayoutDiag = { freezes: 0 }

/** the transaction being dispatched is the pass's TOC page-number refresh: its
 *  page spans changed width, so the leader gaps must be re-fitted (the page
 *  number growing a digit otherwise wraps the tail onto a second line) */
let tocPageRefreshPending = false

/**
 * Per paragraph (document order), the page gaps standing inside its text as
 * offsets from its start: tabs are measured with those gaps in place, and a
 * pagination pass moves them without touching the document.
 */
export function gapsInsideParagraphs(
  gapAt: readonly number[],
  paras: ReadonlyArray<{ pos: number; node: { nodeSize: number } }>,
): string[] {
  let g = 0
  return paras.map((para) => {
    const end = para.pos + para.node.nodeSize
    while (g < gapAt.length && gapAt[g] <= para.pos) g++
    let sig = ''
    for (; g < gapAt.length && gapAt[g] < end; g++) sig += `${gapAt[g] - para.pos},`
    return sig
  })
}

class TabLayoutView {
  private lastSig = ''
  private seenSigs = new Set<string>()
  private frozen = false
  private retryRaf = 0
  private retries = 0
  private resizeObserver?: ResizeObserver
  private lastDomWidth = -1
  /** tab paragraph heights before the last decoration dispatch */
  private heightsBefore = new Map<number, number>()
  /** the element each height in `heightsBefore` was read from */
  private heightEls = new Map<number, HTMLElement>()
  /** serial of the last edited textblock the early-exit check looked at */
  private tabEditsSeen = 0
  /** only what an edit inside one paragraph touched is measured, until a layout input changes */
  private afterTyping = false
  /** the settled event's cold measure, deferred out of the synchronous
   *  dispatch so it does not stack on the task that ends the load; a
   *  pagination pass flushes it before it slices (flushDeferredMeasures) */
  private afterSettled = new DeferredMeasure(() => {
    // ---- diagnostic (GOAL 22): the deferred measure's own cost ----
    const t0 = performance.now()
    try {
      this.measure([])
    } finally {
      const d = ((
        window as unknown as { __wrapDiag2?: Record<string, { calls: number; ms: number }> }
      ).__wrapDiag2 ??= {})
      const e = (d['tabs:settled-deferred'] ??= { calls: 0, ms: 0 })
      e.calls++
      e.ms += performance.now() - t0
    }
  })
  private structureSeen = -1
  private results = new SettledParagraphCache<MeasuredTab[]>(
    (r, d) => r.map((t) => ({ ...t, pos: t.pos + d })),
    undefined,
    false,
  )
  private gapsMeasured = new WeakMap<ProseMirrorNode, string>()
  /** toc entries already sized, keyed by element; the gap they were given */
  private tocGaps = new WeakMap<
    HTMLElement,
    { gap: string; px: number; pageW: number; bodyW: number; zoom: number }
  >()
  // font swaps change text metrics, which shifts every tab's start x
  private onFontsLoaded = () => {
    this.invalidate()
    this.measure()
  }
  private onPhasedSettled = (event?: Event) => {
    // ---- throwaway instrumentation (GOAL 22): per-listener dispatch cost ----
    const t0 = performance.now()
    const type = (event as unknown as { type?: string } | undefined)?.type
    const wkey = `tabs:${type ?? 'init'}`
    try {
      this.afterTyping = false
      // A default-tab-stop change moves tab positions without resizing the
      // paragraph, so rectKey cannot see it — the only case that needs the full
      // cache clear. Wrap widths / settle / doc-css are already invalidated
      // pointwise inside measure(): a changed wrap width shows up in rectKey
      // (offsetWidth), a changed gap set is forgotten by gapsInsideParagraphs.
      // Clearing everything on every convergence pass re-measured every tab
      // paragraph each time (the WRAP_WIDTHS listener fired ~7x during open).
      if (type === DEFAULT_TAB_STOP_CHANGED_EVENT) this.results.clear()
      this.restartConvergence()
      // settled measures only the delta (what the streaming left unsettled —
      // settled results keep without a box read), deferred off the synchronous
      // dispatch: on a large document the delta is the cold measure of the
      // whole tail, and running it inside the dispatch stacked it on the task
      // that ends the load. A wrap-widths event that names its blocks measures
      // only those paragraphs, synchronously.
      if (type === PHASED_CONTENT_SETTLED_EVENT) {
        this.afterSettled.schedule(SETTLED_MEASURE_DELAY_MS)
        return
      }
      const scoped = type === WRAP_WIDTHS_COMMITTED_EVENT && event ? wrapWidthBlocksOf(event) : null
      this.measure(scoped, type !== WRAP_WIDTHS_COMMITTED_EVENT || this.tocInBlocks(scoped))
    } finally {
      const d = ((
        window as unknown as { __wrapDiag2?: Record<string, { calls: number; ms: number }> }
      ).__wrapDiag2 ??= {})
      const e = (d[wkey] ??= { calls: 0, ms: 0 })
      e.calls++
      e.ms += performance.now() - t0
    }
  }

  constructor(
    private view: EditorView,
    private storage: TabStopStorage,
  ) {
    this.measure()
    document.fonts?.addEventListener('loadingdone', this.onFontsLoaded)
    document.addEventListener(PHASED_CONTENT_SETTLED_EVENT, this.onPhasedSettled)
    // section wrap widths / document CSS land after the first measure and
    // re-wrap TOC titles without touching the editor root's width
    document.addEventListener(DOC_CSS_COMMITTED_EVENT, this.onPhasedSettled)
    document.addEventListener(WRAP_WIDTHS_COMMITTED_EVENT, this.onPhasedSettled)
    document.addEventListener(DEFAULT_TAB_STOP_CHANGED_EVENT, this.onPhasedSettled)
    if (typeof ResizeObserver !== 'undefined') {
      // width-only trigger: height changes on every keystroke
      this.resizeObserver = new ResizeObserver(() => {
        const w = this.view.dom.offsetWidth
        if (w === this.lastDomWidth) return
        this.lastDomWidth = w
        this.invalidate()
        this.measure()
      })
      this.resizeObserver.observe(view.dom)
    }
  }

  /** external layout input changed: every paragraph is measured again */
  private invalidate() {
    this.afterTyping = false
    this.results.clear()
    this.restartConvergence()
  }

  private restartConvergence() {
    this.seenSigs.clear()
    this.frozen = false
  }

  /** whether a scoped wrap-widths measure touches TOC entries: their leaders
   *  only need re-fitting when a TOC line itself moved, or a global input
   *  (doc css / fonts / resize / settled) invalidated the layout */
  private tocInBlocks(blocks: readonly HTMLElement[] | null): boolean {
    if (!blocks) return true
    for (const el of blocks)
      if (el.matches('.doc-toc-line') || el.querySelector('.doc-toc-line')) return true
    return false
  }

  update(view: EditorView, prevState: EditorState) {
    let tocDirty = false
    if (view.state.doc !== prevState.doc) {
      if (tocPageRefreshPending) {
        tocPageRefreshPending = false
        this.afterTyping = true
        this.restartConvergence()
        // TOC page refresh rewrites page numbers only: no tab-stop paragraph
        // changed, but the entry leaders must re-fit the new page widths before
        // the paginator measures the lines again
        this.layoutTocLines()
        return
      }
      // typing inside one paragraph leaves every other paragraph its node, its
      // width and so its tabs; any other edit can move the tabs of paragraphs it
      // did not replace (a list renumbered, a column resized)
      if (structureGeneration() === this.structureSeen) {
        this.afterTyping = true
        this.restartConvergence()
        // a text edit in paragraphs that carry no tab (before or after) cannot
        // move a tab decoration nor a TOC leader: skip the enumeration,
        // gap-position copy and DOM reads of measure() (audit QW-2)
        if (!this.tabEditTouches(view, prevState)) return
      } else {
        this.invalidate()
        tocDirty = true
      }
    } else if (
      // selection-only transactions change neither the doc nor tab layout; the
      // plugin-state check keeps the measure→decorate→re-measure convergence alive
      tabStopPluginKey.getState(view.state) === tabStopPluginKey.getState(prevState)
    ) {
      return
    } else {
      this.signalReflow()
    }
    this.measure(undefined, tocDirty)
  }

  /** whether any textblock edited since the last check has (or had) a tab; the
   *  edits are structure-preserving, so a block index means the same in the
   *  previous and the current document */
  private tabEditTouches(view: EditorView, prevState: EditorState): boolean {
    const doc = view.state.doc
    const old = prevState.doc
    let seen = this.tabEditsSeen
    let touches = false
    for (const edit of editedTextblocks()) {
      if (edit.serial <= this.tabEditsSeen) continue
      seen = Math.max(seen, edit.serial)
      if (touches) continue
      if (edit.pos > doc.content.size) {
        touches = true
        continue
      }
      const index = doc.resolve(edit.pos).index(0)
      if (index >= doc.childCount || index >= old.childCount) {
        touches = true
        continue
      }
      if (paraHasTab(doc.child(index)) || paraHasTab(old.child(index))) touches = true
    }
    if (!touches) this.tabEditsSeen = seen
    return touches
  }

  /** `el` is the paragraph element when the caller already has it (from the
   *  settled-measure cache): `view.nodeDOM(pos)` walks every top-level child */
  private paraHeight(pos: number, el?: HTMLElement | null): number | null {
    const target = el ?? this.view.nodeDOM(pos)
    return target instanceof HTMLElement ? target.getBoundingClientRect().height : null
  }

  /** decorations are not doc updates: tell the paginator when they re-wrapped a paragraph */
  private signalReflow() {
    const from = tabReflowStart(this.heightsBefore, (pos) =>
      this.paraHeight(pos, this.heightEls.get(pos)),
    )
    if (from === null) return
    const { view } = this
    view.dispatch(view.state.tr.setMeta(tabReflowMeta, from).setMeta('addToHistory', false))
  }

  destroy() {
    document.fonts?.removeEventListener('loadingdone', this.onFontsLoaded)
    document.removeEventListener(PHASED_CONTENT_SETTLED_EVENT, this.onPhasedSettled)
    document.removeEventListener(DOC_CSS_COMMITTED_EVENT, this.onPhasedSettled)
    document.removeEventListener(WRAP_WIDTHS_COMMITTED_EVENT, this.onPhasedSettled)
    document.removeEventListener(DEFAULT_TAB_STOP_CHANGED_EVENT, this.onPhasedSettled)
    this.resizeObserver?.disconnect()
    if (this.retryRaf) cancelAnimationFrame(this.retryRaf)
    this.afterSettled.cancel()
  }

  /** initial-load dispatches measure before the DOM is measurable; retry on rAF (bounded) */
  private scheduleRetry() {
    if (this.retryRaf || this.retries >= MEASURE_RETRY_MAX) return
    this.retries++
    this.retryRaf = requestAnimationFrame(() => {
      this.retryRaf = 0
      this.measure()
    })
  }

  private measure(scoped?: readonly HTMLElement[] | null, tocDirty = true) {
    if (this.retryRaf) {
      cancelAnimationFrame(this.retryRaf)
      this.retryRaf = 0
    }
    const { view } = this
    // a streamed tail is still landing: measured once, when it has (settled event)
    if (isPhasedContentPending()) return
    if (!view.dom.isConnected) {
      this.scheduleRetry()
      return
    }
    // every edited textblock is looked at by this pass: the early-exit check
    // starts from the next edit
    for (const edit of editedTextblocks())
      if (edit.serial > this.tabEditsSeen) this.tabEditsSeen = edit.serial

    if (tocDirty) this.layoutTocLines()

    const paras: Array<{ node: ProseMirrorNode; pos: number }> = []
    view.state.doc.descendants((node, pos) => {
      if (!node.isTextblock) return true
      if (paraHasTab(node)) paras.push({ node, pos })
      return false
    })

    gapsInsideParagraphs(pageGapPositions(view.state), paras).forEach((gaps, i) => {
      const { node } = paras[i]
      if ((this.gapsMeasured.get(node) ?? '') !== gaps) this.results.forget(node)
      if (gaps) this.gapsMeasured.set(node, gaps)
      else this.gapsMeasured.delete(node)
    })
    this.structureSeen = structureGeneration()
    this.heightsBefore = new Map()
    this.heightEls = new Map()
    const paraRanges: Array<{ from: number; to: number }> = []
    const tabs: MeasuredTab[] = []
    let measurable = false
    const measurePara = (para: { node: ProseMirrorNode; pos: number }, el: HTMLElement) => {
      // Chromium lays tabs out in left-aligned space and only then justifies the
      // line (Word order too). A justification suspension used to ride a root
      // class here; the class change dirtied Blink's whole document subtree
      // (allDescendantsMightBeInvalid — a full-document style recalc per
      // measurement, ~250k elements), and the loop converges without it: a
      // paragraph measures under the alignment its line stands in, the
      // line-shift correction in measureParagraph covers centred/right lines,
      // and justified lines keep their stretched spacing (Word-order difference
      // the probe document's gates show as harmless).
      // only a paragraph measured anew can be given other decorations
      const h = this.paraHeight(para.pos, el)
      if (h !== null) {
        this.heightsBefore.set(para.pos, h)
        this.heightEls.set(para.pos, el)
      }
      return this.measureParagraph(para.node, para.pos, el)
    }
    // a wrap-widths event that names its blocks measures only those paragraphs;
    // the rest keep their settled results (measureWithin falls back to null)
    const measuredAll =
      (scoped && this.results.measureWithin(view, paras, measurePara, scoped)) ??
      this.results.measureAll(view, paras, measurePara, this.afterTyping)
    paras.forEach((para, i) => {
      const measured = measuredAll[i]
      if (!measured) return
      measurable = true
      // a paragraph left out of the layout keeps the browser's own tab advance
      if (measured.length > 0)
        paraRanges.push({ from: para.pos, to: para.pos + para.node.nodeSize })
      tabs.push(...measured)
    })

    if (paras.length > 0 && !measurable) {
      this.scheduleRetry()
      return
    }
    this.retries = 0

    // positions are left out: the decorations in place move with the text, so
    // typing ahead of a tab paragraph changes nothing there is to dispatch
    const sig = JSON.stringify(
      paras.map((para, i) => measuredAll[i]?.map((t) => ({ ...t, pos: t.pos - para.pos })) ?? null),
    )
    const old = tabStopPluginKey.getState(view.state)
    // the same result over decorations a replaced range took with it is not in place
    const inPlace = (old?.find().length ?? 0) === paraRanges.length + tabs.length
    if (sig === this.lastSig && inPlace) return
    if (this.frozen) return
    if (this.seenSigs.has(sig) || this.seenSigs.size >= MEASURE_SIGS_MAX) {
      // oscillation: keep the current decorations until an edit/resize/font
      // load invalidates, instead of dispatching (and recursing) forever
      this.frozen = true
      tabLayoutDiag.freezes++
      console.warn('[docs] tab-stop layout did not converge; keeping current tab decorations')
      return
    }
    this.seenSigs.add(sig)
    this.lastSig = sig

    if (tabs.length === 0 && paraRanges.length === 0 && (!old || old === DecorationSet.empty))
      return

    const decos: Decoration[] = []
    for (const r of paraRanges)
      decos.push(Decoration.node(r.from, r.to, { class: 'has-tab-stops' }))
    for (const t of tabs) {
      // the wrap's forced break and a glyph leader share ::before; the blank
      // line has no text to lead to, so the break wins
      const leader = t.leader && t.leader !== 'none' && !t.wrap ? ` doc-tab-leader-${t.leader}` : ''
      const underline = t.underlined ? ' doc-tab-underline' : ''
      const fixed = t.fixed !== undefined
      const collapse = t.collapsed && !fixed ? ' doc-tab-collapse' : ''
      const glue = t.glue && !fixed ? ' doc-tab-glue' : ''
      const box = fixed ? ' doc-tab-fixed' : ''
      const wrap = t.wrap ? ' doc-tab-wrap' : ''
      const rtl = t.rtl && leader ? ' doc-tab-rtl' : ''
      decos.push(
        // inline-rules: allow — maps the tab layout's result for one tab character
        Decoration.inline(
          t.pos,
          t.pos + 1,
          {
            class: `doc-tab${leader}${underline}${collapse}${glue}${box}${wrap}${rtl}`,
            style: fixed ? `width:${t.fixed}px` : `tab-size:${t.cssSize}px`,
          },
          { wrap: t.wrap },
        ),
      )
    }
    view.dispatch(view.state.tr.setMeta(tabStopPluginKey, decos).setMeta('addToHistory', false))
  }

  /**
   * TOC entries: size each leader to the free width of the title's last line
   * so the page number closes that line, or drop leader + page to a full-width
   * line when it cannot (Word's right tab). Written straight onto the NodeView
   * DOM: decorations do not reach inside a protected node, and preview clones
   * copy the inline style with the markup. Entries whose height moved tell the
   * paginator through the tab reflow meta.
   */
  private layoutTocLines() {
    const { view } = this
    const lines = view.dom.querySelectorAll<HTMLElement>('.doc-toc-line')
    if (lines.length === 0) return
    const changed: Array<{ el: HTMLElement; before: number }> = []
    const pending: Array<{
      tail: HTMLElement
      gap: string
      el: HTMLElement
      entry: { gap: string; px: number; pageW: number; bodyW: number; zoom: number }
    }> = []
    // read everything first, then write: alternating would relayout per entry
    for (const el of lines) {
      const body = el.querySelector<HTMLElement>(':scope > .doc-toc-body')
      const title = body?.querySelector<HTMLElement>(':scope > .doc-toc-title')
      const tail = body?.querySelector<HTMLElement>(':scope > .doc-toc-tail')
      const page = tail?.querySelector<HTMLElement>(':scope > .doc-toc-page')
      if (!body || !title || !tail || !page || el.offsetWidth === 0) continue
      const bodyRect = body.getBoundingClientRect()
      if (bodyRect.width === 0) continue
      const zoom = el.getBoundingClientRect().width / el.offsetWidth
      const cs = getComputedStyle(body)
      const rtl = cs.direction === 'rtl'
      const titleLast = lastLineRect(title, rtl)
      if (!titleLast) continue
      const pageW = page.getBoundingClientRect().width
      // the right tab stop is measured from the column edge (the wrapper's margin box)
      const stopPt = parseFloat(cs.getPropertyValue('--doc-toc-stop'))
      const wrap = el.parentElement
      const wrapRect = wrap?.getBoundingClientRect()
      const wrapCs = wrap ? getComputedStyle(wrap) : null
      const free = tocLineFreeGap({
        rtl,
        body: {
          left: bodyRect.left,
          right: bodyRect.right,
          padLeft: (parseFloat(cs.paddingLeft) || 0) * zoom,
          padRight: (parseFloat(cs.paddingRight) || 0) * zoom,
        },
        titleLast,
        columnStart:
          wrapRect && wrapCs
            ? rtl
              ? wrapRect.right + (parseFloat(wrapCs.marginRight) || 0) * zoom
              : wrapRect.left - (parseFloat(wrapCs.marginLeft) || 0) * zoom
            : null,
        stop: Number.isFinite(stopPt) ? ((stopPt * 96) / 72) * zoom : null,
        pageWidth: pageW,
        // Word fills a gap narrower than one leader glyph with nothing but still
        // keeps the number on the line; a tiny positive min keeps it measurable
        minGap: 1 * zoom,
      })
      // a unit sized to the exact free width overflows by sub-pixel rounding and
      // wraps anyway: give back one layout px (Word's number is flush right)
      let gapPx = free > 0 ? Math.max(0, free / zoom - TOC_GAP_SLACK_PX) : 0
      const cached = this.tocGaps.get(tail)
      const adapted = cached
        ? tocGapAfterPageWidthChange(cached, { pageW, bodyW: bodyRect.width, zoom })
        : null
      if (adapted !== null) gapPx = adapted
      const gap = `${gapPx.toFixed(2)}px`
      const entry = { gap, px: gapPx, pageW, bodyW: bodyRect.width, zoom }
      if (cached?.gap === gap) {
        this.tocGaps.set(tail, entry)
        continue
      }
      pending.push({ tail, gap, el, entry })
    }
    if (pending.length === 0) return
    for (const p of pending) changed.push({ el: p.el, before: p.el.getBoundingClientRect().height })
    for (const p of pending) {
      p.tail.style.setProperty('--doc-toc-gap', p.gap)
      this.tocGaps.set(p.tail, p.entry)
    }
    let from: number | null = null
    for (const c of changed) {
      if (Math.abs(c.el.getBoundingClientRect().height - c.before) <= 0.5) continue
      const pos = view.posAtDOM(c.el, 0)
      if (from === null || pos < from) from = pos
    }
    if (from === null) return
    view.dispatch(view.state.tr.setMeta(tabReflowMeta, from).setMeta('addToHistory', false))
  }

  /** null = paragraph not measurable right now (hidden, not mounted...) */
  private measureParagraph(
    node: ProseMirrorNode,
    pos: number,
    knownEl?: HTMLElement | null,
  ): MeasuredTab[] | null {
    const { view } = this
    const el = knownEl ?? view.nodeDOM(pos)
    if (!(el instanceof HTMLElement) || el.offsetWidth === 0) return null
    const rect = el.getBoundingClientRect()
    if (rect.width === 0) return null
    // rects are in screen px (affected by the page zoom transform); widths we
    // emit are layout px, so divide all measured distances by the scale factor
    const zoom = rect.width / el.offsetWidth
    const cs = window.getComputedStyle(el)
    // measured mirrored: Chromium advances an RTL tab from the right content edge
    const rtl = cs.direction === 'rtl'
    // runs without w:rtl sit in one LTR item, where a tab advances rightwards
    if (rtl && el.querySelector(':scope > .doc-ltr-runs')) return []
    // Word's tab-stop origin: the text column edge (excludes paragraph indent,
    // whether it is margin-left on docParagraph or padding-left on list items)
    const marginStart = parseFloat(rtl ? cs.marginRight : cs.marginLeft) || 0
    const paddingStart = parseFloat(rtl ? cs.paddingRight : cs.paddingLeft) || 0
    const paddingEnd = parseFloat(rtl ? cs.paddingLeft : cs.paddingRight) || 0
    const originX = rtl ? rect.right + marginStart * zoom : rect.left - marginStart * zoom
    // paragraph end content edge in tab-origin space
    const paraW = marginStart + el.clientWidth - paddingEnd
    // CSS tab-size origin: the paragraph content edge, offset from the column
    // edge by the full indent. Known limit: a hanging list marker that escapes
    // its hang box (--li-tab) shifts Chromium's real anchor by amounts that
    // depend on the rendered marker width; such lines can settle one grid
    // cell off (rare TOC-style list entries with wide roman markers).
    const contentEdge = marginStart + paddingStart

    // Chromium expands tabs in left-aligned space and only then shifts the
    // line by text-align (same order as Word). coordsAtPos returns post-shift
    // positions, so measuring a centered/right line inflates every tab's x by
    // the shift — targets grow, the line re-shifts, and the loop never
    // converges (TOC page numbers scatter). Subtract the line's shift: visual
    // line start minus the layout-space start (content edge, plus the first
    // line's text-indent).
    // the paragraph attr is authoritative; the computed textAlign is the
    // fallback for a paragraph without one, and the line-shift correction
    // below takes centred/right lines off the shift they stand in
    const align = (node.attrs?.align as string | null) ?? cs.textAlign
    let lineRects: DOMRect[] | null = null
    let firstLineTop = Infinity
    if (rtl || align === 'center' || align === 'right' || align === 'end') {
      const range = alignRange()
      range.selectNodeContents(el)
      lineRects = Array.from(range.getClientRects())
      for (const r of lineRects) if (r.height > 0) firstLineTop = Math.min(firstLineTop, r.top)
    }
    const dir = rtl ? -1 : 1
    const contentStart = rtl
      ? rect.right - ((parseFloat(cs.borderRightWidth) || 0) + paddingStart) * zoom
      : rect.left + ((parseFloat(cs.borderLeftWidth) || 0) + paddingStart) * zoom
    const textIndent = parseFloat(cs.textIndent) || 0
    const lineAt = (coords: { top: number; bottom: number }) => {
      const mid = (coords.top + coords.bottom) / 2
      let left = Infinity
      let right = -Infinity
      let top = Infinity
      for (const r of lineRects ?? []) {
        if (r.top > mid || r.bottom < mid) continue
        left = Math.min(left, r.left)
        right = Math.max(right, r.right)
        top = Math.min(top, r.top)
      }
      return { start: rtl ? right : left, end: rtl ? left : right, top }
    }
    const alignShiftAt = (coords: { top: number; bottom: number }): number => {
      if (!lineRects) return 0
      const line = lineAt(coords)
      if (!Number.isFinite(line.start)) return 0
      const expected = contentStart + dir * (line.top <= firstLineTop + 1 ? textIndent * zoom : 0)
      return Math.max(0, dir * (line.start - expected))
    }

    // Chromium renders a tab whose distance to the next multiple is smaller
    // than a space glyph by skipping to the following multiple (WebKit rule).
    // Every emitted target must clear that minimum or the rendered advance
    // doubles, the line overflows, and re-measures diverge.
    const minAdv = spaceWidthPx(cs) + 1
    let stops: TabStop[] = []
    const raw = node.attrs?.tabStops as string | null
    if (raw) {
      try {
        const parsed = JSON.parse(raw)
        if (Array.isArray(parsed)) stops = parsed
      } catch {
        /* ignore malformed */
      }
    }
    const stopsPx = stops
      .filter((s) => s.val !== 'clear' && s.val !== 'bar' && Number.isFinite(s.pos))
      // rel stops mirror w:ptab: pos is a percent of the column width
      .map((s) => ({
        x: s.rel === 'margin' ? (s.pos / 100) * paraW : s.pos / TWIPS_PER_PX,
        val: s.val,
        leader: s.leader,
      }))
      .sort((a, b) => a.x - b.x)

    // doc positions of every tab char in this paragraph
    const tabPositions: number[] = []
    const tabUnderlined = new Map<number, boolean>()
    const breakPositions: number[] = []
    node.forEach((child, offset) => {
      if (child.type.name === 'hardBreak') {
        // a break the CSS hides (page/column breaks inside cells) keeps the line
        const dom = view.nodeDOM(pos + 1 + offset) as Element | null
        if (!dom || dom.getClientRects().length > 0) breakPositions.push(pos + 1 + offset)
      }
      if (!child.isText || !child.text) return
      const underlined = child.marks.some((m) => m.type.name === 'underline')
      for (let i = 0; i < child.text.length; i++) {
        if (child.text[i] !== '\t') continue
        const p = pos + 1 + offset + i
        tabPositions.push(p)
        if (underlined) tabUnderlined.set(p, true)
      }
    })

    const paraEnd = pos + node.nodeSize - 1
    // Width of the text between each tab and the next tab (or paragraph end),
    // measured from the tab's END so it excludes the tab's current advance —
    // otherwise the computed target depends on the layout being measured and
    // re-measure never reaches a fixed point.
    const endsAtBreak: boolean[] = []
    const segBreakable: boolean[] = []
    const restBlank: boolean[] = []
    const segWidths = tabPositions.map((tabPos, i) => {
      const segStart = tabPos + 1
      const nextTab = i + 1 < tabPositions.length ? tabPositions[i + 1] : paraEnd
      // a hard break ends the segment on its own line; it is not a wrap
      const nextBreak = breakPositions.find((b) => b >= segStart && b < nextTab)
      endsAtBreak[i] = nextBreak !== undefined
      const segEnd = nextBreak ?? nextTab
      const lineEnd = breakPositions.find((b) => b >= segStart) ?? paraEnd
      restBlank[i] =
        node.textBetween(segStart - pos - 1, lineEnd - pos - 1, undefined, '\ufffc').trim() === ''
      if (segEnd <= segStart) return 0
      segBreakable[i] = SEG_BREAKABLE_RE.test(
        node.textBetween(segStart - pos - 1, segEnd - pos - 1).trim(),
      )
      try {
        if (rtl) return tabSegmentRectsWidth(segmentRects(view, segStart, segEnd), paraW, zoom)
        return tabSegmentWidth(
          view.coordsAtPos(segStart, 1),
          view.coordsAtPos(segEnd, -1),
          paraW,
          zoom,
        )
      } catch {
        return 0
      }
    })
    // total width of this tab's segment plus everything after it on the line
    const restWidths = [...segWidths]
    for (let i = restWidths.length - 2; i >= 0; i--) {
      if (!endsAtBreak[i]) restWidths[i] += restWidths[i + 1]
    }
    const out: MeasuredTab[] = []
    // analytic chain: x of a tab following another tab on the same visual line
    // is the previous target + segment width. DOM positions of later tabs
    // depend on the very decorations being measured (a tab measured on a
    // wrapped line yields a line-relative x whose tab-size then overshoots to
    // a higher multiple once the line unwraps — a wrap/unwrap 2-cycle the
    // signature guard then freezes mid-flight). The chain removes that
    // dependence; a real line break between tabs resets to the measured x.
    const current = tabStopPluginKey.getState(view.state)
    let prevLine: { top: number; bottom: number } | null = null
    let prevEnd = 0
    for (let i = 0; i < tabPositions.length; i++) {
      const tabPos = tabPositions[i]
      // a tab this plugin already wrapped sits at the start of its own line;
      // its Word position is the end of the text before it (previous line),
      // or the wrap decision would flip on every re-measure
      const wrapped = current?.find(tabPos, tabPos + 1).some((d) => d.spec.wrap === true)
      let coords: { left: number; top: number; bottom: number }
      try {
        coords = view.coordsAtPos(tabPos, wrapped ? -1 : 1)
        // coordsAtPos measures whitespace with an empty-range caret rect, which
        // drifts inside line-height:0 runs (doc-ws-run); the glyph's own rect is exact
        const glyph = wrapped ? null : tabGlyphRect(view, tabPos)
        if (glyph) coords = { ...coords, left: rtl ? glyph.right : glyph.left }
        // the text before a wrapped tab ends at its line's left end
        else if (rtl && wrapped && Number.isFinite(lineAt(coords).end))
          coords = { ...coords, left: lineAt(coords).end }
      } catch {
        continue
      }
      const measuredX = tabInlineX(coords.left, originX, alignShiftAt(coords), zoom, rtl)
      const sameLine = prevLine != null && sameVisualLine(coords, prevLine)
      let x = sameLine ? prevEnd : measuredX
      prevLine = { top: coords.top, bottom: coords.bottom }

      const segWidth = segWidths[i]
      const gridTwips = this.storage.defaultTabStopTwips ?? DEFAULT_TAB_TWIPS
      // first-line tab inside the hanging area (negative text-indent)
      const inHang = textIndent < 0 && x < contentEdge
      const tabInput = {
        x,
        minAdv,
        segWidth,
        restWidth: restWidths[i],
        paraW,
        stops: stopsPx,
        gridPx: gridTwips > 0 ? gridTwips / TWIPS_PER_PX : 0,
        hangingX: inHang ? contentEdge : undefined,
        segBreakable: segBreakable[i],
        // a tab already at its line start has nowhere to wrap to
        restBlank: restBlank[i] && x > contentEdge + STOP_SLACK,
      }
      let resolved = resolveTabTarget(tabInput)
      const wrap = resolved.wrap
      // the wrapped tab resolves again from the start of its new line, and
      // its CSS size is relative to that line too
      if (wrap) {
        resolved = resolveTabTarget({ ...tabInput, x: contentEdge, restBlank: false })
        x = contentEdge
      }
      const { target, start, leader, collapsed, boxed, glue } = resolved
      // convert the Word-space target to a CSS tab-size: the next multiple of
      // it past the tab's position must be the target itself, so it needs to
      // stay greater than the tab's content-edge-relative x (by the minimum
      // rendered advance, or Chromium skips to the following multiple).
      // Chromium counts 0 (the content edge) as a multiple too, so a tab left
      // of the edge can neither cross it nor reach an arbitrary point before
      // it; such tabs become a box of the exact advance instead. The box is
      // sized to the stop reached (start), not the collapsed approximation:
      // an inline-block width has no multiple to skip to, and a shorter box
      // would leave the next tab short of the edge, on Chromium's 0 multiple
      const cssSize = inHang ? 0 : Math.max(target - contentEdge, x - contentEdge + 0.6, 0.5)
      prevEnd = start + segWidth
      // 0.5px rounding damps measure→decorate→re-measure oscillation
      out.push({
        pos: tabPos,
        cssSize: Math.round(cssSize * 2) / 2,
        leader,
        underlined: tabUnderlined.get(tabPos),
        collapsed,
        glue,
        wrap,
        rtl: rtl || undefined,
        fixed: inHang
          ? Math.round((start - x) * 2) / 2
          : boxed
            ? Math.round((target - x) * 64) / 64
            : undefined,
      })
    }
    return out
  }
}

const IS_MAC = typeof navigator !== 'undefined' && /mac/i.test(navigator.platform)

export const TabStopExtension = Extension.create({
  name: 'tabStops',
  addStorage() {
    return { defaultTabStopTwips: null } as TabStopStorage
  },
  addKeyboardShortcuts() {
    // Word: Tab in a body paragraph inserts a tab character (default 0.5"
    // stops, or the paragraph's custom w:tabs). Lists indent and tables move
    // to the next cell — those handlers live on DocListItem / NativeTableSupport
    // and run after this one returns false. An unhandled Tab would leave the
    // editor and cycle the ribbon buttons (github.com/genspark-ai/genoffice/issues/101).
    const insertTab = () => {
      if (!this.editor.isEditable) return false
      if (this.editor.isActive('docListItem')) return false
      if (isInTable(this.editor.state)) return false
      const { state, view } = this.editor
      if (!state.selection.$from.parent.isTextblock) return true
      view.dispatch(state.tr.insertText('\t').scrollIntoView())
      return true
    }
    const swallowShiftTab = () => {
      if (!this.editor.isEditable) return false
      if (this.editor.isActive('docListItem')) return false
      if (isInTable(this.editor.state)) return false
      return true
    }
    // Word for Mac's ⌃Tab / ⌥Tab: a tab character where Tab itself moves on (a table cell, a list)
    const tabCharacter = () => {
      const { state, view } = this.editor
      if (!this.editor.isEditable || !state.selection.$from.parent.isTextblock) return false
      view.dispatch(state.tr.insertText('\t').scrollIntoView())
      return true
    }
    return {
      Tab: insertTab,
      'Shift-Tab': swallowShiftTab,
      ...(IS_MAC ? { 'Ctrl-Tab': tabCharacter, 'Alt-Tab': tabCharacter } : {}),
    }
  },
  addProseMirrorPlugins() {
    const storage = this.storage as TabStopStorage
    return [
      new Plugin({
        key: tabStopPluginKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, old) {
            noteFloatTransaction(tr)
            if (tr.getMeta(TOC_PAGE_REFRESH_META)) tocPageRefreshPending = true
            const meta = tr.getMeta(tabStopPluginKey) as Decoration[] | undefined
            if (meta) return DecorationSet.create(tr.doc, meta)
            return old.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)
          },
        },
        view: (view) => new TabLayoutView(view, storage),
      }),
    ]
  },
})

// ---- drop cap rendering extension ----

const dropCapPluginKey = new PluginKey<DecorationSet>('dropCap')

export const DropCapExtension = Extension.create({
  name: 'dropCap',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: dropCapPluginKey,
        props: {
          decorations(state) {
            const decos: Decoration[] = []
            state.doc.forEach((node, offset) => {
              const raw = node.attrs?.dropCap as string | null
              if (!raw) return
              // Word-imported caps store the enlarged size on the run itself
              // (a 52pt letter for lines=3): the 3em first-letter scale is only
              // for editor-created caps whose run keeps the body size —
              // stacking both painted an 8-line giant (real_run2/44). "Own
              // size" means the first run is already enlarged: clearly larger
              // than the paragraph's other text (or 24pt+ when the cap letter
              // is the whole paragraph) — an ordinary explicit body size on
              // the letter still gets the 3em scale (Bugbot).
              const szOf = (n: ProseMirrorNode | null): number | undefined =>
                n?.isText
                  ? ((n.marks.find((m) => m.type.name === 'docTextStyle')?.attrs.sizeHalfPoints as
                      number | undefined) ?? undefined)
                  : undefined
              const firstSz = szOf(node.firstChild)
              let restSz: number | undefined
              node.forEach((child, _off, i) => {
                if (i === 0 || restSz !== undefined || !child.isText) return
                restSz = szOf(child) ?? 0
              })
              const ownSize =
                firstSz !== undefined &&
                (restSz !== undefined ? firstSz >= Math.max(restSz, 20) * 1.8 : firstSz >= 48)
              decos.push(
                Decoration.node(offset, offset + node.nodeSize, {
                  'data-drop-cap': raw,
                  class: ownSize ? 'has-drop-cap drop-cap-own-size' : 'has-drop-cap',
                  style:
                    `--drop-cap-lines: ${dropCapLinesOf(raw)}` +
                    (dropCapGapOf(raw) ? `; --drop-cap-gap: ${dropCapGapOf(raw) / 20}pt` : ''),
                }),
              )
            })
            return decos.length > 0 ? DecorationSet.create(state.doc, decos) : DecorationSet.empty
          },
        },
      }),
    ]
  },
})

// ---- whitespace-only run line height (Word ignores their font size) ----

const wsRunPluginKey = new PluginKey<DecorationSet>('wsRunLineHeight')

/**
 * Word ignores the font size of whitespace-only runs (spaces/tabs) for line
 * height (tdf#137335): the oversized whitespace keeps its advance but the line
 * box stays governed by the text portions (strut on blank lines). Recomputed
 * from the live text so editing into such a run drops the suppression, and a
 * character style's font size is covered the same as a direct w:sz.
 */
export const WsRunLineHeightExtension = Extension.create({
  name: 'wsRunLineHeight',
  addProseMirrorPlugins() {
    return [
      new Plugin(
        textDecorationState(wsRunPluginKey, (node, pos, decos) => {
          if (!node.text || !/^[ \t]+$/.test(node.text)) return
          // only runs with a font-size source or a baseline shift can inflate the line
          const styled = node.marks.some(
            (m) =>
              m.type.name === 'docTextStyle' &&
              (m.attrs.sizeHalfPoints || m.attrs.styleId || m.attrs.positionHalfPoints),
          )
          if (!styled) return
          // inline-rules: allow — formatting-mark display of a whitespace run
          decos.push(Decoration.inline(pos, pos + node.nodeSize, { class: 'doc-ws-run' }))
        }),
      ),
    ]
  },
})

// ---- run shading / highlight on the spaces that end a line ----

const trailSpacePluginKey = new PluginKey<DecorationSet>('trailSpaceFill')

const fillMarkOf = (node: ProseMirrorNode) =>
  node.marks.find((m) => m.type.name === 'docTextStyle' && (m.attrs.shading || m.attrs.highlight))

/** only spaces follow up to the paragraph end or the next break */
function endsItsLine(parent: ProseMirrorNode, index: number): boolean {
  for (let i = index + 1; i < parent.childCount; i++) {
    const next = parent.child(i)
    if (next.type.name === 'hardBreak') return true
    if (!next.isText || !/^ +$/.test(next.text ?? '')) return false
  }
  return true
}

const isTrailSpace = (parent: ProseMirrorNode, index: number) =>
  /^ +$/.test(parent.child(index).text ?? '') && endsItsLine(parent, index)

/**
 * Word paints no run shading or highlight on the spaces that end a line (a
 * paragraph end or a line break; the text before them and a space between
 * words stay filled). Covers a run that is nothing but those spaces. The
 * stylesheet clears the run span holding the space, so the siblings that can
 * share that span (same mark, e.g. across a marked break) repaint the fill.
 */
export const TrailingSpaceFillExtension = Extension.create({
  name: 'trailSpaceFill',
  addProseMirrorPlugins() {
    return [
      new Plugin(
        textDecorationState(trailSpacePluginKey, (node, pos, decos, parent, index) => {
          if (!parent || !node.text || !/^ +$/.test(node.text)) return
          const fill = fillMarkOf(node)
          if (!fill || !endsItsLine(parent, index)) return
          // inline-rules: allow — fill suppression of a whitespace run
          decos.push(Decoration.inline(pos, pos + node.nodeSize, { class: 'doc-trail-space' }))
          const shares = (i: number) => parent.child(i).marks.some((m) => m.eq(fill))
          let first = index
          let at = pos
          while (first > 0 && shares(first - 1)) at -= parent.child(--first).nodeSize
          // the first line-end space of a span repaints all of it
          for (let i = first; i < index; i++) if (isTrailSpace(parent, i)) return
          const style = runFillDecls(fill.attrs).join(';')
          for (let i = first; i < parent.childCount && shares(i); i++) {
            const sibling = parent.child(i)
            if (sibling.type.name !== 'hardBreak' && !isTrailSpace(parent, i))
              decos.push(
                // inline-rules: allow — the run's own fill, repainted beside a cleared space
                Decoration.inline(at, at + sibling.nodeSize, { class: 'doc-run-fill', style }),
              )
            at += sibling.nodeSize
          }
        }),
      ),
    ]
  },
})

// ---- text reflection ----

export const reflectionKey = new PluginKey('textReflection')

function runReflectionOf(node: ProseMirrorNode): RunReflection | null {
  if (!node.isText) return node.type.name === 'hardBreak' ? null : 'off'
  for (const mark of node.marks) {
    const { textReflection, rawRPr, fxOwn, styleId } = mark.attrs
    if (textReflection) {
      const own = parseReflectionAttr(String(textReflection))
      return own ? { own } : 'off'
    }
    // the run switches an inherited one off
    if (typeof rawRPr === 'string' && rawRPr.includes('<w14:reflection')) return 'off'
    if (typeof fxOwn === 'string' && fxOwn.includes('"reflection"')) return 'off'
    if (styleId) return { style: String(styleId) }
  }
  return 'inherit'
}

const blockReflections = new WeakMap<
  ProseMirrorNode,
  { styles: object | undefined; found: { from: number; to: number; attr: string }[] }
>()

/** the paragraphs of one top-level block that are mirrored whole, at offsets from its start */
function reflectedParagraphsOf(block: ProseMirrorNode, styles: Map<string, StyleInfo> | undefined) {
  const cached = blockReflections.get(block)
  if (cached && cached.styles === styles) return cached.found
  const found: { from: number; to: number; attr: string }[] = []
  const paragraph = (para: ProseMirrorNode, at: number) => {
    const runs: RunReflection[] = []
    para.forEach((child) => {
      const run = runReflectionOf(child)
      if (run) runs.push(run)
    })
    const reflection = paragraphReflection(runs, para.attrs.styleId as string | null, styles)
    if (reflection)
      found.push({ from: at, to: at + para.nodeSize, attr: reflectionAttr(reflection) })
  }
  if (block.isTextblock) paragraph(block, 0)
  else
    block.descendants((node, pos) => {
      if (!node.isTextblock) return true
      paragraph(node, pos + 1)
      return false
    })
  blockReflections.set(block, { styles, found })
  return found
}

/**
 * Marks the paragraphs whose every run carries the same w14:reflection (its own, its
 * character style's or the paragraph style's); syncReflections lays the mirror image on
 * them after layout. Nothing is added to the text, so it breaks and orders as it would
 * without the effect.
 */
export const ReflectionExtension = Extension.create({
  name: 'textReflection',
  addProseMirrorPlugins() {
    const editor = this.editor
    let last: { doc: ProseMirrorNode; styles: object | undefined; set: DecorationSet } | null = null
    return [
      new Plugin({
        key: reflectionKey,
        props: {
          decorations(state) {
            const styles = (editor.storage.listNumbering as ListNumberingStorage | undefined)
              ?.styles
            if (last && last.doc === state.doc && last.styles === styles) return last.set
            const decos: Decoration[] = []
            state.doc.forEach((block, pos) => {
              for (const p of reflectedParagraphsOf(block, styles))
                decos.push(Decoration.node(pos + p.from, pos + p.to, { 'data-refl': p.attr }))
            })
            if (decos.length) noteReflection()
            const set = decos.length ? DecorationSet.create(state.doc, decos) : DecorationSet.empty
            last = { doc: state.doc, styles, set }
            return set
          },
        },
      }),
    ]
  },
})

// ---- adjacent-paragraph border merging (Word border groups) ----

export const paraBorderMergePluginKey = new PluginKey('paraBorderMerge')

/**
 * Word border groups (ECMA-376 §17.3.1.24): adjacent top-level paragraphs with
 * identical borders/shading draw top/bottom lines only at the group edges.
 * Display-only classes; the borders attrs still serialize unchanged on save.
 */
/** style-level w:pBdr/w:shd the body merge compares (the strips resolve theirs in the engine) */
const styleTableIds = new WeakMap<object, number>()
let nextStyleTableId = 0
function styleBorderLookup(editor: Editor): {
  lookup: StyleBorderLookup | undefined
  sig: string
} {
  const styles = (editor.storage.listNumbering as ListNumberingStorage | undefined)?.styles
  if (!styles) return { lookup: undefined, sig: '' }
  let id = styleTableIds.get(styles)
  if (id == null) styleTableIds.set(styles, (id = ++nextStyleTableId))
  let defaultId: string | null = null
  for (const info of styles.values()) {
    if (info.isDefault && info.type === 'paragraph') defaultId = info.styleId
  }
  return {
    lookup: (styleId) => {
      const d = styles.get(styleId ?? defaultId ?? '')?.display
      return d ? { borderSides: d.borderSides, shadingFill: d.shadingFill } : undefined
    },
    sig: String(id),
  }
}

export const ParaBorderMergeExtension = Extension.create({
  name: 'paraBorderMerge',
  addProseMirrorPlugins() {
    const styleTable = () => styleBorderLookup(this.editor)
    return [
      blockDecorationPlugin({
        key: paraBorderMergePluginKey,
        build(doc) {
          const { lookup } = styleTable()
          const items: ParaBorderAttrs[] = []
          const spans: Array<{ from: number; to: number }> = []
          doc.forEach((node, offset) => {
            // non-paragraph blocks (tables...) enter as border-less entries: they break adjacency
            items.push(node.isTextblock ? (node.attrs as ParaBorderAttrs) : { break: true })
            spans.push({ from: offset, to: offset + node.nodeSize })
          })
          const decos: Decoration[] = []
          borderMergeFlags(items, lookup).forEach((f, i) => {
            if (!f.suppressTop && !f.suppressBottom) return
            const cls = [
              f.suppressTop ? 'pbdr-suppress-top' : '',
              f.suppressBottom ? 'pbdr-suppress-bottom' : '',
            ]
              .filter(Boolean)
              .join(' ')
            decos.push(Decoration.node(spans[i].from, spans[i].to, { class: cls }))
          })
          return decos
        },
        // a bordered block can join or leave a group; a border-less one only
        // matters when it was grouped before (then it carried a decoration)
        needsRecompute: (node) =>
          node.isTextblock &&
          affectsBorderGroup(node.attrs as ParaBorderAttrs, styleTable().lookup),
        // a text edit inside a style-bordered paragraph keeps its group key: no rebuild
        changed: (before, after) => {
          const { lookup } = styleTable()
          const key = (n: ProseMirrorNode) =>
            n.isTextblock ? borderGroupKey(n.attrs as ParaBorderAttrs, lookup) : ''
          return key(before) !== key(after)
        },
        // a reloaded style table changes which styles carry borders
        signature: () => styleTable().sig,
      }),
    ]
  },
})

// ---- SDT (structured document tag) rendering extension ----

const sdtPluginKey = new PluginKey<boolean>('sdt')

export const SdtExtension = Extension.create({
  name: 'sdt',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: sdtPluginKey,
        // plugin state = "editor focused"; decorations() can't reach the view,
        // and focus changes don't dispatch transactions on their own
        state: {
          init: () => false,
          apply: (tr, focused) => (tr.getMeta(sdtPluginKey) as boolean | undefined) ?? focused,
        },
        // after a ribbon click the editor's own blur already fired (with a
        // relatedTarget), so a later alt-tab only blurs the ribbon control;
        // the window blur is the reliable "chrome must disappear" signal
        view: (editorView) => {
          const onWindowBlur = () => {
            if (sdtPluginKey.getState(editorView.state)) {
              editorView.dispatch(editorView.state.tr.setMeta(sdtPluginKey, false))
            }
          }
          window.addEventListener('blur', onWindowBlur)
          return { destroy: () => window.removeEventListener('blur', onWindowBlur) }
        },
        props: {
          handleDOMEvents: {
            focus: (view) => {
              view.dispatch(view.state.tr.setMeta(sdtPluginKey, true))
              return false
            },
            blur: (view, event) => {
              // Word keeps control chrome while formatting from the toolbar:
              // only clear when focus leaves the document (relatedTarget null —
              // window switch / screenshot), not on ribbon clicks
              if ((event as FocusEvent).relatedTarget) return false
              view.dispatch(view.state.tr.setMeta(sdtPluginKey, false))
              return false
            },
          },
          decorations(state) {
            // Word shows content-control chrome only while the editor has focus
            // and the cursor is inside the control; a static document view
            // (export, screenshot, unfocused window) renders the content alone.
            // "Inside" means fully contained — a doc-wide selection (initial
            // AllSelection, ctrl-A) must not light up every control.
            if (!sdtPluginKey.getState(state)) return DecorationSet.empty
            const { from, to } = state.selection
            // A multi-paragraph control (blocks sharing sdtShell.group) is one
            // control: the caret anywhere inside lights up every member block.
            type Entry = { offset: number; end: number; alias: string; group?: number }
            const entries: Entry[] = []
            state.doc.forEach((node, offset) => {
              const raw = node.attrs?.sdtShell as string | null
              if (!raw) return
              let alias = ''
              let group: number | undefined
              try {
                const parsed = JSON.parse(raw)
                alias = parsed?.alias || parsed?.tag || t('editorContentControl')
                if (typeof parsed?.group === 'number') group = parsed.group
              } catch {
                /* ignore */
              }
              entries.push({ offset, end: offset + node.nodeSize, alias, group })
            })
            const rangeOf = (e: Entry): [number, number] => {
              if (e.group === undefined) return [e.offset, e.end]
              const members = entries.filter((m) => m.group === e.group)
              return [members[0].offset, members[members.length - 1].end]
            }
            const hit = entries.find((e) => {
              const [start, end] = rangeOf(e)
              return from >= start && to <= end
            })
            if (!hit) return DecorationSet.empty
            const members =
              hit.group === undefined ? [hit] : entries.filter((m) => m.group === hit.group)
            const decos = members.map((m, i) =>
              Decoration.node(m.offset, m.end, {
                // one control-wide box: the alias tab renders once, on the first member
                ...(i === 0 ? { 'data-sdt-alias': m.alias } : {}),
                class: i === 0 ? 'has-sdt' : 'has-sdt has-sdt-follow',
              }),
            )
            return DecorationSet.create(state.doc, decos)
          },
        },
      }),
    ]
  },
})

// ---- move revision rendering extension ----

const moveRevisionPluginKey = new PluginKey('moveRevision')

export const MoveRevisionExtension = Extension.create({
  name: 'moveRevision',
  addProseMirrorPlugins() {
    return [
      blockDecorationPlugin({
        key: moveRevisionPluginKey,
        build(doc) {
          const decos: Decoration[] = []
          doc.forEach((node, offset) => {
            const rev = node.attrs?.moveRevision as string | null
            if (!rev) return
            // the paragraph attr only says "moved"; the reviewer is on its run
            // marks, and run marks that name their move render themselves
            let author = ''
            let runLevel = false
            node.descendants((child) => {
              if (!child.isText) return
              const m = child.marks.find((x) => x.type.name === (rev === 'from' ? 'del' : 'ins'))
              if (m?.attrs.move) runLevel = true
              if (m && !author) author = String(m.attrs.author ?? '')
            })
            if (runLevel) return
            decos.push(
              Decoration.node(offset, offset + node.nodeSize, {
                'data-move-revision': rev,
                'data-rev-author': author,
                class: rev === 'from' ? 'has-move-from' : 'has-move-to',
              }),
            )
          })
          return decos
        },
        needsRecompute: (node) => !!node.attrs?.moveRevision,
      }),
    ]
  },
})

// ---- deleted paragraph mark (w:pPr/w:rPr/w:del) collapse extension ----

const paraMarkDelPluginKey = new PluginKey('paraMarkDel')

/**
 * A paragraph whose mark is a tracked deletion and whose inline content is all
 * deleted leaves no trace in Word's All Markup view (the text lives in a margin
 * balloon); collapse it so pagination matches. Partially deleted paragraphs
 * (Word joins them into the next one) keep their height — approximate, but the
 * remaining text still occupies a line either way.
 */
/**
 * Deletion class of a paragraph: mark deleted with nothing else live →
 * collapse; mark live but every inline child deleted → Word keeps one empty
 * line (`doc-para-content-del` gives the paragraph a strut once the deleted
 * runs are hidden); null when nothing applies.
 */
export function paraDeletionClass(node: {
  attrs?: Record<string, unknown>
  childCount: number
  forEach: (f: (child: { marks: readonly { type: { name: string } }[] }) => void) => void
}): string | null {
  let visible = false
  node.forEach((child) => {
    if (!child.marks.some((m) => m.type.name === 'del')) visible = true
  })
  if (node.attrs?.paraMarkDel) {
    return visible ? 'doc-para-mark-del' : 'doc-para-mark-del doc-para-del-collapse'
  }
  return !visible && node.childCount > 0 ? 'doc-para-content-del' : null
}

/**
 * No Markup / Simple Markup show the final text: a paragraph whose mark is a
 * pending deletion runs on into the next one (Word joins them). Returns, per
 * top-level child, the join role classes to add (display-time only).
 */
export function paraJoinClasses(
  doc: ProseMirrorNode,
  mode: RevisionDisplayMode,
): Map<number, string> {
  const out = new Map<number, string>()
  if (mode !== 'none' && mode !== 'simple') return out
  const collapsed = (n: ProseMirrorNode) =>
    !!paraDeletionClass(n)?.includes('doc-para-del-collapse')
  for (let i = 0; i + 1 < doc.childCount; i++) {
    const head = doc.child(i)
    if (!head.isTextblock || !head.attrs?.paraMarkDel || collapsed(head)) continue
    // fully deleted paragraphs in between are hidden: the tail is the next live one
    let j = i + 1
    while (j < doc.childCount && doc.child(j).isTextblock && collapsed(doc.child(j))) j++
    if (j >= doc.childCount || !doc.child(j).isTextblock) continue
    out.set(i, `${out.get(i) ?? ''} doc-para-join-head`.trim())
    out.set(j, 'doc-para-join-tail')
  }
  return out
}

export const ParaMarkDelExtension = Extension.create({
  name: 'paraMarkDel',
  addProseMirrorPlugins() {
    return [
      blockDecorationPlugin({
        key: paraMarkDelPluginKey,
        build(doc) {
          const decos: Decoration[] = []
          const joins = paraJoinClasses(doc, revisionDisplayState.mode)
          doc.forEach((node, offset, index) => {
            if (!node.isTextblock && !node.attrs?.paraMarkDel) return
            const cls = [paraDeletionClass(node), joins.get(index)].filter(Boolean).join(' ')
            if (cls) decos.push(Decoration.node(offset, offset + node.nodeSize, { class: cls }))
          })
          return decos
        },
        needsRecompute: (node) =>
          !!node.attrs?.paraMarkDel ||
          (node.isTextblock && node.childCount > 0 && paraDeletionClass(node) !== null),
        signature: () => revisionDisplayState.mode,
      }),
    ]
  },
})

// ---- pPrChange (tracked paragraph format) rendering extension ----

const pPrChangePluginKey = new PluginKey('pPrChange')

export const PPrChangeExtension = Extension.create({
  name: 'pPrChange',
  addProseMirrorPlugins() {
    return [
      blockDecorationPlugin({
        key: pPrChangePluginKey,
        build(doc) {
          const decos: Decoration[] = []
          doc.forEach((node, offset) => {
            const raw = node.attrs?.pPrChange as string | null
            if (!raw) return
            let author = ''
            let old: Record<string, unknown> = {}
            try {
              const parsed = JSON.parse(raw)
              author = parsed?.author || ''
              old = (parsed?.old ?? {}) as Record<string, unknown>
            } catch {
              /* ignore */
            }
            // original view: override with the pre-revision paragraph format (mirroring the restore subset of revisions.ts reject)
            let style = ''
            if (revisionDisplayState.mode === 'original') {
              const styles = [
                `text-align:${(old.align as string) ?? 'start'}`,
                `margin-left:${old.indentLeft ? Number(old.indentLeft) / 20 : 0}pt`,
                `margin-right:${old.indentRight ? Number(old.indentRight) / 20 : 0}pt`,
                `text-indent:${old.indentFirstLine ? Number(old.indentFirstLine) / 20 : 0}pt`,
                `margin-top:${old.spaceBefore ? Number(old.spaceBefore) / 20 : 0}pt`,
                `margin-bottom:${old.spaceAfter ? Number(old.spaceAfter) / 20 : 0}pt`,
                `background:${old.shadingFill ? `#${old.shadingFill}` : 'transparent'}`,
              ]
              if (old.lineRule === 'exact' || old.lineRule === 'atLeast') {
                styles.push(`line-height:${Number(old.lineRawTwips || 240) / 20}pt`)
              } else if (old.lineSpacing) {
                styles.push(`line-height:${Number(old.lineSpacing) * 1.2}`)
              } else {
                styles.push('line-height:inherit')
              }
              style = styles.join(';')
            }
            decos.push(
              Decoration.node(offset, offset + node.nodeSize, {
                'data-ppr-change-author': author,
                'data-ppr-change-label': t('editorFormatRevision'),
                class: 'has-ppr-change',
                ...(style ? { style } : {}),
              }),
            )
          })
          return decos
        },
        needsRecompute: (node) => !!node.attrs?.pPrChange,
        // the original view restores the pre-revision format through these decorations
        signature: () => revisionDisplayState.mode,
      }),
    ]
  },
})
