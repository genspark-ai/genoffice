// Modified for ForaOffice: use the live document's section boundaries in print preview.
import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { flushSync } from 'react-dom'
import type {
  Block,
  CommentInfo,
  HeaderFooter,
  HfImage,
  HfPartInfo,
  SectionInfo,
  SectionSettings,
} from '@genoffice/docx-engine'
import { decodeEntities } from '@genoffice/docx-engine'
import {
  appendEndnotesBlock,
  appendFloatSpillBlock,
  pageTextEnds,
  assignSections,
  effectiveBottomPx,
  effectiveHfRefs,
  effectiveTopPx,
  formatPageNumber,
  liveSectionsForDocument,
  documentSectionPositions,
  measureBlocks,
  noteAreaPlacement,
  type HfSet,
  hfPartWidthPx,
  hfVariantOf,
  type HfVariant,
  type PageHf,
  pageHfStrips,
  singleVariantGeomOf,
  pinnedFloatPage,
  anchorBoxLift,
  pageRelHang,
  anchorShiftPx,
  sectionBidi,
  sectionColGeom,
  sectionFirstPages,
  sectionGeoms,
  sectionPageCounts,
  outerTableRows,
  sectionVertical,
  verticalBlockShift,
  sectionPageBox,
  rowSplitCss,
  sliceWithLineSplit,
  seamWindow,
  seamDecision,
  buildPageCuts,
  hoistWindow,
  pageCutDiffs,
  type PageCut,
  tableRowTops,
  ROW_SEAM_TOL_PX,
  type BlockBox,
  type BlockMetaOf,
  type FloatBox,
  type PageNoteItem,
  type PageSlice,
  type SectionGeom,
  type SectionHfHeights,
  type SliceOutputs,
  type RowSplitPatch,
} from '../pagination'
import { bodyWindowHeight } from '../pagination-slices'
export { bodyWindowHeight } from '../pagination-slices'
import type { PlanOf } from '../pagination-plan'
import { MAX_FOLLOW_UP_PASSES } from '../pagination-loop'
import {
  applyModelRowFills,
  modelRowFills,
  sameOutputRowGeometry,
  type ModelRowFills,
} from '../pagination-model-tables'
import type { PageLayout } from '../editor/goto'
import { hfVariantHeightsPx, sectionHfHeights } from '../hf-heights'
import { pageMargins } from '../page-margins'
import { cssFontFamily, FOOTNOTE_SEPARATOR_H } from '../line-metrics'
import { hasLineNumbering, syncPreviewLineNumbers } from '../editor/line-numbers'
import { waitForMeasurementResources } from '../editor/model-measure-presentation'
import type { RenderPrintPages } from '../file-actions'
import { activePrintCapture, PDF_PRINT_GROUP_PAGES } from '../print-capture'
import type { CapturedOutputBody } from '../editor/model-viewport-session'
import type { EditorView } from '@tiptap/pm/view'
import {
  anchorPointFor,
  revGroupsOf,
  revWhen,
  visiblePointNear,
  type AnchorBlock,
  type AnchorPoint,
} from '../editor/margin-annotations'
import { pageBorderArtStripStyle, pageBorderStyleOf } from '../editor/pagination-gaps'
import { textColorValue } from '../editor/text-color'
import { textOutlineCssValue } from '../editor/text-outline'
import { noteMarkText } from '../note-format'
import { noteRowBox, noteRunClass } from '../editor/note-dom'
import { useI18n } from '../i18n/locale'
import {
  hfFloatPagePos,
  hfImageHangsOnPara,
  hfFloatTransform,
  hfStripGeom,
  hfWashoutFilter,
  wordArtSvgMarkup,
} from '../editor/hf-dom'
import { HeaderFooterArea } from './HeaderFooterArea'

const twipsToPx = (twips: number) => (twips / 1440) * 96

/**
 * Word's print-markup geometry (measured against Word for Mac PDF output):
 * the sheet is laid out on a virtual page widened by a markup strip, the whole
 * thing is scaled uniformly to fit the paper width and centered vertically,
 * and balloons keep their anchor's unscaled Y. On A4 that comes out to
 * k ≈ 0.745 with the gray strip running from the content's right edge.
 */
const MARKUP_EXTRA_W = 272
const MARKUP_BAND_GUTTER = 8
const BUBBLE_ENTRY = 40
const BUBBLE_RIGHT_PAD = 24
const BUBBLE_STACK_GAP = 8
const BUBBLE_FONT_PX = 12
const BUBBLE_LINE_H = 16
const BUBBLE_PAD_H = 12
/** revision balloons (.pv-rev-bubble): 11px/14px text, 2px padding, 1px border */
const REV_FONT_PX = 11
const REV_LINE_H = 14
const REV_PAD_H = 6
const REV_STACK_GAP = 3
const REV_TEXT_MAX = 300

/** an open comment thread's anchor, in clone flow coordinates; `no` is the
 *  Word print number (document order over all open threads — including
 *  balloon-suppressed ones, which still consume their number) */
export type CommentSpot = { id: string; no: number; top: number; endX: number; endY: number }

/** a tracked revision that lives in a balloon (deletion / format change), in
 *  clone flow coordinates; the leader leaves the revision point (endX, endY) */
export type RevSpot = {
  key: string
  kind: 'del' | 'fmt'
  text: string
  author: string
  date: string | null
  top: number
  endX: number
  endY: number
}

/** one comment-range marker in the parsed block list: owning block, offset in
 *  its XML (document order within the block), and whether it sits inside a
 *  w:tbl (depth-aware — the block may be an SDT-wrapped table or a paragraph
 *  hosting a textbox table) */
type MarkerSpot = { docxIndex: number; off: number; inTbl: boolean }

/**
 * Range markers per comment id, from one scan over the parsed blocks. `start`
 * prefers w:commentRangeStart (falling back to the bare reference), `end`
 * prefers w:commentRangeEnd, matching where Word aligns the balloon and drops
 * the leader.
 */
function scanCommentMarkers(
  blocks: AnchorBlock[] | undefined,
): Map<string, { start?: MarkerSpot; end?: MarkerSpot; ref?: MarkerSpot }> {
  const map = new Map<string, { start?: MarkerSpot; end?: MarkerSpot; ref?: MarkerSpot }>()
  if (!blocks) return map
  const re = /<w:tbl[\s>]|<\/w:tbl>|<w:comment(RangeStart|RangeEnd|Reference)\b[^>]*w:id="([^"]+)"/g
  for (const b of blocks) {
    if (b.docxIndex == null || !b.originalXml) continue
    re.lastIndex = 0
    let depth = 0
    let m: RegExpExecArray | null
    while ((m = re.exec(b.originalXml)) !== null) {
      if (m[0].startsWith('</w:tbl')) depth = Math.max(0, depth - 1)
      else if (m[0].startsWith('<w:tbl')) depth += 1
      else {
        const id = m[2]
        const kind = m[1] === 'RangeStart' ? 'start' : m[1] === 'RangeEnd' ? 'end' : 'ref'
        const entry = map.get(id) ?? {}
        if (!entry[kind]) {
          entry[kind] = { docxIndex: b.docxIndex, off: m.index, inTbl: depth > 0 }
          map.set(id, entry)
        }
      }
    }
  }
  return map
}

/**
 * Open comment threads → print spots, measured against the neutralized canvas.
 * In-paragraph ranges anchor to their .doc-comment spans; ranges without a
 * mark (cross-paragraph, image blocks, table cells) fall back to the marker's
 * block. Numbering and stacking follow document order of the range start,
 * like Word — a geometric sort inverts same-line neighbors (the tie would
 * break on the range END), and dropped threads would shift later numbers.
 */
export function measureCommentSpots(
  pm: HTMLElement,
  comments: CommentInfo[],
  blocks: AnchorBlock[] | undefined,
  origin: number,
  factor: number,
  pmContentLeft: number,
): CommentSpot[] {
  // a thread marked across differently-formatted runs spans several
  // .doc-comment elements: the balloon aligns to the first one, the leader
  // leaves the last one (Word connects at the range end)
  const firstSpanOf = new Map<string, HTMLElement>()
  const lastSpanOf = new Map<string, HTMLElement>()
  for (const span of pm.querySelectorAll<HTMLElement>('.doc-comment')) {
    for (const id of (span.dataset.commentIds ?? '').split(' ')) {
      if (!id) continue
      if (!firstSpanOf.has(id)) firstSpanOf.set(id, span)
      lastSpanOf.set(id, span)
    }
  }
  const markers = scanCommentMarkers(blocks)
  const blockElOf = (spot: MarkerSpot | undefined): HTMLElement | null =>
    spot ? pm.querySelector<HTMLElement>(`[data-idx="${String(spot.docxIndex)}"]`) : null
  type Measured = CommentSpot & {
    spanEl: HTMLElement | null
    orderEl: HTMLElement
    /** range-start offset in the order block's XML; +Infinity until a session
     *  thread (no parsed marker) is interpolated among its block's file threads */
    pos: number
    balloon: boolean
  }
  const measured: Measured[] = []
  for (const c of comments) {
    if (c.parentId || c.done) continue
    const mk = markers.get(c.id)
    const startSpot = mk?.start ?? mk?.ref
    const endSpot = mk?.end ?? mk?.ref
    const spanEl = firstSpanOf.get(c.id) ?? null
    let el = spanEl
    let endEl = lastSpanOf.get(c.id) ?? el
    let balloon = true
    if (!el) {
      const startEl = blockElOf(startSpot)
      if (!startEl) continue
      el = startEl
      endEl = blockElOf(endSpot) ?? startEl
      // Word prints no balloon when the range touches table cells, but the
      // thread still consumes its number
      balloon = !(startSpot?.inTbl || endSpot?.inTbl)
    }
    const rects = [...el.getClientRects()].filter((r) => r.height > 0)
    if (rects.length === 0) continue
    const endRects = [...(endEl?.getClientRects() ?? [])].filter((r) => r.height > 0)
    const first = rects[0]
    const last = endRects[endRects.length - 1] ?? rects[rects.length - 1]
    // order key = owning block + range-start offset in its XML (exact document
    // order); session threads have no marker and group under their span's block
    const orderEl =
      blockElOf(startSpot) ?? spanEl?.closest<HTMLElement>('[data-idx]') ?? (el as HTMLElement)
    measured.push({
      id: c.id,
      no: 0,
      top: (first.top - origin) / factor,
      endX: (last.right - pmContentLeft) / factor,
      endY: (last.bottom - origin) / factor - 1,
      spanEl,
      orderEl,
      pos: startSpot?.off ?? Number.POSITIVE_INFINITY,
      balloon,
    })
  }
  const domBefore = (a: HTMLElement, b: HTMLElement) =>
    (a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0
  // session threads take a position interpolated among the same block's
  // marker-backed threads (span DOM order is range-start order): a pairwise
  // block-vs-span comparison instead would rank the ancestor block first —
  // and mixing keys per pair breaks the sort's transitivity
  for (const m of measured) {
    if (Number.isFinite(m.pos) || !m.spanEl) continue
    let prev = Number.NEGATIVE_INFINITY
    let next = Number.POSITIVE_INFINITY
    let pin = Number.POSITIVE_INFINITY
    // provable bounds: file threads whose own span orders against this one;
    // a shared first span (overlapping ranges on one mark) pins the session
    // range start at that span's document position
    for (const o of measured) {
      if (o === m || o.orderEl !== m.orderEl || !Number.isFinite(o.pos) || !o.spanEl) continue
      if (o.spanEl === m.spanEl) pin = Math.min(pin, o.pos)
      else if (domBefore(o.spanEl, m.spanEl)) prev = Math.max(prev, o.pos)
      else next = Math.min(next, o.pos)
    }
    if (Number.isFinite(pin)) {
      // just after the pinning thread: its loaded Word number stays stable,
      // and markers later in the block XML stay after the session thread
      m.pos = pin + 0.5
      continue
    }
    // spanless fallbacks it cannot be ordered against: keep their Word
    // numbers stable by sorting after them, within the provable window
    for (const o of measured) {
      if (o === m || o.orderEl !== m.orderEl || !Number.isFinite(o.pos) || o.spanEl) continue
      if (o.pos < next) prev = Math.max(prev, o.pos)
    }
    if (Number.isFinite(prev) && Number.isFinite(next)) m.pos = (prev + next) / 2
    else if (Number.isFinite(prev)) m.pos = prev + 0.5
    else if (Number.isFinite(next)) m.pos = next - 0.5
  }
  measured.sort((a, b) => {
    if (a.orderEl !== b.orderEl) return domBefore(a.orderEl, b.orderEl) ? -1 : 1
    if (a.pos !== b.pos) return a.pos - b.pos
    if (a.spanEl && b.spanEl && a.spanEl !== b.spanEl) return domBefore(a.spanEl, b.spanEl) ? -1 : 1
    return a.top - b.top || a.endX - b.endX
  })
  measured.forEach((m, i) => {
    m.no = i + 1
  })
  return measured
    .filter((m) => m.balloon)
    .map(({ id, no, top, endX, endY }) => ({ id, no, top, endX, endY }))
}

/**
 * Balloon revisions (All Markup print view: deletions and format changes have
 * left the text flow) → print spots. Marked text comes from the editor
 * document, anchored where the hidden run sat; protected blocks (TOC entries,
 * field results) carry no marks, so their deleted runs come from the XML,
 * anchored at the block's last line. A collapsed (fully deleted) block has no
 * box and prints no balloon — Word shows nothing for those either.
 */
export function measureRevisionSpots(
  view: EditorView | null,
  pm: HTMLElement,
  blocks: AnchorBlock[] | undefined,
  origin: number,
  factor: number,
  pmContentLeft: number,
  kinds: ReadonlySet<RevSpot['kind']> = new Set(['del', 'fmt']),
): RevSpot[] {
  const spots: RevSpot[] = []
  if (view) {
    for (const g of revGroupsOf(view.state.doc)) {
      if (!kinds.has(g.kind)) continue
      const p = anchorPointFor(view, pm, g.from)
      if (!p) continue
      spots.push({
        key: `m${g.from}`,
        kind: g.kind,
        text: g.text,
        author: g.author,
        date: g.date,
        top: (p.top - origin) / factor,
        endX: (p.left - pmContentLeft) / factor,
        endY: (p.bottom - origin) / factor - 1,
      })
    }
  }
  for (const b of blocks ?? []) {
    if (!kinds.has('del')) break
    if (b.type !== 'passthrough' || b.docxIndex == null || !b.originalXml?.includes('<w:delText'))
      continue
    const el = pm.querySelector<HTMLElement>(`[data-idx="${String(b.docxIndex)}"]`)
    if (!el) continue
    const rects = [...el.getClientRects()].filter((r) => r.height > 0)
    // a collapsed (fully deleted) block anchors where it sat, like a deleted paragraph
    const p: AnchorPoint | null =
      rects.length > 0
        ? {
            top: rects[0].top,
            bottom: rects[rects.length - 1].bottom,
            left: rects[rects.length - 1].right,
          }
        : visiblePointNear(el, pm)
    if (!p) continue
    const text = Array.from(
      b.originalXml.matchAll(/<w:delText(?:\s[^>]*)?>([\s\S]*?)<\/w:delText>|<w:tab\/>/g),
      (m) => (m[1] === undefined ? ' ' : m[1]),
    ).join('')
    const delTag = /<w:del\b[^>]*>/.exec(b.originalXml)?.[0] ?? ''
    const attr = (name: string) =>
      decodeEntities(new RegExp(`w:${name}="([^"]*)"`).exec(delTag)?.[1] ?? '')
    spots.push({
      key: `x${b.docxIndex}`,
      kind: 'del',
      text: decodeEntities(text.trim()),
      author: attr('author'),
      date: attr('date') || null,
      top: (p.top - origin) / factor,
      endX: (p.left - pmContentLeft) / factor,
      endY: (p.bottom - origin) / factor - 1,
    })
  }
  spots.sort((a, b) => a.top - b.top || a.endX - b.endX)
  return spots
}

type BubbleMetrics = { fontPx: number; lineH: number; padH: number }
const COMMENT_METRICS: BubbleMetrics = {
  fontPx: BUBBLE_FONT_PX,
  lineH: BUBBLE_LINE_H,
  padH: BUBBLE_PAD_H,
}
const REV_METRICS: BubbleMetrics = { fontPx: REV_FONT_PX, lineH: REV_LINE_H, padH: REV_PAD_H }

/** width-weighted wrap estimate: bubbles are absolutely stacked before layout */
function estimateBubbleHeight(text: string, innerW: number, m = COMMENT_METRICS): number {
  let w = 0
  let lines = 1
  for (const ch of text) {
    const wide = (ch.codePointAt(0) ?? 0) > 0x2e7f
    const cw = ch === '\n' ? Infinity : wide ? m.fontPx : m.fontPx * 0.55
    if (w + cw > innerW) {
      lines += 1
      w = ch === '\n' ? 0 : cw
    } else {
      w += cw
    }
  }
  return lines * m.lineH + m.padH
}

/** one balloon to stack on a page */
export type BalloonItem = {
  key: string
  /** anchor line top on the page (page coordinates) */
  anchorTop: number
  /** stacking position (see mergeBalloonLists) */
  seq: number
  endX: number
  height: number
  /** height once the page is crowded (one line, text clipped); absent = never compacts */
  compactHeight?: number
  /** always prints; non-sticky balloons are the ones Word routes to its overflow pane */
  sticky: boolean
}

/**
 * One stacking sequence from two lists that are each already in Word's order
 * (comments: document order; revisions: anchor order): merge by `orderTop`
 * (a monotonic stacking Y, so the lists' own order is kept), same-line ties
 * left to right, and number the result. Comparing positions across the two
 * lists would otherwise be arbitrary on a shared line.
 */
export function mergeBalloonLists<T extends { orderTop: number; endX: number }>(
  a: T[],
  b: T[],
): Array<T & { seq: number }> {
  const out: Array<T & { seq: number }> = []
  let i = 0
  let j = 0
  while (i < a.length || j < b.length) {
    const x = a[i]
    const y = b[j]
    const takeA =
      !y || (!!x && (x.orderTop < y.orderTop || (x.orderTop === y.orderTop && x.endX <= y.endX)))
    const it = takeA ? a[i++] : b[j++]
    out.push({ ...it, seq: out.length })
  }
  return out
}

/**
 * Word's balloon stack: each balloon sits at its anchor or below the previous
 * one, then the stack is pulled up from the bottom so it ends inside the
 * content band (balloons may float above their anchor, leaders slant down).
 * A stack that still overflows compacts its compactable balloons, then drops
 * non-sticky ones from the end.
 */
export function stackBalloons<T extends BalloonItem>(
  items: T[],
  bandTop: number,
  bandBottom: number,
  gapOf: (it: T) => number,
): Array<T & { top: number; compact: boolean }> {
  let sorted = [...items].sort((a, b) => a.seq - b.seq)
  const layout = (compact: boolean) => {
    const hs = sorted.map((it) =>
      compact && it.compactHeight != null ? it.compactHeight : it.height,
    )
    const tops: number[] = []
    let prevBottom = -Infinity
    sorted.forEach((it, i) => {
      const top = Math.max(it.anchorTop, prevBottom + gapOf(it))
      tops.push(top)
      prevBottom = top + hs[i]
    })
    let limit = bandBottom
    for (let i = sorted.length - 1; i >= 0; i--) {
      if (tops[i] + hs[i] > limit) tops[i] = limit - hs[i]
      limit = tops[i] - gapOf(sorted[i])
    }
    return { tops, hs, fits: sorted.length === 0 || tops[0] >= bandTop }
  }
  let compact = false
  let res = layout(false)
  if (!res.fits) {
    compact = true
    res = layout(true)
  }
  while (!res.fits) {
    const drop = sorted.map((it) => it.sticky).lastIndexOf(false)
    if (drop < 0) break
    sorted = sorted.filter((_, i) => i !== drop)
    res = layout(true)
  }
  // only sticky balloons left and still too tall: keep them stacked from the band top
  const shift = res.fits ? 0 : bandTop - res.tops[0]
  return sorted.map((it, i) => ({
    ...it,
    top: res.tops[i] + shift,
    compact: compact && it.compactHeight != null,
  }))
}

/** Snapshot of one top-level canvas block for pruned per-page clones (virtual gapless coordinates, layout px) */
export interface CloneChild {
  html: string
  vTop: number
  vBottom: number
  /** CSS margins (layout px): spacer heights must exclude them to keep flow positions exact */
  mt: number
  mb: number
  /** Zero-height carriers can paint outside their box or own an anchor. */
  zero: boolean
  /** Empty OOXML range end without an anchor or any flow contribution. */
  emptyRangeEnd?: boolean
}

/**
 * Per-page full-document clones cost pages × doc DOM; past this budget (top-level
 * blocks × pages) a 300+-page document OOMs the renderer during preview/export
 * ("Promise was collected"), so pages switch to pruned clones: blocks outside the
 * page window collapse into fixed-height spacers.
 */
const CLONE_PRUNE_BUDGET = 150_000
/**
 * Blocks under-count a document whose blocks are individually huge (page-long
 * tables, heavily run-split paragraphs): a 112-page report of 869 blocks but
 * 87k elements stayed under the block budget, so the preview carried 9.7 M
 * nodes and each chunked printToPDF took minutes. Elements are what Blink
 * pays for, so they get their own budget.
 */
const CLONE_PRUNE_ELEMENT_BUDGET = 2_000_000
/** window slack around a page (px): keeps neighbours whose floats/overflow bleed into the page */
const CLONE_PRUNE_PAD = 2000

/** Per-page clones of the whole document are affordable only within both budgets. */
export function shouldPruneClones(pages: number, blocks: number, elements: number): boolean {
  return pages * blocks >= CLONE_PRUNE_BUDGET || pages * elements >= CLONE_PRUNE_ELEMENT_BUDGET
}

const printCloneOmissions =
  'tr.page-gap, tr.page-repeat-header, span.img-resize-handle[data-resize-handle][aria-hidden="true"]:empty'

/**
 * Canvas block → clone HTML. Phantom table rows (page-gap / repeated-header
 * widgets) are removed and rowspans restored to their source values
 * (data-base-rowspan): the canvas grows rowspans to bridge the phantom rows,
 * but the clone hides/drops them, so the grown spans would swallow real rows.
 */
export function cloneBlockHtml(
  el: HTMLElement,
  target?: Pick<BlockBox, 'top' | 'leadFoldPx'>,
): string {
  if (!target && !el.querySelector(`${printCloneOmissions}, [data-base-rowspan]`)) {
    return el.outerHTML
  }
  const tmp = el.cloneNode(true) as HTMLElement
  if (target) {
    tmp.dataset.pvTargetFlowY = String(target.top)
    if (target.leadFoldPx) tmp.dataset.pvTargetInset = String(target.leadFoldPx)
  }
  for (const decoration of tmp.querySelectorAll(printCloneOmissions)) decoration.remove()
  for (const td of Array.from(tmp.querySelectorAll('[data-base-rowspan]'))) {
    td.setAttribute('rowspan', td.getAttribute('data-base-rowspan')!)
  }
  return tmp.outerHTML
}

/** pruned clone for one page window: blocks intersecting [from-pad, to+pad] verbatim, pruned runs as spacers */
export function prunedCloneHtml(kids: CloneChild[], from: number, to: number): string {
  const lo = from - CLONE_PRUNE_PAD
  const hi = to + CLONE_PRUNE_PAD
  const parts: string[] = []
  let lastKept: CloneChild | null = null
  let pruned = false
  for (const c of kids) {
    const outside = c.vBottom <= lo || c.vTop >= hi
    if (!c.zero && outside) {
      pruned = true
      continue
    }
    if (pruned) {
      // spacer replaces the pruned run; its height re-derives the next block's
      // border-box top from the previous kept block's margin edge (spacers
      // suppress margin collapse, so both adjacent margins apply in full)
      const base = lastKept ? lastKept.vBottom + lastKept.mb : 0
      const h = Math.max(0, c.vTop - c.mt - base)
      parts.push(
        `<div class="pv-prune-spacer" style="margin:0;border:0;padding:0;height:${h}px"></div>`,
      )
      pruned = false
    }
    // Keep the spacer boundaries even for omitted ends. Blink rounds each
    // spacer's height independently, so merging several can shift later text.
    if (!(c.emptyRangeEnd && outside)) parts.push(c.html)
    // zero-height markers anchor positions too: skipping them here made every
    // following marker's spacer re-span the full distance from the last real
    // block, inflating the clone flow (blank pages past the drift)
    lastKept = c
  }
  return parts.join('')
}

/**
 * Page-pinned boxes (cover art) ride the full-document clone onto every page at
 * the same page coordinates; only the copy on the owning page (data-pin-page,
 * stamped on the canvas wrapper before cloning) may stay visible. Expressed as
 * CSS rules because React re-assigns each clone's innerHTML on every re-render
 * (the {__html} wrapper is a fresh object), wiping any imperative DOM fixup.
 * visibility (not display): a stray-run wrapper carries flow height the slices
 * were measured with, and hidden ink must not emit glyphs into the PDF layer.
 */
/** Word keeps a paragraph-relative box on the paper: one whose top would land
 *  above the page edge is pushed down to it (boxOffsets = box top - anchor top) */
export function hoistPaperClamp(dy: number, topPx: number, boxOffsets: number[]): number {
  const top = Math.min(...boxOffsets.map((o) => topPx + dy + o))
  return top < 0 ? dy - top : dy
}

/** anchor-relative boxes the hoist re-pins. A wrapper mixing page-relative V
 *  boxes with anchor-relative ones passes neither the all-page-relative nor the
 *  spill gate and stays inside the pv-clip, which cut every box at the flow end
 *  (a page holding only that anchor line exported blank): un-position it and
 *  hoist the anchor-relative boxes whether or not they spill. */
export function hoistPlan(wfs: FloatBox[]): { boxes: FloatBox[]; mixed: boolean } | null {
  if (wfs.some((f) => f.pinned)) return null
  const boxes = wfs.filter((f) => !f.pageRelV)
  if (boxes.length === 0) return null
  return { boxes, mixed: boxes.length < wfs.length }
}

/** horizontal slot of a floating box's inline position (hoist CSS corrects each slot from column to page) */
export function hoistSlotOf(f: { el: HTMLElement }): 'left' | 'center' | 'right' | null {
  // the float slot style (left/clamp/right) lives on the .box-rotator that
  // owns the box, not on the box itself (same carrier lookup as absBoxes)
  const carrier = f.el.parentElement?.classList.contains('box-rotator') ? f.el.parentElement : f.el
  const st = carrier.getAttribute('style') ?? ''
  // a paper-edge X renders as calc(<px> - var(--doc-margin-left)), a column X
  // clamped onto the paper as clamp(<floor>, <px>, <cap>): both are left slots
  if (/(?:^|;)\s*left:\s*(?:calc\(|clamp\([^,]*,\s*)?-?[\d.]+px/.test(st)) return 'left'
  if (/(?:^|;)\s*left:\s*50%/.test(st)) return 'center'
  if (/(?:^|;)\s*right:\s*0(?:px)?\s*(?:;|$)/.test(st)) return 'right'
  return null
}

/**
 * Vertical-text pages: every window clone carries the canvas' own-page translate
 * (--col-dx/dy), so per-page rules re-place each block against THIS page's
 * start (a paragraph continued from the previous page gets a negative offset and
 * its already-shown lines fall outside the clip) and hide the ride-along copies
 * that belong to other pages. The measured horizontal height stands in for the
 * sideways extent (same line count, same line pitch).
 */
export function verticalPageCss(
  blocks: BlockBox[],
  slices: PageSlice[],
  sections: SectionInfo[],
  geoms: SectionGeom[],
): string {
  const rules: string[] = []
  slices.forEach((slice, i) => {
    const si = Math.max(0, Math.min(slice.section, sections.length - 1))
    const mode = sectionVertical(sections[si]?.settings)
    const g = geoms[Math.min(si, geoms.length - 1)]
    if (!mode || !g || slice.regions) return
    const page = `.pv-page[data-pv-page="${i}"]`
    // the clip is the full body height (lines span it), so the window pad's
    // ride-along neighbours must not show: hide the addressable blocks and
    // reveal those intersecting this page (floated frames and other
    // horizontal blocks included; blocks without an index stay visible).
    // Canvas gap chrome (page / hf / notes gaps, cut marks, float hosts) has
    // no index and would paint inside the sheet: hide it too.
    rules.push(
      `${page} .pv-content > [data-idx],` +
        `${page} .pv-content > :is([class*="page-gap"],.page-float-host){visibility:hidden;}`,
    )
    for (const b of blocks) {
      if (!b.el || b.top >= slice.end - 0.5 || b.top + b.height <= slice.start + 0.5) continue
      const idx = b.el.dataset.idx
      if (idx === undefined) continue
      const sel = `${page} .pv-content > [data-idx="${idx}"]`
      if (!b.el.classList.contains('doc-vert-block')) {
        rules.push(`${sel}{visibility:visible;}`)
        continue
      }
      const { dx, dy } = verticalBlockShift(mode, g.contentHeight, b.top - slice.start, b.height)
      rules.push(
        `${sel}{visibility:visible;--pv-vdx:${dx.toFixed(2)}px;--pv-vdy:${dy.toFixed(2)}px;}`,
      )
    }
  })
  return rules.join('\n')
}

/**
 * Glyph ink may overflow its line box (CJK or bold faces whose content area
 * exceeds a tight line height), so the block that opens the next page paints a
 * few pixels above its own top: inside the window of the page before it, which
 * ends exactly there. Word paints nothing of a page's first line on the page
 * before it. Hide that lead block on the preceding page (visibility keeps the
 * flow height); blocks further down cannot reach the window, straddling
 * blocks must stay visible, and floated / anchored carriers are left alone
 * because their boxes may own the page through the pin rules.
 */
export const EDGE_LEAK_PX = 12

export function leadLeakCss(blocks: BlockBox[], slices: PageSlice[]): string {
  const rules: string[] = []
  const pinCarrier = '[data-pin-page],[data-pv-hoist]'
  const root = blocks[0]?.el?.parentElement
  for (const el of root?.querySelectorAll('[data-pv-lead]') ?? [])
    el.removeAttribute('data-pv-lead')
  let leadRows = 0
  slices.forEach((slice, i) => {
    if (i === slices.length - 1 || slice.regions) return
    for (const b of blocks) {
      if (b.top < slice.end - 0.5 || b.top >= slice.end + EDGE_LEAK_PX) continue
      if (b.floated || b.floatTable || b.liftPx || b.pageRelVyPx !== undefined || b.isFloatSpill)
        continue
      const idx = b.el?.dataset.idx
      if (idx === undefined || b.el!.matches(pinCarrier) || b.el!.querySelector(pinCarrier))
        continue
      rules.push(
        `.pv-page[data-pv-page="${i}"] .pv-content > [data-idx="${idx}"]{visibility:hidden;}`,
      )
    }
    // a table cut at a row seam: the seam allowance keeps the collapsed border
    // whole and with it the next row's glyph tops; hide that row's cell
    // contents (its borders and fills stay for the seam)
    for (const b of blocks) {
      if (
        !b.tableRows ||
        !b.el ||
        b.top >= slice.end - ROW_SEAM_TOL_PX ||
        b.top + b.height <= slice.end + ROW_SEAM_TOL_PX
      )
        continue
      const seam = seamDecision(tableRowTops(b), slice.end)
      const tr = seam && seam.row > 0 ? outerTableRows(b.el)[seam.row] : undefined
      if (!tr) continue
      tr.dataset.pvLead = String(leadRows)
      rules.push(
        `.pv-page[data-pv-page="${i}"] .pv-content tr[data-pv-lead="${leadRows}"] > * > *{visibility:hidden;}`,
      )
      leadRows++
    }
    // a page-anchored table lifted into the next page's top margin starts
    // inside this page's window (a negative margin pulls a float over the
    // flow before it); it belongs to the page whose window opens for it
    for (const b of blocks) {
      const hang = pageRelHang(b)
      if (hang >= 0 || b.top < slice.end - 0.5 || b.top + hang >= slice.end - 0.5) continue
      const next = slices[i + 1]
      if (b.top >= next.end - 0.5 && next.end > next.start) continue
      const idx = b.el?.dataset.idx
      if (idx === undefined) continue
      rules.push(
        `.pv-page[data-pv-page="${i}"] .pv-content > [data-idx="${idx}"]{visibility:hidden;}`,
      )
    }
  })
  // a window opened into the top margin for a hanging table also shows the
  // previous page's blocks ending in that band: hide them (floats included);
  // only lifted tables hang there by design and pinned carriers are owned by
  // the pin rules
  slices.forEach((slice, i) => {
    if (i === 0 || !slice.liftTop || slice.regions) return
    for (const b of blocks) {
      if (b.top + b.height > slice.start + 0.5 || b.top + b.height <= slice.start - slice.liftTop)
        continue
      if (b.liftPx) continue
      const idx = b.el?.dataset.idx
      if (idx === undefined || b.el!.matches(pinCarrier) || b.el!.querySelector(pinCarrier))
        continue
      rules.push(
        `.pv-page[data-pv-page="${i}"] .pv-content > [data-idx="${idx}"]{visibility:hidden;}`,
      )
    }
  })
  return rules.join('\n')
}

/** layoutInCell="0" page-positioned cell box (pinCellBoxesToPage stamped its
 *  page): the preview draws a copy at page coordinates on the owning page and
 *  hides the in-flow clones — inside a positioned table the box could neither
 *  escape the pv-clip window nor resolve against the page box */
export interface CellPageBox {
  page: number
  offX: number
  offY: number
  /** X measures from the paper edge (relativeFrom="page"), else from the column start */
  fromPaperEdge: boolean
  fromPage: boolean
  /** behindDoc: the overlay sinks under the page clone like the in-flow box */
  behind: boolean
  html: string
}

export function collectCellPageBoxes(pm: HTMLElement): CellPageBox[] {
  const out: CellPageBox[] = []
  for (const box of pm.querySelectorAll<HTMLElement>(
    '.doc-cell-boxes-page > .doc-textbox[data-cell-page]',
  )) {
    const page = parseInt(box.dataset.pinPage ?? '', 10)
    if (!Number.isFinite(page)) continue
    out.push({
      page,
      offX: parseFloat(box.dataset.cellPageX ?? '') || 0,
      offY: parseFloat(box.dataset.cellPageY ?? '') || 0,
      fromPaperEdge: box.dataset.pageRelXFrom === 'page',
      fromPage: box.dataset.pageRelFrom === 'page',
      behind: (parseInt(box.style.zIndex, 10) || 0) < 0,
      html: box.outerHTML,
    })
  }
  return out
}

/** run-anchored front/behind picture with a page/margin-relative X, drawn once
 *  per owning page at page coordinates (the column clone would clip it) */
export interface PageRelXPicture {
  page: number
  offX: number
  fromPaperEdge: boolean
  /** content-area Y of the picture top on its page (unclamped; the render pins it to the paper) */
  topY: number
  behind: boolean
  html: string
}

/** the inline transform's leading translate(...) (anchor offset, may nest calc()) */
export function stripLeadingTranslate(transform: string): string {
  const m = /^\s*translate\(/.exec(transform)
  if (!m) return transform
  let depth = 0
  for (let i = m[0].length - 1; i < transform.length; i++) {
    if (transform[i] === '(') depth++
    else if (transform[i] === ')' && --depth === 0) return transform.slice(i + 1).trim()
  }
  return ''
}

export function pageRelXPictureHtml(img: HTMLElement): string {
  const copy = img.cloneNode(false) as HTMLElement
  // the overlay sits at the page position: drop the anchor offset, keep rotation/flip
  const xf = stripLeadingTranslate(copy.style.transform)
  if (xf) copy.style.transform = xf
  else copy.style.removeProperty('transform')
  copy.style.left = '0px'
  copy.style.top = '0px'
  delete copy.dataset.pvOverlaid
  return copy.outerHTML
}

/** hoisted boxes show in the body window owning their anchor only (data-pin-win
 *  stamped at hoist time, data-pv-win on each body clone of a regioned page) */
export function hoistWindowCss(wins: ReadonlyMap<number, ReadonlySet<string>>): string {
  const rules: string[] = []
  for (const [pg, keys] of wins) {
    for (const key of keys) {
      const w = `.pv-page[data-pv-page="${pg}"] .pv-content[data-pv-win]:not([data-pv-win="${key}"]) [data-pv-hoist='1'][data-pin-win="${key}"]`
      rules.push(`${w} > .doc-textbox,${w} > .box-rotator,${w} > .doc-img-wrap{visibility:hidden;}`)
    }
  }
  return rules.join('\n')
}

export function pinnedCloneCss(pageCount: number): string {
  const rules: string[] = []
  for (let i = 0; i < pageCount; i++) {
    rules.push(
      `.pv-page[data-pv-page="${i}"] .doc-protected-pagepinned[data-pin-page]:not([data-pin-page="${i}"]){visibility:hidden;}`,
      // page-relative V boxes: same ride-along duplicates, stamped per box
      `.pv-page[data-pv-page="${i}"] [data-page-rel-v='1'][data-pin-page]:not([data-pin-page="${i}"]){visibility:hidden;}`,
      `.pv-page[data-pv-page="${i}"] [data-anchor-dy][data-pin-page]:not([data-pin-page="${i}"]){visibility:hidden;}`,
      // hoisted spill floats (data-pv-hoist wrappers): boxes escape the
      // pv-clip, so their ride-along copies need the same per-page hiding
      `.pv-page[data-pv-page="${i}"] [data-pv-hoist='1']:not([data-pin-page="${i}"]) > .doc-textbox,` +
        `.pv-page[data-pv-page="${i}"] [data-pv-hoist='1']:not([data-pin-page="${i}"]) > .box-rotator,` +
        `.pv-page[data-pv-page="${i}"] [data-pv-hoist='1']:not([data-pin-page="${i}"]) > .doc-img-wrap{visibility:hidden;}`,
    )
  }
  return rules.join('\n')
}

/**
 * Pagination preview: a read-only snapshot of real page slicing over the canvas's continuous
 * flow. Each page = a full content clone + overflow clipping + negative-margin offset; the
 * clone is fixed at the canvas content width (line breaks from measurement must not change),
 * and paper size/margins render per each page's section (mixed portrait/landscape across
 * sections is real). Headers/footers render per page by Word variant rules (first page /
 * odd-even), with real page numbers.
 */
/** anchored header/footer picture on a preview page; an a:srcRect crop becomes
 *  an overflow-hidden window over the scaled image (mirrors hfImgNode) */
function FloatHfImg({
  img,
  pos,
}: {
  img: HfImage
  pos: ReturnType<typeof hfFloatPagePos>
}): React.JSX.Element {
  const base: React.CSSProperties = {
    left: pos.x,
    top: pos.y,
    transform: hfFloatTransform(img, pos),
    ...(img.widthPx ? { width: img.widthPx } : {}),
    ...(img.heightPx ? { height: img.heightPx } : {}),
    ...(img.washout ? { filter: hfWashoutFilter(img.washout) } : {}),
    ...(img.behind ? {} : { zIndex: 1 }),
  }
  if (img.wordArt) {
    return (
      <span
        className="pv-watermark-img"
        aria-hidden="true"
        style={base}
        dangerouslySetInnerHTML={{ __html: wordArtSvgMarkup(img) }}
      />
    )
  }
  const c = img.crop
  if (c && img.widthPx && img.heightPx) {
    const span = (a: number, b: number) => Math.max(0.01, 1 - a - b)
    const sw = img.widthPx / span(c.l, c.r)
    const sh = img.heightPx / span(c.t, c.b)
    return (
      <span className="pv-watermark-img" aria-hidden="true" style={{ ...base, overflow: 'hidden' }}>
        <img
          src={img.dataUrl}
          alt=""
          style={{
            position: 'absolute',
            left: -c.l * sw,
            top: -c.t * sh,
            width: sw,
            height: sh,
            maxWidth: 'none',
          }}
        />
      </span>
    )
  }
  return (
    <img className="pv-watermark-img" src={img.dataUrl} alt="" aria-hidden="true" style={base} />
  )
}

interface PreviewProps {
  /** Source document for pending and deleted section-boundary ownership. */
  documentView: EditorView
  captureOutputBody?: (signal: AbortSignal) => Promise<CapturedOutputBody>
  backgroundOutput?: boolean
  onReady: (count: number, renderPages?: RenderPrintPages) => void
  onError: (error: unknown) => void
  /** Canvas geometry (final section): clone width, single-section fallbacks */
  section: SectionSettings
  /** canvas content-area top (px): the first section's effective top margin, the paper's padding-top */
  canvasTop: number
  /** All sections: for per-page paper geometry (empty array = single section per `section`) */
  sections: SectionInfo[]
  /** settings.xml w:mirrorMargins: even pages swap the side margins */
  mirrorMargins?: boolean
  /** section-break paragraphs whose mark is a tracked deletion (no break in markup views) */
  delSectBreaks?: Set<number>
  /** rId → header/footer parts (multi-section picks by each section's references) */
  hfParts: Record<string, HfPartInfo>
  /** Canvas column-flow geometry (non-null when the canvas column CSS is active): shared by the measuring state / clone wrap width */
  colFlow: { cols: number; colWidthPx: number; gapPx: number } | null
  /** canvas column mode: 'uniform' = whole-page CSS multicol, 'mixed' = per-block layout decorations */
  colMode: 'none' | 'uniform' | 'mixed'
  hf: HfSet
  /** compatibilityMode < 15 header band rule (hfStripGeom) */
  legacyBands?: boolean
  /** unsaved Design → Watermark edit: hide the parsed watermark shape, draw `pendingWatermark` instead */
  watermarkDirty?: boolean
  /** the unsaved watermark as the header image it will parse back as (text or picture) */
  pendingWatermark?: HfImage | null
  /** docxIndex → parse-layer pagination constraints (keepNext/widow/table-row flags) */
  blockMetaOf?: BlockMetaOf
  /** model-side block facts for measureBlocks (App builds them from the editor state) */
  blockPlans?: (view: EditorView) => PlanOf | undefined
  /** the canvas pass's layout (after any pending pass): the PageCut list the sheets print */
  layout?: () => PageLayout | null
  /** Per-page footnote collection (referencing page → entry list), for page-bottom rendering */
  pageFootnotesOf?: (blocks: BlockBox[], slices: PageSlice[]) => PageNoteItem[][]
  /** w:footnotePr w:pos="beneathText": the note area follows the last body line instead of sitting at the page bottom */
  footnotesBeneathText?: boolean
  /** Endnote entries (placed together at the document end, take part in slicing, may continue across pages) */
  endnoteItems?: PageNoteItem[]
  /** Multi-section: the strip a section shows (pending edits, Link to Previous, inheritance) */
  resolveHf?: (
    sections: SectionInfo[],
    sectionIndex: number,
    kind: 'header' | 'footer',
    variant: 'default' | 'first' | 'even',
  ) => { value: HeaderFooter | null; images?: HfImage[]; owner?: number }
  /**
   * Clears the canvas page-gap decorations before the snapshot measure. In-table
   * gap/repeated-header widgets are extra <tr>s that consume rowspan slots, so a
   * vMerge-heavy table measures with collapsed columns (exploding row heights)
   * while they are present; the canvas rebuilds them on its next debounced
   * remeasure after the snapshot.
   */
  clearPageGaps?: () => void
  /** Comment threads: open threads print as Word-style margin balloons (scaled sheet + markup strip) */
  comments?: CommentInfo[]
  /** parsed blocks: anchors for comment ranges that never produced a text mark (cross-paragraph / image / table ranges) */
  anchorBlocks?: (AnchorBlock & Pick<Block, 'bookmarks' | 'hiddenBookmarks'>)[]
  /** editor view while the canvas is in balloon mode (print view, All Markup): deletions / format changes print as margin balloons */
  revisionBalloons?: boolean
  /** revision balloon kinds of the current Show Markup → Balloons mode */
  balloonKinds?: ReadonlySet<RevSpot['kind']>
  onExportPdf: () => void
  onClose: () => void
  /** While true (e.g. the print dialog is stacked on top), Escape must not close the preview */
  suppressEscape?: boolean
  closeDisabled?: boolean
}

export type OutputPaperSettings = Pick<
  PreviewProps,
  | 'section'
  | 'canvasTop'
  | 'sections'
  | 'delSectBreaks'
  | 'blockPlans'
  | 'endnoteItems'
  | 'blockMetaOf'
  | 'hfParts'
  | 'colMode'
  | 'colFlow'
  | 'hf'
  | 'legacyBands'
  | 'resolveHf'
>

function neutralizeOutputPaper(pm: HTMLElement, settings: OutputPaperSettings) {
  // Measure at zoom 1: CSS zoom rounds every box to device pixels, so dividing
  // zoomed rects by the factor drifts from the zoom-1 clones the pages render
  // (a long table accumulates rows of error — repeated headers overprint the
  // first data row and page cuts land mid-row). Neutralizing the canvas zoom
  // for the snapshot makes measurement and clone layout share one geometry.
  const zoomHost = pm.closest<HTMLElement>('.doc-zoom')
  const scaleProperty = zoomHost?.style.scale ? 'scale' : 'zoom'
  const savedZoom = zoomHost?.style[scaleProperty] ?? ''
  if (zoomHost) zoomHost.style[scaleProperty] = '1'
  // switch the columned canvas to the single-flow measuring state (uniform: CSS columns
  // off, width = column width; mixed: block translates off), matching engine column-flow
  // coordinates. vAlign documents carry the same visual translates on the canvas
  // (vAlignShiftSpecs) and the preview applies its own vOffset, so they must be
  // neutralized here too or the shifted rects double-apply.
  const { colMode, section, sections } = settings
  const measureNeutralize =
    colMode !== 'none' ||
    section.vAlign === 'center' ||
    section.vAlign === 'bottom' ||
    sections.some(
      (s) =>
        s.settings.vAlign === 'center' ||
        s.settings.vAlign === 'bottom' ||
        sectionVertical(s.settings),
    )
  if (measureNeutralize) pm.classList.add('measuring-columns')
  return () => {
    if (measureNeutralize) pm.classList.remove('measuring-columns')
    if (zoomHost) zoomHost.style[scaleProperty] = savedZoom
  }
}

const appliedOutputFills = new WeakMap<
  EditorView,
  {
    document: EditorView['state']['doc']
    fills: ModelRowFills
    cuts: PageCut[]
  }
>()

function measureOutputPaper(
  view: EditorView,
  settings: OutputPaperSettings,
  pass: PageLayout | null | undefined,
  solveRows: boolean,
  refreshToc?: CapturedOutputBody['refreshToc'],
) {
  const {
    section,
    canvasTop,
    sections,
    delSectBreaks,
    blockPlans,
    endnoteItems,
    blockMetaOf,
    hfParts,
    colMode,
    colFlow,
    hf,
    legacyBands,
    resolveHf,
  } = settings
  const pm = view.dom
  const factor = 1
  const origin = pm.getBoundingClientRect().top + canvasTop * factor
  const { blocks, totalHeight, floats } = measureBlocks(pm, origin, factor, blockPlans?.(view))
  const live = liveSectionsForDocument(sections, view.state.doc, delSectBreaks)
  if (live.length > 0) {
    const ownership = documentSectionPositions(view.state.doc, live)
    assignSections(blocks, live, 0, (pos) => ownership.get(pos))
  }
  const withEndnotes = appendEndnotesBlock(
    blocks,
    totalHeight,
    endnoteItems ?? [],
    FOOTNOTE_SEPARATOR_H,
  )
  // floating boxes below the flow end still need pages to land on; bottom-
  // margin overhang stays on the page (same allowance as the canvas)
  const lastSec = live.length > 0 ? live[live.length - 1].settings : section
  const flowWithFloats = appendFloatSpillBlock(
    blocks,
    withEndnotes?.totalHeight ?? totalHeight,
    floats,
    lastSec ? twipsToPx(lastSec.marginBottom) : 0,
  )
  const flowH = flowWithFloats ?? withEndnotes?.totalHeight ?? totalHeight
  const splitOut: SliceOutputs = {
    rowSplits: [],
    floatSplits: [],
    ...(solveRows ? { rowFills: [] } : {}),
  }
  /** the preview's own slicing of this snapshot: the fallback without a
   *  canvas pass, and the dev / e2e shadow of the canvas cuts */
  const sliceHere = (): {
    cuts: PageCut[]
    geoms: SectionGeom[]
    hfHs: SectionHfHeights[]
    rowSplits: RowSplitPatch[]
  } => {
    if (live.length > 0) {
      // each section's header/footer variant heights → body push-down (matching the canvas)
      const refs = effectiveHfRefs(live)
      const partOf = (i: number, kind: 'header' | 'footer', variant: HfVariant) => {
        const rId = refs[i]?.[kind]?.[variant]
        return rId ? hfParts[rId] : undefined
      }
      const hfHs = sectionHfHeights(
        live,
        resolveHf
          ? (i, kind, variant) => resolveHf(live, i, kind, variant)
          : (i, kind, variant) => {
              const part = partOf(i, kind, variant)
              const value = part
                ? { text: part.text, pageNumber: part.hasPageNumber, paras: part.paras }
                : null
              if (variant !== 'default') return { value, images: part?.images }
              // the parsed set carries the last section's default strips
              const last = i === live.length - 1
              return {
                value: last ? (kind === 'header' ? hf.header : hf.footer) : value,
                images: part?.images?.length ? part.images : last ? hf.images?.[kind] : undefined,
              }
            },
        { titlePg: hf.titlePg, evenOddHf: hf.evenOddHf, legacyBands },
      )
      const geoms = sectionGeoms(live, hfHs, hf.evenOddHf)
      // when the canvas column layout is inactive, measure as full-width single flow; the geometry drops column flow to match
      if (colMode === 'none') for (const g of geoms) if (g.cols) g.cols = undefined
      const computed = sliceWithLineSplit(blocks, geoms, flowH, factor, blockMetaOf, splitOut)
      const cuts = buildPageCuts(blocks, computed, geoms, hfHs, {
        evenOddHf: hf.evenOddHf,
        titlePgOf:
          live.length > 1 ? (si) => live[Math.min(si, live.length - 1)].titlePg : () => hf.titlePg,
        pageNumberFmtOf: (si) => live[Math.min(si, live.length - 1)]?.pageNumberFmt,
        floatSplits: splitOut.floatSplits,
      })
      return { cuts, geoms, hfHs, rowSplits: splitOut.rowSplits ?? [] }
    }
    const hfPx = hfVariantHeightsPx(
      (kind, variant) => {
        const strips = pageHfStrips(variant, undefined, hf)
        return kind === 'header'
          ? { value: strips.header, images: strips.headerImages }
          : { value: strips.footer, images: strips.footerImages }
      },
      () => twipsToPx(section.pageWidth - section.marginLeft - section.marginRight),
      hfStripGeom(section, legacyBands),
      hf.titlePg,
      hf.evenOddHf,
    )
    const singleGeom: SectionGeom = {
      contentHeight:
        twipsToPx(section.pageHeight) -
        effectiveTopPx(section, hfPx.headerPx) -
        effectiveBottomPx(section, hfPx.footerPx),
      forceBreak: false,
      ...singleVariantGeomOf(section, hfPx),
      ...(sections[0]?.pageNumberStart !== undefined
        ? { pageNumberStart: sections[0].pageNumberStart }
        : {}),
      ...(colFlow ? { cols: colFlow.cols } : {}),
    }
    const computed = sliceWithLineSplit(blocks, [singleGeom], flowH, factor, blockMetaOf, splitOut)
    const cuts = buildPageCuts(blocks, computed, [singleGeom], [hfPx], {
      evenOddHf: hf.evenOddHf,
      titlePgOf: () => hf.titlePg,
      pageNumberFmtOf: () => sections[0]?.pageNumberFmt,
      floatSplits: splitOut.floatSplits,
    })
    return { cuts, geoms: [singleGeom], hfHs: [hfPx], rowSplits: splitOut.rowSplits ?? [] }
  }
  // the sheets print the canvas pass's cuts; the preview measures only for
  // clone geometry. The shadow re-slices this snapshot and counts where it
  // disagrees (previewCutMismatch, asserted 0 by the invariants e2e).
  const shadow =
    import.meta.env.DEV ||
    (window as unknown as { __previewShadow?: boolean }).__previewShadow === true
  let computed: PageCut[]
  let liveGeoms: SectionGeom[]
  let liveHfHs: SectionHfHeights[]
  let rowSplits: RowSplitPatch[]
  let previewCutDiag: string[] = []
  let shadowed = false
  if (pass && pass.cuts.length > 0) {
    ;({ cuts: computed, geoms: liveGeoms, hfHeights: liveHfHs, rowSplits } = pass)
    if (shadow) {
      previewCutDiag = pageCutDiffs(computed, sliceHere().cuts)
      shadowed = true
    }
  } else {
    ;({ cuts: computed, geoms: liveGeoms, hfHs: liveHfHs, rowSplits } = sliceHere())
  }
  // A fresh edit can reach Print before the viewport has solved its split
  // table rows. Apply their heights to this output view and measure again.
  let fills = splitOut.rowFills && modelRowFills(blocks, splitOut.rowFills)
  if (fills) {
    const before = view.state
    const applied = appliedOutputFills.get(view)
    if (
      applied?.document === before.doc &&
      sameOutputRowGeometry(applied, { fills, cuts: computed })
    ) {
      // These cuts are from the actual mounted rows, not the proposed subpixel adjustment.
      fills = applied.fills
    } else {
      applyModelRowFills({ view, sourceFrom: 0, sourceTo: before.doc.content.size }, fills)
      if (view.state !== before) {
        appliedOutputFills.set(view, { document: before.doc, fills, cuts: computed })
        return undefined
      }
    }
    appliedOutputFills.delete(view)
  }
  if (!computed.length) throw new Error('Pagination preview produced no pages')
  // Render fields from the final cuts used to print these very same blocks.
  if (refreshToc?.({ blocks, cuts: computed }, fills)) return undefined
  return {
    origin,
    blocks,
    floats,
    live,
    endnotesTop: withEndnotes?.top ?? null,
    computed,
    liveGeoms,
    liveHfHs,
    rowSplits,
    previewCutDiag,
    shadowed,
  }
}

/** Refresh HTML's field values against the same paper and converged row heights as PDF and print. */
export function settleHtmlPaperFields(
  view: EditorView,
  settings: OutputPaperSettings,
  refreshToc: NonNullable<CapturedOutputBody['refreshToc']>,
) {
  const restore = neutralizeOutputPaper(view.dom, settings)
  try {
    for (let pass = 0; pass <= MAX_FOLLOW_UP_PASSES; pass++) {
      if (measureOutputPaper(view, settings, undefined, true, refreshToc)) return
    }
    throw new Error('Output pagination did not converge')
  } finally {
    restore()
  }
}

export function PaginationPreview(props: PreviewProps) {
  // Keep section, note and header/footer edits on the captured body's revision.
  const initial = useRef(props)
  const settings =
    initial.current.captureOutputBody || initial.current.backgroundOutput ? initial.current : props
  const {
    documentView,
    captureOutputBody,
    blockMetaOf,
    section,
    sections,
    legacyBands,
    mirrorMargins = false,
    hfParts,
    colFlow,
    hf,
    watermarkDirty,
    pendingWatermark,
    layout,
    pageFootnotesOf,
    footnotesBeneathText,
    endnoteItems,
    resolveHf,
    clearPageGaps,
    comments,
    anchorBlocks,
    revisionBalloons,
    balloonKinds,
  } = settings
  const { onExportPdf, onClose, suppressEscape, onReady, onError } = props
  const { t } = useI18n()
  const [slices, setSlices] = useState<PageCut[]>([])
  const [splitCss, setSplitCss] = useState('')
  const [hoistWinCss, setHoistWinCss] = useState('')
  const [vertCss, setVertCss] = useState('')
  const [leakCss, setLeakCss] = useState('')
  const [pageNotes, setPageNotes] = useState<PageNoteItem[][]>([])
  /** per-page flow-coordinate bottom of the body text (beneathText footnote anchor) */
  const [textEnds, setTextEnds] = useState<number[]>([])
  /** Top Y of the endnote area (virtual coordinates); null = no endnotes */
  const [endnotesTop, setEndnotesTop] = useState<number | null>(null)
  const [html, setHtml] = useState('')
  /** non-null = pruned-clone mode (large documents): per-page windows instead of full clones */
  const [cloneKids, setCloneKids] = useState<CloneChild[] | null>(null)
  const [mountedPages, setMountedPages] = useState<ReadonlySet<number>>(() => new Set())
  const scrollRef = useRef<HTMLDivElement>(null)
  const captureSignal = useRef<AbortSignal | null>(null)
  const [cellPageBoxes, setCellPageBoxes] = useState<CellPageBox[]>([])
  const [relXPictures, setRelXPictures] = useState<PageRelXPicture[]>([])
  /** Live section list: a section whose break block was deleted (unsaved) merges into the next, matching the canvas */
  const [secs, setSecs] = useState<SectionInfo[]>(sections)
  /** open comment threads' anchors (clone flow coordinates), in document order */
  const [commentSpots, setCommentSpots] = useState<CommentSpot[]>([])
  const [revSpots, setRevSpots] = useState<RevSpot[]>([])

  const canvasContentW = twipsToPx(section.pageWidth - section.marginLeft - section.marginRight)
  /** Settings of the page's section (single-section documents fall back to the canvas geometry) */
  const settingsOf = (slice: PageSlice): SectionSettings =>
    secs[Math.min(slice.section, secs.length - 1)]?.settings ?? section
  /** Clone wrap width = the section's measurement width (columned canvas = column width);
   *  differing-width sections wrap at their own content width (per-block width decorations ride the clone) */
  const wrapWOf = (sectionIdx: number): number =>
    colFlow?.colWidthPx ??
    sectionPageBox(secs[Math.min(sectionIdx, Math.max(secs.length - 1, 0))]?.settings ?? section)
      .contentWidth

  function snapshot(
    view: EditorView,
    refreshToc?: CapturedOutputBody['refreshToc'],
    blockPlans?: CapturedOutputBody['blockPlans'],
  ) {
    const pm = view.dom
    // before the gaps go: a pending canvas pass runs now and rebuilds its
    // widgets, which the clones below must not carry
    const pass = layout?.()
    clearPageGaps?.()
    const restore = neutralizeOutputPaper(pm, settings)
    const factor = 1
    try {
      const paper = measureOutputPaper(
        view,
        blockPlans ? { ...settings, blockPlans } : settings,
        pass,
        !!captureOutputBody,
        refreshToc,
      )
      if (!paper) return false
      const {
        origin,
        blocks,
        floats,
        live,
        computed,
        liveGeoms,
        liveHfHs,
        rowSplits,
        previewCutDiag,
        shadowed,
      } = paper
      setSecs(live)
      setEndnotesTop(paper.endnotesTop)
      const lastIdx = computed.length - 1
      /** flow-coordinate bottom of page i's clip window (the last page opens to full capacity unless vertically aligned) */
      const winEndOf = (s: PageCut, i: number) => {
        const vAlign =
          live.length > 0
            ? live[Math.min(s.section, live.length - 1)]?.settings.vAlign
            : section.vAlign
        const full = i === lastIdx && vAlign !== 'center' && vAlign !== 'bottom'
        return full ? s.start + s.capacityPx : Math.min(s.end, s.start + s.capacityPx)
      }
      // anchor-shifted textbox wrappers paint off their flow slot: the owning
      // page hides the ride-along copies and its boxes are shifted back inside
      // that page's window (Word keeps a box on its anchor's page)
      for (const b of blocks) {
        const el = b.el
        if (!el?.dataset.anchorDy) continue
        const pg = pinnedFloatPage(computed, b.top)
        el.dataset.pinPage = String(pg)
        const slice = computed[pg]
        // column windows and repeated table headers reshape the clip: no lift there
        if (slice.regions || slice.repeatHeader) {
          el.style.removeProperty('--pv-anchor-lift')
          continue
        }
        const paintTop = b.top + (b.leadFoldPx ?? 0) + anchorShiftPx(el)
        const wrapTop = el.getBoundingClientRect().top
        let top = Infinity
        let bottom = -Infinity
        for (const box of el.querySelectorAll<HTMLElement>(
          // a single shape's box is mirrored by the chrome rotator layer
          ':scope > .doc-textbox, :scope > .box-rotator > .doc-textbox',
        )) {
          const r = box.getBoundingClientRect()
          const boxTop = paintTop + (r.top - wrapTop) / factor
          top = Math.min(top, boxTop)
          bottom = Math.max(bottom, boxTop + r.height / factor)
        }
        const lift =
          top <= bottom ? anchorBoxLift(top, bottom, slice.start, winEndOf(slice, pg)) : 0
        if (Math.abs(lift) > 0.5) el.style.setProperty('--pv-anchor-lift', `${lift}px`)
        else el.style.removeProperty('--pv-anchor-lift')
      }
      // stamp each page-pinned box's owning page on its canvas wrapper before
      // cloning so the per-page CSS rules can hide the copies on other pages
      for (const f of floats) {
        if (f.pinned) {
          const wrap = f.el.closest<HTMLElement>('.doc-protected-pagepinned')
          if (wrap) wrap.dataset.pinPage = String(pinnedFloatPage(computed, f.anchorTop))
        } else if (f.pageRelV) {
          // page-relative V boxes ride every clone too (absolute boxes ignore
          // the pv-clip overflow): nearby pages showed visible duplicates —
          // a cover band re-painted over the TOC two pages later (real_run2/69).
          // Stamped per box: sibling boxes of one anchor can own different pages.
          f.el.dataset.pinPage = String(pinnedFloatPage(computed, f.anchorTop))
        }
      }
      // wrappers whose every box is page-relative V get un-positioned in the
      // preview (like pinned covers): the boxes escape the pv-clip — sized to
      // the page's flow content, it cut a page-bottom cover band clean off —
      // and resolve against the page box at their page-relative offsets
      for (const f of floats) {
        if (!f.pageRelV) continue
        const wrap = f.el.closest<HTMLElement>(
          '.doc-protected-floating, .doc-img-float, .doc-anchor-origin',
        )
        if (!wrap) continue
        const boxes = Array.from(
          wrap.querySelectorAll<HTMLElement>(
            ':scope > .doc-textbox, :scope > .box-rotator > .doc-textbox, ' +
              ':scope > .doc-img-wrap, :scope .doc-inline-img-anchor > img',
          ),
        )
        // static siblings (an inline drawing sharing the paragraph) neither
        // need the shared containing block nor ride the page-margin translate:
        // only absolutely positioned siblings gate the un-positioning; zero-height
        // ones (degenerate guide lines) are invisible and not measured as floats.
        // A single shape's float slot sits on the chrome rotator above the box.
        const absBoxes = boxes.filter((b) => {
          const carrier = b.parentElement?.classList.contains('box-rotator') ? b.parentElement : b
          return (
            /position:\s*absolute/.test(carrier.getAttribute('style') ?? '') &&
            b.getBoundingClientRect().height > 0
          )
        })
        if (absBoxes.length > 0 && absBoxes.every((b) => b.dataset.pageRelV === '1')) {
          wrap.dataset.pvPagerel = '1'
        } else {
          delete wrap.dataset.pvPagerel
        }
      }
      // paragraph-anchored floats spilling past their page's flow window: the
      // pv-clip cuts them on the owning page and the next page's window
      // repaints the spilled part at its top (all windows share one flow
      // clone). Un-position the wrapper so the boxes escape the clip and
      // re-pin to the page box at the anchor's content-area Y; the stamped
      // owning page lets other clones hide the ride-along copies.
      for (const el of pm.querySelectorAll<HTMLElement>('[data-pv-hoist]')) {
        delete el.dataset.pvHoist
        delete el.dataset.pvHoistSlot
        delete el.dataset.pinPage
        delete el.dataset.pinWin
        el.style.removeProperty('--pv-hoist-dy')
      }
      const hoistWins = new Map<number, Set<string>>()
      // the hoist translate uses each page's own top margin (a titlePg first page
      // renders the first-variant header), so the paper clamp must too
      const hoistFirsts = sectionFirstPages(computed)
      const hoistPageTopPx = (pg: number, section: number): number => {
        const first = liveHfHs[section]?.firstHeaderPx
        return hoistFirsts[pg] && first !== undefined && live[section]
          ? effectiveTopPx(live[section].settings, first)
          : (liveGeoms[section]?.topPx ?? 0)
      }
      // run-anchored pictures with a page-relative X: the anchor paragraph
      // keeps its position (and lead shift) in the clone; the picture itself
      // draws once per owning page as a page overlay, every clone copy hidden
      const relXPics: PageRelXPicture[] = []
      for (const f of floats) {
        if (!f.el.matches('.doc-inline-img-anchor > img[data-page-rel-x]') || f.pageRelV) continue
        delete f.el.dataset.pvOverlaid
        const pg = pinnedFloatPage(computed, f.anchorTop)
        const slice = computed[pg]
        if (!slice || slice.repeatHeader) continue
        const win = hoistWindow(slice, f.anchorTop)
        if (!win) continue
        f.el.dataset.pvOverlaid = '1'
        relXPics.push({
          page: pg,
          offX: parseFloat(f.el.dataset.pageRelXPx ?? '') || 0,
          fromPaperEdge: f.el.dataset.pageRelXFrom === 'page',
          topY: win.dy + f.top - f.anchorTop,
          behind: f.el.classList.contains('doc-inline-img--behind'),
          html: pageRelXPictureHtml(f.el),
        })
      }
      setRelXPictures(relXPics)
      const wrapFloats = new Map<HTMLElement, FloatBox[]>()
      for (const f of floats) {
        const wrap = f.el.closest<HTMLElement>('.doc-protected-floating, .doc-img-float')
        if (!wrap) continue
        const list = wrapFloats.get(wrap)
        if (list) list.push(f)
        else wrapFloats.set(wrap, [f])
      }
      for (const [wrap, all] of wrapFloats) {
        // pinned / page-relative wrappers already position against the page
        if (wrap.dataset.pvPagerel === '1' || wrap.classList.contains('doc-protected-pagepinned'))
          continue
        const plan = hoistPlan(all)
        if (!plan) continue
        const { boxes: wfs, mixed } = plan
        // the hoist CSS re-pins against the page box, so each slot (left px,
        // left:50%, right:0) gets its own column-to-page correction
        const slot = hoistSlotOf(wfs[0])
        if (!slot || !wfs.every((f) => hoistSlotOf(f) === slot)) continue
        const pg = pinnedFloatPage(computed, wfs[0].anchorTop)
        const slice = computed[pg]
        if (!slice || slice.repeatHeader) continue
        const win = hoistWindow(slice, wfs[0].anchorTop)
        if (!win) continue
        // in a multi-column region only page-relative X boxes re-pin to the
        // page (the column clone shifts and clips them); column-relative boxes
        // stay with their column, whose left the page has no way to restore
        const pageRelX = wfs.every((f) => f.el.dataset.pageRelX === '1')
        if (win.multiCol && !pageRelX) continue
        const spills = wfs.some((f) => f.top + f.height > win.end + 1 || f.top < win.start - 1)
        if (!spills && !win.multiCol && !mixed) continue
        wrap.dataset.pvHoist = '1'
        wrap.dataset.pvHoistSlot = slot
        wrap.dataset.pinPage = String(pg)
        // a regioned page clones the flow once per column window; the escaped
        // boxes would paint once per window, each copy over the earlier
        // windows' text, so only the anchor's own window keeps them
        const winKey = String(win.start)
        wrap.dataset.pinWin = winKey
        ;(hoistWins.get(pg) ?? hoistWins.set(pg, new Set()).get(pg)!).add(winKey)
        if (mixed) wrap.dataset.pvPagerel = '1'
        const dy = hoistPaperClamp(
          win.dy,
          hoistPageTopPx(pg, slice.section),
          wfs.map((f) => f.top - f.anchorTop),
        )
        wrap.style.setProperty('--pv-hoist-dy', `${dy}px`)
      }
      setSplitCss(rowSplitCss(rowSplits, blocks, computed))
      setHoistWinCss(hoistWindowCss(hoistWins))
      setVertCss(
        liveGeoms.some((g) => g.vertical) ? verticalPageCss(blocks, computed, live, liveGeoms) : '',
      )
      setLeakCss(leadLeakCss(blocks, computed))
      setSlices(computed)
      // read-only snapshot for e2e: the cuts the sheets print and the shadow's verdict
      ;(window as unknown as Record<string, unknown>).__previewDebug = {
        slices: computed,
        shadowed,
        previewCutMismatch: previewCutDiag.length,
        previewCutDiag,
        // the snapshot's block geometry, to locate where a shadow disagreement starts
        blocks: shadowed
          ? blocks.map((b) => ({
              top: b.top,
              height: b.height,
              spaceBeforePx: b.spaceBeforePx,
              spaceAfterPx: b.spaceAfterPx,
              idx: b.el?.dataset.idx,
            }))
          : undefined,
      }
      setPageNotes(pageFootnotesOf ? pageFootnotesOf(blocks, computed) : [])
      setTextEnds(footnotesBeneathText ? pageTextEnds(blocks, computed) : [])
      // comment anchors, measured in the same neutralized geometry as the blocks;
      // content-relative X: the pm element is the padded .doc-page, but the
      // preview clones strip that padding and sit inside the sheet's own
      const pmContentLeft =
        pm.getBoundingClientRect().left + (parseFloat(getComputedStyle(pm).paddingLeft) || 0)
      setCommentSpots(
        comments && comments.length > 0
          ? measureCommentSpots(pm, comments, anchorBlocks, origin, factor, pmContentLeft)
          : [],
      )
      setRevSpots(
        revisionBalloons
          ? measureRevisionSpots(
              view,
              pm,
              anchorBlocks,
              origin,
              factor,
              pmContentLeft,
              balloonKinds,
            )
          : [],
      )
      // Per-page full clones explode on large documents (pages × doc DOM →
      // renderer OOM / "Promise was collected" during printToPDF). Past the
      // budget, snapshot per-block geometry and render pruned windows instead.
      const kidEls = Array.from(pm.children) as HTMLElement[]
      // An overscan clone may lay out an off-page target differently. Resolve
      // links from the same measured block positions that produced these cuts.
      const bookmarkBlocks = new Set(
        anchorBlocks
          ?.filter((b) => b.bookmarks?.length || b.hiddenBookmarks?.length)
          .map((b) => b.docxIndex),
      )
      const targetBlocks = new Map<HTMLElement, BlockBox>()
      for (const b of blocks) {
        if (
          b.el &&
          ((b.docxIndex != null && bookmarkBlocks.has(b.docxIndex)) ||
            /^H[1-6]$/.test(b.el.tagName))
        ) {
          targetBlocks.set(b.el, b)
        }
      }
      const snapshotBlock = (el: HTMLElement) => cloneBlockHtml(el, targetBlocks.get(el))
      setCellPageBoxes(collectCellPageBoxes(pm))
      if (shouldPruneClones(computed.length, kidEls.length, pm.getElementsByTagName('*').length)) {
        const metas: CloneChild[] = []
        // These body-level OOXML range ends are empty passthrough nodes. A
        // bookmark destination lives on the start, not on its matching end.
        const rangeEnds = new Set<Node>()
        view.state.doc.forEach((node, pos) => {
          if (
            node.type.name === 'docProtected' &&
            node.attrs.invisibleMarker &&
            (node.attrs.label === 'w:bookmarkEnd' || node.attrs.label === 'w:permEnd')
          ) {
            const el = view.nodeDOM(pos)
            if (el instanceof HTMLElement && el.matches('.doc-protected-invisible:empty:not([id])'))
              rangeEnds.add(el)
          }
        })
        let gapAccum = 0
        for (const el of kidEls) {
          const rect = el.getBoundingClientRect()
          if (el.classList.contains('page-gap') || el.classList.contains('page-float-host')) {
            gapAccum += rect.height
            continue
          }
          if (el.classList.contains('page-float-carry')) continue
          let innerGap = 0
          for (const g of el.querySelectorAll('.page-gap-inline'))
            innerGap += g.getBoundingClientRect().height
          const cs = window.getComputedStyle(el)
          const vTop = (rect.top - anchorShiftPx(el) * factor - origin - gapAccum) / factor
          const h = (rect.height - innerGap) / factor
          // a CSS float's in-table gaps grow only the float's own box (measureBlocks)
          const cssFloat =
            (el.classList.contains('doc-table-float-left') ||
              el.classList.contains('doc-table-float-right')) &&
            !el.classList.contains('doc-table-float-flow')
          if (!cssFloat) gapAccum += innerGap
          metas.push({
            html: snapshotBlock(el),
            vTop,
            vBottom: vTop + h,
            mt: parseFloat(cs.marginTop) || 0,
            mb: parseFloat(cs.marginBottom) || 0,
            zero: rect.height <= 0,
            emptyRangeEnd:
              rect.height === 0 &&
              cs.marginTop === '0px' &&
              cs.marginBottom === '0px' &&
              rangeEnds.has(el),
          })
        }
        setCloneKids(metas)
        setHtml('')
      } else {
        setCloneKids(null)
        setHtml(kidEls.map(snapshotBlock).join(''))
      }
      return true
    } finally {
      restore()
    }
  }

  useEffect(() => {
    const controller = new AbortController()
    captureSignal.current = controller.signal
    const capture = async () => {
      if (!captureOutputBody) {
        snapshot(documentView)
        return
      }
      const body = await captureOutputBody(controller.signal)
      try {
        if (controller.signal.aborted) return
        for (let pass = 0; pass <= MAX_FOLLOW_UP_PASSES; pass++) {
          if (snapshot(body.view, body.refreshToc, body.blockPlans)) return
        }
        throw new Error('Output pagination did not converge')
      } finally {
        body.destroy()
      }
    }
    void capture().catch((error: unknown) => {
      if (!controller.signal.aborted) onError(error)
    })
    return () => controller.abort()
    // snapshot: measure once on open; deps intentionally empty
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  // The manual preview keeps its full scrollable stack.
  // Continuous line numbering also reads preceding sheets before drawing labels.
  const grouped =
    initial.current.backgroundOutput &&
    slices.length > PDF_PRINT_GROUP_PAGES &&
    !hasLineNumbering(secs)
  const renderPages = useCallback<RenderPrintPages>(async (indices, jobSignal, capture) => {
    // The first group can be requested by the App's preview-ready effect.
    await Promise.resolve()
    const root = scrollRef.current
    if (!root || !captureSignal.current) throw new Error('Pagination preview is closed')
    const signal = AbortSignal.any([captureSignal.current, jobSignal])
    signal.throwIfAborted()
    // A navigation effect can already be queued when a print or export starts.
    if (activePrintCapture() !== capture)
      throw new DOMException('Print source is busy', 'AbortError')
    flushSync(() => setMountedPages(new Set(indices)))
    const first = root.children[indices[0]]
    if (first)
      root.scrollTop += first.getBoundingClientRect().top - root.getBoundingClientRect().top
    await waitForMeasurementResources(root, signal, 'output')
  }, [])
  useEffect(() => {
    if (slices.length) onReady(slices.length, grouped ? renderPages : undefined)
  }, [slices, grouped, renderPages, onReady])

  useEffect(() => {
    // stopPropagation cannot shield this window-level listener from the print
    // dialog's own Escape handler (same target, same phase), so the dialog
    // suppresses it via prop while it is stacked on top
    if (suppressEscape) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation()
        onClose()
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [onClose, suppressEscape])

  // line numbers (w:lnNumType) ride the cloned pages: measured after the sheets mount;
  // markup spots rescale the sheets, so they re-measure too
  useEffect(() => {
    const root = document.querySelector<HTMLElement>('.pv-scroll')
    if (root) syncPreviewLineNumbers(root, secs, blockMetaOf)
  }, [secs, blockMetaOf, slices, commentSpots, revSpots])

  const multiSection = secs.length > 1
  const commentById = useMemo(() => new Map((comments ?? []).map((c) => [c.id, c])), [comments])
  const effRefs = useMemo(() => effectiveHfRefs(secs), [secs])
  const nums = useMemo(() => slices.map((s) => s.pageNo), [slices])
  const firsts = useMemo(() => sectionFirstPages(slices), [slices])
  const sectionPages = useMemo(() => sectionPageCounts(slices), [slices])
  const pinCss = useMemo(() => pinnedCloneCss(slices.length), [slices.length])

  // line positions of endnote entries in virtual coordinates (matching appendEndnotesBlock's line boxes)
  const endnoteRows = useMemo(() => {
    if (endnotesTop === null || !endnoteItems || endnoteItems.length === 0) return []
    let off = endnotesTop
    return endnoteItems.map((item, i) => {
      const height = (i === 0 ? FOOTNOTE_SEPARATOR_H : 0) + item.height
      const row = { item, top: off, height, withSeparator: i === 0 }
      off += height
      return row
    })
  }, [endnotesTop, endnoteItems])

  const toHf = (rId: string | undefined): HeaderFooter | null => {
    const part = rId ? hfParts[rId] : undefined
    if (!part) return null
    return {
      text: part.text,
      pageNumber: part.hasPageNumber,
      paras: part.paras.length > 0 ? part.paras : undefined,
    }
  }

  /** Single section: the resolver's pending state (strip edits land there, not in `hf`); multi-section: pick by each section's references */
  const hfFor = (i: number): PageHf => {
    const pageNo = nums[i]
    if (!multiSection) {
      const variant = hfVariantOf(hf.titlePg, i === 0, hf.evenOddHf, pageNo)
      return pageHfStrips(variant, resolveHf && ((kind) => resolveHf(secs, 0, kind, variant)), hf)
    }
    const slice = slices[i]
    const sec = secs[Math.min(slice.section, secs.length - 1)]
    const refs = effRefs[Math.min(slice.section, effRefs.length - 1)]
    const variant = hfVariantOf(sec.titlePg, firsts[i], hf.evenOddHf, pageNo)
    const ownW = twipsToPx(
      sec.settings.pageWidth - sec.settings.marginLeft - sec.settings.marginRight,
    )
    const inheritedW = (kind: 'header' | 'footer') => {
      const owner = resolveHf?.(secs, slice.section, kind, variant).owner
      const w = hfPartWidthPx(secs, slice.section, kind, variant, owner)
      return Math.abs(w - ownW) > 0.5 ? w : undefined
    }
    const widths = { headerColumnPx: inheritedW('header'), footerColumnPx: inheritedW('footer') }
    if (resolveHf) {
      const h = resolveHf(secs, slice.section, 'header', variant)
      const f = resolveHf(secs, slice.section, 'footer', variant)
      return {
        header: h.value,
        footer: f.value,
        headerImages: h.images,
        footerImages: f.images,
        ...widths,
      }
    }
    const headerRId = refs.header[variant]
    const footerRId = refs.footer[variant]
    return {
      header: toHf(headerRId),
      footer: toHf(footerRId),
      headerImages: headerRId ? hfParts[headerRId]?.images : undefined,
      footerImages: footerRId ? hfParts[footerRId]?.images : undefined,
      ...widths,
    }
  }

  return (
    <div className="pagination-preview">
      <div className="pv-toolbar">
        <span className="pv-title">{t('appPaginationPreview')}</span>
        {slices.length ? (
          <span className="pv-count">{t('appTotalPagesN', { n: slices.length })}</span>
        ) : (
          <progress aria-label={t('appNavPagesPending')} />
        )}
        <span className="pv-hint">{t('appPvHint')}</span>
        <button className="pv-close" data-tip={t('appPvExportTip')} onClick={onExportPdf}>
          {t('appExportPdf')}
        </button>
        <button className="pv-close" disabled={props.closeDisabled} onClick={onClose}>
          {t('appClose')}
        </button>
      </div>
      <style>{pinCss}</style>
      {splitCss && <style>{splitCss}</style>}
      {hoistWinCss && <style>{hoistWinCss}</style>}
      {vertCss && <style>{vertCss}</style>}
      {leakCss && <style>{leakCss}</style>}
      {/* aria-hidden: the cloned page stack is a visual print preview; exposing
          its full-document DOM to the accessibility tree overflows Blink's AX
          update queue on long documents and crashes the renderer */}
      <div className="pv-scroll" ref={scrollRef} aria-hidden="true">
        {slices.map((slice, i) => {
          const s = settingsOf(slice)
          const pageBox = sectionPageBox(s)
          if (grouped && !mountedPages.has(i))
            return (
              <div
                key={i}
                className="pv-page"
                data-pv-page={i}
                data-pv-section={slice.section}
                inert
                style={{ width: pageBox.width, height: pageBox.height }}
              />
            )
          const parts = hfFor(i)
          // this page's side margins: a mirrored document swaps them on even pages
          const sideMargins = pageMargins(s, nums[i], mirrorMargins)
          const mL = twipsToPx(sideMargins.left)
          const mR = twipsToPx(sideMargins.right)
          const pageW = pageBox.width
          const pageH = pageBox.height
          const secContentW = pageBox.contentWidth
          // effective margins after this page's variant header/footer push-down (an over-tall
          // header pushes the body down): the cut's reserved heights, as the slicer used them
          const mTop = effectiveTopPx(s, slice.hf.headerPx)
          const footerReservedPx = slice.hf.footerPx
          const mBottom = effectiveBottomPx(s, footerReservedPx)
          const contentH = pageH - mTop - mBottom
          const notes = pageNotes[i] ?? []
          const notesH =
            notes.length > 0
              ? notes.reduce((sum, n) => sum + n.height, 0) + FOOTNOTE_SEPARATOR_H
              : 0
          // page vertical alignment (sectPr w:vAlign): content of non-full pages shifts down as a whole
          const usedH = Math.min(slice.end - slice.start, contentH)
          const vSpare = Math.max(0, contentH - usedH)
          // (vertical-text pages: the slice span is the sideways fill, not leftover height)
          const vOffset = sectionVertical(s)
            ? 0
            : s.vAlign === 'center'
              ? vSpare / 2
              : s.vAlign === 'bottom'
                ? vSpare
                : 0
          const noteArea = noteAreaPlacement(notesH, textEnds[i], slice, {
            pageH,
            mTop,
            mBottom,
            headerH: slice.repeatHeader?.height ?? 0,
            vOffset,
          })
          // the window opens up into the top margin: fully on the first page (nothing
          // precedes the flow there, so a side-wrapped picture anchored above its
          // paragraph paints into the margin like Word), else by a lifted table's hang
          const openTop = i === 0 ? mTop : Math.min(slice.liftTop ?? 0, mTop)
          // a cut table's incoming edge: the first window on the page grows one pixel
          // up into the top margin so the whole straddling border shows in place;
          // a page opening on a table's bottom edge drops that pixel instead (the
          // previous page's window keeps the whole bottom border)
          const seam = seamWindow(slice, slices[i + 1])
          const seamLift = Math.max(seam.lift, 0)
          const bodyLift = slice.repeatHeader ? 0 : seam.lift
          // page numbers display in the owning section's number format (w:pgNumType w:fmt)
          const pageNoText = formatPageNumber(
            nums[i],
            secs[Math.min(slice.section, secs.length - 1)]?.pageNumberFmt,
          )
          // page border (w:pgBorders): drawn per sheet; w:display counts pages within the section
          const pageBorder = pageBorderStyleOf(s)
          const firstOfSection = i === 0 || slices[i - 1].section !== slice.section
          const drawPageBorder =
            pageBorder &&
            !(pageBorder.display === 'firstPage' && !firstOfSection) &&
            !(pageBorder.display === 'notFirstPage' && firstOfSection)
          // Word print-markup: uniform scale to make room for the markup strip,
          // scaled sheet centered vertically (see MARKUP_EXTRA_W)
          const markupOn = commentSpots.length > 0 || revSpots.length > 0
          const markupK = pageW / (pageW + MARKUP_EXTRA_W)
          const markupOffY = (pageH - pageH * markupK) / 2
          const markupTransform = {
            transform: `translateY(${markupOffY}px) scale(${markupK})`,
            transformOrigin: '0 0',
          } as const
          return (
            <div
              key={i}
              className="pv-page"
              data-pv-page={i}
              data-pv-section={slice.section}
              // inert: cloned pages carry natively focusable nodes (links,
              // contenteditable cells); keyboard focus must not enter the
              // aria-hidden subtree. Kept off .pv-scroll so it stays scrollable.
              inert
              style={
                {
                  width: pageW,
                  height: pageH,
                  '--pv-page-h': `${pageH}px`,
                  '--page-w': `${pageW}px`,
                  '--page-h': `${pageH}px`,
                  '--section-content-w': `${secContentW}px`,
                  '--header-dist': `${pageBox.headerDist}px`,
                  '--footer-dist': `${pageBox.footerDist}px`,
                  '--pv-mr': `${mR}px`,
                  '--pv-ml': `${mL}px`,
                  '--pv-mt': `${mTop}px`,
                  '--pv-mt-page': `${twipsToPx(s.marginTop)}px`,
                } as React.CSSProperties
              }
            >
              <div
                className="pv-sheet"
                style={{
                  padding: `${mTop}px ${mR}px ${mBottom}px ${mL}px`,
                  ...(markupOn ? markupTransform : {}),
                }}
              >
                {drawPageBorder && (
                  <div
                    className={`pv-page-border${pageBorder.zOrder === 'back' ? ' pv-page-border-back' : ''}`}
                    aria-hidden="true"
                    style={{
                      top: pageBorder.sides.top?.insetPx ?? 0,
                      right: pageBorder.sides.right?.insetPx ?? 0,
                      bottom: pageBorder.sides.bottom?.insetPx ?? 0,
                      left: pageBorder.sides.left?.insetPx ?? 0,
                      borderTop: pageBorder.sides.top?.css,
                      borderRight: pageBorder.sides.right?.css,
                      borderBottom: pageBorder.sides.bottom?.css,
                      borderLeft: pageBorder.sides.left?.css,
                      boxShadow: pageBorder.boxShadow,
                    }}
                  >
                    {(['top', 'right', 'bottom', 'left'] as const).map((name) => {
                      const art = pageBorder.sides[name]?.art
                      return art ? (
                        <div
                          key={name}
                          className="page-border-art"
                          style={pageBorderArtStripStyle(name, art) as React.CSSProperties}
                        />
                      ) : null
                    })}
                  </div>
                )}
                {[
                  ...(watermarkDirty && pendingWatermark ? [pendingWatermark] : []),
                  ...(parts.headerImages ?? []).filter(
                    (img) =>
                      img.floating &&
                      !hfImageHangsOnPara(img) &&
                      !(watermarkDirty && (img.wordArt || img.watermark)),
                  ),
                ].map((img, k) => {
                  // picture watermark (anchored image in the header): drawn once
                  // per page behind the body (negative z-index; .pv-page isolates)
                  const pos = hfFloatPagePos(img, {
                    pageW,
                    pageH,
                    marginLeft: mL,
                    marginRight: mR,
                    marginTop: mTop,
                    marginBottom: mBottom,
                    headerDist: pageBox.headerDist,
                    sectMarginTop: twipsToPx(s.marginTop),
                    sectMarginBottom: twipsToPx(s.marginBottom),
                  })
                  return <FloatHfImg key={`wm${k}`} img={img} pos={pos} />
                })}
                {cellPageBoxes
                  .filter((b) => b.page === i)
                  .map((b, k) => (
                    <div
                      key={`cpb${k}`}
                      className="pv-cell-page-box"
                      aria-hidden="true"
                      style={{
                        left: b.fromPaperEdge ? b.offX : mL + b.offX,
                        top: b.fromPage ? b.offY : mTop + b.offY,
                        // the isolated page clone renders after the overlay:
                        // front boxes need a level above it, behind ones below
                        zIndex: b.behind ? -1 : 1,
                      }}
                      dangerouslySetInnerHTML={{ __html: b.html }}
                    />
                  ))}
                {relXPictures
                  .filter((b) => b.page === i)
                  .map((b, k) => (
                    <div
                      key={`rxp${k}`}
                      className="pv-cell-page-box"
                      aria-hidden="true"
                      style={{
                        left: b.fromPaperEdge ? b.offX : mL + b.offX,
                        // paragraph-relative Y rides the body window's vAlign shift;
                        // Word keeps the picture on the paper (hoistPaperClamp)
                        top: Math.max(0, mTop + (slice.regions ? 0 : vOffset) + b.topY),
                        zIndex: b.behind ? -1 : 1,
                      }}
                      dangerouslySetInnerHTML={{ __html: b.html }}
                    />
                  ))}
                {(parts.footerImages ?? [])
                  .filter((img) => img.floating && !hfImageHangsOnPara(img))
                  .map((img, k) => {
                    // anchored footer picture (seal beside the address block):
                    // paragraph-relative offsets measure from the footer strip top
                    const pos = hfFloatPagePos(img, {
                      pageW,
                      pageH,
                      marginLeft: mL,
                      marginRight: mR,
                      marginTop: mTop,
                      marginBottom: mBottom,
                      headerDist: pageBox.headerDist,
                      sectMarginTop: twipsToPx(s.marginTop),
                      sectMarginBottom: twipsToPx(s.marginBottom),
                      paraOriginY: pageH - pageBox.footerDist - footerReservedPx,
                    })
                    return <FloatHfImg key={`fwm${k}`} img={img} pos={pos} />
                  })}
                {/* image-only parts (logo headers) have a null text value but must still render */}
                {(parts.header || parts.headerImages?.some((img) => !img.floating)) && (
                  <HeaderFooterArea
                    kind="header"
                    value={parts.header ?? { text: '' }}
                    images={parts.headerImages?.filter(
                      (img) => !img.floating || hfImageHangsOnPara(img),
                    )}
                    readOnly
                    onCommit={() => {}}
                    pageNo={pageNoText}
                    pageTotal={slices.length}
                    sectionPages={sectionPages[i]}
                    style={
                      parts.headerColumnPx !== undefined
                        ? { width: parts.headerColumnPx }
                        : undefined
                    }
                    boxGeom={{ ...hfStripGeom(s, legacyBands), columnW: parts.headerColumnPx }}
                  />
                )}
                {slice.repeatHeader && !slice.regions && (
                  // tblHeader repeated headers: a broken table's page first renders a clone of the source table's header rows
                  // (the engine already reserved repeatHeader.height on this page)
                  <div
                    className="pv-clip"
                    style={{ height: slice.repeatHeader.height + seamLift, marginTop: -seamLift }}
                  >
                    <div
                      className="pv-offset"
                      style={{
                        marginTop: -(slice.repeatHeader.top - seamLift),
                        width: wrapWOf(slice.section),
                      }}
                    >
                      <div
                        className="doc-page pv-content"
                        dangerouslySetInnerHTML={{
                          __html: cloneKids
                            ? prunedCloneHtml(
                                cloneKids,
                                slice.repeatHeader.top,
                                slice.repeatHeader.top + slice.repeatHeader.height,
                              )
                            : html,
                        }}
                      />
                    </div>
                  </div>
                )}
                {slice.regions ? (
                  // column flow: regions stack vertically; within a region, columns are narrow-clipped side by side (column-leading repeated headers follow their column)
                  slice.regions.map((region, ri) => {
                    const rSec = secs[Math.min(region.section, secs.length - 1)]
                    const rg = rSec
                      ? sectionColGeom(rSec)
                      : (colFlow ?? { cols: 1, colWidthPx: canvasContentW, gapPx: 0 })
                    const extent =
                      ri + 1 < slice.regions!.length
                        ? slice.regions![ri + 1].top - region.top
                        : undefined
                    const multi = rg.cols > 1
                    const rtl = multi && rSec != null && sectionBidi(rSec)
                    const geo = rg as Partial<{ widths: number[]; gaps: number[] }> & typeof rg
                    // per-column width/gap (w:equalWidth="0" lists differ per column);
                    // gaps ride the columns as margins so unequal spaces work too
                    const widthOf = (ci: number) =>
                      multi ? (geo.widths?.[ci] ?? rg.colWidthPx) : undefined
                    const gapAfter = (ci: number) =>
                      multi && ci < region.columns.length - 1 ? (geo.gaps?.[ci] ?? rg.gapPx) : 0
                    return (
                      <div
                        key={ri}
                        className="pv-region"
                        style={{
                          ...(extent !== undefined ? { height: extent } : {}),
                          // RTL section (w:bidi): columns fill right-to-left
                          ...(rtl ? { flexDirection: 'row-reverse' as const } : {}),
                        }}
                      >
                        {region.columns.map((col, ci) => {
                          // the document's very last column window opens to the region's
                          // full capacity: slice bounds can drift a few lines short of the
                          // clone's real height (same allowance as the single-flow branch),
                          // silently cutting the document tail mid-line from export/print
                          const tailWindow =
                            i === slices.length - 1 &&
                            ri === slice.regions!.length - 1 &&
                            ci === region.columns.length - 1 &&
                            vOffset <= 0.5
                          return (
                            <div
                              key={ci}
                              className="pv-col"
                              style={{
                                width: widthOf(ci),
                                ...(rtl
                                  ? { marginLeft: gapAfter(ci) }
                                  : { marginRight: gapAfter(ci) }),
                              }}
                            >
                              {col.repeatHeader && (
                                <div
                                  className="pv-clip"
                                  style={{ height: col.repeatHeader.height }}
                                >
                                  <div
                                    className="pv-offset"
                                    style={{
                                      marginTop: -col.repeatHeader.top,
                                      width: wrapWOf(region.section),
                                    }}
                                  >
                                    <div
                                      className="doc-page pv-content"
                                      dangerouslySetInnerHTML={{
                                        __html: cloneKids
                                          ? prunedCloneHtml(
                                              cloneKids,
                                              col.repeatHeader.top,
                                              col.repeatHeader.top + col.repeatHeader.height,
                                            )
                                          : html,
                                      }}
                                    />
                                  </div>
                                </div>
                              )}
                              <div
                                className="pv-clip"
                                style={{
                                  height: bodyWindowHeight(col, region.height, {
                                    full: tailWindow,
                                    hasNotes: notes.length > 0,
                                    seamExtend: 0,
                                  }),
                                }}
                              >
                                <div
                                  className="pv-offset"
                                  style={{ marginTop: -col.start, width: wrapWOf(region.section) }}
                                >
                                  <div
                                    className="doc-page pv-content"
                                    data-pv-body=""
                                    data-pv-win={col.start}
                                    dangerouslySetInnerHTML={{
                                      __html: cloneKids
                                        ? prunedCloneHtml(
                                            cloneKids,
                                            col.start,
                                            tailWindow ? col.start + region.height : col.end,
                                          )
                                        : html,
                                    }}
                                  />
                                </div>
                              </div>
                            </div>
                          )
                        })}
                      </div>
                    )
                  })
                ) : (
                  <div
                    className="pv-clip"
                    style={{
                      // last page opens to full capacity: slice bounds can drift a few
                      // lines short of the clone's real height (page-crossing tables),
                      // silently dropping the document tail from export/print;
                      // past the real content bottom the window is empty anyway
                      height:
                        openTop +
                        bodyLift +
                        bodyWindowHeight(slice, contentH, {
                          full: (i === slices.length - 1 && vOffset <= 0.5) || !!sectionVertical(s),
                          hasNotes: notes.length > 0,
                          seamExtend: seam.extend,
                        }),
                      ...(vOffset > 0.5 || openTop > 0 || bodyLift
                        ? { marginTop: (vOffset > 0.5 ? vOffset : 0) - openTop - bodyLift }
                        : {}),
                      ...(openTop > 0 ? { paddingTop: openTop } : {}),
                    }}
                  >
                    {/* the offset lives on a separate wrapper: print rules zero out .doc-page's margin;
                      width is fixed to the section's wrap width so the clone never reflows against the paper */}
                    <div
                      className="pv-offset"
                      style={{
                        marginTop: -(slice.start - bodyLift),
                        width: wrapWOf(slice.section),
                      }}
                    >
                      <div
                        className="doc-page pv-content"
                        data-pv-body=""
                        data-pv-win={slice.start}
                        data-pv-cut-inset={openTop + bodyLift || undefined}
                        dangerouslySetInnerHTML={{
                          __html: cloneKids
                            ? prunedCloneHtml(
                                cloneKids,
                                slice.start,
                                // last page opens its clip to full capacity; the window must cover it
                                i === slices.length - 1 ? slice.start + contentH : slice.end,
                              )
                            : html,
                        }}
                      />
                    </div>
                  </div>
                )}
                {notes.length > 0 && (
                  <div
                    className="pv-footnotes"
                    style={{
                      left: mL,
                      width: pageW - mL - mR,
                      height: notesH,
                      ...(noteArea.top === null
                        ? { bottom: twipsToPx(s.marginBottom) }
                        : { top: noteArea.top }),
                    }}
                  >
                    {notes.map((n) => (
                      // entries get reserved heights (DOM-measured at these exact styles);
                      // min-height lets a residual long entry spill into the bottom margin
                      // instead of overprinting the next entry
                      <div
                        key={n.id}
                        className={['pv-footnote', ...noteRowBox(n).classes].join(' ')}
                        style={{ minHeight: n.height, ...noteRowBox(n).style }}
                      >
                        {!n.noRefMark && <sup>{noteMarkText('footnote', n.no)}</sup>}
                        {n.richParas
                          ? n.richParas.map((para, pi) => (
                              <span key={pi}>
                                {pi > 0 && <br />}
                                {para.map((run, ri) => (
                                  <span
                                    key={ri}
                                    className={noteRunClass(run)}
                                    style={{
                                      fontWeight: run.bold ? 600 : undefined,
                                      fontStyle: run.italic ? 'italic' : undefined,
                                      textDecoration:
                                        [run.underline && 'underline', run.strike && 'line-through']
                                          .filter(Boolean)
                                          .join(' ') || undefined,
                                      color: run.color ? textColorValue(run.color) : undefined,
                                      fontSize: run.sizeHalfPoints
                                        ? `${run.sizeHalfPoints / 2}pt`
                                        : undefined,
                                      fontFamily: run.fontAscii
                                        ? cssFontFamily(run.fontAscii)
                                        : undefined,
                                      WebkitTextStroke: run.textOutline
                                        ? textOutlineCssValue(run.textOutline)
                                        : undefined,
                                      textTransform: run.caps === 'all' ? 'uppercase' : undefined,
                                      fontVariantCaps:
                                        run.caps === 'small' ? 'small-caps' : undefined,
                                    }}
                                  >
                                    {run.text}
                                  </span>
                                ))}
                              </span>
                            ))
                          : n.text}
                      </div>
                    ))}
                  </div>
                )}
                {(() => {
                  // endnotes: immediately after the body's end, placed on pages per the slices, may continue across pages
                  const rows = endnoteRows.filter(
                    (r) => r.top >= slice.start - 0.5 && r.top < slice.end - 0.5,
                  )
                  if (rows.length === 0) return null
                  return (
                    <div
                      className={`pv-endnotes${rows[0].withSeparator ? ' with-separator' : ''}`}
                      style={{
                        left: mL,
                        width: pageW - mL - mR,
                        top:
                          mTop +
                          (slice.regions ? 0 : vOffset) +
                          (slice.repeatHeader?.height ?? 0) +
                          (rows[0].top - slice.start) +
                          noteArea.endnoteShift,
                      }}
                    >
                      {rows.map(({ item: n, height, withSeparator }) => (
                        <div
                          key={n.id}
                          className={['pv-footnote', ...noteRowBox(n).classes].join(' ')}
                          style={{ minHeight: height, ...noteRowBox(n).style }}
                        >
                          {withSeparator && <div className="pv-endnote-separator" />}
                          {!n.noRefMark && <sup>{noteMarkText('endnote', n.no)}</sup>}
                          {n.richParas
                            ? n.richParas.map((para, pi) => (
                                <span key={pi}>
                                  {pi > 0 && <br />}
                                  {para.map((run, ri) => (
                                    <span
                                      key={ri}
                                      className={noteRunClass(run)}
                                      style={{
                                        fontWeight: run.bold ? 600 : undefined,
                                        fontStyle: run.italic ? 'italic' : undefined,
                                        textDecoration:
                                          [
                                            run.underline && 'underline',
                                            run.strike && 'line-through',
                                          ]
                                            .filter(Boolean)
                                            .join(' ') || undefined,
                                        color: run.color ? textColorValue(run.color) : undefined,
                                        fontSize: run.sizeHalfPoints
                                          ? `${run.sizeHalfPoints / 2}pt`
                                          : undefined,
                                        fontFamily: run.fontAscii
                                          ? cssFontFamily(run.fontAscii)
                                          : undefined,
                                        WebkitTextStroke: run.textOutline
                                          ? textOutlineCssValue(run.textOutline)
                                          : undefined,
                                        textTransform: run.caps === 'all' ? 'uppercase' : undefined,
                                        fontVariantCaps:
                                          run.caps === 'small' ? 'small-caps' : undefined,
                                      }}
                                    >
                                      {run.text}
                                    </span>
                                  ))}
                                </span>
                              ))
                            : n.text}
                        </div>
                      ))}
                    </div>
                  )
                })()}
                {(parts.footer || parts.footerImages?.some((img) => !img.floating)) && (
                  <HeaderFooterArea
                    kind="footer"
                    value={parts.footer ?? { text: '' }}
                    images={parts.footerImages?.filter(
                      (img) => !img.floating || hfImageHangsOnPara(img),
                    )}
                    readOnly
                    onCommit={() => {}}
                    pageNo={pageNoText}
                    pageTotal={slices.length}
                    sectionPages={sectionPages[i]}
                    style={
                      parts.footerColumnPx !== undefined
                        ? { width: parts.footerColumnPx }
                        : undefined
                    }
                    boxGeom={{ ...hfStripGeom(s, legacyBands), columnW: parts.footerColumnPx }}
                  />
                )}
                <div className="pv-pageno">{i + 1}</div>
              </div>
              {markupOn &&
                (() => {
                  const contentRight = pageW - mR
                  const bubbleLeft = contentRight + BUBBLE_ENTRY
                  const bubbleW = pageW + MARKUP_EXTRA_W - BUBBLE_RIGHT_PAD - bubbleLeft
                  const headerH = slice.repeatHeader?.height ?? 0
                  // the last page opens its clip to full capacity (slice bounds can
                  // land short); its tail anchors must still balloon
                  const sliceEnd =
                    i === slices.length - 1 && vOffset <= 0.5
                      ? Math.max(slice.end, slice.start + contentH - headerH)
                      : slice.end
                  const inPageTopOf = (sp: { top: number }): number | null => {
                    if (!slice.regions) {
                      if (sp.top < slice.start - 0.5 || sp.top >= sliceEnd - 0.5) return null
                      return mTop + vOffset + headerH + (sp.top - slice.start)
                    }
                    const base = slice.regions[0]?.top ?? slice.start
                    for (const region of slice.regions) {
                      for (const col of region.columns) {
                        // the document's last column window opens to the region's full
                        // capacity (see the pv-clip tail allowance): match its anchors too
                        const colEnd =
                          i === slices.length - 1 &&
                          region === slice.regions.at(-1) &&
                          col === region.columns.at(-1) &&
                          vOffset <= 0.5
                            ? Math.max(
                                col.end,
                                col.start + region.height - (col.repeatHeader?.height ?? 0),
                              )
                            : col.end
                        if (sp.top >= col.start - 0.5 && sp.top < colEnd - 0.5)
                          return (
                            mTop +
                            (region.top - base) +
                            (col.repeatHeader?.height ?? 0) +
                            (sp.top - col.start)
                          )
                      }
                    }
                    return null
                  }
                  type Item = Omit<BalloonItem, 'seq'> & {
                    kind: 'comment' | 'del' | 'fmt'
                    label: string
                    text: string
                    /** revision balloons: author line with the relative time (Word's header) */
                    head?: { author: string; when: string }
                    endY: number
                    /** merge key: comments stay in document order even where anchors invert (next column) */
                    orderTop: number
                  }
                  const items: Item[] = []
                  let orderFloor = -Infinity
                  for (const sp of commentSpots) {
                    const anchorTop = inPageTopOf(sp)
                    if (anchorTop === null) continue
                    const root = commentById.get(sp.id)
                    const replies = (comments ?? []).filter((r) => r.parentId === sp.id)
                    const text = [root?.text ?? '', ...replies.map((r) => `${r.author}: ${r.text}`)]
                      .filter(Boolean)
                      .join('\n')
                    // Word labels by initials + running number: "Commented [KICC1]"
                    const label = `${t('appPvCommented')} [${root?.initials ?? ''}${sp.no}]: `
                    orderFloor = Math.max(orderFloor, anchorTop)
                    items.push({
                      key: `c${sp.id}`,
                      kind: 'comment',
                      label,
                      text,
                      anchorTop,
                      orderTop: orderFloor,
                      endX: sp.endX,
                      endY: sp.endY,
                      // the label prefix wraps with the text, so it counts toward the height
                      height: estimateBubbleHeight(label + text, bubbleW - 16),
                      sticky: true,
                    })
                  }
                  const revItems: Item[] = []
                  for (const sp of revSpots) {
                    const anchorTop = inPageTopOf(sp)
                    if (anchorTop === null) continue
                    const label = `${t(sp.kind === 'del' ? 'editorRevDeleted' : 'editorRevFormatted')}: `
                    const text =
                      sp.text.length > REV_TEXT_MAX ? `${sp.text.slice(0, REV_TEXT_MAX)}…` : sp.text
                    revItems.push({
                      key: sp.key,
                      kind: sp.kind,
                      label,
                      text,
                      head: {
                        author: sp.author || t('editorUnknownAuthor'),
                        when: revWhen(sp.date),
                      },
                      anchorTop,
                      orderTop: anchorTop,
                      endX: sp.endX,
                      endY: sp.endY,
                      height:
                        REV_LINE_H + estimateBubbleHeight(label + text, bubbleW - 12, REV_METRICS),
                      compactHeight: 2 * REV_LINE_H + REV_PAD_H,
                      sticky: false,
                    })
                  }
                  const placed = stackBalloons(
                    mergeBalloonLists(items, revItems),
                    mTop,
                    mTop + contentH,
                    (it) => (it.kind === 'comment' ? BUBBLE_STACK_GAP : REV_STACK_GAP),
                  )
                  return (
                    <div
                      className="pv-markup"
                      style={{
                        width: pageW + MARKUP_EXTRA_W,
                        height: pageH,
                        ...markupTransform,
                      }}
                    >
                      <div
                        className="pv-markup-band"
                        style={{
                          left: contentRight + MARKUP_BAND_GUTTER,
                          width: pageW + MARKUP_EXTRA_W - contentRight - MARKUP_BAND_GUTTER * 2,
                        }}
                      />
                      {placed.length > 0 && (
                        <svg
                          className="pv-comment-leaders"
                          width={pageW + MARKUP_EXTRA_W}
                          height={pageH}
                        >
                          {placed.map((p) => {
                            // leader runs from the range end; a range that ends on
                            // another page falls back to the anchor's first line
                            const endsHere =
                              !slice.regions &&
                              p.endY >= slice.start - 0.5 &&
                              p.endY < sliceEnd + 0.5
                            const ex = endsHere ? mL + p.endX : contentRight
                            const ey = endsHere
                              ? mTop + vOffset + headerH + (p.endY - slice.start)
                              : p.anchorTop + BUBBLE_LINE_H - 4
                            return (
                              <path
                                key={p.key}
                                className={p.kind === 'comment' ? undefined : 'pv-leader-rev'}
                                d={`M ${ex} ${ey} L ${contentRight + BUBBLE_ENTRY / 2} ${ey} L ${bubbleLeft} ${p.top + 10}`}
                              />
                            )
                          })}
                        </svg>
                      )}
                      {placed.map((p) => (
                        <div
                          key={p.key}
                          className={
                            p.kind === 'comment'
                              ? 'pv-comment-bubble'
                              : `pv-comment-bubble pv-rev-bubble${p.compact ? ' pv-rev-bubble-compact' : ''}`
                          }
                          style={{ left: bubbleLeft, top: p.top, width: bubbleW }}
                        >
                          {p.head && (
                            <div className="pv-rev-head">
                              <span className="pv-comment-label">{p.head.author}</span>
                              <span className="pv-rev-when">{p.head.when}</span>
                            </div>
                          )}
                          <div className="pv-rev-body">
                            <span className="pv-comment-label">{p.label}</span>
                            {p.text}
                          </div>
                        </div>
                      ))}
                    </div>
                  )
                })()}
            </div>
          )
        })}
      </div>
    </div>
  )
}
