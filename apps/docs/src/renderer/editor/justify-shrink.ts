import { Extension } from '@tiptap/core'
import { Plugin, PluginKey, type EditorState } from '@tiptap/pm/state'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { rangeSlot } from '../dom-range'
import {
  DeferredMeasure,
  SETTLED_MEASURE_DELAY_MS,
  SettledParagraphCache,
  ViewMemories,
  domAtWithin,
  noteFloatTransaction,
} from './settled-measure'
import { applyDecorations, planDecorations } from './shrink-decorations'
import {
  PHASED_CONTENT_LANDED_EVENT,
  PHASED_CONTENT_SETTLED_EVENT,
  isPhasedContentPending,
  isPhasedMeasureHeld,
  phasedStream,
} from '../phased-content'
import {
  DOC_CSS_COMMITTED_EVENT,
  WRAP_WIDTHS_COMMITTED_EVENT,
  wrapWidthBlocksOf,
} from './cjk-punct-shrink'

/**
 * Word 2013+ (settings compatibilityMode >= 15) justified line breaking pulls
 * an extra word onto a line by shrinking the line's spaces. CSS justification
 * only stretches, so Chromium wraps earlier than Word and long justified
 * documents drift pages apart. This extension re-creates Word's pull rule as
 * display-only inline decorations: the affected line's space characters get a
 * negative word-spacing sized so Chromium's greedy breaker takes the same
 * word, and text-align:justify re-distributes whatever slack remains.
 *
 * Pull rule (Word for Mac probes, 2026-08-27): with the candidate word pulled
 * the line overflows its column by delta and holds S space chars; Word pulls iff
 *   1. delta <= 25% of the line's total space width (spaces shrink to >= 75%), and
 *   2. delta/S <= 1/2 * (w + gap - delta)/(S - gap chars) — shrink per space
 *      may cost at most half the per-space stretch that pulling avoids.
 * Verified across 5/10/15/20 spaces, 14/28pt, candidate widths 6-71pt;
 * compatibilityMode 14 documents never shrink.
 */

export interface ShrinkGap {
  /** natural (unshrunk) width, layout px */
  width: number
  /** number of space characters */
  chars: number
  from: number
  to: number
}

export interface ShrinkLine {
  wordWidths: number[]
  /** gaps between words on this line (zero-char entries join mark-split words) */
  gaps: ShrinkGap[]
  /** the wrap-point gap after the last word; null = hard break / paragraph end */
  boundary: ShrinkGap | null
  /** rendered (justify-stretched) width the line fills, layout px */
  avail: number
  /** natural width of the next line's first word; null = no pull candidate */
  nextWordWidth: number | null
  /** natural width of that word's head up to its first break opportunity (a
   *  hyphen fragment); null = the word breaks nowhere */
  nextFragmentWidth?: number | null
  /** the line ends in a line break (w:br / w:cr), not at the paragraph end */
  hardBreak?: boolean
  /** the line contains a non-leading tab stop, which re-anchors the segment after it */
  hasMidTab?: boolean
}

export interface ShrinkDecision {
  gaps: ShrinkGap[]
  /** negative word-spacing per space char, px (negative = expand) */
  perChar: number
}

export interface ShrinkOptions {
  /** compat15 pull rule (default on) */
  shrink?: boolean
  /** Word's default "expand shift return": a justified line ending in a line
   *  break is stretched to the column like any other line (off under
   *  settings.xml doNotExpandShiftReturn) */
  expandBreaks?: boolean
}

const SPACE_SHRINK_MAX = 0.25
const SHRINK_VS_STRETCH = 0.5
/** total overshoot (px) so Chromium's breaker definitely pulls the word */
const SHRINK_EPS = 0.5
/** imbalance floor (px): Blink breaks lines in 1/64px LayoutUnits, so any
 *  overflow of one unit or more is a real wrap (a Cyrillic Times line that
 *  Word fits by twip rounding overflows Chromium by ~1/64px) */
const NOISE = 1 / 128
/** Blink's LayoutUnit: a cap missed by less than one is a measurement artefact */
const LAYOUT_UNIT = 1 / 64
/** a stretched break-ended line stops this short of the column so that
 *  sub-LayoutUnit measurement noise can never re-wrap its last word */
const EXPAND_SHORTFALL = 0.25

export function decideLineShrinks(
  lines: ShrinkLine[],
  opts: ShrinkOptions = {},
): Array<ShrinkDecision | null> {
  const shrink = opts.shrink !== false
  const expandBreaks = opts.expandBreaks === true
  return lines.map((line) => {
    if (line.hasMidTab) return null
    const spaceW = line.gaps.reduce((s, g) => s + g.width, 0)
    const spaceChars = line.gaps.reduce((s, g) => s + g.chars, 0)
    const natural = line.wordWidths.reduce((s, w) => s + w, 0) + spaceW
    const needed = natural - line.avail
    if (needed > NOISE) {
      // the line already holds a word pulled by a previous round: keep the
      // compression that fits it (recomputed fresh from natural widths)
      if (!shrink || spaceChars === 0) return null
      return { gaps: line.gaps, perChar: (needed + SHRINK_EPS) / spaceChars }
    }
    if (line.hardBreak) {
      // CSS leaves a line ending in <br> ragged; Word stretches it
      const slack = -needed - EXPAND_SHORTFALL
      if (!expandBreaks || spaceChars === 0 || slack <= NOISE) return null
      return { gaps: line.gaps, perChar: -slack / spaceChars }
    }
    if (!shrink) return null
    // a zero-char boundary is a hyphen break: the line's own spaces carry the pull
    const b = line.boundary
    if (!b || line.nextWordWidth == null) return null
    const S = spaceChars + b.chars
    const sPrev = spaceChars
    if (sPrev < 1) return null
    // the whole word first (Word takes the longest candidate that fits), then
    // the fragment before its first break opportunity
    const candidates = [line.nextWordWidth]
    if (line.nextFragmentWidth != null && line.nextFragmentWidth < line.nextWordWidth)
      candidates.push(line.nextFragmentWidth)
    for (const w of candidates) {
      const delta = natural + b.width + w - line.avail
      if (delta <= NOISE) return null
      if (delta > SPACE_SHRINK_MAX * (spaceW + b.width) + LAYOUT_UNIT) continue
      if (delta / S > (SHRINK_VS_STRETCH * (w + b.width - delta)) / sPrev) continue
      return { gaps: [...line.gaps, b], perChar: (delta + SHRINK_EPS) / S }
    }
    return null
  })
}

const BREAK_HYPHENS = new Set(['-', '\u2010', '\u2013'])

/** length of the word's head through its first hyphen Chromium breaks after
 *  (anything but whitespace or another hyphen following; digits on either
 *  side break too, "53:4-" | "12"), or 0 */
export function breakOpportunity(text: string): number {
  for (let i = 1; i < text.length - 1; i++) {
    if (!BREAK_HYPHENS.has(text[i])) continue
    const next = text[i + 1]
    if (/\s/.test(next) || BREAK_HYPHENS.has(next)) continue
    return i + 1
  }
  return 0
}

// ── DOM measurement / decoration plumbing ──────────────────────────────────

export interface JustifyShrinkStorage {
  /** settings.xml compatibilityMode >= 15 (legacy modes never shrink) */
  enabled: boolean
  /** stretch justified lines that end in a line break (see ShrinkOptions) */
  expandBreakLines: boolean
}

declare module '@tiptap/core' {
  interface Storage {
    justifyShrink: JustifyShrinkStorage
  }
}

export const justifyShrinkPluginKey = new PluginKey<DecorationSet>('justifyShrink')
/** meta on a convergence-round dispatch: the paginator keeps its pending pass
 *  debounced instead of spending a follow-up per round */
export const JUSTIFY_CONVERGE_META = 'justifyConverge'

/** scripts that break lines without spaces or reorder visually (bidi) —
 *  the word-token model does not hold, leave those paragraphs untouched */
const SKIP_SCRIPT_RE = new RegExp(
  '[\\u0590-\\u08FF\\u200F\\uFB1D-\\uFDFF\\uFE70-\\uFEFF' + // RTL scripts
    '\\u1100-\\u11FF\\u2E80-\\u303F\\u3040-\\u30FF\\u3130-\\u318F' + // jamo, CJK punct, kana
    '\\u31F0-\\u4DBF\\u4E00-\\u9FFF\\uA960-\\uA97F\\uAC00-\\uD7FF' + // CJK, hangul
    '\\uF900-\\uFAFF\\uFE30-\\uFE4F\\uFF00-\\uFFEF]', // compat ideographs, fullwidth forms
)

/** Justification usually comes from the paragraph style (Normal w:jc=both) and
 *  then is not a node attr: an inherited (null) alignment stays a candidate and
 *  the rendered text-align decides in measureParagraph. */
export function isShrinkCandidate(node: {
  attrs?: Record<string, unknown>
  textContent: string
}): boolean {
  const align = node.attrs?.align
  if (align != null && align !== 'justify') return false
  const text = node.textContent
  if (!text.includes(' ') || SKIP_SCRIPT_RE.test(text)) return false
  // Non-leading tabs are gated per-line in measureParagraph so a trailing tab
  // or a tab on another line does not disable shrinking on tab-free lines.
  return true
}

const MEASURE_RETRY_MAX = 10
const MEASURE_SIGS_MAX = 12

export interface MeasuredShrink {
  from: number
  to: number
  perChar: number
}

export type Token =
  | { kind: 'word'; from: number; to: number; atom: boolean; text?: string }
  | { kind: 'space'; from: number; to: number; chars: number }
  | { kind: 'tab'; from: number; to: number }
  | { kind: 'break'; expand: boolean }

/** the words, spaces and tabs of a text run that starts at `base` */
export function textTokens(text: string, base: number): Token[] {
  return Array.from(text.matchAll(/( +)|(\t)|[^ \t]+/g), (m): Token => {
    const from = base + m.index
    const to = from + m[0].length
    if (m[1]) return { kind: 'space', from, to, chars: m[1].length }
    if (m[2]) return { kind: 'tab', from, to }
    return { kind: 'word', from, to, atom: false, text: m[0] }
  })
}

interface WordBox {
  width: number
  top: number
  bottom: number
  left: number
  right: number
  /** width of the head before the first break opportunity (hyphen fragment) */
  frag?: number
}

/** a word Chromium broke at a hyphen: head on one line, tail on the next */
interface SplitWord {
  head: WordBox
  tail: WordBox
}

const HYPHEN_GAP: ShrinkGap = { width: 0, chars: 0, from: 0, to: 0 }

interface LineAcc {
  words: WordBox[]
  gaps: ShrinkGap[]
  boundary: ShrinkGap | null
  hardBreak: boolean
  hasMidTab: boolean
  left: number
  right: number
}

let spaceCtx: CanvasRenderingContext2D | null | undefined
const wordRange = rangeSlot()

function spaceAdvancePx(cs: CSSStyleDeclaration): number {
  if (spaceCtx === undefined) spaceCtx = document.createElement('canvas').getContext('2d')
  if (!spaceCtx) return 4
  spaceCtx.font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`
  return spaceCtx.measureText(' ').width + (parseFloat(cs.letterSpacing) || 0)
}

/** same rendered line = the boxes share more than half the shorter box's height.
 *  Glyph boxes (ascent+descent) are taller than tight line-heights (w:line < 240
 *  auto, or a 1.0 face factor under Blink's Mac ascent bump), so consecutive
 *  lines overlap by a few px and a hairline test would chain the whole
 *  paragraph into one line */
export function sameLine(
  a: { top: number; bottom: number },
  b: { top: number; bottom: number },
): boolean {
  const overlap = Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top)
  return overlap > Math.min(a.bottom - a.top, b.bottom - b.top) / 2
}

interface ViewMemory {
  results: SettledParagraphCache<MeasuredShrink[]>
  domWidth: number
}
const memories = new ViewMemories<ViewMemory>(() => ({
  results: new SettledParagraphCache<MeasuredShrink[]>(
    (r, d) => r.map((s) => ({ ...s, from: s.from + d, to: s.to + d })),
    (r) => r.length === 0,
  ),
  domWidth: -1,
}))

/** ---- diagnostic (GOAL 22): per-call cost + scope of the width listeners ---- */
function wwDiag(key: string, blocks: number, t0: number): void {
  if (typeof window === 'undefined') return
  const d = ((window as unknown as { __wrapDiag3?: Array<Record<string, unknown>> }).__wrapDiag3 ??=
    [])
  d.push({ key, blocks, ms: Math.round(performance.now() - t0) })
}

class JustifyShrinkView {
  private lastSig = ''
  private seenSigs = new Set<string>()
  private afterEdit = new DeferredMeasure(() => this.measure(undefined, 'afterEdit'))
  /** the settled event's cold delta measure, deferred out of the synchronous
   *  dispatch so it does not stack on the task that ends the load; a
   *  pagination pass flushes it before it slices (flushDeferredMeasures) */
  private afterSettled = new DeferredMeasure(() => {
    // ---- diagnostic (GOAL 22): the deferred measure's own cost ----
    const t0 = performance.now()
    try {
      this.measure([], 'settled')
    } finally {
      const d = ((
        window as unknown as { __wrapDiag2?: Record<string, { calls: number; ms: number }> }
      ).__wrapDiag2 ??= {})
      const e = (d['js:settled-deferred'] ??= { calls: 0, ms: 0 })
      e.calls++
      e.ms += performance.now() - t0
    }
  })
  /** the passes since an edit, until a layout input changes: only what the edit touched is measured */
  private afterTyping = false
  /** true while measureRun dispatches its own decorations: the plugin view update
   *  that follows is this loop's next round, not a synchronous re-entry */
  private selfDispatch = false
  /** next convergence round (setTimeout 0): each round is a task of its own
   *  instead of 4-5 nested update measures inside the dispatching task (the
   *  settle pass carried 1.1-1.8 s of nested convergence) */
  private convergeTimer = 0
  private frozen = false
  private retryRaf = 0
  private retries = 0
  private resizeObserver?: ResizeObserver
  private mem: ViewMemory
  private onFontsLoaded = () => {
    this.invalidate()
    this.measure(undefined, 'fonts')
  }
  // style-level w:jc arrives with the doc stylesheet after setContent measured
  private onDocCss = () => {
    // ---- diagnostic (GOAL 22): the full-clear + measure path ----
    const t0 = performance.now()
    try {
      this.invalidate()
      this.measure(undefined, 'doc-css')
    } finally {
      wwDiag('js:doc-css', -1, t0)
    }
  }
  /** a landed pass measured; how many full cache clears (fonts / doc css /
   *  resize) have landed since. Twice and the layout inputs are still moving
   *  under the stream: the rest waits for the settled event */
  private streamMeasured = false
  private streamWasted = 0
  private stream = -1
  private cancelConverge() {
    if (this.convergeTimer) window.clearTimeout(this.convergeTimer)
    this.convergeTimer = 0
  }
  private scheduleConverge() {
    if (this.convergeTimer) return
    this.convergeTimer = window.setTimeout(() => {
      this.convergeTimer = 0
      this.measure(undefined, 'converge')
    }, 0)
  }
  // the paragraphs measured while the tail streamed keep their results
  private onPhasedContent = (event: Event) => {
    // ---- throwaway instrumentation (GOAL 22): per-listener dispatch cost ----
    const t0 = performance.now()
    const wkey = `js:${event.type === PHASED_CONTENT_LANDED_EVENT ? 'landed' : 'settled'}`
    try {
      this.cancelConverge()
      const landed = event.type === PHASED_CONTENT_LANDED_EVENT
      if (this.stream !== phasedStream()) this.streamWasted = 0
      this.stream = phasedStream()
      if (landed && this.streamWasted >= 2) return
      this.streamMeasured = landed
      if (!landed) this.mem.results.restartRounds()
      if (!landed) this.mem.results.forgetLateRewrapped(this.view.state.doc)
      this.afterTyping = false
      this.restartConvergence()
      // The landed events warm the cache only (measure without dispatching):
      // every chunk's new paragraphs are measured once at the tail size they
      // landed at, so after a font load invalidated the cache the stream refills
      // it incrementally instead of the settled pass measuring all ~5200
      // candidates cold in one task (2.3 s + convergence). The settled event
      // still does the authoritative measure + decoration dispatch; what it
      // finds settled and still the same box is skipped.
      if (landed) this.measure(null, 'landed', true)
      else this.afterSettled.schedule(SETTLED_MEASURE_DELAY_MS)
    } finally {
      const d = ((
        window as unknown as { __wrapDiag2?: Record<string, { calls: number; ms: number }> }
      ).__wrapDiag2 ??= {})
      const e = (d[wkey] ??= { calls: 0, ms: 0 })
      e.calls++
      e.ms += performance.now() - t0
    }
  }
  private onWrapWidths = (event: Event) => {
    // ---- diagnostic (GOAL 22): per-listener dispatch cost, per call ----
    const t0 = performance.now()
    let blocks: readonly HTMLElement[] | null = null
    try {
      blocks = wrapWidthBlocksOf(event)
      ;((window as unknown as { __wrapBlocks?: number[] }).__wrapBlocks ??= []).push(
        blocks ? blocks.length : -1,
      )
      if (!blocks) {
        // no blocks named: every block's width may have moved, but the cache's
        // rectKey gate re-measures exactly what the new widths moved (a
        // section width shows up in offsetWidth; letter-spacing re-wraps and
        // shows up in the height). Only a doc-stylesheet change invalidates
        // results that keep their box, so this path keeps the cache instead
        // of clearing it (GOAL 22: the clear + full measure cost the startup
        // final pass 1328ms).
        this.afterTyping = false
        this.restartConvergence()
        this.measure(undefined, 'wrap-widths-full')
        return
      }
      this.mem.results.forgetWithin(blocks)
      this.afterTyping = false
      this.restartConvergence()
      this.measure(blocks, 'wrap-widths')
    } finally {
      const ms = performance.now() - t0
      const d = ((
        window as unknown as { __wrapDiag2?: Record<string, { calls: number; ms: number }> }
      ).__wrapDiag2 ??= {})
      const e = (d['js'] ??= { calls: 0, ms: 0 })
      e.calls++
      e.ms += ms
      wwDiag('js:wrap-widths', blocks ? blocks.length : -1, t0)
    }
  }

  constructor(
    private view: EditorView,
    private storage: JustifyShrinkStorage,
  ) {
    this.mem = memories.claim(view, this)
    this.measure(undefined, 'init')
    document.fonts?.addEventListener('loadingdone', this.onFontsLoaded)
    document.addEventListener(DOC_CSS_COMMITTED_EVENT, this.onDocCss)
    document.addEventListener(WRAP_WIDTHS_COMMITTED_EVENT, this.onWrapWidths)
    document.addEventListener(PHASED_CONTENT_LANDED_EVENT, this.onPhasedContent)
    document.addEventListener(PHASED_CONTENT_SETTLED_EVENT, this.onPhasedContent)
    if (typeof ResizeObserver !== 'undefined') {
      this.resizeObserver = new ResizeObserver(() => {
        const w = this.view.dom.offsetWidth
        if (w === this.mem.domWidth) return
        this.mem.domWidth = w
        this.invalidate()
        this.measure(undefined, 'resize')
      })
      this.resizeObserver.observe(view.dom)
    }
  }

  /** layout input changed (resize, fonts): every paragraph re-measures */
  private invalidate() {
    this.cancelConverge()
    if (this.streamMeasured && isPhasedContentPending()) {
      this.streamMeasured = false
      this.streamWasted++
    }
    this.afterTyping = false
    this.mem.results.clear()
    this.restartConvergence()
  }

  private restartConvergence() {
    this.seenSigs.clear()
    this.frozen = false
    // decorations may have been dropped with the old doc (setContent/reload):
    // an unchanged shrink list must still re-dispatch
    this.lastSig = ''
  }

  update(view: EditorView, prevState: EditorState) {
    if (view.state.doc !== prevState.doc) {
      // untouched paragraphs keep their settled results (keyed on node identity)
      this.cancelConverge()
      this.restartConvergence()
      this.afterTyping = true
      // not on the keystroke: once typing pauses, or when a pagination pass asks
      this.afterEdit.schedule()
      return
    } else if (
      justifyShrinkPluginKey.getState(view.state) === justifyShrinkPluginKey.getState(prevState)
    ) {
      return
    }
    // our own dispatch: measureRun scheduled the next round on a timer so the
    // rounds are separate tasks, not a nested chain inside one update
    if (this.selfDispatch) return
    this.measure(undefined, 'update')
  }

  destroy() {
    this.cancelConverge()
    document.fonts?.removeEventListener('loadingdone', this.onFontsLoaded)
    document.removeEventListener(DOC_CSS_COMMITTED_EVENT, this.onDocCss)
    document.removeEventListener(WRAP_WIDTHS_COMMITTED_EVENT, this.onWrapWidths)
    document.removeEventListener(PHASED_CONTENT_LANDED_EVENT, this.onPhasedContent)
    document.removeEventListener(PHASED_CONTENT_SETTLED_EVENT, this.onPhasedContent)
    this.resizeObserver?.disconnect()
    if (this.retryRaf) cancelAnimationFrame(this.retryRaf)
    this.afterEdit.cancel()
    this.afterSettled.cancel()
    memories.release(this.view, this)
  }

  private scheduleRetry() {
    if (this.retryRaf || this.retries >= MEASURE_RETRY_MAX) return
    this.retries++
    this.retryRaf = requestAnimationFrame(() => {
      this.retryRaf = 0
      this.measure(undefined, 'retry')
    })
  }

  private measure(scoped?: readonly HTMLElement[] | null, trigger = '?', warm = false): void {
    // ---- diagnostic (GOAL 22): per-call attribution of the shrink loop ----
    const t0 = performance.now()
    const r = this.measureRun(scoped, warm, trigger)
    if (typeof window !== 'undefined') {
      const d = ((window as unknown as { __jsDiag?: Array<Record<string, unknown>> }).__jsDiag ??=
        [])
      d.push({ trigger, ts: Math.round(t0), ms: Math.round(performance.now() - t0), ...r })
    }
    // ---------------------------------------------------------------------------
  }

  private measureRun(
    scoped?: readonly HTMLElement[] | null,
    warm = false,
    trigger = '?',
  ): {
    held: boolean
    dispatched: boolean
    sigSame: boolean
  } {
    this.afterEdit.cancel()
    if (this.retryRaf) {
      cancelAnimationFrame(this.retryRaf)
      this.retryRaf = 0
    }
    const { view } = this
    // a streamed tail is still landing: measured when the landed and settled events ask
    if (isPhasedMeasureHeld()) return { held: true, dispatched: false, sigSame: false }
    // PDF export parks the editor subtree (.app.pv-exporting); any layout
    // read here would force the parked document to re-lay out per print chunk
    if (view.dom.closest('.app.pv-exporting')) {
      this.retries = 0
      this.scheduleRetry()
      return { held: false, dispatched: false, sigSame: false }
    }
    const old = justifyShrinkPluginKey.getState(view.state)
    if (!this.storage.enabled && !this.storage.expandBreakLines) {
      if (old && old !== DecorationSet.empty)
        view.dispatch(
          view.state.tr.setMeta(justifyShrinkPluginKey, []).setMeta('addToHistory', false),
        )
      return { held: false, dispatched: false, sigSame: false }
    }
    if (!view.dom.isConnected) {
      this.scheduleRetry()
      return { held: false, dispatched: false, sigSame: false }
    }

    const paras: Array<{ node: ProseMirrorNode; pos: number }> = []
    view.state.doc.descendants((node, pos) => {
      if (!node.isTextblock) return true
      if (isShrinkCandidate(node)) paras.push({ node, pos })
      return false
    })

    const shrinks: MeasuredShrink[] = []
    let measurable = paras.length === 0
    const measurePara = (para: { node: ProseMirrorNode; pos: number }, el: HTMLElement) =>
      this.measureParagraph(para.node, para.pos, el)
    // a wrap-widths event that names its blocks measures only those paragraphs;
    // the rest keep their settled results (measureWithin falls back to null)
    const measuredAll =
      (scoped && this.mem.results.measureWithin(view, paras, measurePara, scoped)) ??
      this.mem.results.measureAll(view, paras, measurePara, this.afterTyping, warm)
    for (const measured of measuredAll) {
      if (!measured) continue
      measurable = true
      if (!warm) shrinks.push(...measured)
    }
    if (!measurable) {
      this.scheduleRetry()
      return { held: false, dispatched: false, sigSame: false }
    }
    this.retries = 0
    // streaming warm-up: fill the cache only; the settled event decides and
    // dispatches the decorations
    if (warm) return { held: false, dispatched: false, sigSame: false }

    const sig = JSON.stringify(shrinks.map((s) => [s.from, s.to, s.perChar]))
    if (sig === this.lastSig) return { held: false, dispatched: false, sigSame: true }
    if (this.frozen) return { held: false, dispatched: false, sigSame: false }
    if (this.seenSigs.has(sig) || this.seenSigs.size >= MEASURE_SIGS_MAX) {
      this.frozen = true
      console.warn('[docs] justify-shrink layout did not converge; keeping current decorations')
      return { held: false, dispatched: false, sigSame: false }
    }
    this.seenSigs.add(sig)
    this.lastSig = sig

    if (shrinks.length === 0 && (!old || old === DecorationSet.empty))
      return { held: false, dispatched: false, sigSame: false }
    const decos = shrinks.map((s) =>
      Decoration.inline(s.from, s.to, {
        class: 'doc-jshrink',
        style: `word-spacing:${-s.perChar}px`,
      }),
    )
    planDecorations(old, decos)
    this.selfDispatch = true
    try {
      const tr = view.state.tr.setMeta(justifyShrinkPluginKey, decos).setMeta('addToHistory', false)
      if (trigger === 'converge') tr.setMeta(JUSTIFY_CONVERGE_META, true)
      view.dispatch(tr)
    } finally {
      this.selfDispatch = false
    }
    // the decorations moved some lines: the next fixed-point round runs on its
    // own task (skipped when the next measure finds the same list)
    this.scheduleConverge()
    return { held: false, dispatched: true, sigSame: false }
  }

  /** null = not measurable right now (hidden / not mounted) → retry */
  private measureParagraph(
    node: ProseMirrorNode,
    pos: number,
    el: HTMLElement,
  ): MeasuredShrink[] | null {
    const { view } = this
    if (el.offsetWidth === 0) return null
    const rect = el.getBoundingClientRect()
    if (rect.width === 0) return null
    const cs = window.getComputedStyle(el)
    if (cs.direction === 'rtl' || cs.textAlign !== 'justify') return []
    const tokens: Token[] = []
    node.forEach((child, offset) => {
      const base = pos + 1 + offset
      if (child.isText && child.text) {
        tokens.push(...textTokens(child.text, base))
      } else if (child.type.name === 'hardBreak') {
        // page and column breaks end the page, not just the line
        const expand = !child.attrs.pageBreak && !child.attrs.colBreak
        tokens.push({ kind: 'break', expand })
      } else {
        tokens.push({ kind: 'word', from: base, to: base + child.nodeSize, atom: true })
      }
    })

    // a space starts where the previous word ended: the DOM is static within a pass
    const domCache = new Map<number, DomPoint>()
    const resolve = domAtWithin(view, node, pos, el)
    const domAt = (p: number) => {
      let d = domCache.get(p)
      if (!d) domCache.set(p, (d = resolve(p)))
      return d
    }
    const atomRect = (from: number) => {
      const dom = view.nodeDOM(from)
      return dom instanceof HTMLElement ? dom.getBoundingClientRect() : null
    }
    return measureLineShrinks(
      el,
      tokens,
      { domAt, atomRect },
      { shrink: this.storage.enabled, expandBreaks: this.storage.expandBreakLines },
    )
  }
}

interface DomPoint {
  node: Node
  offset: number
}

/** where the tokens of a paragraph lie in its rendered element */
export interface TokenDom {
  domAt: (pos: number) => DomPoint
  /** null = the atom is measured like text */
  atomRect: (from: number) => DOMRect | null
}

/** the space changes the rendered lines of a justified paragraph ask for (decideLineShrinks) */
export function measureLineShrinks(
  el: HTMLElement,
  tokens: readonly Token[],
  { domAt, atomRect }: TokenDom,
  opts: ShrinkOptions,
): MeasuredShrink[] {
  const rect = el.getBoundingClientRect()
  const cs = window.getComputedStyle(el)
  // content-box width (layout px): capacity reference for the ragged last
  // line and for break-ended lines, whose rendered extent is their own
  // natural width. Read off the used style, not the integer clientWidth:
  // a borderline pull (natural within 0.1px of the column) flips with a
  // rounded capacity and the loop never settles
  const padX = (parseFloat(cs.paddingLeft) || 0) + (parseFloat(cs.paddingRight) || 0)
  const borderX = (parseFloat(cs.borderLeftWidth) || 0) + (parseFloat(cs.borderRightWidth) || 0)
  const cssW = parseFloat(cs.width)
  const contentW = Number.isFinite(cssW)
    ? cs.boxSizing === 'border-box'
      ? cssW - padX - borderX
      : cssW
    : el.clientWidth - padX
  // rects are screen px (page zoom transform); emitted widths are layout px
  const zoom = rect.width / (contentW + padX + borderX)
  const textIndent = parseFloat(cs.textIndent) || 0

  const styleCache = new Map<Element, number>()
  const spaceGap = (t: Extract<Token, { kind: 'space' }>): ShrinkGap => {
    const dp = domAt(t.from)
    const parent =
      dp.node.nodeType === Node.TEXT_NODE ? dp.node.parentElement : (dp.node as Element)
    let adv = styleCache.get(parent ?? el)
    if (adv === undefined) {
      adv = spaceAdvancePx(window.getComputedStyle(parent ?? el))
      styleCache.set(parent ?? el, adv)
    }
    return { width: adv * t.chars, chars: t.chars, from: t.from, to: t.to }
  }

  const rangeRects = (from: number, to: number): DOMRect[] | null => {
    const a = domAt(from)
    const b = domAt(to)
    const range = wordRange()
    try {
      range.setStart(a.node, a.offset)
      range.setEnd(b.node, b.offset)
    } catch {
      return null
    }
    return Array.from(range.getClientRects()).filter((r) => r.width > 0.01)
  }
  const boxOf = (rects: DOMRect[]): WordBox => {
    const box: WordBox = {
      width: 0,
      top: Infinity,
      bottom: -Infinity,
      left: Infinity,
      right: -Infinity,
    }
    for (const r of rects) {
      box.top = Math.min(box.top, r.top)
      box.bottom = Math.max(box.bottom, r.bottom)
      box.left = Math.min(box.left, r.left)
      box.right = Math.max(box.right, r.right)
    }
    box.width = (box.right - box.left) / zoom
    return box
  }
  // 'wrapped' = the token spans two rendered lines other than at a hyphen:
  // the word model breaks down
  const measureWord = (
    t: Extract<Token, { kind: 'word' }>,
  ): WordBox | SplitWord | null | 'wrapped' => {
    let rects: DOMRect[] | null
    const box = t.atom ? atomRect(t.from) : null
    if (box) {
      rects = [box]
    } else {
      rects = rangeRects(t.from, t.to)
      if (!rects) return 'wrapped'
    }
    if (rects.length === 0) return null // zero-width (hidden run): ignore
    const top = Math.min(...rects.map((r) => r.top))
    const first = rects.filter((r) => r.top - top <= r.height / 2)
    const rest = rects.filter((r) => r.top - top > r.height / 2)
    const headLen = t.text ? breakOpportunity(t.text) : 0
    if (rest.length > 0) {
      if (!headLen) return 'wrapped'
      const tail = boxOf(rest)
      for (const r of rest) if (r.top - tail.top > r.height / 2) return 'wrapped'
      return { head: boxOf(first), tail }
    }
    const word = boxOf(first)
    if (headLen) {
      const head = rangeRects(t.from, t.from + headLen)
      if (head && head.length > 0) {
        const frag = boxOf(head).width
        if (frag > 0 && frag < word.width) word.frag = frag
      }
    }
    return word
  }

  const lines: LineAcc[] = []
  let cur: LineAcc | null = null
  let lastWord: WordBox | null = null
  let pendingSpaces: Array<Extract<Token, { kind: 'space' }>> = []
  let pendingBreak = false
  let pendingExpandBreak = false
  let pendingHyphen = false
  let pendingWord: WordBox | null = null // mark-split word pieces merge until a space

  const mergedGap = (): ShrinkGap | null => {
    if (pendingSpaces.length === 0) return null
    const gs = pendingSpaces.map(spaceGap)
    return {
      width: gs.reduce((s, g) => s + g.width, 0),
      chars: gs.reduce((s, g) => s + g.chars, 0),
      from: gs[0].from,
      to: gs[gs.length - 1].to,
    }
  }

  const flushWord = (): void => {
    if (!pendingWord) return
    const w = pendingWord
    pendingWord = null
    if (cur && lastWord && sameLine(w, lastWord) && !pendingBreak && !pendingHyphen) {
      cur.gaps.push(mergedGap() ?? HYPHEN_GAP)
      cur.words.push(w)
      cur.left = Math.min(cur.left, w.left)
      cur.right = Math.max(cur.right, w.right)
    } else {
      if (cur) {
        cur.boundary = pendingBreak ? null : pendingHyphen ? HYPHEN_GAP : mergedGap()
        cur.hardBreak = pendingExpandBreak
      }
      cur = {
        words: [w],
        gaps: [],
        boundary: null,
        hardBreak: false,
        hasMidTab: false,
        left: w.left,
        right: w.right,
      }
      lines.push(cur)
    }
    lastWord = w
    pendingSpaces = []
    pendingBreak = false
    pendingExpandBreak = false
    pendingHyphen = false
  }

  // pieces of one visual word split by mark boundaries: merge (a line
  // mismatch means the compound wrapped mid-word — bail)
  const joinPiece = (w: WordBox): boolean => {
    if (!pendingWord) {
      pendingWord = w
      return true
    }
    if (!sameLine(w, pendingWord)) return false
    pendingWord = {
      width: pendingWord.width + w.width,
      top: Math.min(pendingWord.top, w.top),
      bottom: Math.max(pendingWord.bottom, w.bottom),
      left: Math.min(pendingWord.left, w.left),
      right: Math.max(pendingWord.right, w.right),
      ...(pendingWord.frag != null
        ? { frag: pendingWord.frag }
        : w.frag != null
          ? { frag: pendingWord.width + w.frag }
          : {}),
    }
    return true
  }

  for (const t of tokens) {
    if (t.kind === 'space') {
      flushWord()
      pendingSpaces.push(t)
    } else if (t.kind === 'tab') {
      flushWord()
      const rects = rangeRects(t.from, t.to)
      if (!rects || rects.length === 0) {
        if (cur && (cur.gaps.length > 0 || pendingSpaces.length > 0)) cur.hasMidTab = true
        pendingSpaces = []
        continue
      }
      const w = boxOf(rects)
      if (cur && lastWord && sameLine(w, lastWord) && !pendingBreak && !pendingHyphen) {
        if (cur.gaps.length > 0 || pendingSpaces.length > 0) cur.hasMidTab = true
        cur.gaps.push(mergedGap() ?? HYPHEN_GAP)
        cur.words.push(w)
        cur.left = Math.min(cur.left, w.left)
        cur.right = Math.max(cur.right, w.right)
      } else {
        // Never pull a tab token from the start of the next line.
        if (cur) {
          cur.boundary = null
          cur.hardBreak = pendingExpandBreak
        }
        cur = {
          words: [w],
          gaps: [],
          boundary: null,
          hardBreak: false,
          hasMidTab: false,
          left: w.left,
          right: w.right,
        }
        lines.push(cur)
      }
      lastWord = w
      pendingSpaces = []
      pendingBreak = false
      pendingExpandBreak = false
      pendingHyphen = false
    } else if (t.kind === 'break') {
      flushWord()
      pendingBreak = true
      pendingExpandBreak = t.expand
      pendingSpaces = []
    } else {
      const w = measureWord(t)
      if (w === 'wrapped') return []
      if (w === null) continue
      if ('tail' in w) {
        // the head ends its line at the hyphen; the tail opens the next one
        if (!joinPiece(w.head)) return []
        flushWord()
        pendingHyphen = true
        pendingWord = w.tail
      } else if (!joinPiece(w)) return []
    }
  }
  flushWord()
  // a paragraph a previous round compressed onto a single line must keep its
  // compression (needed > 0 path), so only a lineless paragraph bails
  if (lines.length === 0) return []
  // a break closing the paragraph's last text line still ends that line
  if (pendingExpandBreak) lines[lines.length - 1].hardBreak = true

  const shrinkLines: ShrinkLine[] = lines.map((l, k) => ({
    wordWidths: l.words.map((w) => w.width),
    gaps: l.gaps,
    boundary: l.boundary,
    // justified lines stretch to their true capacity (float-aware); the
    // ragged last line reports its own compressed extent instead, which
    // would ratchet the keep-compression by EPS every round — use the
    // paragraph content box (minus the first line's text-indent) there
    // a break-ended line is ragged like the last one: its capacity is the
    // content box too (CSS never stretched it, so its extent is its natural width)
    avail:
      k === lines.length - 1 || l.hardBreak
        ? contentW - (k === 0 ? textIndent : 0)
        : (l.right - l.left) / zoom,
    nextWordWidth: l.boundary ? (lines[k + 1]?.words[0]?.width ?? null) : null,
    nextFragmentWidth: l.boundary ? (lines[k + 1]?.words[0]?.frag ?? null) : null,
    ...(l.hardBreak ? { hardBreak: true } : {}),
    ...(l.hasMidTab ? { hasMidTab: true } : {}),
  }))

  const out: MeasuredShrink[] = []
  const decisions = decideLineShrinks(shrinkLines, opts)
  for (const d of decisions) {
    if (!d) continue
    // shrinks round up (the pull must happen), expansions round toward zero
    // (the stretched line must not re-wrap)
    const perChar =
      d.perChar > 0 ? Math.round(d.perChar * 100) / 100 : -Math.floor(-d.perChar * 100) / 100
    if (perChar === 0) continue
    for (const g of d.gaps) {
      if (g.chars === 0) continue
      out.push({ from: g.from, to: g.to, perChar })
    }
  }
  return out
}

export const JustifyShrinkExtension = Extension.create({
  name: 'justifyShrink',
  addStorage(): JustifyShrinkStorage {
    return { enabled: false, expandBreakLines: false }
  },
  addProseMirrorPlugins() {
    const storage = this.storage as JustifyShrinkStorage
    return [
      new Plugin({
        key: justifyShrinkPluginKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, old) {
            noteFloatTransaction(tr)
            const meta = tr.getMeta(justifyShrinkPluginKey) as Decoration[] | undefined
            // the meta array must survive for the App-level 'transaction'
            // listener that re-anchors the pagination pass on it
            if (meta) return applyDecorations(old, tr.doc, meta)
            return old.map(tr.mapping, tr.doc)
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)
          },
        },
        view: (editorView) => new JustifyShrinkView(editorView, storage),
      }),
    ]
  },
})
