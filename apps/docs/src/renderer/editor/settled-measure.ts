import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import { AddMarkStep, RemoveMarkStep, ReplaceStep, type Step } from '@tiptap/pm/transform'
import type { EditorView } from '@tiptap/pm/view'
import { TOC_PAGE_REFRESH_META } from './toc-refresh'

/** CSS floats: the only layout where a paragraph's vertical position changes its line breaks */
// wrap-around floats the paragraphs flow beside (explicit classes: an
// attribute-substring selector scanned the whole editor on every keystroke)
const FLOAT_SELECTOR = [
  ...['square', 'tight', 'through'].flatMap((mode) =>
    ['left', 'right'].flatMap((side) => [
      `.img-wrap-${mode}-${side}`,
      `.doc-inline-img--wrap-${mode}-${side}`,
    ]),
  ),
  '.doc-table-float-left',
  '.doc-table-float-right',
  '.doc-table-float-center',
  '.doc-cell-boxes',
].join(', ')

/**
 * How long a shrink loop waits after an edit before it measures. Measuring on
 * the keystroke itself walked every candidate paragraph of the document twice
 * before the typed character was painted (0.3 s per key on a 380-page
 * document); the decorations in place move with the text meanwhile, and the
 * loop measures once typing pauses or a pagination pass asks.
 */
export const EDIT_MEASURE_DELAY_MS = 250

/**
 * The settled event asks every shrink loop for the one pass the streaming left
 * unsettled — on a large document that is the cold measure of the whole tail,
 * seconds of layout in one dispatch. Deferred out of the synchronous dispatch
 * so it does not stack on the task that ends the load; a pagination pass
 * flushes whatever is still waiting (flushDeferredMeasures) before it slices.
 */
export const SETTLED_MEASURE_DELAY_MS = 50

const waiting = new Set<() => void>()

/** run `measure` once edits pause; a later call for the same `measure` restarts the wait */
export class DeferredMeasure {
  private timer = 0
  private readonly run = () => {
    this.cancel()
    this.measure()
  }

  constructor(private readonly measure: () => void) {}

  /** `delayMs` staggers two deferrals that must not land in one timer batch */
  schedule(delayMs: number = EDIT_MEASURE_DELAY_MS): void {
    if (this.timer) window.clearTimeout(this.timer)
    this.timer = window.setTimeout(this.run, delayMs)
    waiting.add(this.run)
  }

  cancel(): void {
    if (this.timer) window.clearTimeout(this.timer)
    this.timer = 0
    waiting.delete(this.run)
  }
}

/** measure now what is waiting for a pause: a pagination pass must not slice lines the shrink loops are about to move */
export function flushDeferredMeasures(): void {
  for (const run of Array.from(waiting)) run()
}

/** float bands of one editor state, shared by every cache measuring against it */
const floatBandsByState = new WeakMap<object, number[][]>()
/** the float elements of the last scan of one editor; null once a transaction may have added one */
let floatScan: { dom: Element; els: Element[] } | null = null

/** Only a transaction that inserts something other than text can add a float:
 *  plain typing keeps the element list and re-reads the boxes. */
export function noteFloatTransaction(tr: Transaction): void {
  if (!tr.docChanged || noted.has(tr)) return
  noted.add(tr)
  // the TOC page refresh rewrites fieldDisplay.right on docProtected TOC lines
  // only: no textblock changed and no float was added (noteEdit and the float
  // scan both stay put; probe 24s: counting it as structural cleared every
  // tab-stop cache, ~1.5 s)
  if (tr.getMeta(TOC_PAGE_REFRESH_META)) return
  noteEdit(tr)
  if (!floatScan) return
  for (const step of tr.steps) {
    if (step instanceof AddMarkStep || step instanceof RemoveMarkStep) continue
    if (step instanceof ReplaceStep && step.slice.openStart === 0 && step.slice.openEnd === 0) {
      let text = true
      step.slice.content.forEach((n) => {
        if (!n.isText) text = false
      })
      if (text) continue
    }
    floatScan = null
    return
  }
}

/** changes with every transaction that may have re-wrapped a paragraph it did not replace */
export function structureGeneration(): number {
  return structureGen
}

/** the textblocks edited since the last structural change: top-level block
 *  start positions in the current document and the serial of their last edit */
export function editedTextblocks(): ReadonlyArray<{ pos: number; serial: number }> {
  return edits
}

/** every plugin measuring through the cache reports every transaction */
const noted = new WeakSet<Transaction>()
/** counts the transactions that may have changed a paragraph other than the ones they replaced */
let structureGen = 0
/** the textblocks edited since then (start positions), each with the serial of its last edit */
let edits: Array<{ pos: number; serial: number }> = []
let editSerial = 0

function noteEdit(tr: Transaction): void {
  const local = tr.steps.every((step, i) => editsOneTextblock(step, tr.docs[i]))
  if (!local || edits.length >= EDITED_PARAGRAPHS_MAX) {
    structureGen++
    edits = []
    return
  }
  for (const edit of edits) edit.pos = tr.mapping.map(edit.pos, -1)
  tr.steps.forEach((step, i) => {
    const from = (step as ReplaceStep).from
    const pos = tr.mapping.slice(i + 1).map(tr.docs[i].resolve(from).before(), -1)
    const known = edits.find((edit) => edit.pos === pos)
    if (known) known.serial = ++editSerial
    else edits.push({ pos, serial: ++editSerial })
  })
}

/**
 * A step that changes the text or the marks inside one textblock: that
 * paragraph is a new node, and every other paragraph keeps its node, its
 * width and so its lines. Anything else (a split, a deleted column, a table
 * attribute, an inline picture that others wrap around) can re-wrap
 * paragraphs whose nodes it left alone.
 */
function editsOneTextblock(step: Step, doc: ProseMirrorNode): boolean {
  const replace = step instanceof ReplaceStep
  if (!replace && !(step instanceof AddMarkStep || step instanceof RemoveMarkStep)) return false
  const $from = doc.resolve(step.from)
  if (!$from.parent.isTextblock || !$from.sameParent(doc.resolve(step.to))) return false
  if (!replace) return true
  let text = step.slice.openStart === 0 && step.slice.openEnd === 0
  const check = (n: ProseMirrorNode) => {
    if (!n.isText) text = false
  }
  step.slice.content.forEach(check)
  doc.nodesBetween(step.from, step.to, (n, pos) => {
    if (pos >= step.from) check(n)
  })
  return text
}

/** more unsettled paragraphs than this and one pass over all of them is cheaper */
const EDITED_PARAGRAPHS_MAX = 24

function readFloatBands(view: EditorView): number[][] {
  if (!floatScan || floatScan.dom !== view.dom || floatScan.els.some((f) => !f.isConnected))
    floatScan = { dom: view.dom, els: Array.from(view.dom.querySelectorAll(FLOAT_SELECTOR)) }
  // a floating table the paginator flows in place (doc-table-float-flow, a
  // decoration class) is not a float for this pass
  return floatScan.els
    .filter((f) => !f.classList.contains('doc-table-float-flow'))
    .map((f) => {
      const r = f.getBoundingClientRect()
      const cs = getComputedStyle(f)
      return [
        r.top - (parseFloat(cs.marginTop) || 0),
        r.bottom + (parseFloat(cs.marginBottom) || 0),
      ]
    })
}

function floatBandsOf(view: EditorView): number[][] {
  const state = (view as { state?: object }).state
  const cached = state && floatBandsByState.get(state)
  if (cached) return cached
  const bands = readFloatBands(view)
  if (state) floatBandsByState.set(state, bands)
  return bands
}

const AUTOFIT_TABLE = '.doc-table-autofit-contents, .doc-table-autofit-window'

/** the content-sized tables around an element, innermost first */
function autofitTablesOf(el: Element): Element[] {
  const tables: Element[] = []
  for (let t = el.closest(AUTOFIT_TABLE); t; t = t.parentElement?.closest(AUTOFIT_TABLE) ?? null)
    tables.push(t)
  return tables
}

/** false inside a table that sizes its columns to what the cells hold */
function inFixedTables(el: Element): boolean {
  for (let t = el.closest('table'); t; t = t.parentElement?.closest('table') ?? null)
    if (getComputedStyle(t).tableLayout !== 'fixed') return false
  return true
}

function besideFloat(el: HTMLElement, bands: number[][]): boolean {
  const r = el.getBoundingClientRect()
  return bands.some(([top, bottom]) => r.top < bottom && r.bottom > top)
}

/**
 * Run a paragraph measurement against its natural wrap. The paginator's
 * inline page-gap widget forces a line break at the previous pass's cut, so
 * a decision read with it in layout depends on when that pass ran relative
 * to this one (two orders, two page counts); hidden, the paragraph wraps as
 * the paginator itself measures it (its measuring-natural state).
 */
export function measureNatural<T>(el: HTMLElement, fn: () => T): T {
  const gaps = el.querySelectorAll<HTMLElement>('.page-gap-inline')
  if (gaps.length === 0) return fn()
  const prev = Array.from(gaps, (g) => g.style.display)
  gaps.forEach((g) => (g.style.display = 'none'))
  try {
    return fn()
  } finally {
    gaps.forEach((g, i) => (g.style.display = prev[i]))
  }
}

type LateRewrap = (node: ProseMirrorNode, pos: number, doc: ProseMirrorNode) => boolean
const lateRewraps: LateRewrap[] = []

/**
 * A pass that waits for a streamed tail to settle, or runs a frame behind the
 * document, and moves a paragraph's line breaks inside the box it already has
 * (tab stops, hyphenation rules, fit text) names the paragraphs it does that
 * to: what the shrink loops measured for them while the tail streamed is stale.
 */
export function noteLateRewrap(test: LateRewrap): void {
  lateRewraps.push(test)
}

/**
 * What a measuring plugin view keeps when it is re-created in place:
 * registering a plugin re-creates every plugin view, and no layout input can
 * change in between, so the paragraphs measured stay measured. A view that is
 * destroyed and not re-created in the same task takes its memory with it.
 */
export class ViewMemories<M extends object> {
  private kept = new WeakMap<EditorView, { memory: M; owner: object | null }>()

  constructor(private create: () => M) {}

  claim(view: EditorView, owner: object): M {
    let slot = this.kept.get(view)
    if (!slot) this.kept.set(view, (slot = { memory: this.create(), owner }))
    slot.owner = owner
    return slot.memory
  }

  release(view: EditorView, owner: object): void {
    const slot = this.kept.get(view)
    if (slot?.owner !== owner) return
    slot.owner = null
    queueMicrotask(() => {
      if (slot.owner === null && this.kept.get(view) === slot) this.kept.delete(view)
    })
  }
}

interface ViewDescLike {
  node?: ProseMirrorNode | null
  dom?: Node
  /** what view.nodeDOM answers with */
  nodeDOM?: Node | null
  children?: ViewDescLike[]
  size: number
  border: number
}

type DomPoint = { node: Node; offset: number }

/**
 * view.domAtPos for positions inside one textblock, off its own view descriptor:
 * view.domAtPos walks every top-level block before it, N² over a document's words.
 */
export function domAtWithin(
  view: EditorView,
  node: ProseMirrorNode,
  pos: number,
  el: HTMLElement,
): (at: number) => DomPoint {
  type Desc = ViewDescLike & { domFromPos?: (pos: number, side: number) => DomPoint }
  let desc: Desc | undefined
  // under a node decoration the descriptor hangs on the wrapper
  for (let d: Node | null = el; d && d !== view.dom && !desc; d = d.parentNode)
    desc = (d as { pmViewDesc?: Desc }).pmViewDesc
  if (desc?.node !== node || typeof desc.domFromPos !== 'function') return (at) => view.domAtPos(at)
  const inside = desc
  return (at) => inside.domFromPos!(at - pos - inside.border, 0)
}

interface Entry<T> {
  /** paragraph start when measured; results are stored at that offset */
  pos: number
  /** position-independent identity of the result */
  key: string
  rectKey: string
  result: T
  settled: boolean
  /** distinct results seen so far */
  rounds: number
  /** last pass that visited the paragraph (unvisited entries are pruned) */
  gen: number
}

/**
 * A paragraph whose compression re-wraps its own lines can answer differently
 * every round without ever repeating itself. Each answer fits the lines it
 * was measured against, so after this many the last one stays; otherwise the
 * whole document re-measures every unsettled paragraph on every round until
 * the loop's signature cap freezes it (12 rounds on a 6k-paragraph document).
 */
export const MAX_PARA_ROUNDS = 3

/**
 * Per-paragraph result cache for the measure → decorate → re-measure loops of
 * the shrink extensions. The loop re-enters synchronously, so only the
 * extension's own decorations change between passes: a paragraph whose last
 * two results agree and whose box is unchanged would measure the same again,
 * and the costly per-word/per-char DOM walk is skipped.
 *
 * Entries key on the paragraph node's identity, so an edit elsewhere in the
 * document keeps every untouched paragraph's settled result (ProseMirror
 * shares unchanged nodes across states); only its positions shift, which
 * `shift` re-bases. Callers clear() when layout inputs change (resize, font
 * load, document stylesheet).
 */
export class SettledParagraphCache<T> {
  private results = new Map<ProseMirrorNode, Entry<T>>()
  private floatBands: number[][] = []
  private gen = 0
  /** structureGen when every candidate was last measured against its box; -1 before */
  private measuredAt = -1
  private heightAtPass = -1
  /** with floats: how tall each top-level block stood at the last pass */
  private blockHeights: Map<Element, number> | null = null
  /** editSerial at the last pass over every candidate */
  private editsSeen = 0

  /**
   * @param shift re-bases a stored result to a paragraph that moved by delta
   * @param stableNow a result that changes nothing about the paragraph's
   *   own decorations (nothing to shrink) cannot alter its layout, so it is
   *   settled after a single pass
   * @param natural measure with the paginator's inline page gaps hidden; a
   *   measurement that reads positions on the lines as they stand passes false
   */
  constructor(
    private shift: (result: T, delta: number) => T,
    private stableNow: (result: T) => boolean = () => false,
    private natural = true,
  ) {}

  clear(): void {
    this.results.clear()
    this.measuredAt = -1
    this.heightAtPass = -1
    this.blockHeights = null
  }

  forget(node: ProseMirrorNode): void {
    this.results.delete(node)
  }

  /** a paragraph whose box moved since counts its rounds from the start, as one never measured does */
  restartRounds(): void {
    for (const entry of this.results.values()) entry.rounds = 0
  }

  /** the tail has settled: the paragraphs a late pass re-wraps in place are measured again */
  forgetLateRewrapped(doc: ProseMirrorNode): ProseMirrorNode[] {
    const nodes: ProseMirrorNode[] = []
    if (lateRewraps.length === 0 || this.results.size === 0) return nodes
    doc.descendants((node, pos) => {
      if (!node.isTextblock) return true
      if (this.results.has(node) && lateRewraps.some((test) => test(node, pos, doc))) {
        this.results.delete(node)
        nodes.push(node)
      }
      return false
    })
    return nodes
  }

  /** the paragraphs in these top-level blocks wrap at another width: measured again, the rest keep their results */
  forgetWithin(blocks: readonly HTMLElement[]): ProseMirrorNode[] {
    const nodes: ProseMirrorNode[] = []
    for (const el of blocks) {
      const node = (el as { pmViewDesc?: { node?: ProseMirrorNode } }).pmViewDesc?.node
      if (!node) continue
      if (node.isTextblock) nodes.push(node)
      else
        node.descendants((n) => {
          if (n.isTextblock) nodes.push(n)
          return !n.isTextblock
        })
    }
    for (const node of nodes) this.results.delete(node)
    return nodes
  }

  /** once per pass: vertical bands beside which text wraps; drops paragraphs the previous pass never visited */
  beginPass(view: EditorView): void {
    this.gen++
    for (const [node, entry] of this.results)
      if (entry.gen < this.gen - 1) this.results.delete(node)
    this.floatBands = floatBandsOf(view)
  }

  /**
   * Top-level block nodes → their DOM, read off ProseMirror's view descriptors
   * in one walk; view.nodeDOM(pos) descends through every top-level block for
   * each call, which made a pass over N paragraphs cost N².
   */
  static topLevelDom(view: EditorView): Map<ProseMirrorNode, HTMLElement> {
    const map = new Map<ProseMirrorNode, HTMLElement>()
    for (const child of Array.from(view.dom.childNodes)) {
      const desc = (child as { pmViewDesc?: { node?: ProseMirrorNode } }).pmViewDesc
      if (desc?.node && child instanceof HTMLElement) map.set(desc.node, child)
    }
    return map
  }

  /**
   * Every textblock's DOM by document position, off the view descriptors in
   * one walk: view.nodeDOM(pos) for a paragraph in a table descends from the
   * document root each time. A top-level block answers with its outermost
   * element as topLevelDom does (a node decoration may wrap it), a nested one
   * with what view.nodeDOM gives.
   */
  static textblockDom(view: EditorView): Map<number, HTMLElement> {
    const map = new Map<number, HTMLElement>()
    const walk = (desc: ViewDescLike, start: number, top: boolean) => {
      let pos = start
      for (const child of desc.children ?? []) {
        if (child.node?.isTextblock) {
          const el = top ? child.dom : child.nodeDOM
          if (el instanceof HTMLElement) map.set(pos, el)
        } else if (child.node) walk(child, pos + child.border, false)
        pos += child.size
      }
    }
    const root = (view as { docView?: ViewDescLike }).docView
    if (root) walk(root, 0, true)
    return map
  }

  measure(
    view: EditorView,
    node: ProseMirrorNode,
    pos: number,
    measureParagraph: (el: HTMLElement) => T | null,
    dom?: HTMLElement,
  ): T | null {
    const el = dom ?? view.nodeDOM(pos)
    if (!(el instanceof HTMLElement)) return null
    return this.asWrapped(el, () => this.measureEl(node, pos, el, measureParagraph))
  }

  private asWrapped<R>(el: HTMLElement, fn: () => R): R {
    return this.natural ? measureNatural(el, fn) : fn()
  }

  /**
   * One pass over every candidate paragraph, in order. Hiding one paragraph's
   * inline gaps and reading its box lays the whole document out twice, so a
   * keystroke in a long document paid that for every paragraph cut by a page;
   * here all of them are hidden in one write. A paragraph beside a float
   * wraps by where it sits, which the other paragraphs' hidden gaps move, and
   * a content-sized table takes its column widths from what its cells hold,
   * a gap included: those paragraphs are still measured one at a time with
   * only their own gaps hidden.
   */
  measureAll<P extends { node: ProseMirrorNode; pos: number }>(
    view: EditorView,
    paras: readonly P[],
    measureParagraph: (para: P, el: HTMLElement) => T | null,
    afterEdit = false,
    warm = false,
  ): Array<T | null> {
    this.beginPass(view)
    // beside a float a paragraph wraps by where it sits: with floats, the
    // document and every edited block must stand as tall as at the last pass
    // (one paragraph a line taller can cost the next a line, the total unchanged)
    const floats = this.floatBands.length > 0
    const height = floats ? view.dom.offsetHeight : -1
    const moved = height !== this.heightAtPass
    const stood = this.blockHeights
    this.heightAtPass = height
    this.blockHeights = floats
      ? new Map(Array.from(view.dom.children, (el) => [el, (el as HTMLElement).offsetHeight]))
      : null
    if (afterEdit && !moved && this.measuredAt === structureGen) {
      const edited = this.measureEdited(view, paras, measureParagraph, stood)
      if (edited) return edited
    }
    this.measuredAt = structureGen
    this.editsSeen = editSerial
    const byPos = SettledParagraphCache.textblockDom(view)
    const els = paras.map((para) => {
      const el = byPos.get(para.pos) ?? view.nodeDOM(para.pos)
      return el instanceof HTMLElement ? el : null
    })
    const out: Array<T | null> = els.map(() => null)
    const measureAt = (i: number, el: HTMLElement, keyOnTop: boolean) =>
      this.measureEl(
        paras[i].node,
        paras[i].pos,
        el,
        (e) => measureParagraph(paras[i], e),
        keyOnTop,
        warm,
      )
    const gaps = this.natural
      ? els.flatMap((el) =>
          el ? Array.from(el.querySelectorAll<HTMLElement>('.page-gap-inline')) : [],
        )
      : []
    if (gaps.length === 0) {
      els.forEach((el, i) => {
        if (el) out[i] = measureAt(i, el, true)
      })
      return out
    }
    const bands = this.floatBands
    const beside = bands.length > 0 ? els.map((el) => !!el && besideFloat(el, bands)) : null
    const resized = new Set(gaps.flatMap(autofitTablesOf))
    const alone: number[] = []
    const shown = gaps.map((g) => g.style.display)
    for (const g of gaps) g.style.display = 'none'
    try {
      const movedBands = beside ? readFloatBands(view) : []
      els.forEach((el, i) => {
        if (!el) return
        if (
          beside?.[i] ||
          (movedBands.length > 0 && besideFloat(el, movedBands)) ||
          (resized.size > 0 && autofitTablesOf(el).some((t) => resized.has(t)))
        )
          alone.push(i)
        else out[i] = measureAt(i, el, false)
      })
    } finally {
      gaps.forEach((g, i) => (g.style.display = shown[i]))
    }
    for (const i of alone) {
      const el = els[i]!
      out[i] = measureNatural(el, () => measureAt(i, el, true))
    }
    return out
  }

  /**
   * The scoped pass for a `WRAP_WIDTHS_COMMITTED_EVENT` that names the
   * re-wrapped blocks: the paragraphs inside them are measured (their gaps
   * hidden in one batched write, so the first box read below flushes once for
   * the whole batch, as in `measureAll`), and every other settled paragraph
   * keeps its result without a box read — its width did not change, so neither
   * its wrap nor its height did. Returns the same array aligned to `paras`, or
   * null when the shortcut does not hold (floats: a paragraph beside one wraps
   * by where it sits; a paragraph to measure without a DOM element, or inside
   * a table that sizes its columns to its content): the caller then runs the
   * full pass.
   */
  measureWithin<P extends { node: ProseMirrorNode; pos: number }>(
    view: EditorView,
    paras: readonly P[],
    measureParagraph: (para: P, el: HTMLElement) => T | null,
    blocks: readonly HTMLElement[],
  ): Array<T | null> | null {
    // ---- throwaway instrumentation (GOAL 22): why measureWithin falls back ----
    const mwDiag = (o: Record<string, unknown>) => {
      const w =
        typeof window === 'undefined' ? null : (window as unknown as Record<string, unknown>)
      if (w) ((w.__mwDiag ??= []) as Array<Record<string, unknown>>).push(o)
    }
    // --------------------------------------------------------------------------
    this.beginPass(view)
    if (this.floatBands.length > 0) {
      mwDiag({ guard: 'floats', bands: this.floatBands.length })
      return null
    }
    // an entry this pass does not visit would be pruned by the next beginPass
    // although it stays valid: move its generation so it survives
    for (const entry of this.results.values()) entry.gen = this.gen
    const blockSet = new Set(blocks)
    const byPos = SettledParagraphCache.textblockDom(view)
    const els: Array<HTMLElement | null> = paras.map((para) => {
      const el = byPos.get(para.pos) ?? view.nodeDOM(para.pos)
      return el instanceof HTMLElement ? el : null
    })
    // a paragraph belongs to a named block through its top-level ancestor
    const named = els.map((el) => {
      if (!el) return false
      let top = el
      while (top.parentElement && top.parentElement !== view.dom) top = top.parentElement
      return top.parentElement === view.dom && blockSet.has(top)
    })
    const open: number[] = []
    let namedCount = 0
    for (let i = 0; i < paras.length; i++) {
      if (named[i]) namedCount++
      if (named[i] || !this.results.get(paras[i].node)?.settled) open.push(i)
    }
    mwDiag({ guard: 'ok', open: open.length, named: namedCount, paras: paras.length })
    for (const i of open) {
      const el = els[i]
      if (!el || !inFixedTables(el)) {
        mwDiag({ guard: 'table', at: i, open: open.length })
        return null
      }
    }
    const gaps: HTMLElement[] = []
    if (this.natural)
      for (const i of open)
        gaps.push(...Array.from(els[i]!.querySelectorAll<HTMLElement>('.page-gap-inline')))
    const shown = gaps.map((g) => g.style.display)
    for (const g of gaps) g.style.display = 'none'
    const out: Array<T | null> = paras.map(() => null)
    try {
      for (const i of open) {
        const el = els[i]!
        out[i] = this.asWrapped(el, () =>
          this.measureEl(paras[i].node, paras[i].pos, el, (e) => measureParagraph(paras[i], e)),
        )
      }
      const openSet = new Set(open)
      for (let i = 0; i < paras.length; i++) {
        if (openSet.has(i)) continue
        const entry = this.results.get(paras[i].node)
        if (entry?.settled)
          out[i] =
            entry.pos === paras[i].pos
              ? entry.result
              : this.shift(entry.result, paras[i].pos - entry.pos)
      }
    } finally {
      gaps.forEach((g, i) => (g.style.display = shown[i]))
    }
    return out
  }

  /**
   * The pass after typing: only the paragraphs without a settled result are
   * measured, each with its own gaps hidden. The settled ones are not even
   * asked for their box, which would lay the document out. null when that
   * shortcut does not hold: floats (a paragraph beside one wraps by where it
   * sits), a table that sizes its columns to its content, or too many
   * paragraphs to measure one at a time.
   */
  private measureEdited<P extends { node: ProseMirrorNode; pos: number }>(
    view: EditorView,
    paras: readonly P[],
    measureParagraph: (para: P, el: HTMLElement) => T | null,
    stood: Map<Element, number> | null,
  ): Array<T | null> | null {
    // every edited paragraph, a shrink candidate or not: its text sets the
    // column widths of a content-sized table, and its height where the rest sit
    for (const edit of edits) {
      if (edit.serial <= this.editsSeen) continue
      const el = view.nodeDOM(edit.pos)
      if (!(el instanceof HTMLElement) || !inFixedTables(el)) return null
      if (!this.blockHeights) continue
      let top: HTMLElement = el
      while (top.parentElement && top.parentElement !== view.dom) top = top.parentElement
      if (stood?.get(top) !== this.blockHeights.get(top)) return null
    }
    // one node standing at several places (a pasted or generated repeat) has
    // one cache entry between them, so none of its places can be taken on trust
    const seen = new Set<ProseMirrorNode>()
    const repeated = new Set<ProseMirrorNode>()
    for (const { node } of paras) (seen.has(node) ? repeated : seen).add(node)
    const open: number[] = []
    for (let i = 0; i < paras.length; i++) {
      if (!repeated.has(paras[i].node) && this.results.get(paras[i].node)?.settled) continue
      if (open.push(i) > EDITED_PARAGRAPHS_MAX) return null
    }
    const els = open.map((i) => {
      let el = view.nodeDOM(paras[i].pos)
      if (view.state.doc.resolve(paras[i].pos).depth === 0)
        while (el?.parentNode && el.parentNode !== view.dom) el = el.parentNode
      return el instanceof HTMLElement ? el : null
    })
    for (const el of els) if (!el || !inFixedTables(el)) return null
    const out = paras.map((para) => {
      const entry = this.results.get(para.node)
      if (!entry?.settled || repeated.has(para.node)) return null
      entry.gen = this.gen
      return entry.pos === para.pos ? entry.result : this.shift(entry.result, para.pos - entry.pos)
    })
    open.forEach((i, k) => {
      const el = els[k]!
      out[i] = this.asWrapped(el, () =>
        this.measureEl(paras[i].node, paras[i].pos, el, (e) => measureParagraph(paras[i], e)),
      )
    })
    return out
  }

  private measureEl(
    node: ProseMirrorNode,
    pos: number,
    el: HTMLElement,
    measureParagraph: (el: HTMLElement) => T | null,
    keyOnTop = true,
    warm = false,
  ): T | null {
    // layout px: a page-zoom transform changes no line break
    let rectKey = `${el.offsetHeight}:${el.offsetWidth}`
    if (keyOnTop && this.floatBands.length > 0) {
      const r = el.getBoundingClientRect()
      if (this.floatBands.some(([top, bottom]) => r.top < bottom && r.bottom > top))
        rectKey = `${r.top}:${rectKey}`
    }
    const prev = this.results.get(node)
    if (prev) prev.gen = this.gen
    if (prev?.settled && prev.rectKey === rectKey) {
      return prev.pos === pos ? prev.result : this.shift(prev.result, pos - prev.pos)
    }
    const result = measureParagraph(el)
    if (result === null) {
      this.results.delete(node)
      return null
    }
    const key = JSON.stringify(this.shift(result, -pos))
    const rounds = (prev?.rounds ?? 0) + 1
    this.results.set(node, {
      pos,
      key,
      rectKey,
      result,
      settled:
        warm ||
        (prev !== undefined && prev.key === key) ||
        this.stableNow(result) ||
        rounds >= MAX_PARA_ROUNDS,
      rounds,
      gen: this.gen,
    })
    return result
  }
}
