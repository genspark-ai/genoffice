import { DEFAULT_MATH_BREAKS, type MathPr } from '@genoffice/docx-engine'
import { PHASED_CONTENT_SETTLED_EVENT, isPhasedContentPending } from '../phased-content'
import { DeferredMeasure } from './settled-measure'

/**
 * Chromium never breaks a formula, so a display equation wider than its column
 * ran off the page. This pass splits such an equation at its top-level binary
 * and relational operators into the same one-`<math>`-per-line shape a manual
 * break already has. Display only: the node's OMML and MathML stay whole.
 */

export type MathWrapRules = Required<Pick<MathPr, 'brkBin' | 'brkBinSub' | 'wrapRight'>> & {
  wrapIndentPx: number
}

export function mathWrapRulesOf(mathPr: MathPr | undefined): MathWrapRules {
  return {
    brkBin: mathPr?.brkBin ?? DEFAULT_MATH_BREAKS.brkBin,
    brkBinSub: mathPr?.brkBinSub ?? DEFAULT_MATH_BREAKS.brkBinSub,
    wrapRight: mathPr?.wrapRight === true,
    wrapIndentPx: (mathPr?.wrapIndentTwips ?? DEFAULT_MATH_BREAKS.wrapIndentTwips) / 15,
  }
}

const MINUS = '−'
const BREAK_OPERATORS = new Set('+−±∓×÷·⋅∙*=<>≤≥≠≈≡∼∝' + '→←↔⇒⇐⇔∈∉⊂⊃∪∩∧∨')
const OPENERS = new Set('([{')
const CLOSERS = new Set(')]}')

/** operators an operand can end with */
const OPERAND_ENDS = new Set(')]}!%\u2032\u2033\u00B0\u221E')

const isMo = (el: Element) => el.localName === 'mo'
const endsOperand = (el: Element) => !isMo(el) || OPERAND_ENDS.has(el.textContent ?? '')

/**
 * Indices of the row's children a line may break at: operators between two
 * operands, outside any bracket typed as plain characters. A sign after
 * another operator or an opening bracket is unary and stays with its operand.
 */
export function breakCandidates(children: readonly Element[]): number[] {
  const out: number[] = []
  let depth = 0
  for (let i = 0; i < children.length; i++) {
    const el = children[i]
    if (!isMo(el)) continue
    const ch = el.textContent ?? ''
    if (OPENERS.has(ch)) depth++
    else if (CLOSERS.has(ch)) depth = Math.max(0, depth - 1)
    else if (
      depth === 0 &&
      BREAK_OPERATORS.has(ch) &&
      i > 0 &&
      i < children.length - 1 &&
      endsOperand(children[i - 1])
    )
      out.push(i)
  }
  return out
}

export interface WrapLine {
  /** child indices [from, to] of the row */
  from: number
  to: number
}

/**
 * Greedy lines over the row's children. `span(from, to)` is the width those
 * children take side by side; a line that cannot fit even one operand keeps it
 * and overflows as the whole equation did.
 */
export function planWrapLines(
  count: number,
  candidates: readonly number[],
  span: (from: number, to: number) => number,
  availFirst: number,
  availRest: number,
  brkBin: MathWrapRules['brkBin'],
): WrapLine[] {
  const lines: WrapLine[] = []
  let start = 0
  while (start < count) {
    const avail = lines.length === 0 ? availFirst : availRest
    const open = candidates.filter((k) => k > start)
    if (open.length === 0 || span(start, count - 1) <= avail) {
      lines.push({ from: start, to: count - 1 })
      break
    }
    const lastOf = (k: number) => (brkBin === 'before' ? k - 1 : k)
    let pick = open[0]
    for (const k of open) {
      if (span(start, lastOf(k)) > avail) break
      pick = k
    }
    lines.push({ from: start, to: lastOf(pick) })
    start = brkBin === 'after' ? pick + 1 : pick
  }
  return lines
}

const MATH_NS = 'http://www.w3.org/1998/Math/MathML'
export const WRAP_LINE_CLASS = 'doc-math-wrap-line'
export const WRAP_REST_CLASS = 'doc-math-wrap-rest'

/** the sign a repeated subtraction shows on the line it ends and on the line it starts */
function repeatedSign(el: Element, side: 0 | 1, brkBinSub: MathWrapRules['brkBinSub']): string {
  const ch = el.textContent ?? ''
  if (ch !== MINUS && ch !== '-') return ch
  return brkBinSub[side] === '+' ? '+' : MINUS
}

/**
 * One `<math display="block">` per planned line, built from copies of the
 * row's children. An operator moved to a line's edge keeps its infix spacing.
 */
export function buildWrapLines(
  math: Element,
  children: readonly Element[],
  lines: readonly WrapLine[],
  rules: MathWrapRules,
  indent: boolean,
): Element[] {
  const doc = math.ownerDocument
  return lines.map((line, li) => {
    const out = math.cloneNode(false) as Element
    out.classList.add(WRAP_LINE_CLASS)
    if (li > 0) {
      out.classList.add(WRAP_REST_CLASS)
      const style = rules.wrapRight
        ? 'margin-left:auto;margin-right:0'
        : indent
          ? `margin-left:${Math.round(rules.wrapIndentPx * 100) / 100}px`
          : ''
      if (style) out.setAttribute('style', style)
    }
    const row = doc.createElementNS(MATH_NS, 'mrow')
    for (let i = line.from; i <= line.to; i++) {
      const copy = children[i].cloneNode(true) as Element
      const leads = i === line.from && li > 0
      const ends = i === line.to && li < lines.length - 1
      if (isMo(copy) && (leads || ends)) {
        copy.setAttribute('form', 'infix')
        if (rules.brkBin === 'repeat')
          copy.textContent = repeatedSign(copy, leads ? 1 : 0, rules.brkBinSub)
      }
      row.appendChild(copy)
    }
    out.appendChild(row)
    return out
  })
}

/** the single row ommlToMathML wraps an equation line in */
function rowOf(math: Element): Element | null {
  const row = math.firstElementChild
  return row && math.childElementCount === 1 && row.localName === 'mrow' ? row : null
}

interface Measured {
  left: number
  right: number
}

/**
 * The lines replacing one over-wide equation line, or null when it has no
 * operator to break at. `measure` reads layout px.
 */
export function wrapMathLine(
  math: Element,
  availFirst: number,
  availRest: number,
  rules: MathWrapRules,
  indent: boolean,
  measure: (el: Element) => Measured,
): Element[] | null {
  const row = rowOf(math)
  if (!row) return null
  const children = Array.from(row.children)
  const candidates = breakCandidates(children)
  if (candidates.length === 0) return null
  const boxes = children.map(measure)
  const span = (from: number, to: number) => boxes[to].right - boxes[from].left
  const lines = planWrapLines(
    children.length,
    candidates,
    span,
    availFirst,
    availRest,
    rules.brkBin,
  )
  if (lines.length < 2) return null
  return buildWrapLines(math, children, lines, rules, indent)
}

export const MATH_WRAP_CHANGED_EVENT = 'doc-math-wrap-changed'

let rules = mathWrapRulesOf(undefined)
const blocks = new Set<HTMLElement>()
/** the unwrapped markup of a host whose lines this pass replaced */
const pristine = new WeakMap<Element, string>()
const lastSig = new WeakMap<Element, string>()
/** the inline box size a resize observer last saw, per block */
const lastBoxW = new WeakMap<HTMLElement, number>()
/** ---- diagnostic (GOAL 22): phase breakdown of the last wrap call ---- */
let lastPhases = { collect: 0, measure: 0, write: 0 }
/** blocks waiting for a resize measurement while the tail streams */
const queuedResize = new Set<HTMLElement>()
/** the settled event's queued wrap measurements: a separate task (and flushed
 *  before a pagination pass, which slices the equations' heights) so the
 *  1.4 s wrap no longer rides the task that ends the streaming load */
const flushQueuedResize = new DeferredMeasure(() => {
  if (queuedResize.size === 0) return
  const list = Array.from(queuedResize)
  queuedResize.clear()
  wrapDisplayEquations(list, false, 'resize')
})
let observer: ResizeObserver | null = null

/** a line built from measured operand positions can still come out a hair wide */
const REFIT_ROUNDS = 3
const FIT_TOLERANCE = 0.5

function inBodyFlow(block: HTMLElement): boolean {
  return (
    block.hasAttribute('data-math-para') &&
    block.parentElement?.matches('.editor-scroll .ProseMirror.doc-page') === true
  )
}

interface WrapTask {
  block: HTMLElement
  host: HTMLElement
  page: HTMLElement
  /** the block's border-box width: the hidden box is widened to match */
  width: number
  source: string
  before: string
  avail: number
  availRest: number
  scale: number
  indent: boolean
}

/**
 * A hidden contained box that holds equation clones outside the live
 * document: it is appended inside a candidate block (a node view's DOM,
 * where ProseMirror ignores mutations) and stays a descendant of the same
 * `.doc-page`, so the clones keep the document's styles. Created and removed
 * inside one synchronous batch, so no code outside the batch ever sees it.
 * What actually pays is the phase split in `wrapDisplayEquations`: every
 * clone write happens before every geometry read, so a batch costs one
 * document-layout flush instead of one per formula.
 */
function createMeasureBox(anchor: HTMLElement): HTMLElement {
  const box = document.createElement('div')
  box.style.cssText =
    'position:absolute;top:0;left:0;contain:layout;visibility:hidden;pointer-events:none'
  anchor.appendChild(box)
  return box
}

/**
 * Wrap (or unwrap) the given blocks to their columns in one batch. Geometry is
 * read once per block up front, every measurement runs on clones inside the
 * hidden box, and the live hosts receive only their finished markup — one
 * document layout per batch instead of one per formula per refit round.
 * Returns the blocks whose lines changed.
 */
function wrapDisplayEquations(
  entries: Iterable<HTMLElement>,
  force: boolean,
  source = '?',
): HTMLElement[] {
  // ---- diagnostic (GOAL 22): per-call cost of the wrap pass ----
  const t0 = performance.now()
  const list = Array.from(entries)
  let changed: HTMLElement[] = []
  try {
    changed = wrapEquations(list, force)
    return changed
  } finally {
    if (typeof window !== 'undefined') {
      const d = ((
        window as unknown as { __mathDiag?: Array<Record<string, unknown>> }
      ).__mathDiag ??= [])
      d.push({
        source,
        ts: Math.round(t0),
        ms: Math.round(performance.now() - t0),
        entries: list.length,
        blocks: blocks.size,
        changed: changed.length,
        force,
        collect: lastPhases.collect,
        measure: lastPhases.measure,
        write: lastPhases.write,
      })
      lastPhases = { collect: 0, measure: 0, write: 0 }
    }
  }
}

function wrapEquations(entries: readonly HTMLElement[], force: boolean): HTMLElement[] {
  // ---- diagnostic (GOAL 22): phase breakdown ----
  const pT0 = performance.now()
  const candidates: Array<{ block: HTMLElement; host: HTMLElement; page: HTMLElement }> = []
  for (const block of entries) {
    if (!block.isConnected) continue
    const host = block.querySelector<HTMLElement>('.doc-formula-math')
    if (!host || !inBodyFlow(block)) continue
    candidates.push({ block, host, page: block.parentElement as HTMLElement })
  }
  if (candidates.length === 0) {
    lastPhases = { collect: Math.round(performance.now() - pT0), measure: 0, write: 0 }
    return []
  }
  // one hidden box per document root, appended before the first geometry
  // read: the append dirties the document layout and the reads below flush
  // it once for the whole batch
  const firstOfPage = new Map<HTMLElement, HTMLElement>()
  for (const c of candidates) if (!firstOfPage.has(c.page)) firstOfPage.set(c.page, c.block)
  const boxes = new Map<HTMLElement, HTMLElement>()
  for (const [page, anchor] of firstOfPage) boxes.set(page, createMeasureBox(anchor))

  const tasks: WrapTask[] = []
  for (const { block, host, page } of candidates) {
    const blockRect = block.getBoundingClientRect()
    // hidden while its tokens are edited
    if (!block.offsetWidth || !blockRect.width || !host.getBoundingClientRect().width) continue
    const scale = blockRect.width / block.offsetWidth
    const cs = getComputedStyle(block)
    const avail =
      block.clientWidth - (parseFloat(cs.paddingLeft) || 0) - (parseFloat(cs.paddingRight) || 0)
    const first = host.querySelector('math')
    if (!first || avail <= 0) continue
    const indent =
      !rules.wrapRight &&
      getComputedStyle(first).getPropertyValue('--doc-math-line-l').trim() !== 'auto'
    const sig = [
      avail,
      rules.brkBin,
      rules.brkBinSub,
      rules.wrapRight,
      rules.wrapIndentPx,
      indent,
    ].join('|')
    if (!force && lastSig.get(host) === sig) continue
    lastSig.set(host, sig)
    const before = host.innerHTML
    tasks.push({
      block,
      host,
      page,
      width: block.offsetWidth,
      source: pristine.get(host) ?? before,
      before,
      avail,
      availRest: indent ? Math.max(0, avail - rules.wrapIndentPx) : avail,
      scale,
      indent,
    })
  }

  lastPhases = { collect: Math.round(performance.now() - pT0), measure: 0, write: 0 }
  const pT1 = performance.now()
  const byPage = new Map<HTMLElement, WrapTask[]>()
  for (const task of tasks) {
    const group = byPage.get(task.page)
    if (group) group.push(task)
    else byPage.set(task.page, [task])
  }
  // Phase B runs in GLOBAL phases over every page's hidden box, not per page:
  // B1 clones every equation (writes only), B2 reads every width (the first
  // read is the batch's single document flush, the rest hit clean layout),
  // B3 wraps the over-wide ones. A per-page B2 would pay one flush per page —
  // the clones are visibility:hidden, so the writes between pages stay unseen.
  const results: Array<{ task: WrapTask; markup: string; wrapped: boolean }> = []
  interface Prepared {
    task: WrapTask
    cloneHost: HTMLElement
    widths: number[]
  }
  const prepared: Prepared[] = []
  try {
    // B1: every clone is created and filled with its source — writes only.
    for (const [page, group] of byPage) {
      const box = boxes.get(page)
      if (!box) continue
      let widest = 0
      for (const task of group) {
        const cloneBlock = task.block.cloneNode(true) as HTMLElement
        const cloneHost = cloneBlock.querySelector('.doc-formula-math') as HTMLElement
        cloneHost.innerHTML = task.source
        cloneHost.style.minWidth = ''
        box.appendChild(cloneBlock)
        prepared.push({ task, cloneHost, widths: [] })
        widest = Math.max(widest, task.width)
      }
      box.style.width = `${Math.ceil(widest)}px`
    }
    // B2: one read pass over every equation of every page — the first read
    // lays the whole document (and all boxes) out, the rest hit clean layout.
    // No write happens between these reads, so the batch pays one flush.
    for (const p of prepared) {
      const scale = p.task.scale
      p.widths = Array.from(
        p.cloneHost.querySelectorAll(':scope > math'),
        (m) => m.getBoundingClientRect().width / scale,
      )
    }
    // B3: planning and write-backs. Fitting equations cost nothing here
    // (their B1 state already is the result); over-wide ones re-measure
    // their operands — few in practice, so their flushes stay rare.
    for (const p of prepared) {
      const task = p.task
      const scale = task.scale
      const measure = (el: Element): Measured => {
        const r = el.getBoundingClientRect()
        return { left: r.left / scale, right: r.right / scale }
      }
      const widthOf = (el: Element) => el.getBoundingClientRect().width / scale
      let wrapped = false
      let slack = 0
      for (let round = 0; round < REFIT_ROUNDS; round++) {
        if (round > 0) {
          p.cloneHost.innerHTML = task.source
          p.cloneHost.style.minWidth = ''
        }
        wrapped = false
        let over = 0
        const maths = Array.from(p.cloneHost.querySelectorAll(':scope > math'))
        for (let k = 0; k < maths.length; k++) {
          const math = maths[k]
          if ((p.widths[k] ?? widthOf(math)) <= task.avail + FIT_TOLERANCE) continue
          const lines = wrapMathLine(
            math,
            task.avail - slack,
            task.availRest - slack,
            rules,
            task.indent,
            measure,
          )
          if (!lines) continue
          math.replaceWith(...lines)
          wrapped = true
          lines.forEach((line, i) => {
            const breakable = breakCandidates(Array.from(rowOf(line)?.children ?? [])).length > 0
            const room = i === 0 ? task.avail : task.availRest
            if (breakable) over = Math.max(over, widthOf(line) - room)
          })
        }
        if (over <= FIT_TOLERANCE) break
        slack += over
      }
      results.push({ task, markup: p.cloneHost.innerHTML, wrapped })
    }
  } finally {
    for (const box of boxes.values()) box.remove()
  }
  lastPhases = {
    collect: lastPhases.collect,
    measure: Math.round(performance.now() - pT1),
    write: 0,
  }
  const pT2 = performance.now()
  // Phase C: the write-backs — live-document writes only, no reads, so the
  // batch costs the document one layout (flushed by the next reader outside).
  const changed: HTMLElement[] = []
  for (const { task, markup, wrapped } of results) {
    // right-aligned lines end at the column edge, not at the widest line
    const hostEl = task.host as HTMLElement
    if (wrapped) {
      pristine.set(task.host, task.source)
      hostEl.style.minWidth = rules.wrapRight ? `${task.avail}px` : ''
    } else {
      pristine.delete(task.host)
      hostEl.style.minWidth = ''
    }
    if (markup !== task.before) {
      task.host.innerHTML = markup
      changed.push(task.block)
    }
  }
  for (const block of changed) {
    document.dispatchEvent(new CustomEvent(MATH_WRAP_CHANGED_EVENT, { detail: block }))
  }
  lastPhases = {
    collect: lastPhases.collect,
    measure: lastPhases.measure,
    write: Math.round(performance.now() - pT2),
  }
  return changed
}

/**
 * Wrap (or unwrap) one display equation for its current column width. Returns
 * whether its lines changed.
 */
export function wrapDisplayEquation(block: HTMLElement, force = false): boolean {
  return wrapDisplayEquations([block], force, 'single').includes(block)
}

function rewrapAll(source: string): void {
  wrapDisplayEquations(blocks, true, source)
}

/** the open document's break rules; every wrapped equation is laid out again */
export function setMathWrapRules(mathPr: MathPr | undefined): void {
  rules = mathWrapRulesOf(mathPr)
  rewrapAll('rules')
}

/** keep one display equation wrapped to its column as the column changes */
export function observeMathWrap(block: HTMLElement): (() => void) | undefined {
  if (!block.hasAttribute('data-math-para') || typeof ResizeObserver === 'undefined') return
  if (!observer) {
    observer = new ResizeObserver((entries) => {
      // Height-only resizes — the page-gap re-cutting of a streaming document —
      // move nothing the wrap depends on (the column width). The observer's own
      // box sizes filter them out without a layout read, so a re-cutting pass
      // costs no measurement; only inline-axis changes reach the wrap (GOAL 22:
      // 31 firings totalling ~6s on the probe document were height changes).
      // A vertical writing mode's inline axis is the block one — a width-only
      // change there is missed, the rare case the old code covered by luck.
      const targets: HTMLElement[] = []
      for (const entry of entries) {
        const el = entry.target as HTMLElement
        const w = entry.contentBoxSize?.[0]?.inlineSize
        if (w === undefined) {
          targets.push(el)
          continue
        }
        const prev = lastBoxW.get(el)
        lastBoxW.set(el, w)
        if (prev === w) continue
        targets.push(el)
      }
      if (targets.length === 0) return
      // Measuring mid-stream pays a flush of the pass's dirt on every firing;
      // the shrink loops are held the same way until the settled event — the
      // queue runs one batch there, on a clean layout (GOAL 22)
      if (isPhasedContentPending()) {
        for (const el of targets) queuedResize.add(el)
        return
      }
      wrapDisplayEquations(targets, false, 'resize')
    })
    document.fonts?.addEventListener('loadingdone', () => rewrapAll('fonts'))
    document.addEventListener(PHASED_CONTENT_SETTLED_EVENT, () => {
      if (queuedResize.size === 0) return
      flushQueuedResize.schedule(0)
    })
  }
  blocks.add(block)
  observer.observe(block)
  return () => {
    blocks.delete(block)
    observer?.unobserve(block)
  }
}
