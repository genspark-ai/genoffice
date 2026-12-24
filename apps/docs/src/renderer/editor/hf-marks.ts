import type { EditorView } from '@tiptap/pm/view'
import { FaceMetrics, circle } from './space-marks'

/**
 * Formatting marks in headers and footers (genoffice#2809). A strip is drawn
 * by one of three paths (the edge strips, the strips between pages, the
 * editor an open strip mounts), and its height feeds the page layout, so the
 * marks are not put into any of them: like the body's space dots they are
 * drawn beside the page from the rendered text, and cannot move a line.
 */

const SVG_NS = 'http://www.w3.org/2000/svg'
const PROBE_PX = 100
const STRIP = '.page-hf'
/** one paragraph, or one line of it */
const PARA = '.page-hf-cell-para, .doc-textbox-para, .page-hf-para:not(.page-hf-row)'
/** a line of a paragraph that a line break ends (hf-dom) */
export const HF_OPEN_LINE_CLASS = 'page-hf-line-open'
/** boxes hung off a paragraph: not part of its text */
const NOT_TEXT = `${PARA}, .page-hf-row, .page-hf-textbox, .page-hf-obstacle, .ProseMirror-separator`
const OWN_LAYERS = '.doc-fmt-spaces, .doc-fmt-hf'
const GLYPH_SCALE = 0.85
const PILCROW = '\u00b6'
const LINE_BREAK = '\u21b5'
const NBSP = '\u00a0'

interface Glyph {
  ch: string
  /** the inline-start edge (the middle for a mark over a character) and the baseline */
  x: number
  y: number
  /** css px of the text it belongs to */
  size: number
  family: string
  middle?: boolean
  rtl: boolean
}

/** a piece of a line: its inline-start and inline-end edges and its baseline, window px */
interface Anchor {
  start: number
  end: number
  baseline: number
  el: Element
}

interface Found {
  dots: string[]
  glyphs: Glyph[]
}

const inside = (b: DOMRect | null, x: number, y: number): boolean =>
  !b || (x >= b.left - 0.5 && x <= b.right + 0.5 && y >= b.top && y <= b.bottom)

class Collector {
  readonly found: Found = { dots: [], glyphs: [] }
  private readonly range: Range
  private readonly styles = new Map<Element, CSSStyleDeclaration>()

  constructor(
    private readonly win: Window,
    private readonly faces: FaceMetrics,
    /** window px → layer px */
    private readonly toLayer: (x: number, y: number) => [number, number],
    private readonly scale: number,
  ) {
    this.range = win.document.createRange()
  }

  private cs(el: Element): CSSStyleDeclaration {
    let cs = this.styles.get(el)
    if (!cs) this.styles.set(el, (cs = this.win.getComputedStyle(el)))
    return cs
  }

  strip(strip: Element): void {
    const open = strip.matches('.page-hf-has-boxes, .page-hf-editing')
    const bounds = open ? null : strip.getBoundingClientRect()
    for (const para of Array.from(strip.querySelectorAll(PARA))) {
      const lines = Array.from(para.children).filter((el) => el.matches('div.page-hf-tabbed'))
      if (lines.length === 0) {
        this.line(para, para.classList.contains(HF_OPEN_LINE_CLASS) ? LINE_BREAK : PILCROW, bounds)
        continue
      }
      lines.forEach((line, i) =>
        this.line(line, i === lines.length - 1 ? PILCROW : LINE_BREAK, bounds),
      )
    }
  }

  private line(line: Element, endMark: string, strip: DOMRect | null): void {
    const rtl = this.cs(line).direction === 'rtl'
    const cell = line.closest('.page-hf-cell')?.getBoundingClientRect() ?? null
    // the open editor holds its text as it is typed; a drawn strip wraps every run
    const typed = !!line.closest('.page-hf-editor')
    const glyphs: Glyph[] = []
    const at: { last: Anchor | null; placeholder: Anchor | null } = {
      last: null,
      placeholder: null,
    }
    const anchorOf = (r: DOMRect, el: Element): Anchor => ({
      start: rtl ? r.right : r.left,
      end: rtl ? r.left : r.right,
      baseline: r.top + r.height * this.faces.of(this.cs(el)).baseline,
      el,
    })
    const glyph = (ch: string, x: number, a: Anchor, middle = false) => {
      const cs = this.cs(a.el)
      glyphs.push({
        ch,
        x,
        y: a.baseline,
        size: (parseFloat(cs.fontSize) || 0) * GLYPH_SCALE,
        family: cs.fontFamily,
        middle,
        rtl,
      })
    }
    const tabArrow = (a: Anchor) => glyph(rtl ? '\u2190' : '\u2192', a.start, a)
    const text = (node: Text, parent: Element) => {
      const { range } = this
      range.selectNodeContents(node)
      const rects = range.getClientRects()
      const whole = rects[rects.length - 1]
      if (!whole || whole.height === 0) return
      if (parent === line && !typed) {
        // the stand-in that keeps an empty line open
        at.placeholder ??= anchorOf(whole, parent)
        return
      }
      const m = this.faces.of(this.cs(parent))
      const data = node.data
      for (let i = 0; i < data.length; i++) {
        const ch = data[i]
        if (ch !== ' ' && ch !== NBSP && ch !== '\n') continue
        range.setStart(node, i)
        range.setEnd(node, i + 1)
        const r = range.getBoundingClientRect()
        if (r.height === 0) continue
        if (ch === '\n') glyph(LINE_BREAK, r.left, anchorOf(r, parent))
        // a space the line collapsed away has no box
        else if (r.width === 0) continue
        else if (ch === NBSP) glyph('\u00b0', r.left + r.width / 2, anchorOf(r, parent), true)
        else {
          const cx = r.left + r.width / 2
          const cy = r.top + r.height * (m.baseline - m.rise)
          if (!inside(cell, cx, cy) || !inside(strip, cx, cy)) continue
          const [x, y] = this.toLayer(cx, cy)
          this.found.dots.push(circle(x, y, (r.height * m.radius) / this.scale))
        }
      }
      at.last = anchorOf(whole, parent)
    }
    const walk = (root: Element) => {
      for (let node = root.firstChild; node; node = node.nextSibling) {
        if (node.nodeType === 3) {
          text(node as Text, root)
          continue
        }
        if (node.nodeType !== 1) continue
        const el = node as Element
        if (el.matches(NOT_TEXT)) continue
        if (el.matches('.page-hf-tabseg')) {
          // a pinned segment: its tab's gap opens where the piece before it ends
          const before: Anchor | null = at.last
          at.last = null
          walk(el)
          const own: Anchor | null = at.last
          const ref = own ?? before
          if (ref) {
            const edge = line.getBoundingClientRect()
            const x = before ? before.end : rtl ? edge.right : edge.left
            tabArrow({ ...ref, start: x })
          }
          at.last = own ?? before
          continue
        }
        const r = el.getBoundingClientRect()
        if (r.width === 0 && r.height === 0) continue
        if (el.matches('.page-hf-tab-gap')) {
          // an empty inline box: it stands on the baseline
          const gap: Anchor = {
            start: rtl ? r.right : r.left,
            end: rtl ? r.left : r.right,
            baseline: r.bottom,
            el: root,
          }
          tabArrow(gap)
          at.last = gap
        } else if (el.matches('.doc-tab')) {
          at.last = anchorOf(r, el)
          tabArrow(at.last)
        } else if (el.tagName === 'BR') {
          const a = anchorOf(r, root)
          // the editor's own closing break is the paragraph's end, not a line break
          if (el.classList.contains('ProseMirror-trailingBreak')) at.last = a
          else glyph(LINE_BREAK, a.start, a)
        } else if (el.matches('.hf-field')) at.last = anchorOf(r, el)
        else if (el.tagName === 'IMG') {
          // a picture in the line carries the line's end on; one hung off the paragraph does not
          if (this.cs(el).position === 'absolute') continue
          const end = rtl ? r.left : r.right
          at.last = at.last
            ? { ...at.last, end }
            : { start: rtl ? r.right : r.left, end, baseline: r.bottom, el: root }
        } else walk(el)
      }
    }
    walk(line)
    const end: Anchor | null = at.last ?? at.placeholder
    const gap = 2 * this.scale * (rtl ? -1 : 1)
    if (end) glyph(endMark, at.last ? end.end + gap : end.start, end)
    for (const g of glyphs) {
      // what a cell or the strip cuts off has no mark; a closing mark may hang past the edge
      const closing = g.ch === PILCROW || g.ch === LINE_BREAK
      const x = closing ? g.x - 2 * gap : g.x
      const y = g.y - g.size * this.scale * 0.3
      if (!inside(cell, x, y) || (!closing && !inside(strip, x, y))) continue
      const [lx, ly] = this.toLayer(g.x, g.y)
      this.found.glyphs.push({ ...g, x: lx, y: ly })
    }
  }
}

interface LayerDom {
  svg: SVGSVGElement
  path: SVGPathElement
  texts: SVGGElement
}

export class HfMarkLayer {
  private dom: LayerDom | null = null
  private readonly faces: FaceMetrics
  private active = false
  private frame = 0
  private stale = false
  private painted: { top: number; bottom: number } | null = null
  private sig = ''
  private mo: MutationObserver | null = null
  private ro: ResizeObserver | null = null

  constructor(private readonly view: EditorView) {
    this.faces = new FaceMetrics(view.dom.ownerDocument)
  }

  /** the page and its edge strips; the strips between pages are inside the editor */
  private root(): Element | null {
    return this.view.dom.closest('.page-wrap')
  }

  private create(): LayerDom {
    const doc = this.view.dom.ownerDocument
    const svg = doc.createElementNS(SVG_NS, 'svg')
    svg.setAttribute('class', 'doc-fmt-hf')
    svg.setAttribute('aria-hidden', 'true')
    const path = doc.createElementNS(SVG_NS, 'path')
    const texts = doc.createElementNS(SVG_NS, 'g')
    svg.append(path, texts)
    return { svg, path, texts }
  }

  setActive(active: boolean): void {
    if (active === this.active) return
    this.active = active
    const win = this.view.dom.ownerDocument.defaultView
    if (!win) return
    if (active) {
      const root = this.root()
      if (root) {
        this.mo = new MutationObserver(this.onMutations)
        this.mo.observe(root, {
          subtree: true,
          childList: true,
          characterData: true,
          attributes: true,
        })
        if (typeof ResizeObserver !== 'undefined') {
          this.ro = new ResizeObserver(this.invalidate)
          this.ro.observe(root)
        }
      }
      win.addEventListener('scroll', this.onScroll, { capture: true, passive: true })
      win.addEventListener('resize', this.invalidate)
      win.document.fonts?.addEventListener('loadingdone', this.onFonts)
      this.invalidate()
    } else {
      this.mo?.disconnect()
      this.ro?.disconnect()
      this.mo = this.ro = null
      win.removeEventListener('scroll', this.onScroll, { capture: true })
      win.removeEventListener('resize', this.invalidate)
      win.document.fonts?.removeEventListener('loadingdone', this.onFonts)
      if (this.frame) win.cancelAnimationFrame(this.frame)
      this.frame = 0
      this.painted = null
      this.sig = ''
      this.dom?.svg.remove()
    }
  }

  destroy(): void {
    this.setActive(false)
  }

  private readonly invalidate = (): void => {
    this.stale = true
    this.schedule()
  }

  private readonly onMutations = (records: MutationRecord[]): void => {
    // the two mark layers redraw themselves: their own changes are not news
    const own = (n: Node) =>
      (n.nodeType === 1 ? (n as Element) : n.parentElement)?.closest(OWN_LAYERS)
    if (records.some((r) => !own(r.target))) this.invalidate()
  }

  private readonly onScroll = (): void => this.schedule()

  private readonly onFonts = (): void => {
    this.faces.clear()
    this.invalidate()
  }

  private schedule(): void {
    if (this.frame || !this.active) return
    const win = this.view.dom.ownerDocument.defaultView
    if (!win) return
    this.frame = win.requestAnimationFrame(() => {
      this.frame = 0
      this.paint()
    })
  }

  private paint(): void {
    const host = this.view.dom.parentElement
    const root = this.root()
    const win = this.view.dom.ownerDocument.defaultView
    if (!host || !root || !win || !this.active) return
    const { svg, path, texts } = (this.dom ??= this.create())
    if (svg.parentElement !== host) host.append(svg)
    const box = svg.getBoundingClientRect()
    const scale = box.width / PROBE_PX
    if (!(scale > 0)) return
    const vh = win.innerHeight
    if (!this.stale && this.painted) {
      const above = -box.top - this.painted.top
      const below = this.painted.bottom - (vh - box.top)
      if (above > vh / 4 && below > vh / 4) return
    }
    this.stale = false
    const band = { top: -vh, bottom: 2 * vh }
    const collector = new Collector(
      win,
      this.faces,
      (x, y) => [(x - box.left) / scale, (y - box.top) / scale],
      scale,
    )
    for (const strip of Array.from(root.querySelectorAll(STRIP))) {
      const r = strip.getBoundingClientRect()
      if ((r.width === 0 && r.height === 0) || r.bottom < band.top || r.top > band.bottom) continue
      collector.strip(strip)
    }
    this.painted = { top: band.top - box.top, bottom: band.bottom - box.top }
    const { dots, glyphs } = collector.found
    const d = dots.join('')
    if (path.getAttribute('d') !== d) path.setAttribute('d', d)
    const f = (v: number) => String(Math.round(v * 100) / 100)
    const sig = glyphs
      .map((g) => `${g.ch}|${f(g.x)}|${f(g.y)}|${f(g.size)}|${g.family}|${g.rtl}`)
      .join('\n')
    if (sig === this.sig) return
    this.sig = sig
    const doc = svg.ownerDocument
    while (texts.childElementCount > glyphs.length) texts.lastElementChild!.remove()
    glyphs.forEach((g, i) => {
      const el =
        (texts.children[i] as SVGTextElement | undefined) ??
        texts.appendChild(doc.createElementNS(SVG_NS, 'text'))
      el.textContent = g.ch
      el.setAttribute('x', f(g.x))
      el.setAttribute('y', f(g.y))
      el.setAttribute('font-size', f(g.size))
      el.setAttribute('font-family', g.family)
      el.setAttribute('text-anchor', g.middle ? 'middle' : g.rtl ? 'end' : 'start')
    })
  }
}
