import type { EditorView } from '@tiptap/pm/view'

/**
 * Word's dot on every ordinary space while formatting marks are on
 * (genoffice#2809). A long document has a space every few characters, so the
 * dots are not decorations: one SVG beside the editor draws those near the
 * viewport, placed from the rendered text. The editor DOM is untouched, so
 * the marks cannot change layout and cost nothing off screen. Being outside
 * the page, the layer leaves out by itself what a box on the page cuts off.
 */

const SVG_NS = 'http://www.w3.org/2000/svg'
/** layout width of the layer's box; its client width gives the zoom scale */
const PROBE_PX = 100
const SKIP = '.ProseMirror-widget, .page-gap, .doc-fmt-mark, .doc-tab'
/** containers whose children are tested against the band before being entered */
const CONTAINERS = new Set([
  'TABLE',
  'THEAD',
  'TBODY',
  'TFOOT',
  'TR',
  'TD',
  'TH',
  'DIV',
  'UL',
  'OL',
])
/** leaf blocks whose lines are painted outside their own box */
const PAINTS_OUTSIDE = '.doc-col-cut'
const LINEAR_MAX = 16
/** boxes that cut off what they hold; the layer sits outside them and has to cut its dots itself */
const CLIPS = [
  '.cell-clip',
  '.cell-vert',
  '[data-cell-clip]',
  '[data-grid-gap] > *',
  ".doc-textbox:not([style*='overflow:visible'])",
  '.doc-oversize-clip',
  '.doc-carried-stop',
  '.doc-diagram',
  '.doc-diagram-shape:not(.doc-diagram-canvas *)',
  '.doc-chart-title',
  '.doc-broken-img-frame',
  "[style*='overflow:hidden']",
  '.view-story .doc-protected:not(.doc-protected-invisible)',
].join(', ')
/** a filled text box keeps the light paper colours on the dark page */
const FILLED_BOX = 'doc-textbox-filled'

export interface Band {
  top: number
  bottom: number
  /** how far content may be painted from its place in document order: one page (columns, anchored boxes) */
  slack: number
}

export interface DotMetrics {
  /** all as fractions of the text box height: baseline from the top, dot centre above the baseline, dot radius */
  baseline: number
  rise: number
  radius: number
}

const FALLBACK: DotMetrics = { baseline: 0.8, rise: 0.22, radius: 0.045 }

/** where the dot of a face sits in its text box, measured once per face */
export class FaceMetrics {
  private readonly known = new Map<string, DotMetrics>()
  private ctx: CanvasRenderingContext2D | null | undefined

  constructor(private readonly doc: Document) {}

  clear(): void {
    this.known.clear()
  }

  of(cs: CSSStyleDeclaration): DotMetrics {
    const face = `${cs.fontStyle} ${cs.fontWeight} 100px ${cs.fontFamily}`
    const known = this.known.get(face)
    if (known) return known
    if (this.ctx === undefined) {
      try {
        this.ctx = this.doc.createElement('canvas').getContext('2d') ?? null
      } catch {
        this.ctx = null
      }
    }
    let m = FALLBACK
    if (this.ctx) {
      this.ctx.font = face
      const tm = this.ctx.measureText('\u00b7')
      const boxH = tm.fontBoundingBoxAscent + tm.fontBoundingBoxDescent
      const ink = tm.actualBoundingBoxAscent + tm.actualBoundingBoxDescent
      if (boxH > 0 && ink > 0) {
        m = {
          baseline: tm.fontBoundingBoxAscent / boxH,
          rise: (tm.actualBoundingBoxAscent - tm.actualBoundingBoxDescent) / 2 / boxH,
          radius: ink / 2 / boxH,
        }
      }
    }
    this.known.set(face, m)
    return m
  }
}

interface Box {
  left: number
  top: number
  right: number
  bottom: number
}

const holds = (b: Box, x: number, y: number): boolean =>
  x >= b.left && x <= b.right && y >= b.top && y <= b.bottom

const cut = (r: Box, by: Box | null): Box =>
  by
    ? {
        left: Math.max(r.left, by.left),
        top: Math.max(r.top, by.top),
        right: Math.min(r.right, by.right),
        bottom: Math.min(r.bottom, by.bottom),
      }
    : r

/** what the ancestors of a piece of text do to its dots */
interface Place {
  clip: Box | null
  light: boolean
}

const OPEN: Place = { clip: null, light: false }

/** null for an element without a box; an anchor that takes no room still has a place */
const visibleRect = (el: Element): DOMRect | null => {
  const r = el.getBoundingClientRect()
  return r.width === 0 && r.height === 0 && r.top === 0 && r.left === 0 ? null : r
}

/** the column boxes of a CSS multi-column container, in window px */
export interface Columns {
  count: number
  /** inline start edge of the first column */
  origin: number
  /** column width plus gap */
  pitch: number
  gap: number
  rtl: boolean
}

/**
 * Sections with one column layout make the page itself a balanced multi-column
 * box: its children run down each column in turn, so a later block can sit a
 * whole column height above the one before it.
 */
function columnsOf(el: Element): Columns | null {
  const win = el.ownerDocument.defaultView
  if (!win || !(el instanceof win.HTMLElement)) return null
  const cs = win.getComputedStyle(el)
  const count = parseInt(cs.columnCount, 10)
  if (!(count > 1) || el.offsetWidth === 0) return null
  const box = el.getBoundingClientRect()
  const scale = box.width / el.offsetWidth
  const px = (v: string) => (parseFloat(v) || 0) * scale
  const gap = cs.columnGap === 'normal' ? px(cs.fontSize) : px(cs.columnGap)
  const start = box.left + px(cs.borderLeftWidth) + px(cs.paddingLeft)
  const end = box.right - px(cs.borderRightWidth) - px(cs.paddingRight)
  const pitch = (end - start + gap) / count
  if (!(pitch > 0)) return null
  const rtl = cs.direction === 'rtl'
  return { count, origin: rtl ? end : start, pitch, gap, rtl }
}

/** where a child starts and ends in the reading order of its container: column, then height */
interface Extent {
  startCol: number
  top: number
  endCol: number
  bottom: number
}

function extentOf(el: Element, cols: Columns | null): Extent | null {
  if (!cols) {
    const r = visibleRect(el)
    return r && { startCol: 0, top: r.top, endCol: 0, bottom: r.bottom }
  }
  // one box per column the child is in
  const boxes = Array.from(el.getClientRects()).filter((r) => r.width !== 0 || r.height !== 0)
  if (boxes.length === 0) return null
  // by its middle: an outdented or overflowing box still counts for its own column
  const col = (r: DOMRect) => {
    const mid = (r.left + r.right) / 2
    const offset = cols.rtl ? cols.origin - mid : mid - cols.origin
    return Math.min(cols.count - 1, Math.max(0, Math.floor((offset + cols.gap / 2) / cols.pitch)))
  }
  const first = boxes[0]
  const last = boxes[boxes.length - 1]
  return { startCol: col(first), top: first.top, endCol: col(last), bottom: last.bottom }
}

/**
 * [from, to) runs of the children that can reach the band. Children follow
 * the reading order (down a column, then the next column), give or take the
 * slack, so each column's run is found by two binary searches.
 */
export function childrenNearBand(
  kids: ArrayLike<Element>,
  band: Band,
  cols: Columns | null = null,
): Array<[number, number]> {
  const n = kids.length
  const extentFrom = (i: number, end: number): Extent | null => {
    for (; i < end; i++) {
      const e = extentOf(kids[i], cols)
      if (e) return e
    }
    return null
  }
  const top = band.top - band.slack
  const bottom = band.bottom + band.slack
  const runs: Array<[number, number]> = []
  let lo = 0
  for (let c = 0; c < (cols?.count ?? 1) && lo < n; c++) {
    let hi = n
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      const e = extentFrom(mid, hi)
      if (e && (e.endCol < c || (e.endCol === c && e.bottom < top))) lo = mid + 1
      else hi = mid
    }
    const from = lo
    hi = n
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      const e = extentFrom(mid, hi)
      if (e && (e.startCol < c || (e.startCol === c && e.top <= bottom))) lo = mid + 1
      else hi = mid
    }
    if (lo === from) continue
    const prev = runs[runs.length - 1]
    if (prev && prev[1] >= from) prev[1] = lo
    else runs.push([from, lo])
    // a child that runs on into the next column is that column's first
    lo = Math.max(from, lo - 1)
  }
  return runs
}

/** text nodes of the document content that can be inside the band, in document order */
export function textNodesInBand(
  root: Element,
  band: Band,
  out: Text[] = [],
  ownText = true,
): Text[] {
  const cull = CONTAINERS.has(root.tagName)
  const kids = root.children
  const runs: Array<[ChildNode | null, ChildNode | null]> =
    cull && kids.length > LINEAR_MAX
      ? childrenNearBand(kids, band, columnsOf(root)).map(([from, to]) => [
          kids[from],
          kids[to] ?? null,
        ])
      : [[root.firstChild, null]]
  for (const [start, end] of runs) {
    for (let node = start; node && node !== end; node = node.nextSibling) {
      if (node.nodeType === 3) {
        if (ownText && (node as Text).data.includes(' ')) out.push(node as Text)
        continue
      }
      if (node.nodeType !== 1) continue
      const el = node as Element
      if (el.matches(SKIP)) continue
      let inBand = true
      if (cull) {
        const r = visibleRect(el)
        if (!r || r.bottom < band.top - band.slack || r.top > band.bottom + band.slack) continue
        // content can be painted away from its element's own box, on the same page: a
        // box anchored to this block, lines lifted onto the next column. Containers
        // near the band are entered and their children tested by their own boxes.
        inBand = r.bottom >= band.top && r.top <= band.bottom
        if (!inBand && !CONTAINERS.has(el.tagName) && !el.matches(PAINTS_OUTSIDE)) continue
      }
      textNodesInBand(
        el,
        band,
        out,
        inBand || !CONTAINERS.has(el.tagName) || el.matches(PAINTS_OUTSIDE),
      )
    }
  }
  return out
}

export const circle = (x: number, y: number, r: number): string => {
  const f = (v: number) => String(Math.round(v * 100) / 100)
  return `M${f(x - r)} ${f(y)}a${f(r)} ${f(r)} 0 1 0 ${f(2 * r)} 0a${f(r)} ${f(r)} 0 1 0 ${f(-2 * r)} 0`
}

interface ParentInfo {
  m: DotMetrics
  place: Place
}

interface LayerDom {
  svg: SVGSVGElement
  path: SVGPathElement
  /** the dots of text inside a light island, which keep the light mark colour */
  island: SVGPathElement
  range: Range
}

export class SpaceMarkLayer {
  private dom: LayerDom | null = null
  private readonly faces: FaceMetrics
  private active = false
  private frame = 0
  private stale = false
  /** layout px, in the host's box */
  private top = 0
  private painted: { top: number; bottom: number } | null = null
  private mo: MutationObserver | null = null
  private ro: ResizeObserver | null = null

  constructor(private readonly view: EditorView) {
    this.faces = new FaceMetrics(view.dom.ownerDocument)
  }

  private create(): LayerDom {
    const doc = this.view.dom.ownerDocument
    const svg = doc.createElementNS(SVG_NS, 'svg')
    svg.setAttribute('class', 'doc-fmt-spaces')
    svg.setAttribute('aria-hidden', 'true')
    const path = doc.createElementNS(SVG_NS, 'path')
    const island = doc.createElementNS(SVG_NS, 'path')
    island.setAttribute('class', 'doc-fmt-spaces-island')
    svg.append(path, island)
    return { svg, path, island, range: doc.createRange() }
  }

  setActive(active: boolean): void {
    if (active === this.active) return
    this.active = active
    const win = this.view.dom.ownerDocument.defaultView
    if (!win) return
    if (active) {
      this.mo = new MutationObserver(this.invalidate)
      this.mo.observe(this.view.dom, {
        subtree: true,
        childList: true,
        characterData: true,
        attributes: true,
      })
      if (typeof ResizeObserver !== 'undefined') {
        this.ro = new ResizeObserver(this.invalidate)
        this.ro.observe(this.view.dom)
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
      this.dom?.svg.remove()
    }
  }

  destroy(): void {
    this.setActive(false)
  }

  readonly invalidate = (): void => {
    this.stale = true
    this.schedule()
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
    const { view } = this
    const host = view.dom.parentElement
    const win = view.dom.ownerDocument.defaultView
    if (!host || !win || !this.active) return
    const { svg, path, island, range } = (this.dom ??= this.create())
    if (svg.parentElement !== host) host.append(svg)
    const box = svg.getBoundingClientRect()
    const scale = box.width / PROBE_PX
    if (!(scale > 0)) return
    const hostTop = box.top - this.top * scale
    const vh = win.innerHeight
    // an edit repaints close to the window; scrolling then asks for a full window either side
    let margin = vh / 4
    if (!this.stale && this.painted) {
      const above = -hostTop - this.painted.top
      const below = this.painted.bottom - (vh - hostTop)
      if (above > vh / 4 && below > vh / 4) return
      margin = vh
    }
    this.stale = false
    const pageH = parseFloat(win.getComputedStyle(view.dom).getPropertyValue('--page-h')) || 0
    const band: Band = { top: -margin, bottom: vh + margin, slack: Math.max(vh, pageH * scale) }
    const top = (band.top - hostTop) / scale
    const byParent = new Map<Element, ParentInfo>()
    const places = new Map<Element, Place>()
    const parts: string[] = []
    const lightParts: string[] = []
    for (const text of textNodesInBand(view.dom, band)) {
      const parent = text.parentElement
      if (!parent) continue
      let info = byParent.get(parent)
      if (!info) {
        info = {
          m: this.faces.of(win.getComputedStyle(parent)),
          place: this.placeOf(parent, places),
        }
        byParent.set(parent, info)
      }
      const { m, place } = info
      const data = text.data
      for (let i = data.indexOf(' '); i !== -1; i = data.indexOf(' ', i + 1)) {
        range.setStart(text, i)
        range.setEnd(text, i + 1)
        const r = range.getBoundingClientRect()
        if (r.height === 0 || r.bottom < band.top || r.top > band.bottom) continue
        const cx = r.left + r.width / 2
        const cy = r.top + r.height * (m.baseline - m.rise)
        if (place.clip && !holds(place.clip, cx, cy)) continue
        ;(place.light ? lightParts : parts).push(
          circle(
            (cx - box.left) / scale,
            (cy - hostTop) / scale - top,
            (r.height * m.radius) / scale,
          ),
        )
      }
    }
    this.top = top
    this.painted = { top: band.top - hostTop, bottom: band.bottom - hostTop }
    svg.style.top = `${top}px`
    const d = parts.join('')
    if (path.getAttribute('d') !== d) path.setAttribute('d', d)
    const light = lightParts.join('')
    if (island.getAttribute('d') !== light) island.setAttribute('d', light)
  }

  private placeOf(el: Element, memo: Map<Element, Place>): Place {
    if (el === this.view.dom) return OPEN
    const known = memo.get(el)
    if (known) return known
    const up = el.parentElement ? this.placeOf(el.parentElement, memo) : OPEN
    const light = up.light || el.classList.contains(FILLED_BOX)
    let place = up
    if (el.matches(CLIPS)) place = { light, clip: cut(el.getBoundingClientRect(), up.clip) }
    else if (light !== up.light) place = { light, clip: up.clip }
    memo.set(el, place)
    return place
  }
}
