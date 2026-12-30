import { Extension } from '@tiptap/core'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import type { EditorView } from '@tiptap/pm/view'
import { insideFloatTable, isPageTurn } from './pagination-gaps'
import { pageReaderShadow, topPushAt, type PageCut } from '../pagination-cuts'
import type { FloatBox as MeasuredFloat } from '../pagination-types'
import { appliedFloatShift } from './layout-health'
import { TopLevelPositions } from './top-level-pos'
import {
  obstacleBounds,
  wrapperBoxes,
  wrapperObstacleFacts,
  type ObstacleFacts,
  type ObstacleShadow,
} from './obstacle-plan'
import type { PlanOf } from '../pagination-plan'

const key = new PluginKey<DecorationSet>('wrapObstacles')

/** node decorations carrying the measured gap of each displaced paragraph
 *  (inline styles on plain paragraphs do not survive ProseMirror redraws) */
export const WrapObstaclesExtension = Extension.create({
  name: 'wrapObstacles',
  addProseMirrorPlugins() {
    return [
      new Plugin<DecorationSet>({
        key,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, set) {
            const next = tr.getMeta(key) as DecorationSet | undefined
            return next ?? set.map(tr.mapping, tr.doc)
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

/** wrap rectangle in column coordinates (text clearance included) */
export interface ObstacleRect {
  left: number
  right: number
  top: number
  bottom: number
  /** wrapTopAndBottom band: a pushed paragraph keeps its space-before below it */
  band?: boolean
  /** placed on the page, not from an anchor paragraph (a header drawing
   *  reaching into the body, a page-placed frame): lines flow past it one by
   *  one (a float inside the paragraph), not the whole paragraph at one gap */
  perLine?: boolean
}

/** smallest free row (px) between bands worth laying paragraphs into */
const MIN_BAND_GAP = 4
/** Word lays no line, empty ones included, into a side gap under 0.25in (probe 2026-11-26) */
export const MIN_SIDE_GAP_PX = 24

export interface LinePlacement {
  top: number
  left: number
  right: number
}

/**
 * Word's per-line wrap rule (probes 2026-10-13): a line that crosses a
 * side-wrapped drawing takes the widest free gap of its column when the gap
 * holds the line's first word and is at least 0.25in wide (a 40pt gap took a
 * 25pt word, a 60pt gap refused a 90pt one, a 17.7pt gap refused "is"), else
 * it moves down to the bottom of the drawing that blocks it (not a whole-line
 * step) and tries again.
 */
export function placeLine(
  rects: readonly ObstacleRect[],
  top: number,
  lineH: number,
  colLeft: number,
  colRight: number,
  needW: number,
): LinePlacement {
  let y = top
  const need = Math.max(needW, MIN_SIDE_GAP_PX)
  for (let guard = 0; guard < 64; guard++) {
    const hit = rects.filter(
      (r) => r.top < y + lineH && r.bottom > y && r.right > colLeft && r.left < colRight,
    )
    if (hit.length === 0) return { top: y, left: colLeft, right: colRight }
    let best: [number, number] = [colLeft, colLeft]
    let cursor = colLeft
    for (const r of [...hit].sort((a, b) => a.left - b.left)) {
      if (r.left - cursor > best[1] - best[0]) best = [cursor, r.left]
      cursor = Math.max(cursor, r.right)
    }
    if (colRight - cursor > best[1] - best[0]) best = [cursor, colRight]
    if (best[1] - best[0] >= need) return { top: y, left: best[0], right: best[1] }
    y = Math.min(...hit.map((r) => r.bottom))
  }
  return { top: y, left: colLeft, right: colRight }
}

const SIDE_IMG_SEL = ['square', 'tight', 'through']
  .flatMap((w) => [`img.doc-inline-img--wrap-${w}-left`, `img.doc-inline-img--wrap-${w}-right`])
  .join(', ')

/** the float that holds a picture's room at the top of its paragraph (pictureRooms) */
const ROOM_CLASS = 'doc-pic-room'

const sideImagesOf = (el: HTMLElement): HTMLElement[] =>
  el.getElementsByTagName('img').length === 0
    ? []
    : Array.from(el.querySelectorAll<HTMLElement>(SIDE_IMG_SEL)).filter(
        (img) => !img.closest('.doc-textbox'),
      )

export interface FloatBox {
  side: 'left' | 'right'
  left: number
  right: number
  top: number
  bottom: number
}

/** CSS stacks a float against an earlier one its margin box meets (same side: pushed
 *  off its posOffset X; opposite side: pushed down); Word keeps the declared position
 *  (probe 2026-11-02, D1-D3), so such a picture takes the overlay route */
export function floatStacks(box: FloatBox, floats: readonly FloatBox[]): boolean {
  return floats.some(
    (f) =>
      f.top < box.bottom &&
      f.bottom > box.top &&
      (f.side === box.side || (f.left < box.right && f.right > box.left)),
  )
}

const sideOf = (img: HTMLElement): 'left' | 'right' =>
  img.className.includes('-right') ? 'right' : 'left'

function recordFloats(
  imgs: readonly HTMLElement[],
  rel: (r: DOMRect) => ObstacleRect,
  floats: FloatBox[],
): void {
  for (const img of imgs) {
    const r = rel(img.getBoundingClientRect())
    if (r.bottom <= r.top) continue
    const [l, rr, , bt] = distOf(img)
    const mt = parseFloat(getComputedStyle(img).marginTop) || 0
    floats.push({
      side: sideOf(img),
      left: r.left - l,
      right: r.right + rr,
      top: r.top - mt,
      bottom: r.bottom + bt,
    })
  }
}

const distOf = (el: HTMLElement): [number, number, number, number] => {
  const d = (el.dataset.wrapDist ?? '').split(' ').map(Number)
  return [d[0] || 0, d[1] || 0, d[2] || 0, d[3] || 0]
}

/** flow blocks whose lines wrap: paragraphs, headings (h1-h6), list items */
const isTextBlock = (el: Element): boolean =>
  el.tagName === 'P' || /^H[1-6]$/.test(el.tagName) || el.classList.contains('doc-li')

const px = (v: number): string => `${(Math.round(v * 10) / 10).toFixed(1)}px`

interface Write {
  el: HTMLElement
  style: Record<string, string>
  data: Record<string, string | undefined>
}

interface ParaSpec {
  el: HTMLElement
  base: [number, number, number]
  pad: [number, number, number]
}

/** per-line gap of a paragraph's first lines beside a header drawing */
interface FloatSpec {
  el: HTMLElement
  side: 'left' | 'right'
  width: number
  height: number
  /** flow px between the previous float of the paragraph (or its first line top) and this one */
  lead?: number
  /** keeps the paragraph's last lines off a picture of a later paragraph (reachAbove) */
  reach?: boolean
}

/** px of a line a picture's room may cover before the line gives way (two measured edges) */
const REACH_SLACK_PX = 1

const REACH_CLASS = 'doc-reach-float'

/** the lines of the paragraph above that give way to a picture, counted on its lines at full width */
export interface ReachSpan {
  /** lines that stay at full width */
  first: number
  /** lines the picture's room meets */
  covered: number
  /** the most lines the float runs over */
  most: number
}

/**
 * A side-wrapped picture is drawn where its offset and its turn put it, also
 * above its own paragraph (turned about its centre, or placed above its anchor
 * line), and the lines before it give way: a picture stood on end at offset 0
 * shortens the two lines above it. A float shortens only the lines after it,
 * so the paragraph above takes a float of its own over its last lines; `reach`
 * is how far the picture's room comes up past that paragraph's last line. The lines are counted at full width
 * (`fullLines`), so the answer does not move with the lines the float adds.
 * Narrowed lines hold less: the float then runs over the lines that makes
 * (reachLines), up to what the covered lines can come to at the width left
 * (`stretch`, full width over that width), so a word too long for the gap
 * cannot push it down without end.
 */
export function reachSpan(
  reach: number,
  lineH: number,
  fullLines: number,
  stretch: number,
): ReachSpan | null {
  if (!(reach > REACH_SLACK_PX) || !(lineH > 0) || fullLines < 1) return null
  const covered = Math.min(fullLines, Math.ceil((reach - REACH_SLACK_PX) / lineH))
  const most = Math.max(covered, Math.ceil(covered * Math.max(1, stretch)) + 1)
  return { first: fullLines - covered, covered, most }
}

/**
 * How many lines the float runs over so that the paragraph ends beside it:
 * `linesWith` lays the paragraph out with the float over that many lines and
 * answers how many lines the paragraph then has.
 */
export function reachLines(span: ReachSpan, linesWith: (lines: number) => number): number {
  let lines = span.covered
  for (let guard = 0; guard < 32 && lines < span.most; guard++) {
    const need = linesWith(lines) - span.first
    if (need <= lines) break
    lines = Math.min(span.most, need)
  }
  return lines
}

/**
 * What a paragraph holds apart from what a pass put into it (widgets): its
 * text with the formatting of its runs and its own attributes. Text of the
 * same length and in as many lines can still break at other words.
 */
export function contentSig(el: HTMLElement): string {
  const own = el.cloneNode(true) as HTMLElement
  for (const widget of Array.from(own.getElementsByClassName('ProseMirror-widget'))) widget.remove()
  let hash = 5381
  const add = (text: string) => {
    for (let i = 0; i < text.length; i++) hash = ((hash << 5) + hash + text.charCodeAt(i)) | 0
  }
  for (const attr of Array.from(own.attributes)) add(`${attr.name}=${attr.value};`)
  add(own.innerHTML)
  return (hash >>> 0).toString(36)
}

interface ReachFit {
  /** what the fit was measured for */
  sig: string
  floats: Array<{ side: 'left' | 'right'; width: number; lead: number; height: number }>
}

// the last fit of a paragraph: laid out again only when what it rests on changed
const reachFits = new WeakMap<HTMLElement, ReachFit>()

// paragraphs whose float sent their own last lines to the next page, with
// where they stood (pageSlot): there they keep their lines at full width, or
// the layout with the float and the one without take turns
const reachSplit = new WeakMap<HTMLElement, string>()

/** how far down its page a paragraph starts, and how much text it holds */
function pageSlot(el: HTMLElement, rel: (r: DOMRect) => ObstacleRect): string {
  let pageTop = 0
  for (let b = el.previousElementSibling; b; b = b.previousElementSibling) {
    if (b.classList.contains('page-gap')) {
      pageTop = rel(b.getBoundingClientRect()).bottom
      break
    }
    const inner = b.getElementsByClassName('page-gap-inline')
    if (inner.length) {
      pageTop = rel(inner[inner.length - 1].getBoundingClientRect()).bottom
      break
    }
  }
  return `${Math.round(rel(el.getBoundingClientRect()).top - pageTop)} ${el.textContent?.length ?? 0}`
}

/**
 * A reach float the paragraph's text no longer fills (the layout took lines
 * back since the pass that sized it) ends below the paragraph, where it pushes
 * the picture under it aside; measured there, the picture would ask for a
 * wider float still. It is cut back to the paragraph's last line before any
 * picture below is measured.
 */
function trimReach(el: HTMLElement, factor: number): void {
  const spans = Array.from(el.getElementsByClassName(REACH_CLASS)) as HTMLElement[]
  if (spans.length === 0) return
  const cs = getComputedStyle(el)
  const bottom =
    el.getBoundingClientRect().bottom -
    ((parseFloat(cs.borderBottomWidth) || 0) + (parseFloat(cs.paddingBottom) || 0)) * factor
  for (const s of spans) {
    if (parseFloat(s.style.width) === 0) continue
    const b = s.getBoundingClientRect()
    if (b.bottom > bottom - 0.5 * factor)
      s.style.height = px(Math.max(0, (bottom - b.top) / factor - 1))
  }
}

/** the room of a run picture as drawn: its box (turned) plus the wrap distances */
interface PictureRoom {
  side: 'left' | 'right'
  top: number
  /** the edge its text stops at */
  edge: number
  /** how far above its own paragraph the room starts */
  over: number
}

/**
 * The pictures of `el` drawn above it: only those meet the lines before it.
 * `raised` is how much higher this pass draws a picture than it stands now.
 */
function roomsAbove(
  el: HTMLElement,
  imgs: readonly HTMLElement[],
  rel: (r: DOMRect) => ObstacleRect,
  raised?: ReadonlyMap<HTMLElement, number>,
): PictureRoom[] {
  const cs = getComputedStyle(el)
  // where the layout has the paragraph: its glyph shift is display only
  const ownTop =
    rel(el.getBoundingClientRect()).top - (cs.position === 'relative' ? parseFloat(cs.top) || 0 : 0)
  const rooms: PictureRoom[] = []
  for (const img of imgs) {
    const b = rel(img.getBoundingClientRect())
    if (b.bottom <= b.top) continue
    const [l, r, t] = distOf(img)
    const side = sideOf(img)
    const top = b.top - (raised?.get(img) ?? 0) - t
    const over = ownTop - top
    if (!(over > REACH_SLACK_PX)) continue
    rooms.push({ side, top, edge: side === 'right' ? b.left - l : b.right + r, over })
  }
  return rooms
}

const BLOCK_PICTURE_SIDE = /\bimg-wrap-(?:square|tight|through)-(left|right)\b/

/**
 * The same for a picture in a paragraph of its own, which floats as a block:
 * its box holds the place and the picture inside is lifted over it by what a
 * turn or an offset above the anchor line adds.
 */
function blockPictureRoom(el: HTMLElement, rel: (r: DOMRect) => ObstacleRect): PictureRoom | null {
  if (!el.classList.contains('doc-protected-image')) return null
  const side = BLOCK_PICTURE_SIDE.exec(el.className)?.[1] as 'left' | 'right' | undefined
  const drawn = side ? el.querySelector('.doc-img-wrap') : null
  if (!side || !drawn) return null
  const box = rel(el.getBoundingClientRect())
  const b = rel(drawn.getBoundingClientRect())
  if (b.bottom <= b.top) return null
  const over = box.top - b.top
  if (!(over > REACH_SLACK_PX)) return null
  const cs = getComputedStyle(el)
  if (cs.float !== side) return null
  // the text-side margin of the float is its wrap distance
  const edge =
    side === 'right'
      ? Math.min(box.left, b.left) - (parseFloat(cs.marginLeft) || 0)
      : Math.max(box.right, b.right) + (parseFloat(cs.marginRight) || 0)
  return { side, top: b.top, edge, over }
}

/** runs writes to a paragraph's own DOM with ProseMirror's observer off */
type Quiet = <T>(write: () => T) => T

/**
 * The block before `el`, and whether a page turn stands between the two. A
 * page turn between two blocks is an element of its own (the gap widget); a
 * float-carry spacer is one too, but it is flow space on the page: the block
 * above it is met like any other, the spacer's height further up.
 */
export function blockBefore(el: Element): { above: Element | null; turn: boolean } {
  let above = el.previousElementSibling
  let turn = false
  while (above?.classList.contains('page-gap')) {
    if (isPageTurn(above)) turn = true
    above = above.previousElementSibling
  }
  return { above, turn }
}

/**
 * Gives the plain paragraphs above `el` the floats that keep their lines off
 * the pictures of `el` drawn above it (reachSpan). Paragraphs on an earlier
 * page, running over a page turn, with pictures or a wrap of their own, or
 * with lines of mixed heights stay as they are.
 *
 * The lines such a float adds can send `el` to the next page, where its
 * picture has nothing above it; taking the float back would bring `el` back
 * under the lines it covered. So a paragraph that already gave way keeps its
 * float across the page turn: `el` stays on the new page.
 */
function reachAbove(
  el: HTMLElement,
  rooms: readonly PictureRoom[],
  rel: (r: DOMRect) => ObstacleRect,
  factor: number,
  plain: ReadonlySet<Element>,
  lineFloats: FloatSpec[],
  quiet: Quiet,
): void {
  const before = blockBefore(el)
  let above = before.above
  if (before.turn) {
    if (
      above instanceof HTMLElement &&
      plain.has(above) &&
      above.getElementsByClassName(REACH_CLASS).length > 0
    ) {
      // as if `el` still stood under it, less the space between the two
      const space = Math.max(
        parseFloat(getComputedStyle(above).marginBottom) || 0,
        parseFloat(getComputedStyle(el).marginTop) || 0,
      )
      reachInto(above, rooms, rel, factor, lineFloats, quiet, space)
    }
    return
  }
  for (; above instanceof HTMLElement && plain.has(above); above = above.previousElementSibling) {
    if (!reachInto(above, rooms, rel, factor, lineFloats, quiet)) return
  }
}

/**
 * One paragraph of reachAbove; true when a picture's room comes up past its
 * first line too. `turnSpace` is set for the paragraph that ends the page
 * before: the pictures are taken as standing that far under its last line.
 */
function reachInto(
  el: HTMLElement,
  rooms: readonly PictureRoom[],
  rel: (r: DOMRect) => ObstacleRect,
  factor: number,
  lineFloats: FloatSpec[],
  quiet: Quiet,
  turnSpace?: number,
): boolean {
  if (reachSplit.has(el)) {
    if (reachSplit.get(el) === pageSlot(el, rel)) return false
    // it moved or changed since: the float may fit where it stands now
    reachSplit.delete(el)
  }
  const cs = getComputedStyle(el)
  const lineH = parseFloat(cs.lineHeight)
  if (!(lineH > 0)) return false
  // the glyph shift of the paragraph is display only (styles.css --doc-lead-shift):
  // lines give way by where the layout has them, like the picture's own place
  const shift = cs.position === 'relative' ? parseFloat(cs.top) || 0 : 0
  const r = rel(el.getBoundingClientRect())
  const edgeTop = (parseFloat(cs.borderTopWidth) || 0) + (parseFloat(cs.paddingTop) || 0)
  const edgeBottom = (parseFloat(cs.borderBottomWidth) || 0) + (parseFloat(cs.paddingBottom) || 0)
  const top = r.top - shift + edgeTop
  const bottom = r.bottom - shift - edgeBottom
  const left = r.left + (parseFloat(cs.borderLeftWidth) || 0) + (parseFloat(cs.paddingLeft) || 0)
  const right =
    r.right - (parseFloat(cs.borderRightWidth) || 0) - (parseFloat(cs.paddingRight) || 0)
  const reachOf = (o: PictureRoom): number =>
    turnSpace === undefined ? bottom - o.top : o.over - turnSpace
  const reaching = rooms.filter((o) => reachOf(o) > REACH_SLACK_PX)
  if (reaching.length === 0) return false
  const spans = Array.from(el.getElementsByClassName(REACH_CLASS)) as HTMLElement[]
  // a paragraph that runs over a page turn has its first lines on the page before
  if (el.getElementsByClassName('page-gap-inline').length) {
    if (spans.length) reachSplit.set(el, pageSlot(el, rel))
    return false
  }
  const linesNow = Math.round((bottom - top) / lineH)
  if (linesNow < 1 || Math.abs(linesNow * lineH - (bottom - top)) > lineH / 4) return false
  const sides: Array<{ side: 'left' | 'right'; width: number; reach: number; stretch: number }> = []
  for (const side of ['left', 'right'] as const) {
    // the picture that comes up furthest on this side
    const room = reaching.filter((o) => o.side === side).sort((a, b) => reachOf(b) - reachOf(a))[0]
    if (!room) continue
    const width = side === 'right' ? right - room.edge : room.edge - left
    const gap = right - left - width
    if (width <= 0 || gap < MIN_SIDE_GAP_PX) continue
    sides.push({ side, width, reach: reachOf(room), stretch: (right - left) / gap })
  }
  const sig = [
    contentSig(el),
    linesNow,
    Math.round(right - left),
    lineH,
    ...sides.flatMap((o) => [o.side, Math.round(o.width), Math.round(o.reach)]),
  ].join(' ')
  let fit = reachFits.get(el)
  if (!fit || fit.sig !== sig) {
    const lines = (): number =>
      Math.round((el.getBoundingClientRect().height / factor - edgeTop - edgeBottom) / lineH)
    fit = {
      sig,
      floats: quiet(() => {
        // the lines at full width: without the floats an earlier pass put here
        for (const s of spans) s.style.display = 'none'
        const fullLines = lines()
        const out: ReachFit['floats'] = []
        const probes: HTMLElement[] = []
        for (const o of sides) {
          const span = reachSpan(o.reach, lineH, fullLines, o.stretch)
          if (!span) continue
          // the float as the decoration will make it, to see what it does to the lines
          const lead = span.first * lineH
          const strut = document.createElement('span')
          strut.style.cssText = `float:${o.side};clear:${o.side};width:0;height:${px(lead)}`
          const box = document.createElement('span')
          box.style.cssText = `float:${o.side};clear:${o.side};width:${px(o.width)};height:0`
          el.insertBefore(box, el.firstChild)
          el.insertBefore(strut, box)
          probes.push(strut, box)
          // a pixel short of the last line's bottom: the float never reaches the next block
          const height = (n: number): number => n * lineH - 1
          const over = reachLines(span, (n) => {
            box.style.height = px(height(n))
            return lines()
          })
          box.style.height = px(height(over))
          out.push({ side: o.side, width: o.width, lead, height: height(over) })
        }
        for (const probe of probes) probe.remove()
        for (const s of spans) s.style.removeProperty('display')
        return out
      }),
    }
    reachFits.set(el, fit)
  }
  for (const f of fit.floats) {
    lineFloats.push({
      el,
      side: f.side,
      width: f.width,
      height: f.height,
      lead: f.lead > 0 ? f.lead : undefined,
      reach: true,
    })
  }
  return turnSpace === undefined && reaching.some((o) => o.top < top - REACH_SLACK_PX)
}

interface RoomSpec {
  el: HTMLElement
  /** the wrap class of the picture: the side it floats to and the gap its text keeps by default */
  wrap: string
  /** the picture's own inline style: its size, margins, turn and shape */
  style: string
  dist: string
  /** the paragraph's own padding above its first line, which the float starts under */
  pad: number
}

const WRAP_CLASS = /\bdoc-inline-img--wrap-(?:square|tight|through)-(?:left|right)\b/

/** breaks that end a line of the paragraph on its page; a page or column break sends the rest elsewhere */
const LINE_BREAK_NOT = ['ProseMirror-trailingBreak', 'doc-page-br', 'doc-col-br']

/** text, an in-line object or a line break of `el` stands before `img`: its anchor is not the start of the paragraph */
export function anchoredInside(el: HTMLElement, img: HTMLElement): boolean {
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, {
    // widgets (page turns with their header text, floats of an earlier pass) are no content
    acceptNode: (n) =>
      n instanceof HTMLElement && n.classList.contains('ProseMirror-widget')
        ? NodeFilter.FILTER_REJECT
        : NodeFilter.FILTER_ACCEPT,
  })
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (n === img) return false
    if (n.nodeType === Node.TEXT_NODE) {
      if ((n.nodeValue ?? '').trim()) return true
    } else if (
      n instanceof HTMLImageElement &&
      !n.classList.contains('ProseMirror-separator') &&
      !n.matches(SIDE_IMG_SEL)
    ) {
      return true
    } else if (
      n instanceof HTMLBRElement &&
      !LINE_BREAK_NOT.some((cls) => n.classList.contains(cls))
    ) {
      // the anchor stands on a later line of the paragraph
      return true
    }
  }
  return false
}

/**
 * The picture of `el` that is drawn from the top of its paragraph
 * (pictureRooms): the paragraph's one side-wrapped picture, placed by an
 * offset from its paragraph (data-para-y) and anchored inside the text.
 *
 * A paragraph with a second side-wrapped picture is left as it is: the floats
 * that would hold the two rooms at its top meet like any two floats (on one
 * side the second is pushed off its place, across the column it is pushed
 * down), and text would then run under a picture whose room stands elsewhere.
 */
export function pictureFromTop(el: HTMLElement, imgs: readonly HTMLElement[]): HTMLElement | null {
  if (!(el.tagName === 'P' || /^H[1-6]$/.test(el.tagName))) return null
  if (imgs.length !== 1) return null
  const img = imgs[0]
  if (img.dataset.paraY !== '1' || !WRAP_CLASS.test(img.className)) return null
  return anchoredInside(el, img) ? img : null
}

/**
 * A wrapped picture's vertical offset counts from the top of its paragraph,
 * and every line of the paragraph is laid around it, wherever in the
 * paragraph the anchor sits: anchored after two lines of text at offset 0,
 * the picture starts at the first line and the lines from there give way; the
 * same turned on end and at an angle. A float starts at the line of its
 * anchor and narrows only the lines from there on.
 *
 * So a picture anchored inside the text of its paragraph (pictureFromTop) is
 * drawn from the paragraph's top (styles.css [data-pic-top], at the offsets
 * it carries for the overlay), and the paragraph opens with a float of the
 * picture's own box: the same class and inline style, so it takes the room
 * the picture would take as the first thing in the paragraph. It is no img,
 * so it is no picture to anything that looks for the pictures of a page; the
 * paginator reads it by its class where it asks how far a paragraph's float
 * hangs below the paragraph (pagination-measure). Neither
 * depends on the lines of the paragraph or on where a page turn falls in it,
 * so there is nothing to settle. The mark sits on the paragraph, which a
 * picture redrawn after a drag still stands in: it is measured at its new
 * place at once. Returns how much higher the picture is drawn than it stands
 * now.
 *
 * Left as they are: pictures placed on the page or centred on their line
 * (no data-para-y), pictures that open their paragraph, and paragraphs with
 * more than one side-wrapped picture.
 */
function pictureRooms(
  el: HTMLElement,
  imgs: readonly HTMLElement[],
  rel: (r: DOMRect) => ObstacleRect,
  rooms: RoomSpec[],
): Map<HTMLElement, number> | undefined {
  const img = pictureFromTop(el, imgs)
  if (!img) return undefined
  const cs = getComputedStyle(el)
  // the float starts under the paragraph's own padding (a space before that is
  // laid out as padding, the space inside a border); so does the picture
  const pad = parseFloat(cs.paddingTop) || 0
  rooms.push({
    el,
    wrap: WRAP_CLASS.exec(img.className)![0],
    style: img.getAttribute('style') ?? '',
    dist: img.dataset.wrapDist ?? '',
    pad,
  })
  if (el.dataset.picTop === '1') return undefined
  // still a float at its anchor line: where it goes once it is drawn from the top
  const top = rel(el.getBoundingClientRect()).top + (parseFloat(cs.borderTopWidth) || 0) + pad
  // the glyph shift of the paragraph, which the picture does not ride
  const shift = cs.position === 'relative' ? parseFloat(cs.top) || 0 : 0
  const raised = new Map<HTMLElement, number>()
  const b = rel(img.getBoundingClientRect())
  if (b.bottom > b.top) {
    // a turned picture is drawn about the centre of its box
    const over = Math.max(0, (b.bottom - b.top - img.offsetHeight) / 2)
    const y = parseFloat(img.dataset.obsY ?? '') || 0
    raised.set(img, b.top + over - (top + y - shift))
  }
  return raised
}

/** header obstacles of a page (hfBodyObstacles): column px, y from the page's body top */
export type HeaderObstaclesOf = (pageIdx: number) => readonly ObstacleRect[]

/** a header obstacle in the frame the paragraphs are measured in: canvas px, as drawn */
export function seededHfObstacle(
  o: ObstacleRect,
  colLeftPm: number,
  bodyTop: number,
): ObstacleRect {
  return {
    left: o.left + colLeftPm,
    right: o.right + colLeftPm,
    top: o.top + bodyTop,
    bottom: o.bottom + bodyTop,
    perLine: true,
  }
}

/** wrapped boxes positioned on each page (pageBoxObstacles): pm px, y from the page's body top */
export type PageBoxObstacles = ReadonlyMap<number, readonly ObstacleRect[]>

/**
 * Word keeps a wrapped drawing placed against the page or margin at that
 * place on its anchor's page and lays every line of the page around it, the
 * lines above the anchor included. The anchor's page comes from the previous
 * pass's cuts, like the header obstacles. A wrapTopAndBottom box takes the
 * whole column width; pages laid out in columns are left alone.
 */
export function pageBoxObstacles(
  pm: HTMLElement,
  factor: number,
  cuts: readonly PageCut[],
  floats: readonly MeasuredFloat[],
  firstPagePush: number,
): Map<number, ObstacleRect[]> {
  const out = new Map<number, ObstacleRect[]>()
  let frame: { left: number; colLeft: number; colRight: number } | undefined
  cuts.forEach((cut, page) => {
    if (cut.regions) return
    for (const i of cut.boxes) {
      const f = floats[i]
      if (!f || !f.pageRelV || f.pinned || !f.el.isConnected) continue
      const band = f.el.dataset.pageBand === '1'
      if (!band && f.el.dataset.wrapSide !== '1') continue
      if (!frame) {
        const r = pm.getBoundingClientRect()
        const cs = getComputedStyle(pm)
        const colLeft = parseFloat(cs.paddingLeft) || 0
        frame = {
          left: r.left,
          colLeft,
          colRight: r.width / factor - (parseFloat(cs.paddingRight) || 0),
        }
      }
      const r = f.el.getBoundingClientRect()
      const [l, rr, t, b] = band ? [0, 0, 0, 0] : distOf(f.el)
      const push = f.pageRelFromPage ? (topPushAt(cuts, page) ?? firstPagePush) : 0
      const top = f.top - f.anchorTop - push
      const left = (r.left - frame.left) / factor
      const rect: ObstacleRect = band
        ? {
            left: frame.colLeft,
            right: frame.colRight,
            top,
            bottom: top + f.height,
            band: true,
            perLine: true,
          }
        : {
            left: left - l,
            right: left + r.width / factor + rr,
            top: top - t,
            bottom: top + f.height + b,
            perLine: true,
          }
      const list = out.get(page)
      if (list) list.push(rect)
      else out.set(page, [rect])
    }
  })
  return out
}

/**
 * Rows of obstacles no line fits beside: a band, or side-wrapped frames that
 * cover the column between them. Each row runs from an obstacle's top to the
 * first place a line fits again (placeLine), so a frame that leaves a gap
 * lower down blocks only the rows above the gap.
 */
export function blockedRows(
  rects: readonly ObstacleRect[],
  colLeft: number,
  colRight: number,
  lineH: number,
): ObstacleRect[] {
  const out: ObstacleRect[] = []
  for (const top of [...new Set(rects.map((o) => o.top))].sort((a, b) => a - b)) {
    const last = out[out.length - 1]
    if (last && top < last.bottom) continue
    const bottom = placeLine(rects, top, lineH, colLeft, colRight, 0).top
    if (bottom > top) out.push({ left: colLeft, right: colRight, top, bottom })
  }
  return out
}

/**
 * The bands a paragraph's later lines run into: those starting below its
 * first line (`from`) and above its last (`to`), merged where the row between
 * two holds no line.
 */
export function bandSpans(
  bands: readonly ObstacleRect[],
  from: number,
  to: number,
  lineH: number,
): Array<[number, number]> {
  const out: Array<[number, number]> = []
  for (const o of [...bands].sort((a, b) => a.top - b.top)) {
    if (o.top < from || o.top >= to || o.bottom <= o.top) continue
    const last = out[out.length - 1]
    if (last && o.top - last[1] < lineH) last[1] = Math.max(last[1], o.bottom)
    else out.push([o.top, o.bottom])
  }
  return out
}

/** what a pass seeded, to tell whether the next one would seed the same */
export const pageBoxObstaclesSig = (m: PageBoxObstacles): string =>
  Array.from(m, ([page, rects]) =>
    [page, ...rects.flatMap((r) => [r.left, r.right, r.top, r.bottom].map(Math.round))].join(','),
  ).join(';')

// last values written per element: a follow-up pass is only worth scheduling
// when this pass decided differently, not when it re-asserts a value another
// pre-measure pass (syncAnchorBands' strut drops) reset in between
const lastWritten = new WeakMap<HTMLElement, string>()

/**
 * Side-wrapped drawings of multi-drawing anchor paragraphs are absolutely
 * positioned boxes CSS never wraps around. Word treats every wrap rectangle
 * as an obstacle for every later line of the page: a heading under a photo
 * row flows into the free area beside a lower photo, empty paragraphs fill
 * the rows above a low photo row. This pass measures those rectangles (plus
 * the overlaid run pictures of paragraphs it already moved) and gives each
 * paragraph whose first line crosses one the measured gap as padding
 * (top = displacement, left/right = gap). Uniform per paragraph: later lines
 * keep the first line's gap. A page gap resets the obstacle set. Idempotent:
 * every value derives from undisplaced geometry (box offsets, paragraph
 * tops, first-word widths). Returns whether any write changed the layout.
 */
export function syncWrapObstacles(
  pm: HTMLElement,
  factor: number,
  view: EditorView,
  planOf?: PlanOf,
  /** I9 shadow sink: the model obstacles against the rendered boxes */
  shadow?: ObstacleShadow,
  /** blocks that open a page in the previous pass's cuts (pageLeadsOf) with
   *  their page index; the obstacle set is cleared in front of them */
  pageLeads: ReadonlyMap<Element, number> = new Map(),
  /** header drawings reaching into each page's body: seeded at every page start */
  headerObstaclesOf?: HeaderObstaclesOf,
  pageBoxes?: PageBoxObstacles,
  /** the page turns of an earlier pass stand in the DOM. Before the first
   *  layout a paragraph that will open a page still stands right under the
   *  one that ends the page before, whose lines its picture never meets */
  paged = true,
): boolean {
  const pmRect = pm.getBoundingClientRect()
  const rel = (r: DOMRect): ObstacleRect => ({
    left: (r.left - pmRect.left) / factor,
    right: (r.right - pmRect.left) / factor,
    top: (r.top - pmRect.top) / factor,
    bottom: (r.bottom - pmRect.top) / factor,
  })
  const writes: Write[] = []
  const paras: ParaSpec[] = []
  const lineFloats: FloatSpec[] = []
  let rects: ObstacleRect[] = []
  const floats: FloatBox[] = []
  // the canvas padding is the first page's margins; the header rectangles of
  // a page are column px from its body top (the gap widget's bottom edge)
  const pmCs = headerObstaclesOf || pageBoxes?.size ? getComputedStyle(pm) : null
  const colLeftPm = pmCs ? parseFloat(pmCs.paddingLeft) || 0 : 0
  const seedHeader = (pageIdx: number, bodyTop: number) => {
    for (const o of pageBoxes?.get(pageIdx) ?? [])
      rects.push({ ...o, top: o.top + bodyTop, bottom: o.bottom + bodyTop })
    if (!headerObstaclesOf) return
    for (const o of headerObstaclesOf(pageIdx)) rects.push(seededHfObstacle(o, colLeftPm, bodyTop))
  }
  const gapBottom = (el: Element | null): number | undefined => {
    if (!el) return undefined
    if (isPageTurn(el)) return rel(el.getBoundingClientRect()).bottom
    // a row / cell / line lead: the turn widget sits inside the straddling block
    const inner = Array.from(el.querySelectorAll('.page-gap-inline')).filter(isPageTurn).pop()
    return inner ? rel(inner.getBoundingClientRect()).bottom : undefined
  }
  // paragraphs this pass leaves in plain flow: a picture of a later paragraph
  // that is drawn above its own may move their last lines aside
  const plain = new Set<Element>()
  const observer = (view as unknown as { domObserver?: { stop(): void; start(): void } })
    .domObserver
  const quiet: Quiet = (write) => {
    observer?.stop()
    try {
      return write()
    } finally {
      observer?.start()
    }
  }
  // such a picture met before the first layout: the next pass has the page turns
  let unpaged = false
  const reachFrom = (el: HTMLElement, rooms: readonly PictureRoom[]) => {
    if (rooms.length === 0) return
    if (paged) reachAbove(el, rooms, rel, factor, plain, lineFloats, quiet)
    else unpaged = true
  }
  const rooms: RoomSpec[] = []
  const inFlow = (el: HTMLElement, imgs: readonly HTMLElement[]) => {
    recordFloats(imgs, rel, floats)
    if (imgs.length === 0) {
      plain.add(el)
      trimReach(el, factor)
      return
    }
    reachFrom(el, roomsAbove(el, imgs, rel, pictureRooms(el, imgs, rel, rooms)))
  }
  seedHeader(0, pmCs ? parseFloat(pmCs.paddingTop) || 0 : 0)
  // a float-carry spacer (page-gap-carry) is flow space on the last portion's
  // page, not a turn: it keeps the obstacles like any other spacer
  let domTurns = 0
  let cutTurns = 0
  // turns inside the previous block reset in front of this one (once, like pageLeadsOf)
  let innerTurnBefore = false
  // the turn counts only feed the pageReaderShadow diagnostic (reported below):
  // with the shadow off, the per-block .page-gap-inline scan is dead work
  const countTurns = pageReaderShadow.enabled
  for (const el of Array.from(pm.children) as HTMLElement[]) {
    if (el.classList.contains('page-gap')) {
      if (countTurns && isPageTurn(el) && !insideFloatTable(el)) {
        domTurns++
        // the gap's lead is the same block the inner turn would reset: one entry
        innerTurnBefore = false
      }
      continue
    }
    if (
      el.classList.contains('page-float-host') ||
      el.classList.contains('page-float-carry') ||
      el.classList.contains('page-repeat-header')
    ) {
      continue
    }
    if (countTurns) {
      if (innerTurnBefore) domTurns++
      innerTurnBefore = Array.from(el.querySelectorAll('.page-gap-inline')).some(
        (g) => isPageTurn(g) && !insideFloatTable(g),
      )
    }
    const leadPage = pageLeads.get(el)
    if (leadPage !== undefined) {
      if (countTurns) cutTurns++
      rects = []
      seedHeader(
        leadPage,
        gapBottom(el.previousElementSibling) ?? rel(el.getBoundingClientRect()).top,
      )
    }
    if (el.classList.contains('doc-protected-floating')) {
      if (el.classList.contains('doc-protected-pagepinned')) continue
      collectWrapper(el, rel, rects, writes, factor, planOf, shadow)
      continue
    }
    if (!isTextBlock(el)) {
      const room = blockPictureRoom(el, rel)
      if (room) reachFrom(el, [room])
      continue
    }
    const imgs = sideImagesOf(el)
    if (rects.length === 0 && el.dataset.obsMode !== '1' && !(imgs.length && floats.length)) {
      inFlow(el, imgs)
      continue
    }
    if (!placeParagraph(el, rel, rects, paras, lineFloats, factor, imgs, floats)) inFlow(el, imgs)
  }
  if (pageReaderShadow.enabled && domTurns !== cutTurns)
    pageReaderShadow.report('obstacleTurns', domTurns, cutTurns)
  let changed = unpaged
  for (const w of writes) {
    const sig = JSON.stringify([w.style, w.data])
    if (lastWritten.get(w.el) !== sig) {
      lastWritten.set(w.el, sig)
      changed = true
    }
    for (const [k, v] of Object.entries(w.style)) {
      if (w.el.style.getPropertyValue(k) === v) continue
      if (v) w.el.style.setProperty(k, v)
      else w.el.style.removeProperty(k)
    }
    for (const [k, v] of Object.entries(w.data)) {
      if (w.el.dataset[k] === v) continue
      if (v === undefined) delete w.el.dataset[k]
      else w.el.dataset[k] = v
    }
  }
  const positions = new TopLevelPositions(view)
  const decos: Decoration[] = []
  for (const p of paras) {
    const range = positions.of(p.el)
    if (!range) continue
    const style = `padding-top:${px(p.base[0] + p.pad[0])};padding-left:${px(p.base[1] + p.pad[1])};padding-right:${px(p.base[2] + p.pad[2])}`
    const base = p.base.map((v) => Math.round(v * 10) / 10).join(' ')
    decos.push(
      Decoration.node(
        range.from,
        range.to,
        { style, 'data-obs-mode': '1', 'data-obs-base': base },
        { key: `obs-${style}-${base}` },
      ),
    )
  }
  lineFloats.forEach((f, i) => {
    const range = positions.of(f.el)
    if (!range) return
    const box = `float:${f.side};width:${px(f.width)};height:${px(f.height)}`
    // a zero-width float lowers the box: a margin would shorten the lines above it
    const styles =
      f.lead === undefined
        ? [box]
        : [`float:${f.side};clear:${f.side};width:0;height:${px(f.lead)}`, `${box};clear:${f.side}`]
    for (const style of styles) {
      decos.push(
        Decoration.widget(
          range.from + 1,
          () => {
            const span = document.createElement('span')
            span.className = f.reach ? `doc-hf-wrap-float ${REACH_CLASS}` : 'doc-hf-wrap-float'
            span.contentEditable = 'false'
            span.style.cssText = style
            return span
          },
          {
            side: -1,
            // a reach float is one per side: where it starts and its style name it.
            // One that a pass cut back (trimReach) is fitted again in that pass and
            // then starts elsewhere or has another height: never the node kept here
            key: f.reach
              ? `reach-float-${px(f.lead ?? 0)}-${style}`
              : `hf-float-${f.lead === undefined ? '' : `${i}-`}${style}`,
          },
        ),
      )
    }
  })
  const roomsIn = new Map<HTMLElement, number>()
  for (const room of rooms) {
    const range = positions.of(room.el)
    if (!range) continue
    // which of its paragraph's rooms it is: typing before the picture keeps the float
    const nth = roomsIn.get(room.el) ?? 0
    roomsIn.set(room.el, nth + 1)
    if (nth === 0) {
      decos.push(
        room.pad > 0
          ? Decoration.node(
              range.from,
              range.to,
              { 'data-pic-top': '1', style: `--pic-top-pad:${px(room.pad)}` },
              { key: `pic-top-${px(room.pad)}` },
            )
          : Decoration.node(range.from, range.to, { 'data-pic-top': '1' }, { key: 'pic-top' }),
      )
    }
    decos.push(
      Decoration.widget(
        range.from + 1,
        () => {
          // the picture's class and style on a plain element: its box is laid out
          // like the picture's, and nothing that counts or picks the pictures of a
          // page (an img) finds a second one here
          const float = document.createElement('span')
          float.className = `${room.wrap} ${ROOM_CLASS}`
          float.setAttribute('aria-hidden', 'true')
          float.contentEditable = 'false'
          float.setAttribute('style', room.style)
          if (room.dist) float.dataset.wrapDist = room.dist
          return float
        },
        { side: -1, key: `pic-room-${nth}-${room.wrap}-${room.dist}-${room.style}` },
      ),
    )
  }
  const prev = key.getState(view.state)
  // the set hands its decorations back in document order, whatever order they were made in
  const keysOf = (all: readonly Decoration[]) => all.map(specKey).sort().join('|')
  const prevKeys = keysOf(prev ? prev.find() : [])
  const nextKeys = keysOf(decos)
  if (prevKeys !== nextKeys) {
    const next = DecorationSet.create(view.state.doc, decos)
    view.dispatch(view.state.tr.setMeta(key, next).setMeta('addToHistory', false))
    changed = true
  }
  return changed
}

const specKey = (d: Decoration): string => `${d.from}:${(d.spec as { key?: string }).key ?? ''}`

function collectWrapper(
  el: HTMLElement,
  rel: (r: DOMRect) => ObstacleRect,
  rects: ObstacleRect[],
  writes: Write[],
  factor: number,
  planOf?: PlanOf,
  shadow?: ObstacleShadow,
): void {
  const all = wrapperBoxes(el)
  const sides = all.filter((b) => b.dataset.wrapSide === '1')
  const data: Write['data'] = {}
  const wr = rel(el.getBoundingClientRect())
  const domTop = wr.top
  const facts = planOf
    ? wrapperObstacleFacts(el, planOf(el), wr.right - wr.left, factor)
    : undefined
  if (facts && shadow) shadowWrapper(el, facts, all, sides, wr, rel, shadow)
  dropWrapper(el, wr, rects, writes, factor)
  const sideCount = facts ? facts.sides.length : sides.length
  if (sideCount === 0) {
    if (el.dataset.obsBottom !== undefined) {
      writes.push({ el, style: {}, data: { obsBottom: undefined, obsMaxh: undefined } })
    }
    dropStrut(el, wr, rects, writes, factor)
    const bands = gapBandsOf(el, factor)
    if (!bands) {
      restoreBand(el, writes)
      return
    }
    for (const [a, b] of bands) {
      rects.push({
        left: wr.left,
        right: wr.right,
        top: wr.top + a,
        bottom: wr.top + b,
        band: true,
      })
    }
    collapseBand(el, rects, wr.top, rel, writes, factor)
    return
  }
  const wrTop = wr.top
  let bottom = 0
  let maxH = 0
  // the boxes' undisplaced rectangles: from the model when the block has a
  // plan (the rendered boxes are then the I9 shadow), else read off the DOM
  const boxRects = facts ? planBoxRects(facts, wr.left, domTop) : domBoxRects(sides, rel)
  const own = boxRects.map(({ r, dist: [l, rr, t, b] }) => ({
    left: r.left - l,
    right: r.right + rr,
    top: r.top - t,
    bottom: r.bottom + b,
  }))
  const allSides = facts ? facts.allSides : sides.length === all.length
  const bandKeep = facts ? facts.bandKeep : el.dataset.bandKeep === '1'
  const placed = bandKeep ? columnSpanRect(own, wr.left, wr.right) : own
  dropStrut(el, wr, rects, writes, factor, placed)
  rects.push(...placed)
  for (const { r } of boxRects) {
    bottom = Math.max(bottom, r.bottom - wrTop)
    maxH = Math.max(maxH, r.bottom - r.top)
  }
  // the page-turn rule applies when every drawing of the anchor is a side
  // wrap; a band-keep wrapper keeps its own overflow rule
  if (allSides && !bandKeep && bottom > 0) {
    data.obsBottom = px(bottom)
    data.obsMaxh = px(maxH)
  } else {
    data.obsBottom = undefined
    data.obsMaxh = undefined
  }
  writes.push({ el, style: {}, data })
  syncBand(el, allSides, rects, wrTop, rel, writes, factor)
}

/**
 * Shapes side by side that together span the column leave no room beside any
 * one of them: such a row blocks the column down to its tallest shape. Shapes
 * of the same anchor that leave a usable gap keep their own rectangles.
 */
export function columnSpanRect(
  own: readonly ObstacleRect[],
  left: number,
  right: number,
): ObstacleRect[] {
  const rows: ObstacleRect[][] = []
  for (const r of [...own].sort((a, b) => a.top - b.top)) {
    const row = rows[rows.length - 1]
    if (row && r.top < Math.max(...row.map((o) => o.bottom))) row.push(r)
    else rows.push([r])
  }
  return rows.flatMap((row) => {
    let edge = left
    for (const r of [...row].sort((a, b) => a.left - b.left)) {
      if (r.left - edge >= MIN_SIDE_GAP_PX) return row
      edge = Math.max(edge, r.right)
    }
    if (right - edge >= MIN_SIDE_GAP_PX) return row
    return [
      {
        left: Math.min(left, ...row.map((r) => r.left)),
        right: Math.max(right, ...row.map((r) => r.right)),
        top: row[0].top,
        bottom: Math.max(...row.map((r) => r.bottom)),
      },
    ]
  })
}

interface BoxRect {
  r: ObstacleRect
  dist: [number, number, number, number]
}

function planBoxRects(facts: ObstacleFacts, left: number, top: number): BoxRect[] {
  const out: BoxRect[] = []
  for (const b of facts.sides) {
    if (b.pageRelV || b.h === undefined || b.h <= 0) continue
    const o = obstacleBounds(b, b.h)
    out.push({
      r: { left: left + o.x, right: left + o.x + o.w, top: top + o.y, bottom: top + o.y + o.h },
      dist: b.dist,
    })
  }
  return out
}

function domBoxRects(sides: HTMLElement[], rel: (r: DOMRect) => ObstacleRect): BoxRect[] {
  const out: BoxRect[] = []
  for (const box of sides) {
    // a page-positioned box is not anchor-relative; the display shift
    // (syncFloatShifts, recomputed after every slicing) is not geometry
    if (box.dataset.pageRelV === '1') continue
    const r = rel(box.getBoundingClientRect())
    if (r.bottom <= r.top) continue
    const dy = appliedFloatShift(box)
    r.top -= dy
    r.bottom -= dy
    out.push({ r, dist: distOf(box) })
  }
  return out
}

const OBSTACLE_TOL = 0.5

/** I9 `obstacle`: the model's wrap rectangles against the rendered boxes (undisplaced) */
function shadowWrapper(
  el: HTMLElement,
  facts: ObstacleFacts,
  all: HTMLElement[],
  sides: HTMLElement[],
  wr: ObstacleRect,
  rel: (r: DOMRect) => ObstacleRect,
  shadow: ObstacleShadow,
): void {
  shadow.wrappers++
  const push = (cls: string, plan: unknown, scrape: unknown) =>
    shadow.diffs.push({ el, cls, plan, scrape })
  if (facts.sides.length !== sides.length) {
    push('obstacle.count', facts.sides.length, sides.length)
    return
  }
  if (facts.allSides !== (sides.length === all.length))
    push('obstacle.allSides', facts.allSides, sides.length === all.length)
  if (facts.bandKeep !== (el.dataset.bandKeep === '1'))
    push('obstacle.bandKeep', facts.bandKeep, el.dataset.bandKeep === '1')
  const bands = facts.bands.map(([a, b]) => `${a}:${b}`).join(' ')
  if (bands !== (el.dataset.bands ?? '')) push('obstacle.bands', bands, el.dataset.bands ?? '')
  const r1 = (n: number) => Math.round(n * 10) / 10
  facts.sides.forEach((b, i) => {
    const box = sides[i]
    const pageRelV = box.dataset.pageRelV === '1'
    if (b.pageRelV !== pageRelV) {
      push('obstacle.pageRelV', b.pageRelV, pageRelV)
      return
    }
    if (pageRelV) return
    shadow.boxes++
    const dist = distOf(box)
    if (b.dist.some((v, k) => Math.abs(v - dist[k]) > OBSTACLE_TOL))
      push('obstacle.dist', b.dist, dist)
    const r = rel(box.getBoundingClientRect())
    const dy = appliedFloatShift(box)
    const scrape = [r.left, r.top - dy, r.right, r.bottom - dy]
    if (b.h === undefined) {
      if (r.bottom - r.top > OBSTACLE_TOL) push('obstacle.height', undefined, r1(r.bottom - r.top))
      return
    }
    const o = obstacleBounds(b, b.h)
    const plan = [wr.left + o.x, wr.top + o.y, wr.left + o.x + o.w, wr.top + o.y + o.h]
    if (plan.some((v, k) => Math.abs(v - scrape[k]) > OBSTACLE_TOL))
      push('obstacle', plan.map(r1), scrape.map(r1))
  })
}

/**
 * A union band (data-band: the row's gaps are slivers) reserves the whole
 * band as flow height, which also pushes the paragraphs that Word lays in
 * the free rows above the drawings. With the drawings tracked as obstacles
 * the band collapses to the anchor line, but only for a lone wrapper whose
 * band region is followed by plain paragraphs (tables and further anchors
 * keep the band route and the anchor-run layout of syncAnchorBands).
 */
function syncBand(
  el: HTMLElement,
  allSides: boolean,
  // every obstacle of the page so far, the wrapper's own boxes included
  rects: ObstacleRect[],
  wrTop: number,
  rel: (r: DOMRect) => ObstacleRect,
  writes: Write[],
  factor: number,
): void {
  const band = Math.round(parseFloat(el.dataset.band ?? '0') || 0)
  if (
    !allSides ||
    band <= 0 ||
    el.dataset.bandKeep === '1' ||
    el.dataset.bandBeside === '1' ||
    el.dataset.bandAdj !== undefined ||
    isWrapper(el.previousElementSibling) ||
    isWrapper(el.nextElementSibling)
  ) {
    restoreBand(el, writes)
    return
  }
  const line = lineOf(el, factor)
  if (line <= 0 || !plainFlowWithinBand(el, line, band, [], factor)) {
    restoreBand(el, writes)
    return
  }
  collapseBand(el, rects, wrTop, rel, writes, factor)
}

/** the wrapper's band collapses to its anchor line (the drawings are tracked
 *  as obstacles); the line sits beside its drawings when any gap is left
 *  (probe: a V=0 picture shifts it sideways), else below the blocking one */
function collapseBand(
  el: HTMLElement,
  rects: ObstacleRect[],
  wrTop: number,
  rel: (r: DOMRect) => ObstacleRect,
  writes: Write[],
  factor: number,
): void {
  const strut = strutOf(el)
  const line = lineOf(el, factor)
  if (!strut || line <= 0) {
    restoreBand(el, writes)
    return
  }
  const wr = rel(el.getBoundingClientRect())
  const lineTop =
    wrTop + (strut.getBoundingClientRect().top - el.getBoundingClientRect().top) / factor
  const drop = placeLine(rects, lineTop, line, wr.left, wr.right, 0).top - lineTop
  writes.push({ el, style: { 'min-height': px(line + drop) }, data: { obsBand: '1' } })
  writes.push({
    el: strut,
    style: { 'padding-top': drop > 0.5 ? px(drop) : '' },
    data: { obsDrop: drop > 0.5 ? px(drop) : undefined },
  })
}

/**
 * Walks the blocks after a band wrapper until the flow has passed the band:
 * only plain paragraphs (or further anchors) may lie there, a table keeps the
 * band route (its rows cannot be displaced). `bands` (wrapper-relative,
 * merged) simulate the pushes so a table that lands below them still passes.
 */
function plainFlowWithinBand(
  el: HTMLElement,
  line: number,
  band: number,
  bands: ReadonlyArray<readonly [number, number]>,
  factor: number,
): boolean {
  let acc = line
  for (
    let sib = el.nextElementSibling as HTMLElement | null;
    sib && acc < band;
    sib = sib.nextElementSibling as HTMLElement | null
  ) {
    if (sib.classList.contains('page-gap') || sib.classList.contains('page-float-host')) continue
    const sibStrut = isWrapper(sib) ? strutOf(sib) : null
    if (!isTextBlock(sib) && !sibStrut) return false
    const cs = getComputedStyle(sib)
    if (bands.length === 0) {
      acc +=
        (sibStrut ?? sib).getBoundingClientRect().height / factor +
        (parseFloat(cs.marginTop) || 0) +
        (parseFloat(cs.marginBottom) || 0)
      continue
    }
    // undisplaced geometry: this pass's own pushes come off again
    const applied = sibStrut
      ? parseFloat(sib.dataset.obsWrapDrop ?? '') || 0
      : sib.dataset.obsMode === '1'
        ? (parseFloat(cs.paddingTop) || 0) -
          (Number((sib.dataset.obsBase ?? '').split(' ')[0]) || 0)
        : 0
    const mt = (parseFloat(cs.marginTop) || 0) - (sibStrut ? applied : 0)
    const h =
      (sibStrut ?? sib).getBoundingClientRect().height / factor -
      (sibStrut ? parseFloat(sibStrut.style.paddingTop) || 0 : applied)
    let top = acc + mt
    for (const [a, b] of bands) if (a < top + h && b > top) top = b + mt
    acc = top + h + (parseFloat(cs.marginBottom) || 0)
  }
  return true
}

/**
 * Word lays the paragraphs after a wrapTopAndBottom anchor into the free rows
 * its bands leave (a stat-tile row above a title bar: three small paragraphs
 * fit between them); the union band would push them all below. The merged
 * band intervals (wrapper-relative px) when a usable gap exists and the band
 * region is followed by plain flow; null keeps the band route.
 */
function gapBandsOf(el: HTMLElement, factor: number): Array<[number, number]> | null {
  if (
    el.dataset.bandKeep === '1' ||
    el.dataset.bandBeside === '1' ||
    el.dataset.bandAdj !== undefined ||
    isWrapper(el.previousElementSibling) ||
    isWrapper(el.nextElementSibling)
  ) {
    return null
  }
  const band = Math.round(parseFloat(el.dataset.band ?? '0') || 0)
  if (band <= 0) return null
  const line = lineOf(el, factor)
  if (line <= 0) return null
  const merged = bandGapRows(
    (el.dataset.bands ?? '').split(' ').map((s) => s.split(':').map(Number) as [number, number]),
    line,
  )
  return merged && plainFlowWithinBand(el, line, band, merged, factor) ? merged : null
}

/**
 * Merged wrapTopAndBottom band intervals (anchor-relative px) when they leave
 * a free row of at least MIN_BAND_GAP below the anchor line or between two
 * bands; null when the union band already describes the flow exclusion.
 */
export function bandGapRows(
  bands: ReadonlyArray<readonly [number, number]>,
  line: number,
): Array<[number, number]> | null {
  const sorted = bands
    .filter(([a, b]) => Number.isFinite(a) && Number.isFinite(b) && b > a)
    .sort((a, b) => a[0] - b[0])
  const merged: Array<[number, number]> = []
  for (const [a, b] of sorted) {
    const last = merged[merged.length - 1]
    if (last && a <= last[1]) last[1] = Math.max(last[1], b)
    else merged.push([a, b])
  }
  if (merged.length === 0) return null
  let gap = merged[0][0] - line
  for (let i = 1; i < merged.length; i++) gap = Math.max(gap, merged[i][0] - merged[i - 1][1])
  return gap >= MIN_BAND_GAP ? merged : null
}

/**
 * An anchor paragraph whose own line falls into an EARLIER wrapper's band
 * moves whole below it in Word, drawings included (they hang from the
 * paragraph's actual top), so the push goes on the wrapper's margin rather
 * than the strut. Idempotent via the recorded drop and inline base.
 */
function dropWrapper(
  el: HTMLElement,
  wr: ObstacleRect,
  rects: ObstacleRect[],
  writes: Write[],
  factor: number,
): void {
  const bands = rects.filter((r) => r.band)
  const applied = parseFloat(el.dataset.obsWrapDrop ?? '') || 0
  if (bands.length === 0 && !applied) return
  const strut = strutOf(el)
  const line = lineOf(el, factor)
  let drop = 0
  if (strut && line > 0 && bands.length) {
    const lineTop =
      wr.top -
      applied +
      (strut.getBoundingClientRect().top - el.getBoundingClientRect().top) / factor
    drop = placeLine(bands, lineTop, line, wr.left, wr.right, 0).top - lineTop
  }
  if (drop > 0.5) {
    const base =
      el.dataset.obsWrapBase !== undefined ? el.dataset.obsWrapBase : el.style.marginTop || ''
    const baseMt = parseFloat(base) || 0
    writes.push({
      el,
      style: { 'margin-top': px(baseMt + drop) },
      data: { obsWrapDrop: px(drop), obsWrapBase: base },
    })
    wr.top -= applied - drop
    wr.bottom -= applied - drop
  } else if (applied) {
    writes.push({
      el,
      style: { 'margin-top': el.dataset.obsWrapBase || '' },
      data: { obsWrapDrop: undefined, obsWrapBase: undefined },
    })
    wr.top -= applied
    wr.bottom -= applied
  }
}

const strutOf = (el: HTMLElement): HTMLElement | null =>
  el.querySelector<HTMLElement>(':scope > .doc-anchor-strut, :scope > .doc-textbox-stray')

/** the anchor line's height (px) without a drop pad written by an earlier pass */
const lineOf = (el: HTMLElement, factor: number): number => {
  const strut = strutOf(el)
  if (!strut) return 0
  return strut.getBoundingClientRect().height / factor - (parseFloat(strut.style.paddingTop) || 0)
}

/**
 * The anchor paragraph's own line against EARLIER obstacles: it stays where
 * any gap is left (an empty line fits anywhere) and drops to the blocking
 * drawing's bottom otherwise. Only a drop this pass decided is written (or
 * cleared), so syncAnchorBands' own band drops stay untouched.
 */
function dropStrut(
  el: HTMLElement,
  wr: ObstacleRect,
  rects: ObstacleRect[],
  writes: Write[],
  factor: number,
  own: readonly ObstacleRect[] = [],
): void {
  const strut = strutOf(el)
  if (!strut) return
  const strutPad = parseFloat(strut.style.paddingTop) || 0
  const ownPad = strut.dataset.obsDrop !== undefined
  const line = strut.getBoundingClientRect().height / factor - strutPad
  if (line <= 0) return
  const lineTop =
    wr.top + (strut.getBoundingClientRect().top - el.getBoundingClientRect().top) / factor
  if (strut.classList.contains('doc-textbox-stray')) {
    placeStray(strut, wr, lineTop, line, own.length ? [...rects, ...own] : rects, writes, factor)
    return
  }
  const drop = rects.length
    ? placeLine(rects, lineTop, line, wr.left, wr.right, 0).top - lineTop
    : 0
  if (drop > 0.5) {
    writes.push({ el: strut, style: { 'padding-top': px(drop) }, data: { obsDrop: px(drop) } })
  } else if (ownPad) {
    writes.push({ el: strut, style: { 'padding-top': '' }, data: { obsDrop: undefined } })
  }
}

/**
 * The anchor paragraph's own text wraps like any other paragraph: its first
 * line takes the gap beside the drawings that cross it, the paragraph's own
 * included, or starts below them (placeLine); later lines keep that gap.
 */
function placeStray(
  strut: HTMLElement,
  wr: ObstacleRect,
  top: number,
  height: number,
  rects: readonly ObstacleRect[],
  writes: Write[],
  factor: number,
): void {
  const cs = getComputedStyle(strut)
  const sided = strut.dataset.obsSide !== undefined
  const stored = (strut.dataset.obsSide ?? '').split(' ').map(Number)
  const base =
    sided && stored.length >= 2 && stored.slice(0, 2).every(Number.isFinite)
      ? stored.slice(0, 2)
      : [parseFloat(cs.paddingLeft) || 0, parseFloat(cs.paddingRight) || 0]
  const box = strut.getBoundingClientRect()
  const elLeft = wr.left + (box.left - strut.parentElement!.getBoundingClientRect().left) / factor
  const colLeft = elLeft + base[0]
  const colRight = elLeft + box.width / factor - base[1]
  const colW = colRight - colLeft
  // narrowed text is taller: the wrap is decided on the height it had at full
  // width, measured again in this pass once that width changed, since a later
  // pass may never come (FollowUpChain)
  const fullH = strayFullHeight(sided, stored, colW, height, () =>
    measureAtFullWidth(strut, base, factor),
  )
  // a top pad without this pass's mark keeps the text below the paragraph's
  // own band (syncAnchorBands): the text starts under it and the pad stays
  const hadDrop = strut.dataset.obsDrop !== undefined
  const bandPad = hadDrop ? 0 : parseFloat(strut.style.paddingTop) || 0
  const lh = parseFloat(cs.lineHeight)
  const lineH = Number.isFinite(lh) && lh > 0 ? Math.min(lh, height) : height
  const needW =
    firstWord(strut)
      .flatMap((word) => Array.from(word.getClientRects()))
      .reduce((w, r) => w + r.width, 0) / factor
  const start = top + bandPad
  const p = strayPlacement(rects, start, lineH, fullH, colLeft, colRight, needW)
  // under a band pad the text is not moved again: a placement further down
  // would pair a gap of lower rows with text that stays where it is
  const at = bandPad > 0 && p.top - start > 0.5 ? { top, left: colLeft, right: colRight } : p
  const drop = bandPad > 0 ? 0 : at.top - top
  const pad = [at.left - colLeft, colRight - at.right]
  const write = strayWrite(drop, pad, base, hadDrop, sided, [fullH, colW])
  if (write) writes.push({ el: strut, ...write })
}

/** The anchor text's height at full width: stored while that width holds, measured otherwise */
export function strayFullHeight(
  sided: boolean,
  stored: readonly number[],
  colW: number,
  height: number,
  measure: () => number,
): number {
  if (!sided) return height
  return stored[2] > 0 && Math.abs(stored[3] - colW) < 1 ? stored[2] : measure()
}

/** The text's height with its side pads put back to `base`, leaving its inline style as it was */
export function measureAtFullWidth(
  strut: HTMLElement,
  base: readonly number[],
  factor: number,
): number {
  const { paddingLeft, paddingRight } = strut.style
  strut.style.paddingLeft = `${base[0]}px`
  strut.style.paddingRight = `${base[1]}px`
  const h =
    strut.getBoundingClientRect().height / factor - (parseFloat(strut.style.paddingTop) || 0)
  strut.style.paddingLeft = paddingLeft
  strut.style.paddingRight = paddingRight
  return h
}

/**
 * What a placement writes on the anchor paragraph's text. The top pad is
 * touched only for a drop decided here, or to take one back: a pad that
 * keeps the line below the paragraph's own band (syncAnchorBands) stays.
 */
export function strayWrite(
  drop: number,
  pad: readonly number[],
  base: readonly number[],
  hadDrop: boolean,
  sided: boolean,
  measured: readonly number[] = [0, 0],
): Pick<Write, 'style' | 'data'> | null {
  const dropped = drop > 0.5
  const narrowed = pad[0] > 0.5 || pad[1] > 0.5
  if (!dropped && !narrowed && !sided && !hadDrop) return null
  const side = (k: number): string => (narrowed ? px(base[k] + pad[k]) : base[k] ? px(base[k]) : '')
  return {
    style: {
      ...(dropped ? { 'padding-top': px(drop) } : hadDrop ? { 'padding-top': '' } : {}),
      ...(narrowed || sided ? { 'padding-left': side(0), 'padding-right': side(1) } : {}),
    },
    data: {
      obsDrop: dropped ? px(drop) : undefined,
      obsSide: narrowed
        ? [...base, ...measured].map((v) => Math.round(v * 10) / 10).join(' ')
        : undefined,
    },
  }
}

/**
 * Where a block of text of `height` goes: its first line decides the drop,
 * and the block takes the gap that stays clear down its whole height when
 * there is one, so no later line runs under a drawing that starts lower.
 */
export function strayPlacement(
  rects: readonly ObstacleRect[],
  top: number,
  lineH: number,
  height: number,
  colLeft: number,
  colRight: number,
  needW: number,
): { top: number; left: number; right: number } {
  const first = placeLine(rects, top, lineH, colLeft, colRight, needW)
  const whole = placeLine(rects, first.top, height, colLeft, colRight, needW)
  return whole.top === first.top ? whole : first
}

function restoreBand(el: HTMLElement, writes: Write[]): void {
  if (el.dataset.obsBand !== '1') return
  const band = Math.round(parseFloat(el.dataset.band ?? '0') || 0)
  writes.push({
    el,
    style: { 'min-height': band > 0 ? `${band}px` : '' },
    data: { obsBand: undefined },
  })
}

const isWrapper = (el: Element | null): boolean =>
  !!el &&
  el.classList.contains('doc-protected-floating') &&
  !el.classList.contains('doc-protected-pagepinned')

/** the first word's fragments; an inline page gap splits its text node in two */
export function firstWord(el: HTMLElement): Range[] {
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, {
    acceptNode: (n) =>
      n.parentElement?.closest('.doc-textbox, .doc-anchor-strut, .page-gap')
        ? NodeFilter.FILTER_REJECT
        : NodeFilter.FILTER_ACCEPT,
  })
  const out: Range[] = []
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    const text = node.nodeValue ?? ''
    const m = out.length ? /^()(\S*)/.exec(text) : /^(\s*)(\S+)/.exec(text)
    if (!m) continue
    if (m[2]) {
      const range = document.createRange()
      range.setStart(node, m[1].length)
      range.setEnd(node, m[1].length + m[2].length)
      out.push(range)
    }
    if (m[1].length + m[2].length < text.length) break
  }
  return out
}

function placeParagraph(
  el: HTMLElement,
  rel: (r: DOMRect) => ObstacleRect,
  rects: ObstacleRect[],
  paras: ParaSpec[],
  lineFloats: FloatSpec[],
  factor: number,
  imgs: readonly HTMLElement[],
  floats: readonly FloatBox[],
): boolean {
  const cs = getComputedStyle(el)
  // base = the paragraph's own padding before this pass added to it
  let base = (el.dataset.obsBase ?? '').split(' ').map(Number)
  if (el.dataset.obsMode !== '1' || base.length !== 3 || base.some((v) => !Number.isFinite(v))) {
    base = [
      parseFloat(cs.paddingTop) || 0,
      parseFloat(cs.paddingLeft) || 0,
      parseFloat(cs.paddingRight) || 0,
    ]
  }
  const applied = el.dataset.obsMode === '1' ? (parseFloat(cs.paddingTop) || 0) - base[0] : 0
  const r = rel(el.getBoundingClientRect())
  const border = [
    parseFloat(cs.borderTopWidth) || 0,
    parseFloat(cs.borderLeftWidth) || 0,
    parseFloat(cs.borderRightWidth) || 0,
  ]
  const top = r.top + border[0] + base[0]
  const colLeft = r.left + border[1] + base[1]
  const colRight = r.right - border[2] - base[2]
  const lh = parseFloat(cs.lineHeight)
  const lineH =
    Number.isFinite(lh) && lh > 0
      ? lh
      : Math.max(1, r.bottom - r.top - applied - base[0] - border[0])
  const hits = rects.filter(
    (o) => o.top < top + lineH && o.bottom > top && o.right > colLeft && o.left < colRight,
  )
  const external = hits.length > 0
  // a paragraph that starts above page-placed frames and runs into them
  // resumes below them: a column-wide float inside the paragraph, lowered to
  // the frames (lines beside a frame that leaves a gap stay as they are)
  if (!external && imgs.length === 0) {
    const spans = bandSpans(
      blockedRows(
        rects.filter((o) => o.perLine && o.right > colLeft && o.left < colRight),
        colLeft,
        colRight,
        lineH,
      ),
      top + lineH,
      // the last line's bottom, less a pixel: only a line box that really
      // overlaps the frames is moved below them, and with it the paragraph's
      // end, so the float never reaches into the next block
      r.bottom - (parseFloat(cs.borderBottomWidth) || 0) - (parseFloat(cs.paddingBottom) || 0) - 1,
      lineH,
    )
    let from = top
    for (const [a, b] of spans) {
      lineFloats.push({
        el,
        side: 'left',
        width: colRight - colLeft,
        height: b - a,
        lead: a - from,
      })
      from = b
    }
    return spans.length > 0
  }
  // summed fragment widths: layout-independent even when an earlier pass
  // left the word broken across lines in a too-narrow gap
  const needW =
    firstWord(el)
      .flatMap((word) => Array.from(word.getClientRects()))
      .reduce((w, r) => w + r.width, 0) / factor
  // the paragraph's own run pictures become overlays at their anchor offsets
  // (data-obs-mode CSS); their rectangles join the obstacle set from here on
  const marginLeft = parseFloat(cs.getPropertyValue('--doc-margin-left')) || 0
  const marginRight = parseFloat(cs.getPropertyValue('--doc-margin-right')) || 0
  // a column-relative X measures from the column edge, outside the paragraph's
  // start indent (margin) and list padding (WT L400)
  const colEdge = r.left - (cs.direction === 'rtl' ? 0 : parseFloat(cs.marginLeft) || 0) + border[1]
  const own: ObstacleRect[] = []
  let stacked = false
  for (const img of imgs) {
    const b = img.getBoundingClientRect()
    if (b.height <= 0) continue
    const w = b.width / factor
    const h = b.height / factor
    const x = parseFloat(img.dataset.obsX ?? '')
    // a posOffset X keeps the picture on the paper (probe 2026-11-02, C3)
    const left = Number.isFinite(x)
      ? Math.max(
          colEdge - marginLeft,
          Math.min(
            colEdge + x - (img.dataset.obsXFrom === 'page' ? marginLeft : 0),
            r.right - border[2] + marginRight - w,
          ),
        )
      : sideOf(img) === 'right'
        ? colRight - w
        : colLeft
    const y = top + (parseFloat(img.dataset.obsY ?? '') || 0)
    const [l, rr, t, bt] = distOf(img)
    const rect = { left: left - l, right: left + w + rr, top: y - t, bottom: y + h + bt }
    own.push(rect)
    // as a float its margin box would start at the line top
    if (floatStacks({ side: sideOf(img), ...rect, top: Math.min(top, rect.top) }, floats))
      stacked = true
  }
  if (!external && !stacked) return false
  const all = own.length ? [...rects, ...own] : rects
  const p = placeLine(all, top, lineH, colLeft, colRight, needW)
  rects.push(...own)
  // beside a header drawing the lines flow one by one: a float of the gap's
  // complement, as tall as the drawing reaches, inside the paragraph; capped
  // at the paragraph so it does not spill into the next block's lines (which
  // take their own float when the drawing still crosses them)
  if (!own.length && p.top === top && hits.every((o) => o.perLine)) {
    const side = p.left > colLeft ? 'left' : p.right < colRight ? 'right' : null
    if (side) {
      const paraBottom = r.bottom - (parseFloat(cs.borderBottomWidth) || 0)
      const height = Math.min(Math.max(...hits.map((o) => o.bottom)), paraBottom) - top
      const width = side === 'left' ? p.left - colLeft : colRight - p.right
      lineFloats.push({ el, side, width, height })
      return true
    }
  }
  // a band pushes the paragraph whole: its space-before reopens below the band
  // (probe: 3.75pt before + 8pt line landed 11.75pt under the band bottom)
  const bandHit = rects.some(
    (o) =>
      o.band && o.top < top + lineH && o.bottom > top && o.right > colLeft && o.left < colRight,
  )
  const padTop = p.top - top + (bandHit && p.top - top > 0.5 ? parseFloat(cs.marginTop) || 0 : 0)
  paras.push({
    el,
    base: [base[0], base[1], base[2]],
    pad: [padTop, p.left - colLeft, colRight - p.right],
  })
  return true
}
