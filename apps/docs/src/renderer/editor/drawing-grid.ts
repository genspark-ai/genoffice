/**
 * The drawing grid of Format > Document > Document Grid > Drawing Grid:
 * what View > Gridlines draws and what a dragged picture, shape or text box
 * snaps to. The grid starts over on every page, at the page's margin corner
 * or at its own origin from the page's corner. Where the canvas shows no
 * sheets (Web and Draft views) it runs down the canvas from the first page.
 */
import type { DrawingGrid } from '@genoffice/docx-engine'
import { latestPageBoxes, onPageBoxes, pageBoxAt, type PageBox } from './page-boxes'

const TWIPS_PER_PX = 15
/** an eighth of an inch: the spacing a file without one is drawn with */
export const DEFAULT_GRID_SPACING_TWIPS = 180
export const DEFAULT_GRID_DISPLAY_EVERY = 2
export const DEFAULT_GRID_ORIGIN_TWIPS = { horizontal: 1800, vertical: 1440 }
const MIN_SPACING_TWIPS = 15
const SNAP_KEY = 'aidocs.snapToDrawingGrid'
const SNAP_OBJECTS_KEY = 'aidocs.snapToObjects'
/** how near a side has to come to another object's side to take it, in px of the page */
const OBJECT_SNAP_PX = 6
const OBJECTS =
  '.doc-protected .doc-textbox, .doc-img-wrap, img.doc-inline-img, .doc-chart-canvas svg'

export interface GridGeometry {
  /** px between grid points */
  stepX: number
  stepY: number
  /** a vertical gridline every n horizontal steps; 0 draws none */
  everyX: number
  /** a horizontal gridline every n vertical steps */
  everyY: number
  /** px from the page edge, when the grid does not start at the margins */
  origin: { x: number; y: number } | null
}

const spacingOf = (twips: number | undefined): number =>
  (twips !== undefined && twips >= MIN_SPACING_TWIPS ? twips : DEFAULT_GRID_SPACING_TWIPS) /
  TWIPS_PER_PX

export function gridGeometry(grid: DrawingGrid | null | undefined): GridGeometry {
  return {
    stepX: spacingOf(grid?.horizontalSpacing),
    stepY: spacingOf(grid?.verticalSpacing),
    everyX: Math.max(0, grid?.displayHorizontalEvery ?? DEFAULT_GRID_DISPLAY_EVERY),
    // horizontal lines have no off state of their own
    everyY: Math.max(1, grid?.displayVerticalEvery ?? DEFAULT_GRID_DISPLAY_EVERY),
    origin: grid?.ownOrigin
      ? {
          x: (grid.horizontalOrigin ?? 0) / TWIPS_PER_PX,
          y: (grid.verticalOrigin ?? 0) / TWIPS_PER_PX,
        }
      : null,
  }
}

const px = (n: number) => `${Math.round(n * 1000) / 1000}px`

/** the declarations View > Gridlines reads for a document that states a grid */
export function gridlinesCss(grid: DrawingGrid | null | undefined): string {
  if (!grid) return ''
  const g = gridGeometry(grid)
  return [
    `--docs-grid-x:${px(g.stepX * Math.max(1, g.everyX))}`,
    `--docs-grid-y:${px(g.stepY * g.everyY)}`,
    ...(g.everyX === 0 ? ['--docs-grid-columns:none'] : []),
    ...(g.origin
      ? ['--docs-grid-box:padding-box', `--docs-grid-at:${px(g.origin.x)} ${px(g.origin.y)}`]
      : []),
  ].join('; ')
}

const hasTextArea = (b: PageBox) =>
  b.width - b.margin.left - b.margin.right > 0 && b.height - b.margin.top - b.margin.bottom > 0

/** where a page's gridlines go on the page wrap: its text area, the lines counted from the grid's origin */
function pageGridCss(b: PageBox, g: GridGeometry): string {
  return [
    `left:${px(b.left + b.margin.left)}`,
    `top:${px(b.top + b.margin.top)}`,
    `width:${px(b.width - b.margin.left - b.margin.right)}`,
    `height:${px(b.height - b.margin.top - b.margin.bottom)}`,
    ...(g.origin
      ? [`background-position:${px(g.origin.x - b.margin.left)} ${px(g.origin.y - b.margin.top)}`]
      : []),
  ].join(';')
}

/**
 * The gridlines as one layer per page on the page wrap, beside the document.
 * A page keeps its layer from pass to pass, and only a layer whose page moved
 * or changed size is written again. Hands back how many were written.
 */
export function syncPageGrids(
  wrap: HTMLElement,
  boxes: readonly PageBox[],
  g: GridGeometry,
): number {
  let layer = wrap.querySelector<HTMLElement>(':scope > .page-grids')
  const pages = boxes.filter(hasTextArea)
  if (pages.length === 0) {
    layer?.remove()
    return 0
  }
  if (!layer) {
    layer = document.createElement('div')
    layer.className = 'page-grids'
    wrap.appendChild(layer)
  }
  let written = 0
  pages.forEach((box, i) => {
    let el = layer.children[i] as HTMLElement | undefined
    if (!el) {
      el = document.createElement('div')
      el.className = 'page-grid'
      layer.appendChild(el)
    }
    const css = pageGridCss(box, g)
    if (el.dataset.at === css) return
    el.dataset.at = css
    el.dataset.page = String(box.page)
    el.style.cssText = css
    written++
  })
  while (layer.children.length > pages.length) layer.lastElementChild?.remove()
  return written
}

/** Draws the gridlines page by page after every pagination pass, until the returned function is called. */
export function showPageGrids(grid: DrawingGrid | null | undefined): () => void {
  const g = gridGeometry(grid)
  let shown: HTMLElement | null = null
  const stop = onPageBoxes((pass) => {
    if (shown && shown !== pass?.wrap) syncPageGrids(shown, [], g)
    shown = pass?.wrap ?? null
    if (pass) syncPageGrids(pass.wrap, pass.boxes, g)
  })
  return () => {
    stop()
    if (shown) syncPageGrids(shown, [], g)
  }
}

/** the grid point nearest to `value` on an axis that starts at `origin` */
export const snapToStep = (value: number, origin: number, step: number): number =>
  step > 0 ? origin + Math.round((value - origin) / step) * step : value

let active = gridGeometry(null)

export function setActiveDrawingGrid(grid: DrawingGrid | null | undefined): void {
  active = gridGeometry(grid)
}

const stored = (key: string): boolean => {
  try {
    return localStorage.getItem(key) === '1'
  } catch {
    return false
  }
}

const store = (key: string, on: boolean): void => {
  try {
    localStorage.setItem(key, on ? '1' : '0')
  } catch {
    // private mode: the setting lasts for the session's reads only
  }
}

/** "Snap objects to grid": kept on this computer, like Word keeps it out of the file */
export const snapsToGrid = (): boolean => stored(SNAP_KEY)
export const setSnapsToGrid = (on: boolean): void => store(SNAP_KEY, on)

/** "Snap objects to other objects": the sides of the other objects on the page are lines too */
export const snapsToObjects = (): boolean => stored(SNAP_OBJECTS_KEY)
export const setSnapsToObjects = (on: boolean): void => store(SNAP_OBJECTS_KEY, on)

interface ClientGrid {
  x: number
  y: number
  stepX: number
  stepY: number
  zoom: number
}

/** the grid in client px of the page that shows at `clientY` on the canvas holding `el` */
function clientGrid(el: Element, clientY: number): ClientGrid | null {
  const page = el.closest('.doc-page')
  if (!(page instanceof HTMLElement)) return null
  const zoomEl = page.closest('.doc-zoom')
  const zoom = zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
  const pass = latestPageBoxes()
  if (pass && pass.boxes.length > 1 && pass.wrap.contains(page)) {
    const wrap = pass.wrap.getBoundingClientRect()
    const box = pageBoxAt(pass.boxes, (clientY - wrap.top) / zoom)
    // the first page keeps the reading below, unless it is centred on a wider paper
    if (box && (box !== pass.boxes[0] || pass.wrap.classList.contains('paper-mixed')))
      return {
        x: wrap.left + (box.left + (active.origin?.x ?? box.margin.left)) * zoom,
        y: wrap.top + (box.top + (active.origin?.y ?? box.margin.top)) * zoom,
        stepX: active.stepX * zoom,
        stepY: active.stepY * zoom,
        zoom,
      }
  }
  const rect = page.getBoundingClientRect()
  const style = getComputedStyle(page)
  const inset = (edge: 'Left' | 'Top') =>
    active.origin
      ? (edge === 'Left' ? page.clientLeft : page.clientTop) +
        (edge === 'Left' ? active.origin.x : active.origin.y)
      : (edge === 'Left' ? page.clientLeft : page.clientTop) +
        (parseFloat(style[`padding${edge}`]) || 0)
  return {
    x: rect.left + inset('Left') * zoom,
    y: rect.top + inset('Top') * zoom,
    stepX: active.stepX * zoom,
    stepY: active.stepY * zoom,
    zoom,
  }
}

type DragEvent = Pick<MouseEvent, 'clientX' | 'clientY'> &
  Partial<Pick<MouseEvent, 'metaKey' | 'altKey'>>

const MAC = typeof navigator !== 'undefined' && /mac/i.test(navigator.platform)

/** the key held to let go of the grid for this drag: Command on a Mac, Alt elsewhere */
export const overridesSnap = (e: DragEvent): boolean => (MAC ? e.metaKey : e.altKey) === true

/** the key held to size a picture about its centre: Option on a Mac, Ctrl elsewhere */
export const sizesAboutCentre = (e: Pick<MouseEvent, 'altKey' | 'ctrlKey'>): boolean =>
  MAC ? e.altKey : e.ctrlKey

/**
 * How far, in page px, an arrow key takes a box (client px) to the next grid line: the side that
 * leads the move lands on it, as on a slide. Null while objects do not snap to the grid.
 */
export function gridNudge(
  el: Element,
  box: { left: number; top: number; width: number; height: number },
  axis: 'x' | 'y',
  dir: 1 | -1,
): number | null {
  const grid = snapsToGrid() ? clientGrid(el, box.top) : null
  if (!grid) return null
  const [start, size] = axis === 'x' ? [box.left, box.width] : [box.top, box.height]
  const step = axis === 'x' ? grid.stepX : grid.stepY
  const edge = (dir > 0 ? start + size : start) - grid[axis]
  // a side already on a line, give or take what the layout rounds, goes on to the next one
  const slack = Math.min(0.1, 0.5 / step)
  const next = dir > 0 ? Math.floor(edge / step + slack) + 1 : Math.ceil(edge / step - slack) - 1
  return (next * step - edge) / grid.zoom
}

interface Sides {
  x: number[]
  y: number[]
}

/** the sides, in client px, of the objects showing on the page of `el` other than `el` itself */
function otherObjectSides(el: Element): Sides {
  const sides: Sides = { x: [], y: [] }
  const page = el.closest('.doc-page')
  if (!page) return sides
  for (const other of page.querySelectorAll(OBJECTS)) {
    if (other === el || other.contains(el) || el.contains(other)) continue
    const box = other.getBoundingClientRect()
    if (box.width <= 0 || box.height <= 0) continue
    if (box.bottom < 0 || box.top > window.innerHeight) continue
    sides.x.push(box.left, box.right)
    sides.y.push(box.top, box.bottom)
  }
  return sides
}

interface Snapper {
  /** where a span starting at `start` goes: a side of it onto another object's side, else its start onto the grid */
  place(axis: 'x' | 'y', start: number, size: number): number
}

/** what this drag snaps to, on the page showing at `clientY`; null when it snaps to nothing */
function snapperFor(el: Element, e: DragEvent, clientY: number): Snapper | null {
  if (overridesSnap(e)) return null
  const toGrid = snapsToGrid()
  const toObjects = snapsToObjects()
  const grid = toGrid || toObjects ? clientGrid(el, clientY) : null
  if (!grid) return null
  const sides = toObjects ? otherObjectSides(el) : null
  const reach = OBJECT_SNAP_PX * grid.zoom
  return {
    place(axis, start, size) {
      let best: number | null = null
      for (const side of sides?.[axis] ?? [])
        for (const shift of size ? [side - start, side - start - size] : [side - start])
          if (Math.abs(shift) <= reach && (best === null || Math.abs(shift) < Math.abs(best)))
            best = shift
      if (best !== null) return start + best
      if (!toGrid) return start
      return snapToStep(start, grid[axis], axis === 'x' ? grid.stepX : grid.stepY)
    },
  }
}

/** the pointer of `e`, moved onto the nearest grid point */
export function snappedPoint(el: Element, e: DragEvent): { x: number; y: number } {
  const snap = snapperFor(el, e, e.clientY)
  if (!snap) return { x: e.clientX, y: e.clientY }
  return { x: snap.place('x', e.clientX, 0), y: snap.place('y', e.clientY, 0) }
}

/**
 * The pointer of a move drag that began at `start` with the object's box at
 * `box`: where the pointer has to be for the box to sit on the grid, or with
 * a side on a side of another object.
 */
export function snappedDragPointer(
  el: Element,
  start: { x: number; y: number },
  box: { left: number; top: number; width?: number; height?: number },
  e: DragEvent,
): { x: number; y: number } {
  const left = box.left + (e.clientX - start.x)
  const top = box.top + (e.clientY - start.y)
  const snap = snapperFor(el, e, top)
  if (!snap) return { x: e.clientX, y: e.clientY }
  return {
    x: e.clientX + snap.place('x', left, box.width ?? 0) - left,
    y: e.clientY + snap.place('y', top, box.height ?? 0) - top,
  }
}

export interface ResizeDrag {
  /** the object's box in client px when the drag began */
  box: { left: number; top: number; right: number; bottom: number }
  zoom: number
  /** the size the drag began at, in page px */
  start: { w: number; h: number }
  /** the side each axis moves; null for an axis the handle leaves alone */
  x: 'left' | 'right' | null
  y: 'top' | 'bottom' | null
  /** a corner that keeps the proportions: one side snaps and the other follows */
  locked?: boolean
  min: { w: number; h: number }
}

/**
 * The size of a handle drag, in page px, with its moving sides taken to the
 * grid. About the centre, a side makes half of the growth.
 */
export function snappedResize(
  el: Element,
  drag: ResizeDrag,
  size: { w: number; h: number },
  e: DragEvent,
  aboutCentre = false,
): { w: number; h: number } {
  const snap = snapperFor(el, e, drag.box.top)
  if (!snap) return size
  const { box, zoom, start } = drag
  let { w, h } = size
  const share = aboutCentre ? 2 : 1
  if (drag.x) {
    const out = drag.x === 'right' ? 1 : -1
    const from = box[drag.x]
    const to = snap.place('x', from + (out * (w - start.w) * zoom) / share, 0)
    const next = start.w + (share * out * (to - from)) / zoom
    if (next >= drag.min.w) {
      if (drag.locked) h = (h * next) / w
      w = next
    }
  }
  if (drag.y && !(drag.locked && drag.x)) {
    const out = drag.y === 'bottom' ? 1 : -1
    const from = box[drag.y]
    const to = snap.place('y', from + (out * (h - start.h) * zoom) / share, 0)
    const next = start.h + (share * out * (to - from)) / zoom
    if (next >= drag.min.h) {
      if (drag.locked) w = (w * next) / h
      h = next
    }
  }
  return { w, h }
}

/**
 * The drag of a handle on the box `el` shows as: null for a rotated box,
 * whose sides are not the ones the grid would hold. A side that moves with
 * the text flow (`floats` false) is left alone.
 */
export function resizeDragOf(
  el: Element,
  zoom: number,
  start: { w: number; h: number },
  handle: { west?: boolean; east?: boolean; north?: boolean; south?: boolean },
  options: { floats: boolean; locked?: boolean; min: { w: number; h: number } },
): ResizeDrag | null {
  const box = el.getBoundingClientRect()
  if (el instanceof HTMLElement) {
    const turned = (shown: number, laidOut: number) => Math.abs(shown - laidOut * zoom) > 1.5
    if (turned(box.width, el.offsetWidth) || turned(box.height, el.offsetHeight)) return null
  }
  const x = handle.east ? 'right' : handle.west && options.floats ? 'left' : null
  const y = handle.south ? 'bottom' : handle.north && options.floats ? 'top' : null
  if (!x && !y) return null
  return { box, zoom, start, x, y, locked: options.locked, min: options.min }
}
