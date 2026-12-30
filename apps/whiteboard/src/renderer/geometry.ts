import type { Point } from '../shared/board'

export interface Box extends Point {
  width: number
  height: number
}
export interface Camera extends Point {
  zoom: number
}

export function boxBetween(a: Point, b: Point): Box {
  return {
    x: Math.min(a.x, b.x),
    y: Math.min(a.y, b.y),
    width: Math.max(1, Math.abs(b.x - a.x)),
    height: Math.max(1, Math.abs(b.y - a.y)),
  }
}

export interface Turned extends Box {
  rotation?: number
}

// quarter turns come out exact, so a box on its side still sits on whole units
function turn(degrees: number): { cos: number; sin: number } {
  const quarter = degrees / 90
  if (Number.isInteger(quarter)) {
    const at = ((quarter % 4) + 4) % 4
    return { cos: [1, 0, -1, 0][at], sin: [0, 1, 0, -1][at] }
  }
  const angle = (degrees * Math.PI) / 180
  return { cos: Math.cos(angle), sin: Math.sin(angle) }
}

export function turnedPoint(point: Point, about: Point, degrees: number): Point {
  if (!degrees) return point
  const { cos, sin } = turn(degrees)
  const dx = point.x - about.x
  const dy = point.y - about.y
  return { x: about.x + dx * cos - dy * sin, y: about.y + dx * sin + dy * cos }
}

/** The upright box around the object as it stands. */
export function extent(shape: Turned): Box {
  if (!shape.rotation) return shape
  const by = turn(shape.rotation)
  const cos = Math.abs(by.cos)
  const sin = Math.abs(by.sin)
  const width = shape.width * cos + shape.height * sin
  const height = shape.width * sin + shape.height * cos
  return {
    x: shape.x + (shape.width - width) / 2,
    y: shape.y + (shape.height - height) / 2,
    width,
    height,
  }
}

export function bounds(shapes: readonly Turned[]): Box {
  if (!shapes.length) return { x: 0, y: 0, width: 1, height: 1 }
  let left = Infinity,
    top = Infinity,
    right = -Infinity,
    bottom = -Infinity
  for (const turned of shapes) {
    const shape = extent(turned)
    left = Math.min(left, shape.x)
    top = Math.min(top, shape.y)
    right = Math.max(right, shape.x + shape.width)
    bottom = Math.max(bottom, shape.y + shape.height)
  }
  return { x: left, y: top, width: right - left, height: bottom - top }
}

export function overlaps(a: Box, b: Box): boolean {
  return (
    a.x <= b.x + b.width && a.x + a.width >= b.x && a.y <= b.y + b.height && a.y + a.height >= b.y
  )
}

/** How far right `box` moves to lie `gap` clear of every box in `taken`: not at all when it does already. */
export function stepAside(box: Box, taken: readonly Box[], gap: number): number {
  let x = box.x
  const inTheWay = (other: Box) =>
    x < other.x + other.width + gap &&
    x + box.width + gap > other.x &&
    box.y < other.y + other.height + gap &&
    box.y + box.height + gap > other.y
  for (let hit = taken.find(inTheWay); hit; hit = taken.find(inTheWay)) x = hit.x + hit.width + gap
  return x - box.x
}

export function worldPoint(screen: Point, camera: Camera): Point {
  return { x: (screen.x - camera.x) / camera.zoom, y: (screen.y - camera.y) / camera.zoom }
}

export function zoomAt(camera: Camera, screen: Point, requested: number): Camera {
  const zoom = Math.min(4, Math.max(0.1, requested))
  const world = worldPoint(screen, camera)
  return { x: screen.x - world.x * zoom, y: screen.y - world.y * zoom, zoom }
}

/**
 * The view two fingers leave as they move from `from` to `to` on the screen: zoomed by how far
 * apart they went, with the spot of the board that was between them still between them.
 */
export function pinched(camera: Camera, from: [Point, Point], to: [Point, Point]): Camera {
  const between = ([a, b]: [Point, Point]) => ({ x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 })
  const apart = ([a, b]: [Point, Point]) => Math.hypot(a.x - b.x, a.y - b.y)
  const zoom = Math.min(4, Math.max(0.1, (camera.zoom * apart(to)) / Math.max(1, apart(from))))
  const world = worldPoint(between(from), camera)
  const mid = between(to)
  return { x: mid.x - world.x * zoom, y: mid.y - world.y * zoom, zoom }
}

const FIT_PAD = { x: 80, y: 55 }
const FIT_MIN_ZOOM = 0.1

/** Whether a fit shows all of `box`: one too large for the smallest zoom is cut off at its ends. */
export function fitShows(box: Box, width: number, height: number): boolean {
  return (
    box.width * FIT_MIN_ZOOM <= width - 2 * FIT_PAD.x &&
    box.height * FIT_MIN_ZOOM <= height - 2 * FIT_PAD.y
  )
}

export function fitTo(box: Box, width: number, height: number): Camera {
  const zoom = Math.max(
    FIT_MIN_ZOOM,
    Math.min(1.5, (width - 2 * FIT_PAD.x) / box.width, (height - 2 * FIT_PAD.y) / box.height),
  )
  return {
    x: (width - box.width * zoom) / 2 - box.x * zoom,
    y: (height - box.height * zoom) / 2 - box.y * zoom,
    zoom,
  }
}

/** The part of the board a window of this size shows, inside the margin a fit leaves. */
export function viewBox(camera: Camera, width: number, height: number): Box {
  const { x, y } = worldPoint(FIT_PAD, camera)
  return {
    x,
    y,
    width: Math.max(0, width - 2 * FIT_PAD.x) / camera.zoom,
    height: Math.max(0, height - 2 * FIT_PAD.y) / camera.zoom,
  }
}

/** The camera that shows all of `box`: moved the least where it fits at this zoom, else fitted to it. */
export function reveal(camera: Camera, box: Box, width: number, height: number): Camera {
  const view = viewBox(camera, width, height)
  if (box.width > view.width + 0.5 || box.height > view.height + 0.5)
    return fitTo(box, width, height)
  const shift = (start: number, size: number, from: number, room: number) =>
    start < from ? from - start : Math.min(0, from + room - start - size)
  const dx = shift(box.x, box.width, view.x, view.width)
  const dy = shift(box.y, box.height, view.y, view.height)
  if (Math.abs(dx) < 0.5 && Math.abs(dy) < 0.5) return camera
  return { ...camera, x: camera.x + dx * camera.zoom, y: camera.y + dy * camera.zoom }
}

/**
 * How far a stretch of the screen from `lo` to `hi` moves to show in the `size` from `from`,
 * `room` clear of its edges: not at all when all of it shows already, and by its start when it
 * is longer than the room there is.
 */
export function panToShow(lo: number, hi: number, from: number, size: number, room: number) {
  if (lo >= from && hi <= from + size) return 0
  if (hi - lo > size - 2 * room || lo < from + room) return from + room - lo
  return from + size - room - hi
}

/**
 * The part of a stretch from `lo` to `hi` left clear by a panel docked to one `side` of it and
 * lying over it from `from` to `to`, measured from `lo`: what lies past the panel's inner edge.
 * All of it when the panel does not lie over it.
 */
export function clearSpan(lo: number, hi: number, side: 'left' | 'right', from = hi, to = hi) {
  if (to <= lo || from >= hi || to <= from) return { from: 0, size: hi - lo }
  return side === 'left'
    ? { from: Math.min(to, hi) - lo, size: hi - Math.min(to, hi) }
    : { from: 0, size: Math.max(from, lo) - lo }
}

/** the snapping grid's cell, in board units */
const GRID_CELL = 24
/** each wider grid keeps every fourth mark of the one under it */
const GRID_WIDER = 4
/** screen px between marks: under the first a grid is gone, from the second on it is drawn in full */
const GRID_GONE = 10
const GRID_FULL = 18

/**
 * The grid as drawn at a zoom, in screen px. Zoomed out, the marks would close up into a
 * texture over the whole board, so the near grid fades as they do and leaves every fourth
 * one standing: `near` drawn at `strength` (0 to 1) over `far` drawn in full.
 */
export function gridAt(zoom: number): { near: number; far: number; strength: number } {
  let near = GRID_CELL * zoom
  while (near <= GRID_GONE) near *= GRID_WIDER
  return {
    near,
    far: near * GRID_WIDER,
    strength: Math.min(1, (near - GRID_GONE) / (GRID_FULL - GRID_GONE)),
  }
}
