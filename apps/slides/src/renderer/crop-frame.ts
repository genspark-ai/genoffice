/**
 * Where a picture's crop frame stands when the picture, or a group it is in, is turned or
 * flipped: the frame is worked on upright, in the space the picture's box lies in, and shown
 * through the matrix that takes that space to the slide.
 */
export type Matrix = [number, number, number, number, number, number]

interface Rect {
  x: number
  y: number
  w: number
  h: number
}
interface Turn {
  rotationDeg: number
  flipH?: boolean
  flipV?: boolean
}

/** `m` after `n`, both as CSS matrix(a b c d e f) */
export function multiply(m: Matrix, n: Matrix): Matrix {
  return [
    m[0] * n[0] + m[2] * n[1],
    m[1] * n[0] + m[3] * n[1],
    m[0] * n[2] + m[2] * n[3],
    m[1] * n[2] + m[3] * n[3],
    m[0] * n[4] + m[2] * n[5] + m[4],
    m[1] * n[4] + m[3] * n[5] + m[5],
  ]
}

/** The turn and flip of a box about its centre */
export function turnMatrix(box: Rect & Turn): Matrix {
  const t = (box.rotationDeg * Math.PI) / 180
  const sx = box.flipH ? -1 : 1
  const sy = box.flipV ? -1 : 1
  const [a, b, c, d] = [Math.cos(t) * sx, Math.sin(t) * sx, -Math.sin(t) * sy, Math.cos(t) * sy]
  const cx = box.x + box.w / 2
  const cy = box.y + box.h / 2
  return [a, b, c, d, cx - a * cx - c * cy, cy - b * cx - d * cy]
}

/** A group's own px, in which its members lie, to the space the group lies in */
export function groupMatrix(box: Rect & Turn): Matrix {
  return multiply(turnMatrix(box), [1, 0, 0, 1, box.x, box.y])
}

export function isIdentity(m: Matrix): boolean {
  const near = (v: number, to: number) => Math.abs(v - to) < 1e-9
  return (
    near(m[0], 1) &&
    near(m[1], 0) &&
    near(m[2], 0) &&
    near(m[3], 1) &&
    near(m[4], 0) &&
    near(m[5], 0)
  )
}

/** A move on the slide as the same move in the space `m` comes from */
export function moveBack(m: Matrix, dx: number, dy: number): [number, number] {
  const det = m[0] * m[3] - m[1] * m[2]
  if (Math.abs(det) < 1e-12) return [dx, dy]
  return [(m[3] * dx - m[2] * dy) / det, (m[0] * dy - m[1] * dx) / det]
}

/**
 * The box a picture takes when its frame becomes `next` (upright, in the space of `box`):
 * it turns about its centre, so the centre moves by the change seen through its turn and flip.
 */
export function reframedBox(box: Rect & Turn, next: Rect): Rect {
  if (!box.rotationDeg && !box.flipH && !box.flipV) return next
  const dx = (next.x + next.w / 2 - box.x - box.w / 2) * (box.flipH ? -1 : 1)
  const dy = (next.y + next.h / 2 - box.y - box.h / 2) * (box.flipV ? -1 : 1)
  const t = (box.rotationDeg * Math.PI) / 180
  const cx = box.x + box.w / 2 + dx * Math.cos(t) - dy * Math.sin(t)
  const cy = box.y + box.h / 2 + dx * Math.sin(t) + dy * Math.cos(t)
  return { x: cx - next.w / 2, y: cy - next.h / 2, w: next.w, h: next.h }
}

/** `next` against `box` as fractions of the box: the form a group member's frame change is sent in */
export function frameChange(box: Rect, next: Rect): { l: number; t: number; w: number; h: number } {
  const w = Math.max(box.w, 1e-6)
  const h = Math.max(box.h, 1e-6)
  return { l: (next.x - box.x) / w, t: (next.y - box.y) / h, w: next.w / w, h: next.h / h }
}

/**
 * Pixel crop frame → absolute crop ratios 0..1 of the full original image
 */
export function srcRectFromRect(
  full: Rect,
  cx: number,
  cy: number,
  cw: number,
  ch: number,
): { l: number; t: number; r: number; b: number } {
  const l = (cx - full.x) / full.w
  const t = (cy - full.y) / full.h
  const r = (full.x + full.w - cx - cw) / full.w
  const b = (full.y + full.h - cy - ch) / full.h
  // a side past the image stays negative; rounding noise around the edge is the edge
  const clamp = (v: number) => (Math.abs(v) < 1e-6 ? 0 : v)
  return { l: clamp(l), t: clamp(t), r: clamp(r), b: clamp(b) }
}

export type CropHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w'

const MIN_FRAME = 20

/**
 * The frame after a handle is dragged by (dx, dy) from `start`. The image does not hold
 * it: a side may pass the image's edge, which leaves the frame empty there, as in
 * PowerPoint. Only the frame's own size has a floor.
 */
export function resizedFrame(handle: CropHandle, start: Rect, dx: number, dy: number): Rect {
  let { x, y, w, h } = start
  if (handle.includes('w')) {
    x = Math.min(start.x + dx, start.x + start.w - MIN_FRAME)
    w = start.w - (x - start.x)
  } else if (handle.includes('e')) w = Math.max(start.w + dx, MIN_FRAME)
  if (handle.includes('n')) {
    y = Math.min(start.y + dy, start.y + start.h - MIN_FRAME)
    h = start.h - (y - start.y)
  } else if (handle.includes('s')) h = Math.max(start.h + dy, MIN_FRAME)
  return { x, y, w, h }
}
