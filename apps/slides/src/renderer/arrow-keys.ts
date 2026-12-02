/**
 * What the arrow keys do to a selected object, as measured in PowerPoint:
 * a move to the next grid line while Snap to Grid is on, one screen pixel
 * otherwise; Shift changes the size about the centre by a tenth, in the
 * direction of the key (both ways for an object with Lock aspect ratio on).
 */

export interface KeyBox {
  x: number
  y: number
  w: number
  h: number
}

/**
 * How far one arrow press moves the selection along an axis (same unit as the
 * box). With a grid, the edge that leads the move goes to the next grid line:
 * the first press lands on it, every further press is one grid step. Without
 * one (Snap to Grid off, or the Control key held) the move is `pixel`, one
 * screen pixel at the zoom in use.
 */
export function arrowMove(
  lo: number,
  hi: number,
  dir: 1 | -1,
  gridStep: number | null,
  pixel: number,
): number {
  if (!gridStep || gridStep <= 0) return dir * pixel
  const edge = dir > 0 ? hi : lo
  // an edge already on a line (within rounding) goes on to the next one
  const lines = edge / gridStep
  const next = dir > 0 ? Math.floor(lines + 1e-6) + 1 : Math.ceil(lines - 1e-6) - 1
  return next * gridStep - edge
}

const SCALE = 1.1

/**
 * Shift+Right / Left makes the object a tenth wider / narrower and Shift+Up / Down a tenth
 * taller / shorter, about its centre; the shrinking keys undo the growing ones exactly.
 * `axis` 'both' is for an object that keeps its proportions, which scales as a whole.
 */
export function scaleAboutCenter<B extends KeyBox>(
  box: B,
  grow: boolean,
  axis: 'w' | 'h' | 'both' = 'both',
): B {
  const k = grow ? SCALE : 1 / SCALE
  const w = axis === 'h' ? box.w : box.w * k
  const h = axis === 'w' ? box.h : box.h * k
  return { ...box, x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w, h }
}
