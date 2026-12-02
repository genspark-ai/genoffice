/**
 * The Draw tab's erasers and Lasso Select, as geometry on the ink's vector
 * points. A stroke is one picture, so erasing part of it replaces the picture
 * with pictures of the pieces left.
 */
import type { PictureRenderNode } from '@genoffice/pptx-render'
import { strokeBounds, type InkPoint, type InkStroke } from './ink'

/** PowerPoint's Eraser menu, in its order */
export const ERASER_KINDS = ['stroke', 'small', 'medium', 'segment'] as const
export type EraserKind = (typeof ERASER_KINDS)[number]

/** how far from the pointer each eraser reaches, in slide px */
export const ERASER_RADIUS: Record<EraserKind, number> = {
  stroke: 6,
  small: 4,
  medium: 10,
  segment: 6,
}

export interface InkEntry {
  node: PictureRenderNode
  stroke: InkStroke
}

/** The stroke where it sits on the slide now: its points are stored relative to the box it was drawn in. */
export function pageStroke({ node, stroke }: InkEntry): InkStroke {
  const orig = strokeBounds(stroke)
  const sx = node.box.w / (orig.w || 1)
  const sy = node.box.h / (orig.h || 1)
  return {
    ...stroke,
    width: stroke.width * Math.max(Math.min(sx, sy), 0.01),
    points: stroke.points.map((p) => ({
      x: node.box.x + (p.x - orig.x) * sx,
      y: node.box.y + (p.y - orig.y) * sy,
    })),
  }
}

const STEP = 1

/** The polyline with points no further apart than a pixel, so cuts land where the eraser passed. */
function densify(points: InkPoint[]): InkPoint[] {
  const out: InkPoint[] = [points[0]!]
  for (let i = 1; i < points.length; i++) {
    const a = points[i - 1]!
    const b = points[i]!
    const n = Math.ceil(Math.hypot(b.x - a.x, b.y - a.y) / STEP)
    for (let k = 1; k <= n; k++) {
      out.push({ x: a.x + ((b.x - a.x) * k) / n, y: a.y + ((b.y - a.y) * k) / n })
    }
  }
  return out
}

function distToPath(p: InkPoint, path: InkPoint[]): number {
  if (path.length === 1) return Math.hypot(p.x - path[0]!.x, p.y - path[0]!.y)
  let best = Infinity
  for (let i = 1; i < path.length; i++) {
    const a = path[i - 1]!
    const b = path[i]!
    const dx = b.x - a.x
    const dy = b.y - a.y
    const len = dx * dx + dy * dy
    const t = len === 0 ? 0 : Math.max(0, Math.min(1, ((p.x - a.x) * dx + (p.y - a.y) * dy) / len))
    best = Math.min(best, Math.hypot(p.x - (a.x + t * dx), p.y - (a.y + t * dy)))
  }
  return best
}

/** Runs of kept points become strokes of their own. */
function pieces(stroke: InkStroke, points: InkPoint[], erased: boolean[]): InkStroke[] {
  const out: InkStroke[] = []
  let run: InkPoint[] = []
  const flush = () => {
    if (run.length > 1) out.push({ ...stroke, points: run })
    run = []
  }
  points.forEach((p, i) => (erased[i] ? flush() : run.push(p)))
  flush()
  return out
}

/**
 * Small / Medium Eraser: what is left of a stroke (page coordinates) after an
 * eraser of `radius` moved along `path`; null when it did not touch the stroke.
 */
export function erasePart(stroke: InkStroke, path: InkPoint[], radius: number): InkStroke[] | null {
  const points = densify(stroke.points)
  const reach = radius + stroke.width / 2
  const erased = points.map((p) => distToPath(p, path) <= reach)
  return erased.some(Boolean) ? pieces(stroke, points, erased) : null
}

function crosses(a: InkPoint, b: InkPoint, c: InkPoint, d: InkPoint): boolean {
  const side = (p: InkPoint, q: InkPoint, r: InkPoint) =>
    Math.sign((q.x - p.x) * (r.y - p.y) - (q.y - p.y) * (r.x - p.x))
  return side(a, b, c) !== side(a, b, d) && side(c, d, a) !== side(c, d, b)
}

/**
 * Segment Eraser: the stroke loses each stretch the eraser touched, out to
 * where it meets another stroke (or to its end). null when it was not touched.
 */
export function eraseSegment(
  stroke: InkStroke,
  others: InkStroke[],
  path: InkPoint[],
  radius: number,
): InkStroke[] | null {
  const points = densify(stroke.points)
  const reach = radius + stroke.width / 2
  const touched = points.map((p) => distToPath(p, path) <= reach)
  if (!touched.some(Boolean)) return null
  // cut[i]: the step from point i-1 to point i crosses another stroke
  const cut = points.map((p, i) => {
    if (i === 0) return false
    const prev = points[i - 1]!
    return others.some((other) =>
      other.points.some((q, j) => j > 0 && crosses(prev, p, other.points[j - 1]!, q)),
    )
  })
  const erased = points.map(() => false)
  let start = 0
  for (let i = 1; i <= points.length; i++) {
    if (i < points.length && !cut[i]) continue
    if (touched.slice(start, i).some(Boolean)) erased.fill(true, start, i)
    start = i
  }
  return pieces(stroke, points, erased)
}

function inside(p: InkPoint, loop: InkPoint[]): boolean {
  let hit = false
  for (let i = 0, j = loop.length - 1; i < loop.length; j = i++) {
    const a = loop[i]!
    const b = loop[j]!
    if (a.y > p.y !== b.y > p.y && p.x < ((b.x - a.x) * (p.y - a.y)) / (b.y - a.y) + a.x) {
      hit = !hit
    }
  }
  return hit
}

/** Lasso Select: the strokes with most of their length inside the loop drawn round them. */
export function lassoHits(entries: InkEntry[], loop: InkPoint[]): string[] {
  if (loop.length < 3) return []
  return entries
    .filter((entry) => {
      const points = densify(pageStroke(entry).points)
      return points.filter((p) => inside(p, loop)).length * 2 > points.length
    })
    .map((entry) => entry.node.sourceId)
}
