import type { LineEnd, Point } from '../shared/board'

/** What marks an end of a line, in the line's own colour. */
export interface EndMark {
  // how far short of its tip the line itself stops, where the mark is hollow or a cross there
  inset: number
  polygon?: { points: Point[]; hollow: boolean }
  circle?: { x: number; y: number; r: number; hollow: boolean }
  // drawn at the line's width
  strokes: Point[][]
}

/**
 * The mark at `tip` of a line that arrives from `from`, for a head of `size`. A hollow head
 * and the ring of "zero or" stand clear of the line, which stops at their far side.
 */
export function endMark(
  kind: Exclude<LineEnd, 'none'>,
  tip: Point,
  from: Point,
  size: number,
): EndMark {
  const length = Math.hypot(tip.x - from.x, tip.y - from.y) || 1
  const ux = (tip.x - from.x) / length
  const uy = (tip.y - from.y) / length
  // back from the tip along the line, and to its side
  const at = (back: number, aside = 0): Point => ({
    x: tip.x - ux * back - uy * aside,
    y: tip.y - uy * back + ux * aside,
  })
  const arms = (angle: number, reach: number) => [
    at(reach * Math.cos(angle), reach * Math.sin(angle)),
    at(reach * Math.cos(angle), -reach * Math.sin(angle)),
  ]
  const half = size * 0.6
  const bar = (back: number) => [at(back, half), at(back, -half)]
  const foot = [at(0, half), at(size), at(0, -half)]
  const ring = (back: number) => {
    const r = size * 0.3
    return {
      inset: back + 2 * r,
      circle: { ...at(back + r), r, hollow: true },
      strokes: [[at(back), tip]],
    }
  }
  switch (kind) {
    case 'open': {
      const [a, b] = arms(0.52, size)
      return { inset: 0, strokes: [[a, tip, b]] }
    }
    case 'triangle':
    case 'hollowTriangle': {
      const hollow = kind === 'hollowTriangle'
      const reach = size * 1.25
      return {
        inset: hollow ? reach * Math.cos(0.38) : 0,
        polygon: { points: [tip, ...arms(0.38, reach)], hollow },
        strokes: [],
      }
    }
    case 'diamond':
    case 'hollowDiamond': {
      const hollow = kind === 'hollowDiamond'
      const [a, b] = arms(0.5, size * 0.8)
      return {
        inset: hollow ? size * 1.4 : 0,
        polygon: { points: [tip, a, at(size * 1.4), b], hollow },
        strokes: [],
      }
    }
    case 'oval':
      return { inset: 0, circle: { ...at(size * 0.4), r: size * 0.4, hollow: false }, strokes: [] }
    case 'hollowOval': {
      const r = size * 0.4
      return { inset: 2 * r, circle: { ...at(r), r, hollow: true }, strokes: [] }
    }
    case 'bar':
      return { inset: 0, strokes: [bar(0)] }
    case 'cross': {
      // the line ends in the middle of the cross, whose far side is the tip
      const reach = size * 0.45
      return {
        inset: reach,
        strokes: [
          [at(0, reach), at(2 * reach, -reach)],
          [at(0, -reach), at(2 * reach, reach)],
        ],
      }
    }
    case 'one':
      return { inset: 0, strokes: [bar(size * 0.7)] }
    case 'onlyOne':
      return { inset: 0, strokes: [bar(size * 0.6), bar(size)] }
    case 'many':
      return { inset: 0, strokes: [foot] }
    case 'oneOrMany':
      return { inset: 0, strokes: [foot, bar(size * 1.35)] }
    case 'zeroOrOne': {
      const mark = ring(size * 0.95)
      return { ...mark, strokes: [...mark.strokes, bar(size * 0.6)] }
    }
    case 'zeroOrMany': {
      const mark = ring(size * 1.1)
      return { ...mark, strokes: [...mark.strokes, foot] }
    }
  }
}

/**
 * Where the line's hops, measured along `points`, lie along the line as it is `drawn` short of
 * its marks; a hop that would reach `size` into a cut end is left out.
 */
export function trimmedHops(
  points: readonly Point[],
  drawn: readonly Point[],
  hops: readonly number[],
  size: number,
): number[] {
  const far = (a: Point, b: Point) => Math.hypot(b.x - a.x, b.y - a.y)
  const cut = far(points[0], drawn[0])
  if (!cut && !far(points[points.length - 1], drawn[drawn.length - 1])) return [...hops]
  const length = drawn.slice(1).reduce((sum, point, index) => sum + far(drawn[index], point), 0)
  return hops.map((hop) => hop - cut).filter((hop) => hop >= size && hop <= length - size)
}

/** The line's points with each end drawn back along its own run by that end's inset. */
export function trimmedLine(points: readonly Point[], start: number, end: number): Point[] {
  const out = points.map((point) => ({ ...point }))
  const pull = (at: number, toward: number, inset: number) => {
    const a = out[at]
    const b = out[toward]
    const length = Math.hypot(b.x - a.x, b.y - a.y)
    // a run shorter than the mark keeps a stub of itself
    const share = length ? Math.min(inset / length, 0.9) : 0
    out[at] = { x: a.x + (b.x - a.x) * share, y: a.y + (b.y - a.y) * share }
  }
  if (out.length < 2) return out
  if (start) pull(0, 1, start)
  if (end) pull(out.length - 1, out.length - 2, end)
  return out
}
