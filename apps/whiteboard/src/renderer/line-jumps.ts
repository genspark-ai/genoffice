import type { ArrowShape, JumpStyle, LineJumps, Point, Shape } from '../shared/board'

export type { JumpStyle }

/** How a line hops: the style it is drawn in, and the distances along it of its hops, in order. */
export interface Hops {
  style: JumpStyle
  at: number[]
}

/** How far a hop reaches either side of the crossing, and how high it rises, for a line this wide. */
export function jumpSize(lineWidth: number): number {
  return 5 + lineWidth * 1.5
}

/** The style a line hops in: its own, or the board's; nothing when it crosses lines flat. */
export function jumpStyleOf(
  arrow: ArrowShape,
  board: LineJumps | undefined,
): JumpStyle | undefined {
  if (board?.hidden || arrow.jump === 'never') return undefined
  return arrow.jump ?? board?.style
}

interface Run {
  a: Point
  b: Point
  // where along its line the run starts, and how long it is
  from: number
  length: number
  level: boolean
  upright: boolean
}

function runsOf(arrow: ArrowShape): Run[] {
  const runs: Run[] = []
  let from = 0
  for (let i = 0; i + 1 < arrow.points.length; i++) {
    const a = { x: arrow.x + arrow.points[i].x, y: arrow.y + arrow.points[i].y }
    const b = { x: arrow.x + arrow.points[i + 1].x, y: arrow.y + arrow.points[i + 1].y }
    const length = Math.hypot(b.x - a.x, b.y - a.y)
    if (length > 0)
      runs.push({
        a,
        b,
        from,
        length,
        level: Math.abs(b.y - a.y) <= Math.abs(b.x - a.x) * 0.02,
        upright: Math.abs(b.x - a.x) <= Math.abs(b.y - a.y) * 0.02,
      })
    from += length
  }
  return runs
}

// Where along `p` its run crosses `q`'s, strictly inside both; nothing when they only touch,
// lie on one line or miss.
function crossing(p: Run, q: Run): number | undefined {
  const rx = p.b.x - p.a.x
  const ry = p.b.y - p.a.y
  const sx = q.b.x - q.a.x
  const sy = q.b.y - q.a.y
  const cross = rx * sy - ry * sx
  if (Math.abs(cross) < 1e-9) return undefined
  const t = ((q.a.x - p.a.x) * sy - (q.a.y - p.a.y) * sx) / cross
  const u = ((q.a.x - p.a.x) * ry - (q.a.y - p.a.y) * rx) / cross
  const inside = (value: number) => value > 1e-6 && value < 1 - 1e-6
  return inside(t) && inside(u) ? t : undefined
}

// Whether a line that hops, by the board's rule, hops where its run `own` crosses `across`;
// `above` says whether it is drawn above the other line.
function hops(on: LineJumps['on'], own: Run, across: Run, above: boolean): boolean {
  if (on === 'horizontal') return own.level && !across.level
  if (on === 'vertical') return own.upright && !across.upright
  return above
}

const CELL = 256

/**
 * For each line that hops, its style and the distances along it of the crossings it hops. A
 * line hops in its own style, or in the board's; which crossings it hops is the board's rule
 * (`on`), every line drawn below it when the board names no axis. A crossing the other line,
 * drawn above it, hops itself is not hopped twice; one too near an end or a turn of the line,
 * or too near the last one hopped, is crossed flat: there is no room for the hop. Lines are
 * found near each other through a grid of their bounds, so a board of many lines is not
 * compared line by line.
 */
export function lineJumps(shapes: readonly Shape[], board?: LineJumps): Map<string, Hops> {
  const found = new Map<string, Hops>()
  if (board?.hidden) return found
  const arrows = shapes.filter((shape): shape is ArrowShape => shape.type === 'arrow')
  const styles = arrows.map((arrow) => jumpStyleOf(arrow, board))
  if (!styles.some(Boolean)) return found
  const cells = new Map<string, number[]>()
  const keys = (arrow: ArrowShape) => {
    const out: string[] = []
    for (let i = Math.floor(arrow.x / CELL); i <= Math.floor((arrow.x + arrow.width) / CELL); i++)
      for (
        let j = Math.floor(arrow.y / CELL);
        j <= Math.floor((arrow.y + arrow.height) / CELL);
        j++
      )
        out.push(`${i},${j}`)
    return out
  }
  arrows.forEach((arrow, index) => {
    for (const key of keys(arrow)) {
      const list = cells.get(key)
      if (list) list.push(index)
      else cells.set(key, [index])
    }
  })
  const runs = arrows.map(runsOf)
  const on = board?.on
  arrows.forEach((line, at) => {
    const style = styles[at]
    if (!style) return
    const size = jumpSize(line.strokeWidth ?? 3)
    const near = new Set<number>()
    for (const key of keys(line)) for (const index of cells.get(key) ?? []) near.add(index)
    const hits: number[] = []
    for (const index of near) {
      if (index === at) continue
      const other = arrows[index]
      if (
        other.x > line.x + line.width ||
        line.x > other.x + other.width ||
        other.y > line.y + line.height ||
        line.y > other.y + other.height
      )
        continue
      const above = at > index
      for (const own of runs[at])
        for (const across of runs[index]) {
          const t = crossing(own, across)
          if (t === undefined) continue
          if (!hops(on, own, across, above)) continue
          // the other line, above this one, hops this crossing itself
          if (!above && styles[index] && hops(on, across, own, true)) continue
          const along = own.length * t
          if (along < size + 1 || own.length - along < size + 1) continue
          hits.push(own.from + along)
        }
    }
    hits.sort((a, b) => a - b)
    const kept: number[] = []
    for (const hit of hits)
      if (!kept.length || hit - kept[kept.length - 1] >= 2 * size + 2) kept.push(hit)
    if (kept.length) found.set(line.id, { style, at: kept })
  })
  return found
}

const tidy = (value: number) => Math.round(value * 100) / 100

/**
 * The path of a line through `points` that hops at each of `jumps` (distances along it, in
 * order) in `style`. A hop rises above a run that lies across and to the left of one that
 * stands up, whichever way the line runs, so lines that cross the same way hop alike.
 */
export function jumpedPath(
  points: readonly Point[],
  jumps: readonly number[],
  style: JumpStyle,
  size: number,
): string {
  const out: string[] = [`M${tidy(points[0].x)} ${tidy(points[0].y)}`]
  let from = 0
  let next = 0
  for (let i = 0; i + 1 < points.length; i++) {
    const a = points[i]
    const b = points[i + 1]
    const length = Math.hypot(b.x - a.x, b.y - a.y)
    if (!length) continue
    const u = { x: (b.x - a.x) / length, y: (b.y - a.y) / length }
    // the side a hop rises to: up across a level run, left of an upright one
    let n = { x: u.y, y: -u.x }
    if (Math.abs(u.x) >= Math.abs(u.y) ? n.y > 0 : n.x > 0) n = { x: -n.x, y: -n.y }
    const at = (along: number, lift = 0) =>
      `${tidy(a.x + u.x * along + n.x * lift)} ${tidy(a.y + u.y * along + n.y * lift)}`
    while (next < jumps.length && jumps[next] < from + length) {
      const along = jumps[next] - from
      const before = along - size
      const after = along + size
      out.push(`L${at(before)}`)
      if (style === 'gap') out.push(`M${at(after)}`)
      else if (style === 'square')
        out.push(`L${at(before, size)}`, `L${at(after, size)}`, `L${at(after)}`)
      else if (style === 'sharp') out.push(`L${at(along, size)}`, `L${at(after)}`)
      // a half circle, drawn as the cubic whose handles reach 4/3 of its radius out
      else out.push(`C${at(before, (size * 4) / 3)} ${at(after, (size * 4) / 3)} ${at(after)}`)
      next++
    }
    out.push(`L${tidy(b.x)} ${tidy(b.y)}`)
    from += length
  }
  return out.join(' ')
}
