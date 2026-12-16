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
 * or too near the last one hopped, is crossed flat: there is no room for the hop. A curved
 * line has no turns, only the chords it is drawn through, so its hops may span them. Lines are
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
    const smooth = line.route === 'curved'
    const last = runs[at][runs[at].length - 1]
    const total = last ? last.from + last.length : 0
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
          // a curve is drawn through many short chords: its hop has room anywhere clear of
          // the line's ends, where a run of any other line has to hold the whole hop
          const room = smooth
            ? Math.min(own.from + along, total - own.from - along)
            : Math.min(along, own.length - along)
          if (room < size + 1) continue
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
 * order) in `style`. A hop runs straight from `size` before its crossing to `size` after it, so
 * on a curve it may span several chords. It rises above a run that lies across and to the left
 * of one that stands up, whichever way the line runs, so lines that cross the same way hop
 * alike.
 */
export function jumpedPath(
  points: readonly Point[],
  jumps: readonly number[],
  style: JumpStyle,
  size: number,
): string {
  const runs: { a: Point; b: Point; from: number; length: number }[] = []
  let total = 0
  for (let i = 0; i + 1 < points.length; i++) {
    const a = points[i]
    const b = points[i + 1]
    const length = Math.hypot(b.x - a.x, b.y - a.y)
    if (!length) continue
    runs.push({ a, b, from: total, length })
    total += length
  }
  const pointAt = (along: number): Point => {
    const run = runs.find((item) => along <= item.from + item.length) ?? runs[runs.length - 1]
    const share = Math.min(1, Math.max(0, (along - run.from) / run.length))
    return { x: run.a.x + (run.b.x - run.a.x) * share, y: run.a.y + (run.b.y - run.a.y) * share }
  }
  const xy = (point: Point) => `${tidy(point.x)} ${tidy(point.y)}`
  const out: string[] = [`M${xy(points[0])}`]
  let next = 0
  for (const jump of jumps) {
    if (!runs.length) break
    const before = jump - size
    const after = jump + size
    // the corners the line passes before the hop; those inside it are hopped over
    while (next < runs.length && runs[next].from + runs[next].length <= before)
      out.push(`L${xy(runs[next++].b)}`)
    const start = pointAt(before)
    const end = pointAt(after)
    while (next < runs.length && runs[next].from + runs[next].length <= after) next++
    const span = Math.hypot(end.x - start.x, end.y - start.y) || 1
    const u = { x: (end.x - start.x) / span, y: (end.y - start.y) / span }
    // the side a hop rises to: up across a level run, left of an upright one
    let n = { x: u.y, y: -u.x }
    if (Math.abs(u.x) >= Math.abs(u.y) ? n.y > 0 : n.x > 0) n = { x: -n.x, y: -n.y }
    const at = (along: number, lift = 0) =>
      xy({ x: start.x + u.x * along + n.x * lift, y: start.y + u.y * along + n.y * lift })
    out.push(`L${xy(start)}`)
    if (style === 'gap') out.push(`M${xy(end)}`)
    else if (style === 'square') out.push(`L${at(0, size)}`, `L${at(span, size)}`, `L${xy(end)}`)
    else if (style === 'sharp') out.push(`L${at(span / 2, size)}`, `L${xy(end)}`)
    // a half circle, drawn as the cubic whose handles reach 4/3 of its radius out
    else out.push(`C${at(0, (size * 4) / 3)} ${at(span, (size * 4) / 3)} ${xy(end)}`)
  }
  while (next < runs.length) out.push(`L${xy(runs[next++].b)}`)
  return out.join(' ')
}
