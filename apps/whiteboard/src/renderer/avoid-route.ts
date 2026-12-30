import type { Point } from '../shared/board'
import type { Box } from './geometry'

/** A way a line end can leave: from `exit`, straight along `out`; a free end leaves any way. */
export interface Lead {
  exit: Point
  out?: Point
  // the box the end is held by
  box?: Box
}

const BEND = 48
const ROUNDS = 16
// the objects one line is led round: past these it is left as it lies
const MOST = 60
const DIRS: readonly Point[] = [
  { x: 1, y: 0 },
  { x: 0, y: 1 },
  { x: -1, y: 0 },
  { x: 0, y: -1 },
]

const grown = (box: Box, by: number): Box => ({
  x: box.x - by,
  y: box.y - by,
  width: box.width + 2 * by,
  height: box.height + 2 * by,
})

const inside = (box: Box, x: number, y: number) =>
  x > box.x && x < box.x + box.width && y > box.y && y < box.y + box.height

/** Whether the run from `a` to `b` passes through the box, not merely along its edge. */
export function crosses(box: Box, a: Point, b: Point): boolean {
  // the stretch of the run, from 0 at `a` to 1 at `b`, that lies between the sides
  let enter = 0
  let leave = 1
  for (const [from, by, low, high] of [
    [a.x, b.x - a.x, box.x, box.x + box.width],
    [a.y, b.y - a.y, box.y, box.y + box.height],
  ]) {
    if (!by) {
      if (from <= low || from >= high) return false
      continue
    }
    const one = (low - from) / by
    const other = (high - from) / by
    enter = Math.max(enter, Math.min(one, other))
    leave = Math.min(leave, Math.max(one, other))
  }
  return enter < leave
}

// where a lead meets the edge of its box set `margin` out
function stub(lead: Lead, margin: number): Point {
  const { exit, out, box } = lead
  if (!out || !box) return exit
  const wide = grown(box, margin)
  return {
    x: out.x ? (out.x > 0 ? wide.x + wide.width : wide.x) : exit.x,
    y: out.y ? (out.y > 0 ? wide.y + wide.height : wide.y) : exit.y,
  }
}

function tidy(path: Point[]): Point[] {
  const out: Point[] = []
  for (const point of path) {
    const last = out[out.length - 1]
    if (last && Math.abs(last.x - point.x) < 1e-6 && Math.abs(last.y - point.y) < 1e-6) continue
    const before = out[out.length - 2]
    if (
      before &&
      Math.abs(
        (last.x - before.x) * (point.y - last.y) - (last.y - before.y) * (point.x - last.x),
      ) < 1e-6 &&
      (last.x - before.x) * (point.x - last.x) + (last.y - before.y) * (point.y - last.y) >= 0
    )
      out.pop()
    out.push(point)
  }
  return out
}

// the shortest way with the fewest corners along the edges of the boxes, from a start to an end
function search(starts: Lead[], ends: Lead[], boxes: Box[], margin: number): Point[] | undefined {
  const from = starts.map((lead) => ({ lead, at: stub(lead, margin) }))
  const to = ends.map((lead) => ({ lead, at: stub(lead, margin) }))
  const lines = (axis: 'x' | 'y', size: 'width' | 'height') => {
    const values = boxes.flatMap((box) => [box[axis], box[axis] + box[size]])
    for (const a of from) {
      values.push(a.at[axis])
      for (const b of to) values.push((a.at[axis] + b.at[axis]) / 2)
    }
    for (const b of to) values.push(b.at[axis])
    return [...new Set(values)].sort((p, q) => p - q)
  }
  const xs = lines('x', 'width')
  const ys = lines('y', 'height')
  const ny = ys.length
  const shut = (x: number, y: number) => boxes.some((box) => inside(box, x, y))
  const node = (at: Point) => xs.indexOf(at.x) * ny + ys.indexOf(at.y)
  const GOAL = xs.length * ny * 4
  const cost = new Float64Array(GOAL + 1).fill(Infinity)
  const prev = new Int32Array(GOAL + 1).fill(-1)
  const heap: [number, number][] = []
  const push = (state: number, value: number, before: number) => {
    if (value >= cost[state]) return
    cost[state] = value
    prev[state] = before
    let i = heap.length
    heap.push([value, state])
    while (i > 0) {
      const up = (i - 1) >> 1
      if (heap[up][0] <= heap[i][0]) break
      ;[heap[up], heap[i]] = [heap[i], heap[up]]
      i = up
    }
  }
  const pop = () => {
    const top = heap[0]
    const last = heap.pop()!
    if (heap.length) {
      heap[0] = last
      for (let i = 0; ;) {
        const l = 2 * i + 1
        const r = l + 1
        let least = i
        if (l < heap.length && heap[l][0] < heap[least][0]) least = l
        if (r < heap.length && heap[r][0] < heap[least][0]) least = r
        if (least === i) break
        ;[heap[least], heap[i]] = [heap[i], heap[least]]
        i = least
      }
    }
    return top
  }
  const dirOf = (out: Point) => DIRS.findIndex((dir) => dir.x === out.x && dir.y === out.y)
  const first = new Map<number, Lead>()
  for (const { lead, at } of from) {
    if (shut(at.x, at.y)) continue
    for (let dir = 0; dir < 4; dir++) {
      if (lead.out && dirOf(lead.out) !== dir) continue
      const state = node(at) * 4 + dir
      if (!first.has(state)) first.set(state, lead)
      push(state, 0, -1)
    }
  }
  // the way a line comes in at each place an end can be met
  const goals = new Map<number, { lead: Lead; dir: number }[]>()
  for (const { lead, at } of to) {
    if (shut(at.x, at.y)) continue
    const list = goals.get(node(at)) ?? []
    list.push({ lead, dir: lead.out ? (dirOf(lead.out) + 2) % 4 : -1 })
    goals.set(node(at), list)
  }
  if (!heap.length || !goals.size) return
  while (heap.length) {
    const [value, state] = pop()
    if (value > cost[state]) continue
    if (state === GOAL) break
    const at = state >> 2
    const dir = state & 3
    const met = goals.get(at)
    if (met)
      push(GOAL, value + (met.some((goal) => goal.dir < 0 || goal.dir === dir) ? 0 : BEND), state)
    const ix = Math.floor(at / ny)
    const iy = at % ny
    for (let next = 0; next < 4; next++) {
      if (next === (dir + 2) % 4) continue
      const jx = ix + DIRS[next].x
      const jy = iy + DIRS[next].y
      if (jx < 0 || jy < 0 || jx >= xs.length || jy >= ny) continue
      if (shut(xs[jx], ys[jy]) || shut((xs[ix] + xs[jx]) / 2, (ys[iy] + ys[jy]) / 2)) continue
      const length = Math.abs(xs[jx] - xs[ix]) + Math.abs(ys[jy] - ys[iy])
      push((jx * ny + jy) * 4 + next, value + length + (next === dir ? 0 : BEND), state)
    }
  }
  if (cost[GOAL] === Infinity) return
  const last = prev[GOAL]
  const met = goals.get(last >> 2)!
  const end = (met.find((goal) => goal.dir === (last & 3)) ?? met[0]).lead
  const path: Point[] = [end.exit]
  let state = last
  for (; prev[state] >= 0; state = prev[state])
    path.push({ x: xs[Math.floor((state >> 2) / ny)], y: ys[(state >> 2) % ny] })
  path.push({ x: xs[Math.floor((state >> 2) / ny)], y: ys[(state >> 2) % ny] })
  path.push(first.get(state)!.exit)
  return path.reverse()
}

/**
 * A line of level and upright runs from one of `starts` to one of `ends` that passes through
 * none of `obstacles`, each kept `margin` away. Only the obstacles a way runs into are gone
 * round, so a board of many objects costs what the few in the way cost. Nothing when no such
 * line is found, or too many objects are in its way.
 */
export function avoidRoute(
  starts: Lead[],
  ends: Lead[],
  obstacles: readonly Box[],
  margin: number,
): Point[] | undefined {
  const held = [...starts, ...ends].flatMap((lead) => (lead.box ? [lead.box] : []))
  const own = [...new Set(held)].map((box) => grown(box, margin))
  const wide = obstacles.map((box) => grown(box, margin))
  const picked = new Set<Box>()
  for (let round = 0; round < ROUNDS && picked.size <= MOST; round++) {
    const path = search(starts, ends, [...own, ...picked], margin)
    if (!path) return
    // the first and last runs lie within the room round the objects the ends are held by
    const runs = path.slice(1, -2).map((point, index) => [point, path[index + 2]] as const)
    const hit = wide.filter((box) => !picked.has(box) && runs.some(([a, b]) => crosses(box, a, b)))
    if (!hit.length) return tidy(path)
    for (const box of hit) picked.add(box)
  }
}
