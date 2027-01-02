import { turnOf, type ArrowShape, type Point, type Shape } from '../shared/board'
import { avoidRoute, crosses, type Lead } from './avoid-route'
import { extent, turnedPoint, type Box } from './geometry'
import { shapeDef } from './shape-library'

const GAP = 4

export function connectable(shape: Shape): boolean {
  return (
    shape.type !== 'arrow' &&
    shape.type !== 'pen' &&
    shape.type !== 'frame' &&
    shape.type !== 'lane' &&
    shape.type !== 'pool'
  )
}

export function centerOf(box: Box): Point {
  return { x: box.x + box.width / 2, y: box.y + box.height / 2 }
}

/**
 * The topmost object an arrow end dropped at `point` attaches to: one it is on, or one with a
 * side port within `reach` of it.
 */
export function connectTarget(shapes: readonly Shape[], point: Point, except?: string, reach = 0) {
  for (let index = shapes.length - 1; index >= 0; index--) {
    const shape = shapes[index]
    if (shape.id === except || !connectable(shape)) continue
    const margin = 6
    const at = turnedPoint(point, centerOf(shape), -turnOf(shape))
    if (
      at.x >= shape.x - margin &&
      at.x <= shape.x + shape.width + margin &&
      at.y >= shape.y - margin &&
      at.y <= shape.y + shape.height + margin
    )
      return shape
  }
  // on no object: the topmost with a side port within reach
  if (!reach) return
  for (let index = shapes.length - 1; index >= 0; index--) {
    const shape = shapes[index]
    if (shape.id !== except && connectable(shape) && sidePort(shape, point, reach)) return shape
  }
}

/** Where the line from the object's center toward `toward` leaves its outline. */
export function outlinePoint(shape: Shape, toward: Point): Point {
  const center = centerOf(shape)
  const turn = turnOf(shape)
  if (turn) {
    // met on the object as it lies upright, then turned with it
    const upright = { ...shape, rotation: undefined } as Shape
    return turnedPoint(outlinePoint(upright, turnedPoint(toward, center, -turn)), center, turn)
  }
  const dx = toward.x - center.x
  const dy = toward.y - center.y
  if (!dx && !dy) return center
  const def = shapeDef(shape)
  const outline = def && 'outline' in def ? def.outline?.(shape.width, shape.height) : undefined
  if (outline) {
    // the farthest crossing of the ray from the center with the outline, in units of (dx, dy)
    let reach = 0
    const cx = shape.width / 2
    const cy = shape.height / 2
    outline.forEach((a, index) => {
      const b = outline[(index + 1) % outline.length]
      const ex = b.x - a.x
      const ey = b.y - a.y
      const cross = dx * ey - dy * ex
      if (!cross) return
      const t = ((a.x - cx) * ey - (a.y - cy) * ex) / cross
      const u = ((a.x - cx) * dy - (a.y - cy) * dx) / cross
      if (t > reach && u >= -1e-9 && u <= 1 + 1e-9) reach = t
    })
    if (reach) {
      const length = Math.hypot(dx, dy)
      const scale = reach + GAP / length
      const tidy = (value: number) => Math.round(value * 1000) / 1000
      return { x: tidy(center.x + dx * scale), y: tidy(center.y + dy * scale) }
    }
  }
  const rx = shape.width / 2 + GAP
  const ry = shape.height / 2 + GAP
  let scale: number
  if (shape.type === 'ellipse') scale = 1 / Math.hypot(dx / rx, dy / ry)
  else if (shape.type === 'diamond') scale = 1 / (Math.abs(dx) / rx + Math.abs(dy) / ry)
  else scale = Math.min(dx ? rx / Math.abs(dx) : Infinity, dy ? ry / Math.abs(dy) : Infinity)
  return { x: center.x + dx * scale, y: center.y + dy * scale }
}

export type Port = NonNullable<ArrowShape['fromAt']>

/** The point of the object's box at `at` (shares of its width and height), turned with it. */
export function portPoint(shape: Shape, at: Port): Point {
  const point = { x: shape.x + shape.width * at.x, y: shape.y + shape.height * at.y }
  const turn = turnOf(shape)
  return turn ? turnedPoint(point, centerOf(shape), turn) : point
}

/**
 * Where a line through a port leaves the object: a port on a side of a box is met there and
 * left straight out of that side; one inside it, or on a round or drawn outline, is projected
 * onto the outline from the middle.
 */
function portExit(shape: Shape, at: Port): Point {
  const middle = Math.abs(at.x - 0.5) < 1e-9 && Math.abs(at.y - 0.5) < 1e-9
  if (middle) return centerOf(shape)
  const def = shapeDef(shape)
  const drawn = def && 'outline' in def && def.outline
  const side = at.x === 0 || at.x === 1 || at.y === 0 || at.y === 1
  if (!side || drawn || shape.type === 'ellipse' || shape.type === 'diamond')
    return outlinePoint(shape, portPoint(shape, at))
  const across = portAcross(at)
  const out = {
    x: shape.x + shape.width * at.x + (across ? (at.x < 0.5 ? -GAP : GAP) : 0),
    y: shape.y + shape.height * at.y + (across ? 0 : at.y < 0.5 ? -GAP : GAP),
  }
  const turn = turnOf(shape)
  return turn ? turnedPoint(out, centerOf(shape), turn) : out
}

/** Whether a port lies on a side, so a line through it leaves across (left/right) or along. */
function portAcross(at: Port): boolean {
  return Math.abs(at.x - 0.5) >= Math.abs(at.y - 0.5)
}

// Where the outline is met straight out of the center along one axis.
function facePoint(shape: Shape, x: number, y: number): Point {
  const center = centerOf(shape)
  return outlinePoint(shape, { x: center.x + x, y: center.y + y })
}

function elbow(
  start: Point,
  end: Point,
  from?: Shape,
  to?: Shape,
  axis?: ArrowShape['axis'],
  ports: { from?: Port; to?: Port } = {},
  shift: ArrowShape['shift'] = {},
): Point[] {
  const a = from ? centerOf(from) : start
  const b = to ? centerOf(to) : end
  if ((from && ports.from) || (to && ports.to)) {
    // a port fixes where an end leaves and which way: out across its side
    const horizontal0 = Math.abs(b.x - a.x) >= Math.abs(b.y - a.y)
    const way = (shape: Shape | undefined, port: Port | undefined, toward: Point) =>
      port
        ? portAcross(port)
        : shape
          ? Math.abs(toward.x - centerOf(shape).x) >= Math.abs(toward.y - centerOf(shape).y)
          : horizontal0
    const startAcross = way(from, ports.from, b)
    const endAcross = way(to, ports.to, a)
    const face = (
      shape: Shape | undefined,
      port: Port | undefined,
      point: Point,
      other: Point,
      across: boolean,
    ) => {
      if (!shape) return point
      if (port) return portExit(shape, port)
      const center = centerOf(shape)
      return across
        ? facePoint(shape, other.x >= center.x ? 1 : -1, 0)
        : facePoint(shape, 0, other.y >= center.y ? 1 : -1)
    }
    const p = face(from, ports.from, start, b, startAcross)
    const q = face(to, ports.to, end, a, endAcross)
    if (startAcross && endAcross) {
      if (Math.abs(p.y - q.y) < 1) return [p, q]
      const mid = (p.x + q.x) / 2 + (shift.x ?? 0)
      return [p, { x: mid, y: p.y }, { x: mid, y: q.y }, q]
    }
    if (!startAcross && !endAcross) {
      if (Math.abs(p.x - q.x) < 1) return [p, q]
      const mid = (p.y + q.y) / 2 + (shift.y ?? 0)
      return [p, { x: p.x, y: mid }, { x: q.x, y: mid }, q]
    }
    return startAcross ? [p, { x: q.x, y: p.y }, q] : [p, { x: p.x, y: q.y }, q]
  }
  let horizontal = Math.abs(b.x - a.x) >= Math.abs(b.y - a.y)
  if (axis && from && to) {
    const clear = (lo: number, size: number, other: number, otherSize: number) =>
      lo + size <= other || other + otherSize <= lo
    const f = extent(from)
    const t = extent(to)
    if (axis === 'vertical' && clear(f.y, f.height, t.y, t.height)) horizontal = false
    if (axis === 'horizontal' && clear(f.x, f.width, t.x, t.width)) horizontal = true
  }
  const side = (shape: Shape | undefined, point: Point, other: Point): Point => {
    if (!shape) return point
    const center = centerOf(shape)
    return horizontal
      ? facePoint(shape, other.x >= center.x ? 1 : -1, 0)
      : facePoint(shape, 0, other.y >= center.y ? 1 : -1)
  }
  const p = side(from, start, b)
  const q = side(to, end, a)
  // the run across stays between the two faces when the objects come closer: past one of them
  // it would pass behind that object
  const between = (one: number, other: number, moved = 0) => {
    const half = Math.abs(one - other) / 2
    const most = from && to ? Math.max(0, half - GAP) : Infinity
    return (one + other) / 2 + Math.max(-most, Math.min(most, moved))
  }
  if (horizontal ? Math.abs(p.y - q.y) < 1 : Math.abs(p.x - q.x) < 1) return [p, q]
  if (horizontal) {
    const mid = between(p.x, q.x, shift.x)
    return [p, { x: mid, y: p.y }, { x: mid, y: q.y }, q]
  }
  const mid = between(p.y, q.y, shift.y)
  return [p, { x: p.x, y: mid }, { x: q.x, y: mid }, q]
}

const STEPS = 32

// An elbow's two corners pull the line into a curve that leaves and enters as the elbow does.
function curve(path: Point[]): Point[] {
  if (path.length !== 4) return path
  const [p, a, b, q] = path
  const tidy = (value: number) => Math.round(value * 1000) / 1000
  const at = (t: number): Point => {
    const u = 1 - t
    const mix = (k: 'x' | 'y') =>
      tidy(u * u * u * p[k] + 3 * u * u * t * a[k] + 3 * u * t * t * b[k] + t * t * t * q[k])
    return { x: mix('x'), y: mix('y') }
  }
  return [p, ...Array.from({ length: STEPS - 1 }, (_, index) => at((index + 1) / STEPS)), q]
}

const ARC = 8
// an arc this small stays within the room a detour leaves round the objects it passes
const BEND = 12

// A path with more corners keeps its runs and turns each corner into an arc.
function rounded(path: Point[], arc = ARC): Point[] {
  if (path.length < 3) return path
  const tidy = (value: number) => Math.round(value * 1000) / 1000
  const toward = (from: Point, to: Point, reach: number): Point => {
    const length = Math.hypot(to.x - from.x, to.y - from.y) || 1
    return {
      x: from.x + ((to.x - from.x) * reach) / length,
      y: from.y + ((to.y - from.y) * reach) / length,
    }
  }
  const points = [path[0]]
  for (let index = 1; index < path.length - 1; index++) {
    const corner = path[index]
    const before = path[index - 1]
    const after = path[index + 1]
    const reach = Math.min(
      BEND,
      Math.hypot(corner.x - before.x, corner.y - before.y) / 2,
      Math.hypot(after.x - corner.x, after.y - corner.y) / 2,
    )
    const a = toward(corner, before, reach)
    const b = toward(corner, after, reach)
    for (let step = 0; step <= arc; step++) {
      const t = step / arc
      const u = 1 - t
      points.push({
        x: tidy(u * u * a.x + 2 * u * t * corner.x + t * t * b.x),
        y: tidy(u * u * a.y + 2 * u * t * corner.y + t * t * b.y),
      })
    }
  }
  return [...points, path[path.length - 1]]
}

const STUB = 24

interface Span {
  x: number
  y: number
  width: number
  height: number
}

// Just past `face` along y, inside the first gap no obstacle in [x1, x2] fills.
function freeBand(face: number, dir: 1 | -1, x1: number, x2: number, obstacles: Span[]): number {
  const blocking = obstacles
    .filter((o) => o.x < x2 && o.x + o.width > x1)
    .map((o) => (dir > 0 ? [o.y, o.y + o.height] : [-(o.y + o.height), -o.y]))
    .sort((p, q) => p[0] - q[0])
  let cursor = dir * face
  let gap = Infinity
  for (const [start, end] of blocking) {
    if (end <= cursor) continue
    if (start > cursor) {
      gap = start - cursor
      break
    }
    cursor = end
  }
  return dir * (cursor + Math.min(STUB, gap / 2))
}

// Whether the straight run along y at `x` from `y1` to `y2` passes through an obstacle.
function cut(x: number, y1: number, y2: number, obstacles: Span[]): boolean {
  const lo = Math.min(y1, y2)
  const hi = Math.max(y1, y2)
  return obstacles.some((o) => o.x < x && o.x + o.width > x && o.y < hi && o.y + o.height > lo)
}

// Leaves and enters through the faces toward the gap between layers, then runs in a lane
// past every object in its span; both are measured against the objects as they are now.
// An end with an object sitting on that face uses its lane-side face, then the face behind.
// An end with a port on the lane's side leaves from there, unless an object stands beside it.
function detoured(
  from: Shape,
  to: Shape,
  detour: NonNullable<ArrowShape['detour']>,
  ports: { from?: Port; to?: Port },
  shapes: Iterable<Shape>,
): Point[] {
  const vertical = detour.side === 'left' || detour.side === 'right'
  const flip = (p: Point): Point => (vertical ? p : { x: p.y, y: p.x })
  const box = (turned: Shape): Span => {
    const shape = extent(turned)
    return vertical
      ? { x: shape.x, y: shape.y, width: shape.width, height: shape.height }
      : { x: shape.y, y: shape.x, width: shape.height, height: shape.width }
  }
  const f = box(from)
  const t = box(to)
  const obstacles = [...shapes]
    .filter((s) => s.id !== from.id && s.id !== to.id && connectable(s))
    .map(box)
  const far = detour.side === 'right' || detour.side === 'bottom'
  const down = t.y + t.height / 2 >= f.y + f.height / 2
  const above = down && t.y > f.y + f.height / 2
  const face = (shape: Shape, across: number, along: number) =>
    flip(vertical ? facePoint(shape, across, along) : facePoint(shape, along, across))
  // the way from an end out to its run toward the lane: stubs clear everything toward the
  // lane side, then the lane clears everything they span
  const leave = (shape: Shape, span: Span, dir: 1 | -1, others: Span[]) => {
    const x = span.x + span.width / 2
    const y = span.y + span.height / 2
    const through = (dir: 1 | -1) => {
      const edge = face(shape, 0, dir).y
      const run = far
        ? freeBand(edge, dir, x, Infinity, others)
        : freeBand(edge, dir, -Infinity, x, others)
      return {
        run,
        path: [
          { x, y: edge },
          { x, y: run },
        ],
        clear: !cut(x, edge, run, others),
      }
    }
    const first = through(dir)
    if (first.clear) return first
    const edge = face(shape, far ? 1 : -1, 0).x
    const beside = others.some(
      (o) => (far ? o.x + o.width > edge : o.x < edge) && o.y < y && o.y + o.height > y,
    )
    if (!beside) return { run: y, path: [{ x: edge, y }] }
    const behind = through(dir > 0 ? -1 : 1)
    return behind.clear ? behind : first
  }
  const atPort = (shape: Shape, port: Port | undefined, others: Span[]) => {
    if (!port) return
    const { x, y } = flip(portExit(shape, port))
    const beside = others.some(
      (o) => (far ? o.x + o.width > x : o.x < x) && o.y < y && o.y + o.height > y,
    )
    return beside ? undefined : { run: y, path: [{ x, y }] }
  }
  const out = atPort(from, ports.from, [t, ...obstacles])
  const back = atPort(to, ports.to, [f, ...obstacles])
  const start = out ?? leave(from, f, down ? 1 : -1, [t, ...obstacles])
  const end = back ?? leave(to, t, above ? -1 : 1, [f, ...obstacles])
  // beside both objects in full where it leaves from their sides, as the layout sets its lanes
  const sides = out && back ? [f.y, t.y, f.y + f.height, t.y + t.height] : []
  const lo = Math.min(start.run, end.run, ...sides)
  const hi = Math.max(start.run, end.run, ...sides)
  const inSpan = [f, t, ...obstacles.filter((o) => o.y < hi && o.y + o.height > lo)]
  const lane = far
    ? Math.max(...inSpan.map((o) => o.x + o.width)) + detour.offset
    : Math.min(...inSpan.map((o) => o.x)) - detour.offset
  return [
    ...start.path,
    { x: lane, y: start.run },
    { x: lane, y: end.run },
    ...end.path.reverse(),
  ].map(flip)
}

const LOOP = 24

type Side = 'top' | 'right' | 'bottom' | 'left'

// The side of its box a port lies on, as a line leaving it goes out of it.
function portSide(at: Port): Side {
  if (portAcross(at)) return at.x < 0.5 ? 'left' : 'right'
  return at.y < 0.5 ? 'top' : 'bottom'
}

const SIDE_OUT: Record<Side, Point> = {
  top: { x: 0, y: -1 },
  right: { x: 1, y: 0 },
  bottom: { x: 0, y: 1 },
  left: { x: -1, y: 0 },
}

/**
 * A line from an object back to itself. Each end leaves its side straight out, from its port
 * or, without one, the start out of the right side and the end into the top, and the line goes
 * round the box the shorter way, `LOOP` clear of it: out of the right, round the top right
 * corner and down into the top when neither end has a port.
 */
function loopAround(shape: Shape, ports: { from?: Port; to?: Port } = {}): Point[] {
  const tilt = turnOf(shape)
  if (tilt) {
    // drawn round the object as it lies upright, then turned with it
    const center = centerOf(shape)
    const upright = { ...shape, rotation: undefined } as Shape
    return loopAround(upright, ports).map((point) => turnedPoint(point, center, tilt))
  }
  const box = extent(shape)
  const left = box.x - LOOP
  const top = box.y - LOOP
  const right = box.x + box.width + LOOP
  const bottom = box.y + box.height + LOOP
  const exit = (port: Port | undefined, fallback: { point: Point; side: Side }) =>
    port ? { point: portExit(shape, port), side: portSide(port) } : fallback
  const start = exit(ports.from, {
    point: { x: box.x + box.width + GAP, y: box.y + box.height * 0.3 },
    side: 'right',
  })
  const end = exit(ports.to, {
    point: { x: box.x + box.width * 0.7, y: box.y - GAP },
    side: 'top',
  })
  // straight out of the side, as far as the box set `LOOP` round it
  const out = ({ point, side }: { point: Point; side: Side }): Point =>
    side === 'left'
      ? { x: left, y: point.y }
      : side === 'right'
        ? { x: right, y: point.y }
        : side === 'top'
          ? { x: point.x, y: top }
          : { x: point.x, y: bottom }
  const a = out(start)
  const b = out(end)
  // the way round, measured clockwise from the top left corner
  const wide = right - left
  const tall = bottom - top
  const round = 2 * (wide + tall)
  const along = (point: Point, side: Side) =>
    side === 'top'
      ? point.x - left
      : side === 'right'
        ? wide + point.y - top
        : side === 'bottom'
          ? wide + tall + right - point.x
          : 2 * wide + tall + bottom - point.y
  const corners: [number, Point][] = [
    [0, { x: left, y: top }],
    [wide, { x: right, y: top }],
    [wide + tall, { x: right, y: bottom }],
    [2 * wide + tall, { x: left, y: bottom }],
  ]
  const from = along(a, start.side)
  const clockwise = (((along(b, end.side) - from) % round) + round) % round
  const turn = clockwise <= round / 2 ? 1 : -1
  const span = turn > 0 ? clockwise : round - clockwise
  const passed = corners
    .map(([at, corner]) => {
      const ahead = ((((at - from) * turn) % round) + round) % round
      return { ahead, corner }
    })
    .filter(({ ahead }) => ahead > 1e-6 && ahead < span - 1e-6)
    .sort((p, q) => p.ahead - q.ahead)
    .map(({ corner }) => corner)
  return [start.point, a, ...passed, b, end.point]
}

// Whether world points are a loop as `loopAround` draws it round some box with these ports, at
// any turn: a stub out of each end, every run square to the next, and the last run lying to
// the first as the end's side lies to the start's. Such a loop is the board's own and is drawn
// again round its object as that moves, turns or changes size; once one of its corners is
// moved it no longer matches, and its corners are the user's bends.
function isLoop(points: readonly Point[], ports: { from?: Port; to?: Port }): boolean {
  if (points.length < 4 || points.length > 8) return false
  const runs = points.slice(1).map((p, i) => ({ x: p.x - points[i].x, y: p.y - points[i].y }))
  const length = (v: Point) => Math.hypot(v.x, v.y)
  const first = runs[0]
  const last = runs[runs.length - 1]
  const stub = (v: Point) => Math.abs(length(v) - (LOOP - GAP)) < 0.5
  if (!stub(first) || !stub(last)) return false
  for (let i = 0; i + 1 < runs.length; i++) {
    const u = runs[i]
    const v = runs[i + 1]
    if (Math.abs(u.x * v.x + u.y * v.y) >= 0.5 * (length(u) + length(v))) return false
  }
  const out = SIDE_OUT[ports.from ? portSide(ports.from) : 'right']
  const into = SIDE_OUT[ports.to ? portSide(ports.to) : 'top']
  const scale = length(first) * length(last)
  // the last run comes in against its side's way out
  const dot = (first.x * last.x + first.y * last.y) / scale
  const cross = (first.x * last.y - first.y * last.x) / scale
  return (
    Math.abs(dot + (out.x * into.x + out.y * into.y)) < 0.05 &&
    Math.abs(cross + (out.x * into.y - out.y * into.x)) < 0.05
  )
}

const CLEAR = 16
const OUTS: readonly Point[] = [
  { x: 1, y: 0 },
  { x: -1, y: 0 },
  { x: 0, y: 1 },
  { x: 0, y: -1 },
]

// the boxes a line may have to go round, kept for as long as the objects are the same
const blocks = new WeakMap<ReadonlyMap<string, Shape>, { id: string; box: Box }[]>()
function blocksOf(byId: ReadonlyMap<string, Shape>) {
  let list = blocks.get(byId)
  if (!list) {
    list = [...byId.values()]
      .filter(connectable)
      .map((shape) => ({ id: shape.id, box: extent(shape) }))
    blocks.set(byId, list)
  }
  return list
}

const overlaps = (a: Box, b: Box) =>
  a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + b.height && b.y < a.y + a.height

// the ways an end can leave: out of its port, or out of any side of the object it is held by
function leads(point: Point, shape?: Shape, port?: Port): Lead[] {
  if (!shape) return [{ exit: point }]
  const box = extent(shape)
  const center = centerOf(shape)
  if (port) {
    const exit = portExit(shape, port)
    const turn = turnOf(shape)
    const at = turnedPoint(exit, center, -turn)
    const dx = at.x - center.x
    const dy = at.y - center.y
    if (Math.abs(dx) > 1e-6 || Math.abs(dy) > 1e-6) {
      // straight out of the outline there, as the object is turned: along the axis nearest to
      // that, the line only gets further from the object
      const local =
        shape.type === 'ellipse'
          ? { x: dx / shape.width ** 2, y: dy / shape.height ** 2 }
          : shape.type === 'diamond'
            ? { x: Math.sign(dx) / shape.width, y: Math.sign(dy) / shape.height }
            : Math.abs(dx) * shape.height >= Math.abs(dy) * shape.width
              ? { x: Math.sign(dx), y: 0 }
              : { x: 0, y: Math.sign(dy) }
      const normal = turnedPoint(local, { x: 0, y: 0 }, turn)
      const across = Math.abs(normal.x) >= Math.abs(normal.y)
      const out = across ? { x: Math.sign(normal.x), y: 0 } : { x: 0, y: Math.sign(normal.y) }
      return [{ exit, box, out }]
    }
  }
  return OUTS.map((out) => ({ exit: facePoint(shape, out.x, out.y), out, box }))
}

// The way round the objects `plain` passes through; nothing when it passes through none, or
// no way round is found. An object an end lies on or in is not in its way: a line out of a box
// drawn on a larger one leaves across it.
function around(
  plain: Point[],
  start: Point,
  end: Point,
  from: Shape | undefined,
  to: Shape | undefined,
  ports: { from?: Port; to?: Port },
  byId: ReadonlyMap<string, Shape>,
): Point[] | undefined {
  const at = (point: Point, shape?: Shape): Box =>
    shape ? extent(shape) : { ...point, width: 0, height: 0 }
  const a = at(start, from)
  const b = at(end, to)
  const touches = (box: Box, other: Box) =>
    other.width ? overlaps(box, other) : crosses(box, other, other)
  const inWay = blocksOf(byId)
    .filter(
      ({ id, box }) => id !== from?.id && id !== to?.id && !touches(box, a) && !touches(box, b),
    )
    .map(({ box }) => box)
  const through = (box: Box) => plain.some((point, i) => i > 0 && crosses(box, plain[i - 1], point))
  if (!inWay.some(through)) return
  return avoidRoute(leads(start, from, ports.from), leads(end, to, ports.to), inWay, CLEAR)
}

/**
 * World points of the arrow path, following the objects its ends are attached to. A straight
 * line held by an object keeps its inner points as bends: they stay where they are while the
 * objects move, and move with the line itself. `spread` sets a straight line that shares its
 * two objects with others that far to one side of the line between their middles.
 */
export function routePoints(
  arrow: ArrowShape,
  byId: ReadonlyMap<string, Shape>,
  spread = 0,
): Point[] {
  const world = arrow.points.map((p) => ({ x: arrow.x + p.x, y: arrow.y + p.y }))
  const from = arrow.from ? byId.get(arrow.from) : undefined
  const to = arrow.to ? byId.get(arrow.to) : undefined
  let start = world[0]
  let end = world[world.length - 1]
  if (!from && !to && (arrow.route ?? 'straight') === 'straight') return world
  const ports = { from: arrow.fromAt, to: arrow.toAt }
  // an end someone put on another side than the lane's is not led to the lane
  const away = (port?: Port) => port && portSide(port) !== arrow.detour?.side
  const led = arrow.detour && !away(ports.from) && !away(ports.to)
  if (arrow.route !== 'straight' && arrow.route && arrow.detour && led && from && to) {
    const beside = detoured(from, to, arrow.detour, ports, byId.values())
    return arrow.route === 'curved' ? rounded(beside) : beside
  }
  // both ends on one object: a loop round it whatever the route, each end from its port
  const self = from && from === to ? from : undefined
  const clear = arrow.avoid || arrow.detour
  if (clear && arrow.route && arrow.route !== 'straight' && (from || to) && !self) {
    // as it lies by itself while nothing is in its way: the path it is drawn along
    const plain =
      arrow.route === 'curved'
        ? curve(elbow(start, end, from, to, arrow.axis, ports))
        : elbow(start, end, from, to, arrow.axis, ports, arrow.shift)
    const round = around(plain, start, end, from, to, ports, byId)
    // a line holds so many points: a curve takes its corners in fewer steps to stay within them
    const corners = (round?.length ?? 0) - 2
    const arc = Math.min(ARC, Math.floor((MAX_LINE_POINTS - 2) / corners) - 1)
    if (round && round.length <= MAX_LINE_POINTS && (arrow.route === 'elbow' || arc >= 1))
      return arrow.route === 'curved' ? rounded(round, arc) : round
  }
  if (arrow.route === 'elbow')
    return self
      ? loopAround(self, ports)
      : elbow(start, end, from, to, arrow.axis, ports, arrow.shift)
  if (arrow.route === 'curved')
    return self
      ? rounded(loopAround(self, ports))
      : curve(elbow(start, end, from, to, arrow.axis, ports))
  const bends = world.slice(1, -1)
  if (self && (!bends.length || isLoop(world, ports))) return loopAround(self, ports)
  // each end leaves toward its nearest bend, or the other end
  const first = bends[0] ?? (to ? centerOf(to) : end)
  const last = bends[bends.length - 1] ?? (from ? centerOf(from) : start)
  if (from) start = arrow.fromAt ? portExit(from, arrow.fromAt) : outlinePoint(from, first)
  if (to) end = arrow.toAt ? portExit(to, arrow.toAt) : outlinePoint(to, last)
  if (spread && from && to && !bends.length) {
    const a = centerOf(from)
    const b = centerOf(to)
    const length = Math.hypot(b.x - a.x, b.y - a.y) || 1
    const shift = { x: (-(b.y - a.y) / length) * spread, y: ((b.x - a.x) / length) * spread }
    const moved = (point: Point) => ({ x: point.x + shift.x, y: point.y + shift.y })
    const aside = (shape: Shape) => ({ ...shape, x: shape.x + shift.x, y: shift.y + shape.y })
    // a line parallel to the one between the middles, met on each outline set aside with it
    return [outlinePoint(aside(from), moved(b)), outlinePoint(aside(to), moved(a))]
  }
  return [start, ...bends, end]
}

export const MAX_LINE_POINTS = 64

/**
 * The path of a straight line whose bends are its own to set, as it lies on the board: where
 * it was last routed, so one of several lines fanned out between two objects is its own line.
 * Nothing for an elbow or a curve, or for a loop the board draws round an object itself.
 */
export function bendPath(arrow: ArrowShape, byId: ReadonlyMap<string, Shape>): Point[] | undefined {
  if ((arrow.route ?? 'straight') !== 'straight') return
  const world = arrow.points.map((p) => ({ x: arrow.x + p.x, y: arrow.y + p.y }))
  const self = arrow.from && arrow.from === arrow.to && byId.has(arrow.from)
  if (self && (world.length <= 2 || isLoop(world, { from: arrow.fromAt, to: arrow.toAt }))) return
  return world
}

/** The four places an end can be fixed to: the middle of each side of the object's box. */
export const SIDE_PORTS: readonly Port[] = [
  { x: 0.5, y: 0 },
  { x: 1, y: 0.5 },
  { x: 0.5, y: 1 },
  { x: 0, y: 0.5 },
]

/** Where a side port shows on the object: on its outline. */
export function sidePortPoint(shape: Shape, at: Port): Point {
  return outlinePoint(shape, portPoint(shape, at))
}

/** The side port of the object within `reach` of `point`, the nearest of them. */
export function sidePort(shape: Shape, point: Point, reach: number): Port | undefined {
  let best: Port | undefined
  let nearest = reach
  for (const at of SIDE_PORTS) {
    const on = sidePortPoint(shape, at)
    const far = Math.hypot(on.x - point.x, on.y - point.y)
    if (far <= nearest) [best, nearest] = [at, far]
  }
  return best
}

/** The arrow with an end fixed to a port of the object it holds, or free of one. */
export function withPort(arrow: ArrowShape, end: 'start' | 'end', at?: Port): ArrowShape {
  const key = end === 'start' ? 'fromAt' : 'toAt'
  const { [key]: _, ...rest } = arrow
  const held = end === 'start' ? arrow.from : arrow.to
  return (at && held ? { ...rest, [key]: { ...at } } : rest) as ArrowShape
}

const MAX_SHIFT = 20000

/**
 * The middle run of an elbow as it lies on the board, the one that can be set aside: its two
 * ends, and whether it runs up and down. Nothing for an elbow without one (a single corner or
 * a straight run), one led beside its objects, or a loop.
 */
export function elbowRun(
  arrow: ArrowShape,
  byId: ReadonlyMap<string, Shape>,
): { a: Point; b: Point; upright: boolean } | undefined {
  if (arrow.route !== 'elbow') return
  const from = arrow.from ? byId.get(arrow.from) : undefined
  const to = arrow.to ? byId.get(arrow.to) : undefined
  if ((arrow.detour && from && to) || (from && from === to)) return
  const points = routePoints(arrow, byId)
  if (points.length !== 4) return
  // led round an object, it has no run of its own to set aside
  if (arrow.avoid) {
    const { avoid: _, ...plain } = arrow
    const own = routePoints(plain, byId)
    if (own.length !== 4 || own.some((p, i) => p.x !== points[i].x || p.y !== points[i].y)) return
  }
  const [, a, b] = points
  return { a, b, upright: Math.abs(a.x - b.x) < Math.abs(a.y - b.y) }
}

/**
 * The elbow with its middle run through `point`. Within `slack` of where the run lies by
 * itself, halfway between the ends, it is left there.
 */
export function withRunAt(
  arrow: ArrowShape,
  shapes: readonly Shape[],
  point: Point,
  slack: number,
): ArrowShape {
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const run = elbowRun(arrow, byId)
  if (!run) return arrow
  const moved = run.upright ? point.x - run.a.x : point.y - run.a.y
  // set across for an upright run and up or down for a level one: it is that run's alone
  const way = run.upright ? 'x' : 'y'
  const by = Math.max(-MAX_SHIFT, Math.min(MAX_SHIFT, (arrow.shift?.[way] ?? 0) + moved))
  const { shift: _, ...rest } = arrow
  return (Math.abs(by) < slack ? rest : { ...rest, shift: { [way]: by } }) as ArrowShape
}

/**
 * The straight line with a bend of its own at `point`: the point at `at` of its path moved
 * there, or with `insert` a new one set before it. A bend within `slack` of the straight run
 * between its neighbours is no bend, and is dropped.
 */
export function withBend(
  arrow: ArrowShape,
  shapes: readonly Shape[],
  at: number,
  point: Point,
  insert: boolean,
  slack: number,
): ArrowShape {
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const path = bendPath(arrow, byId)
  if (!path) return arrow
  if (at < 1 || at > path.length - (insert ? 1 : 2)) return arrow
  if (insert && path.length >= MAX_LINE_POINTS) return arrow
  path.splice(at, insert ? 0 : 1, point)
  // the run it would lie on is the line's without it: a held end leaves toward its nearest bend
  const without = path.filter((_, index) => index !== at)
  const plain = arrowThrough(arrow, without)
  // set aside, as it is again once it has no bend, from the lines it shares its objects with
  const fan = spreads(shapes.map((shape) => (shape.id === arrow.id ? plain : shape)))
  const straight = routePoints(plain, byId, fan.get(arrow.id))
  const a = straight[at - 1] ?? path[at - 1]
  const b = straight[at] ?? path[at + 1]
  const run = Math.hypot(b.x - a.x, b.y - a.y)
  const along = run ? ((point.x - a.x) * (b.x - a.x) + (point.y - a.y) * (b.y - a.y)) / run : 0
  const off = run
    ? Math.abs((point.x - a.x) * (b.y - a.y) - (point.y - a.y) * (b.x - a.x)) / run
    : Math.hypot(point.x - a.x, point.y - a.y)
  if (off < slack && along >= 0 && along <= run) path.splice(at, 1)
  return arrowThrough(arrow, path)
}

const SPREAD = 14

// How far each straight line that shares both its objects with another sits to one side, so
// none lies on top of another: the lines between two objects, either way, fan out evenly.
function spreads(shapes: readonly Shape[]): Map<string, number> {
  const groups = new Map<string, ArrowShape[]>()
  for (const shape of shapes) {
    if (shape.type !== 'arrow' || !shape.from || !shape.to || shape.from === shape.to) continue
    if ((shape.route ?? 'straight') !== 'straight' || shape.fromAt || shape.toAt) continue
    if (shape.points.length > 2) continue
    const key = shape.from < shape.to ? `${shape.from}\n${shape.to}` : `${shape.to}\n${shape.from}`
    const group = groups.get(key)
    if (group) group.push(shape)
    else groups.set(key, [shape])
  }
  const out = new Map<string, number>()
  for (const group of groups.values()) {
    if (group.length < 2) continue
    group.forEach((arrow, index) => {
      const side = (index - (group.length - 1) / 2) * SPREAD
      // measured across the line from the lower id to the higher, whichever way the arrow runs
      out.set(arrow.id, arrow.from! < arrow.to! ? side : -side)
    })
  }
  return out
}

/**
 * The arrow without the port of an end that holds no object. A port is a place on the object an
 * end meets, so it goes with the end: it must not come back on whatever the end meets next.
 */
export function withoutLoosePorts(arrow: ArrowShape): ArrowShape {
  if ((arrow.from || !arrow.fromAt) && (arrow.to || !arrow.toAt)) return arrow
  const next = { ...arrow }
  if (!next.from) delete next.fromAt
  if (!next.to) delete next.toAt
  return next
}

/**
 * The arrow between `start` and `end` with its ends held by `from` and `to`, built on `base`
 * when an end of an arrow is dragged.
 */
/** Whether the ends of a line are the ones the layout of a diagram gives it: on the side its lane runs. */
export function sidePorts(arrow: ArrowShape): boolean {
  const side = arrow.detour?.side
  const on = (port: ArrowShape['fromAt']) => port && portSide(port) === side
  return Boolean(on(arrow.fromAt) && on(arrow.toAt))
}

export function attachedArrow(
  id: string,
  start: Point,
  end: Point,
  from?: string,
  to?: string,
  base?: ArrowShape,
): ArrowShape {
  const arrow: ArrowShape = {
    ...(base ?? { id, type: 'arrow', color: '#253247', x: 0, y: 0, width: 1, height: 1 }),
    points: [],
    from,
    to,
  } as ArrowShape
  if (!from) delete arrow.from
  if (!to) delete arrow.to
  // a port is a place on the object an end met: it goes when that end meets another or none
  if (base?.from !== from) delete arrow.fromAt
  if (base?.to !== to) delete arrow.toAt
  if (base?.from !== from || base?.to !== to) {
    delete arrow.shift
    // the layout placed both ends, for the two objects the line joined
    if (base && sidePorts(base)) {
      delete arrow.fromAt
      delete arrow.toAt
    }
  }
  const drawn = arrowThrough(arrow, [start, end])
  // attached ends are routed with their objects; a free line bends between its own ends
  return from || to ? drawn : arrowThrough(drawn, routePoints(drawn, new Map()))
}

export function arrowThrough(arrow: ArrowShape, points: Point[]): ArrowShape {
  const left = Math.min(...points.map((p) => p.x))
  const top = Math.min(...points.map((p) => p.y))
  const right = Math.max(...points.map((p) => p.x))
  const bottom = Math.max(...points.map((p) => p.y))
  return {
    ...arrow,
    x: left,
    y: top,
    width: Math.max(1, right - left),
    height: Math.max(1, bottom - top),
    points: points.map((p) => ({ x: p.x - left, y: p.y - top })),
  }
}

const same = (a: ArrowShape, b: ArrowShape) =>
  a.x === b.x &&
  a.y === b.y &&
  a.width === b.width &&
  a.height === b.height &&
  a.from === b.from &&
  a.to === b.to &&
  a.points.length === b.points.length &&
  a.points.every((p, i) => p.x === b.points[i].x && p.y === b.points[i].y)

/**
 * Re-routes every attached arrow against the objects as they are now; an end whose
 * object is gone keeps its last position. Unchanged arrows keep their identity.
 */
export function followConnectors(shapes: Shape[]): Shape[] {
  if (!shapes.some((shape) => shape.type === 'arrow' && (shape.from || shape.to))) return shapes
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const spread = spreads(shapes)
  let changed = false
  const next = shapes.map((shape) => {
    if (shape.type !== 'arrow' || (!shape.from && !shape.to)) return shape
    let arrow = shape
    const live = (id?: string) =>
      id && byId.has(id) && connectable(byId.get(id)!) ? id : undefined
    if (live(arrow.from) !== arrow.from || live(arrow.to) !== arrow.to)
      arrow = withoutLoosePorts({ ...arrow, from: live(arrow.from), to: live(arrow.to) })
    const routed = arrowThrough(arrow, routePoints(arrow, byId, spread.get(arrow.id)))
    if (same(routed, shape)) return shape
    changed = true
    return routed
  })
  return changed ? next : shapes
}

/** The point `at` of the way along a polyline (halfway by default), where an arrow label sits. */
export function midpoint(points: readonly Point[], at = 0.5): Point {
  const lengths = points.slice(1).map((p, i) => Math.hypot(p.x - points[i].x, p.y - points[i].y))
  let half = lengths.reduce((sum, length) => sum + length, 0) * at
  for (let i = 0; i < lengths.length; i++) {
    if (half <= lengths[i] && lengths[i] > 0) {
      const t = half / lengths[i]
      return {
        x: points[i].x + (points[i + 1].x - points[i].x) * t,
        y: points[i].y + (points[i + 1].y - points[i].y) * t,
      }
    }
    half -= lengths[i]
  }
  // past the last run by a rounding error, or a path that ends on a run of no length
  return at > 0.5 ? points[points.length - 1] : points[0]
}

export function removeShapes(shapes: Shape[], ids: ReadonlySet<string>): Shape[] {
  const kept = shapes.filter((shape) => !ids.has(shape.id))
  if (kept.length === shapes.length) return shapes
  const nodes = new Set(shapes.filter(connectable).map((shape) => shape.id))
  const links = new Map<string, ArrowShape & { from: string; to: string }>()
  for (const shape of kept) {
    if (shape.type !== 'arrow' || !shape.from || !shape.to || shape.from === shape.to) continue
    if (nodes.has(shape.from) && nodes.has(shape.to))
      links.set(shape.id, shape as ArrowShape & { from: string; to: string })
  }
  if (!links.size) return kept
  const key = (from: string, to: string) => JSON.stringify([from, to])
  const joined = new Set([...links.values()].map((arrow) => key(arrow.from, arrow.to)))
  const pending = new Set([...ids].filter((id) => nodes.has(id)))
  const dropped = new Set<string>()
  for (let healed = true; healed;) {
    healed = false
    for (const id of pending) {
      const ins = [...links.values()].filter((arrow) => arrow.to === id)
      const outs = [...links.values()].filter((arrow) => arrow.from === id)
      // many in and many out: which pairs belong together is anyone's guess
      if (!ins.length || !outs.length || (ins.length > 1 && outs.length > 1)) continue
      if ([...ins, ...outs].some((arrow) => arrow.locked)) continue
      healed = true
      pending.delete(id)
      nodes.delete(id)
      for (const arrow of [...ins, ...outs]) {
        links.delete(arrow.id)
        dropped.add(arrow.id)
      }
      let reused = false
      for (const a of ins)
        for (const b of outs) {
          if (a.from === b.to || joined.has(key(a.from, b.to))) continue
          joined.add(key(a.from, b.to))
          const base = ins.length === 1 && reused ? b : a
          reused = true
          const label = base.label || b.label
          // the joined line runs between other objects: the bends and the run offset of the old
          // one do not fit it, and each end keeps the port it had on the object it still meets
          const { fromAt: _from, toAt: _to, shift: _shift, ...plain } = base
          const ends = [base.points[0], base.points[base.points.length - 1]]
          links.set(base.id, {
            ...plain,
            from: a.from,
            to: b.to,
            points: ends,
            ...(a.fromAt ? { fromAt: a.fromAt } : {}),
            ...(b.toAt ? { toAt: b.toAt } : {}),
            ...(label ? { label } : {}),
          })
          dropped.delete(base.id)
        }
    }
  }
  return kept.filter((shape) => !dropped.has(shape.id)).map((shape) => links.get(shape.id) ?? shape)
}
