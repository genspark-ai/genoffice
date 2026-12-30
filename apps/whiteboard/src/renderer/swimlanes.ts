import type { LaneShape, Point, Shape } from '../shared/board'
import { removeShapes } from './connectors'
import { bounds, extent, overlaps, type Box, type Camera } from './geometry'

export const LANE_HEADER = 36
export const POOL_TITLE = 40
const SMALLEST = { length: 160, thickness: 60 }

export interface SwimlaneSpec {
  title?: string
  lanes: string[]
  // horizontal: lanes are rows and the flow runs left to right
  orientation: 'horizontal' | 'vertical'
  origin: Point
  laneSize?: { length: number; thickness: number | number[] }
}

/** A pool: an optional title bar over lanes that share one group, in lane order. */
export function swimlaneShapes(spec: SwimlaneSpec, id: () => string): Shape[] {
  const vertical = spec.orientation === 'vertical'
  const length = spec.laneSize?.length ?? (vertical ? 520 : 900)
  const sizes = spec.lanes.map((_, index) => {
    const size = spec.laneSize?.thickness ?? (vertical ? 260 : 150)
    return typeof size === 'number' ? size : (size[index] ?? SMALLEST.thickness)
  })
  const group = id()
  const top = spec.origin.y + (spec.title ? POOL_TITLE : 0)
  let across = vertical ? spec.origin.x : top
  const lanes: Shape[] = spec.lanes.map((text, index) => {
    const at = across
    across += sizes[index]
    return {
      id: id(),
      type: 'lane',
      group,
      color: '#f1f5f9',
      text,
      ...(vertical
        ? { x: at, y: top, width: sizes[index], height: length, vertical: true }
        : { x: spec.origin.x, y: at, width: length, height: sizes[index] }),
    }
  })
  if (!spec.title) return lanes
  const title: Shape = {
    id: id(),
    type: 'pool',
    group,
    color: '#e2e8f0',
    text: spec.title,
    ...spec.origin,
    width: vertical ? across - spec.origin.x : length,
    height: POOL_TITLE,
  }
  return [title, ...lanes]
}

const isLane = (shape: Shape): shape is LaneShape => shape.type === 'lane'

export function poolLanes(shapes: readonly Shape[], group: string): LaneShape[] {
  return shapes
    .filter((shape): shape is LaneShape => isLane(shape) && shape.group === group)
    .sort((a, b) => (a.vertical ? a.x - b.x : a.y - b.y))
}

/** The pool a selection is, when it is nothing but one pool's lanes and title. */
export function poolGroup(selected: readonly Shape[]): string | undefined {
  const group = selected[0]?.group
  if (!group || !selected.some(isLane)) return
  return selected.every((s) => s.group === group && (isLane(s) || s.type === 'pool'))
    ? group
    : undefined
}

export function laneAt(shapes: readonly Shape[], box: Box): LaneShape | undefined {
  const x = box.x + box.width / 2
  const y = box.y + box.height / 2
  return shapes.find(
    (lane): lane is LaneShape =>
      isLane(lane) &&
      x >= lane.x &&
      x <= lane.x + lane.width &&
      y >= lane.y &&
      y <= lane.y + lane.height,
  )
}

// What sits in the lanes: by its center, leaving out attached connectors, which follow their ends.
function contained(
  shapes: readonly Shape[],
  lanes: readonly LaneShape[],
  skip: ReadonlySet<string>,
) {
  const ids = new Set<string>()
  for (const shape of shapes) {
    if (isLane(shape) || shape.type === 'pool' || shape.locked || skip.has(shape.id)) continue
    if (shape.type === 'arrow' && (shape.from || shape.to)) continue
    if (laneAt(lanes, shape)) ids.add(shape.id)
  }
  return ids
}

// Every part of each pool that `ids` touches: a pool is moved, copied and removed whole.
function poolParts(shapes: readonly Shape[], ids: ReadonlySet<string>): ReadonlySet<string> {
  const part = (shape: Shape) => isLane(shape) || shape.type === 'pool'
  const groups = new Set(
    shapes.filter((s) => ids.has(s.id) && part(s) && s.group).map((s) => s.group as string),
  )
  if (!groups.size) return ids
  return new Set([
    ...ids,
    ...shapes.filter((s) => part(s) && s.group && groups.has(s.group)).map((s) => s.id),
  ])
}

/** What carries the objects lying wholly inside it: a frame, or a box set to hold. */
export const isHolder = (shape: Shape): boolean =>
  shape.type === 'frame' || (shape.type === 'rectangle' && Boolean(shape.holds))

const within = (box: Box, around: Box): boolean =>
  box.x >= around.x &&
  box.y >= around.y &&
  box.x + box.width <= around.x + around.width &&
  box.y + box.height <= around.y + around.height

/**
 * What a selection drag over `area` picks: the objects it touches, but a frame or a pool only
 * when all of it is inside, so a drag within one picks what lies there and leaves it be.
 */
export function swept(shapes: readonly Shape[], area: Box): string[] {
  const part = (shape: Shape) => isLane(shape) || shape.type === 'pool'
  return shapes
    .filter((shape) => {
      if (shape.type === 'frame') return within(extent(shape), area)
      if (!part(shape)) return overlaps(area, extent(shape))
      const whole = shape.group
        ? shapes.filter((other) => part(other) && other.group === shape.group)
        : [shape]
      return within(bounds(whole), area)
    })
    .map((shape) => shape.id)
}

/** The smallest frame around the spot: the one a click on its empty inside means. */
export function frameAt(shapes: readonly Shape[], { x, y }: Point): Shape | undefined {
  return shapes
    .filter(
      (shape) => shape.type === 'frame' && within({ x, y, width: 0, height: 0 }, extent(shape)),
    )
    .sort((a, b) => a.width * a.height - b.width * b.height)[0]
}

/**
 * What each object lies in: the smallest of the frames wholly around it and the lane its middle
 * is in. A pool lies in a frame as a whole; an attached connector lies in nothing, since it
 * follows its ends.
 */
function holders(shapes: readonly Shape[], seated = true): Map<string, Shape> {
  const frames = shapes.flatMap((frame, index) => (isHolder(frame) ? [{ frame, index }] : []))
  const lanes = seated ? shapes.filter(isLane) : []
  const part = (shape: Shape) => (isLane(shape) || shape.type === 'pool') && shape.group
  const pools = new Map<string, Box>()
  for (const group of new Set(shapes.flatMap((shape) => part(shape) || [])))
    pools.set(group, bounds(shapes.filter((shape) => part(shape) === group)))
  const boxOf = (shape: Shape): Box => pools.get(part(shape) || '') ?? bounds([shape])
  const roomOf = (shape: Shape) => shape.width * shape.height
  const held = new Map<string, Shape>()
  const seats: [Shape, LaneShape[]][] = []
  shapes.forEach((shape, index) => {
    if (shape.type === 'arrow' && (shape.from || shape.to)) return
    const box = boxOf(shape)
    const area = box.width * box.height
    let holder: Shape | undefined
    let size = Infinity
    for (const { frame, index: at } of frames) {
      const room = frame.width * frame.height
      // of two frames on the same spot, the one drawn first holds the other
      const larger = !isHolder(shape) || room > area || (room === area && at < index)
      // a box on its side holds what lies in it as it stands
      if (frame !== shape && room < size && larger && within(box, extent(frame))) {
        holder = frame
        size = room
      }
    }
    if (holder) held.set(shape.id, holder)
    if (isLane(shape) || shape.type === 'pool') return
    const x = shape.x + shape.width / 2
    const y = shape.y + shape.height / 2
    // the lanes its middle is in, the innermost first
    const under = lanes
      .filter((lane) => within({ x, y, width: 0, height: 0 }, lane) && roomOf(lane) < size)
      .sort((a, b) => roomOf(a) - roomOf(b))
    if (under.length) seats.push([shape, under])
  })
  // a frame is not in a lane of a pool it is around, nor in one that lies in it by way of
  // other frames and pools: nothing lies in itself, however they are laid over each other
  const inItself = (frame: Shape, lane: LaneShape) => {
    if (within(boxOf(lane), extent(frame))) return true
    let at: Shape | undefined = lane
    for (let steps = 0; at && at !== frame && steps <= shapes.length; steps++) at = held.get(at.id)
    return at === frame
  }
  for (const [shape, under] of seats) {
    const lane = isHolder(shape) ? under.find((lane) => !inItself(shape, lane)) : under[0]
    if (lane) held.set(shape.id, lane)
  }
  return held
}

/** The frame or holding box each object lies wholly in, the smallest of several. */
export const framesAround = (shapes: readonly Shape[]): Map<string, Shape> => holders(shapes, false)

/**
 * What the pools and frames that `ids` touch carry, each with the outermost of them it lies in:
 * what sits in a lane or inside a frame, and what those hold in turn. A locked object stays,
 * and so does what it holds.
 */
export function poolRiders(shapes: readonly Shape[], ids: ReadonlySet<string>) {
  const parts = poolParts(shapes, ids)
  const riders = new Map<string, Shape>()
  if (!shapes.some((s) => parts.has(s.id) && (isHolder(s) || isLane(s)))) return riders
  const held = holders(shapes)
  for (const shape of shapes) {
    if (shape.locked) continue
    const seen = new Set([shape.id])
    let top: Shape | undefined
    for (let at = held.get(shape.id); at && !at.locked && !seen.has(at.id); at = held.get(at.id)) {
      seen.add(at.id)
      if (parts.has(at.id)) top = at
    }
    if (top) riders.set(shape.id, top)
  }
  return riders
}

/**
 * `ids` grown to whole pools and to what their lanes and frames carry: the unit that is moved,
 * lined up and copied.
 */
export function withPools(shapes: readonly Shape[], ids: ReadonlySet<string>): ReadonlySet<string> {
  const parts = poolParts(shapes, ids)
  const riders = poolRiders(shapes, parts)
  if (parts === ids && [...riders.keys()].every((id) => ids.has(id))) return ids
  return poolParts(shapes, new Set([...parts, ...riders.keys()]))
}

/** `withPools` plus the connectors attached only to objects in it, for a copy. */
export function withPoolLinks(shapes: readonly Shape[], ids: ReadonlySet<string>) {
  const scope = withPools(shapes, ids)
  if (scope === ids) return ids
  const links = shapes.filter(
    (s) =>
      s.type === 'arrow' &&
      (s.from || s.to) &&
      (!s.from || scope.has(s.from)) &&
      (!s.to || scope.has(s.to)),
  )
  return new Set([...scope, ...links.map((link) => link.id)])
}

/** How far to shift a copy: past the copied pool, and past any lanes already lying there. */
export function copyOffset(shapes: readonly Shape[], items: readonly Shape[]): Point {
  const parts = items.filter((item) => isLane(item) || item.type === 'pool')
  if (!parts.length) return { x: 24, y: 24 }
  const box = bounds(parts)
  const step = box.height + 48
  const taken = shapes.filter((shape) => isLane(shape) || shape.type === 'pool')
  let y = step
  while (taken.some((part) => overlaps({ ...box, y: box.y + y }, part))) y += step
  return { x: 0, y }
}

// Restacks the pool's lanes edge to edge in the given order at one length; the title follows,
// and what sits in a lane moves with it unless `carry` is off.
function stack(
  shapes: Shape[],
  group: string,
  lanes: LaneShape[],
  length: number,
  carry = true,
): Shape[] {
  const before = poolLanes(shapes, group)
  if (!before.length || !lanes.length) return shapes
  const vertical = Boolean(before[0].vertical)
  const title = shapes.find((shape) => shape.type === 'pool' && shape.group === group)
  const first = bounds(before)
  // a title an imported drawing keeps apart from its lanes stays apart: the gap holds a row
  const start = title ? { x: title.x, y: Math.max(title.y + title.height, first.y) } : first
  const placed = new Map<string, LaneShape>()
  let across = vertical ? start.x : start.y
  for (const lane of lanes) {
    placed.set(
      lane.id,
      vertical
        ? { ...lane, x: across, y: start.y, height: length }
        : { ...lane, x: start.x, y: across, width: length },
    )
    across += vertical ? lane.width : lane.height
  }
  const moves = new Map<string, Point>()
  const taken = new Set<string>()
  for (const lane of carry ? before : []) {
    const to = placed.get(lane.id)
    const inside = contained(shapes, [lane], taken)
    for (const id of inside) taken.add(id)
    if (!to || (to.x === lane.x && to.y === lane.y)) continue
    for (const id of inside) moves.set(id, { x: to.x - lane.x, y: to.y - lane.y })
  }
  const known = new Set(before.map((lane) => lane.id))
  const added = lanes.filter((lane) => !known.has(lane.id)).map((lane) => placed.get(lane.id)!)
  const last = before.reduce((index, lane) => Math.max(index, shapes.indexOf(lane)), -1)
  const same = (a: Shape, b: Shape) =>
    a.x === b.x && a.y === b.y && a.width === b.width && a.height === b.height
  const next: Shape[] = []
  shapes.forEach((shape, index) => {
    if (shape === title) {
      const fitted = { ...shape, x: start.x, width: vertical ? across - start.x : length }
      next.push(same(fitted, shape) ? shape : fitted)
    } else if (isLane(shape) && shape.group === group) {
      const to = placed.get(shape.id)
      if (to) next.push(same(to, shape) ? shape : to)
    } else {
      const move = moves.get(shape.id)
      next.push(move ? { ...shape, x: shape.x + move.x, y: shape.y + move.y } : shape)
    }
    if (index === last) next.push(...added)
  })
  return next
}

const lengthOf = (lane: LaneShape) => (lane.vertical ? lane.height : lane.width)
const thick = (lane: LaneShape, size: number): LaneShape =>
  lane.vertical ? { ...lane, width: size } : { ...lane, height: size }

// A lane's far corner sets its own thickness and the length of every lane in the pool.
export function resizeLane(shapes: Shape[], laneId: string, dx: number, dy: number): Shape[] {
  const lane = shapes.find((shape): shape is LaneShape => isLane(shape) && shape.id === laneId)
  if (!lane?.group) return shapes
  const along = lane.vertical ? dy : dx
  const across = lane.vertical ? dx : dy
  const size = Math.max(SMALLEST.thickness, (lane.vertical ? lane.width : lane.height) + across)
  return stack(
    shapes,
    lane.group,
    poolLanes(shapes, lane.group).map((item) => (item.id === laneId ? thick(item, size) : item)),
    Math.max(SMALLEST.length, lengthOf(lane) + along),
  )
}

/** Sets every lane's thickness and the pool's length, leaving what sits in the lanes alone. */
export function sizePool(shapes: Shape[], group: string, sizes: number[], length: number) {
  const lanes = poolLanes(shapes, group)
  return stack(
    shapes,
    group,
    lanes.map((lane, index) => thick(lane, sizes[index] ?? SMALLEST.thickness)),
    length,
    false,
  )
}

export function addLane(
  shapes: Shape[],
  group: string,
  after: string | undefined,
  id: string,
  text: string,
): Shape[] {
  const lanes = poolLanes(shapes, group)
  if (!lanes.length) return shapes
  const found = lanes.findIndex((lane) => lane.id === after)
  const index = found < 0 ? lanes.length - 1 : found
  const { locked: _, ...model } = lanes[index]
  lanes.splice(index + 1, 0, { ...model, id, text })
  return stack(shapes, group, lanes, lengthOf(lanes[0]))
}

/**
 * Takes objects off the board. A lane goes with what sits in it, the lanes after it close
 * the gap, and a pool left without lanes loses its title.
 */
export function removeWithPools(shapes: Shape[], ids: ReadonlySet<string>): Shape[] {
  const lanes = shapes.filter((shape): shape is LaneShape => isLane(shape) && ids.has(shape.id))
  if (!lanes.length) return removeShapes(shapes, ids)
  const gone = new Set([...ids, ...contained(shapes, lanes, ids)])
  let next = shapes
  for (const group of new Set(lanes.flatMap((lane) => (lane.group ? [lane.group] : [])))) {
    const kept = poolLanes(next, group).filter((lane) => !gone.has(lane.id))
    const held = shapes.some(
      (s) => (isLane(s) || s.type === 'pool') && s.group === group && s.locked,
    )
    // a pool with a locked part keeps its gap: closing it would move what is locked
    if (held && kept.length) continue
    if (kept.length) next = stack(next, group, kept, lengthOf(kept[0]))
    else
      for (const s of shapes)
        if (s.type === 'pool' && s.group === group && !s.locked) gone.add(s.id)
  }
  // healing first, so a flow that ran through the lane is rejoined around it
  return removeShapes(next, gone).filter(
    (s) => !(s.type === 'arrow' && s.from && s.to && gone.has(s.from) && gone.has(s.to)),
  )
}

export function removeLane(shapes: Shape[], laneId: string): Shape[] {
  const lane = shapes.find((shape): shape is LaneShape => isLane(shape) && shape.id === laneId)
  if (!lane?.group || poolLanes(shapes, lane.group).length < 2) return shapes
  return removeWithPools(shapes, new Set([laneId]))
}

// Over the lane's header; a row lane's name runs bottom to top, so its field is turned to match.
export function laneEditorBox(lane: LaneShape, camera: Camera) {
  const header = LANE_HEADER * camera.zoom
  const long = (lane.vertical ? lane.width : lane.height) * camera.zoom
  const width = long
  const height = header
  const x = lane.x * camera.zoom + camera.x + (lane.vertical ? long : header) / 2
  const y = lane.y * camera.zoom + camera.y + (lane.vertical ? header : long) / 2
  return {
    left: x - width / 2,
    top: y - height / 2,
    width,
    height,
    fontSize: Math.min(Math.max(12, 14 * camera.zoom), header * 0.7),
    // the usual padding and border would use up a thin header
    padding: '0 4px',
    borderWidth: 0,
    lineHeight: `${height}px`,
    transform: lane.vertical ? undefined : 'rotate(-90deg)',
  }
}
