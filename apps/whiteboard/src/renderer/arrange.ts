import type { Shape } from '../shared/board'
import { bounds } from './geometry'
import { poolRiders, withPools } from './swimlanes'

export type Align = 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom'
export type Layer = 'front' | 'forward' | 'backward' | 'back'

/** The selection grown to whole groups, so a group is picked and moved as one. */
export function withGroups(shapes: readonly Shape[], ids: Iterable<string>): Set<string> {
  const chosen = new Set(ids)
  const groups = new Set(
    shapes.filter((s) => chosen.has(s.id) && s.group).map((s) => s.group as string),
  )
  if (!groups.size) return chosen
  for (const shape of shapes) if (shape.group && groups.has(shape.group)) chosen.add(shape.id)
  return chosen
}

export function reorder(shapes: Shape[], ids: ReadonlySet<string>, layer: Layer): Shape[] {
  const picked = shapes.filter((s) => ids.has(s.id))
  const rest = shapes.filter((s) => !ids.has(s.id))
  if (!picked.length || !rest.length) return shapes
  if (layer === 'front') return [...rest, ...picked]
  if (layer === 'back') return [...picked, ...rest]
  const next = [...shapes]
  const step = layer === 'forward' ? 1 : -1
  const order = step > 0 ? [...next.keys()].reverse() : [...next.keys()]
  for (const index of order) {
    const swap = index + step
    if (!ids.has(next[index].id) || swap < 0 || swap >= next.length || ids.has(next[swap].id))
      continue
    ;[next[index], next[swap]] = [next[swap], next[index]]
  }
  return next
}

const keyOf = (shape: Shape) => (shape.group ? `g:${shape.group}` : `s:${shape.id}`)

interface Unit {
  box: Shape[]
  riders: Shape[]
}

// Groups line up as one block; ungrouped objects line up on their own. A pool is always
// whole, and what sits in its lanes rides along without counting toward its box.
function units(shapes: readonly Shape[], ids: ReadonlySet<string>): Unit[] {
  const scope = withPools(shapes, ids)
  const riders = poolRiders(shapes, ids)
  const byKey = new Map<string, Unit>()
  for (const shape of shapes) {
    if (!scope.has(shape.id) || shape.locked) continue
    const lane = riders.get(shape.id)
    const key = keyOf(lane ?? shape)
    const unit = byKey.get(key) ?? { box: [], riders: [] }
    ;(lane ? unit.riders : unit.box).push(shape)
    byKey.set(key, unit)
  }
  return [...byKey.values()].filter((unit) => unit.box.length)
}

function shift(shapes: Shape[], moves: Map<string, { x: number; y: number }>): Shape[] {
  if (!moves.size) return shapes
  return shapes.map((shape) => {
    const move = moves.get(shape.id)
    return move && (move.x || move.y)
      ? { ...shape, x: shape.x + move.x, y: shape.y + move.y }
      : shape
  })
}

export function align(shapes: Shape[], ids: ReadonlySet<string>, edge: Align): Shape[] {
  const blocks = units(shapes, ids)
  if (blocks.length < 2) return shapes
  const all = bounds(blocks.flatMap((block) => block.box))
  const moves = new Map<string, { x: number; y: number }>()
  for (const block of blocks) {
    const box = bounds(block.box)
    const x =
      edge === 'left'
        ? all.x - box.x
        : edge === 'right'
          ? all.x + all.width - box.x - box.width
          : edge === 'center'
            ? all.x + all.width / 2 - box.x - box.width / 2
            : 0
    const y =
      edge === 'top'
        ? all.y - box.y
        : edge === 'bottom'
          ? all.y + all.height - box.y - box.height
          : edge === 'middle'
            ? all.y + all.height / 2 - box.y - box.height / 2
            : 0
    for (const shape of [...block.box, ...block.riders]) moves.set(shape.id, { x, y })
  }
  return shift(shapes, moves)
}

/** Equal gaps between the blocks, keeping the outermost two where they are. */
export function distribute(
  shapes: Shape[],
  ids: ReadonlySet<string>,
  axis: 'horizontal' | 'vertical',
): Shape[] {
  const blocks = units(shapes, ids).map((block) => ({ block, box: bounds(block.box) }))
  if (blocks.length < 3) return shapes
  const horizontal = axis === 'horizontal'
  blocks.sort((a, b) => (horizontal ? a.box.x - b.box.x : a.box.y - b.box.y))
  const start = horizontal ? blocks[0].box.x : blocks[0].box.y
  const last = blocks[blocks.length - 1].box
  const end = horizontal ? last.x + last.width : last.y + last.height
  const used = blocks.reduce((sum, { box }) => sum + (horizontal ? box.width : box.height), 0)
  const gap = (end - start - used) / (blocks.length - 1)
  const moves = new Map<string, { x: number; y: number }>()
  let cursor = start
  for (const { block, box } of blocks) {
    const delta = cursor - (horizontal ? box.x : box.y)
    for (const shape of [...block.box, ...block.riders])
      moves.set(shape.id, horizontal ? { x: delta, y: 0 } : { x: 0, y: delta })
    cursor += (horizontal ? box.width : box.height) + gap
  }
  return shift(shapes, moves)
}

// a pool's lanes and title are one group for good: grouping and ungrouping pass them by
const free = (shape: Shape, ids: ReadonlySet<string>) =>
  ids.has(shape.id) && shape.type !== 'lane' && shape.type !== 'pool'

export function group(shapes: Shape[], ids: ReadonlySet<string>, id: string): Shape[] {
  if (shapes.filter((shape) => free(shape, ids)).length < 2) return shapes
  return shapes.map((shape) => (free(shape, ids) ? { ...shape, group: id } : shape))
}

export function ungroup(shapes: Shape[], ids: ReadonlySet<string>): Shape[] {
  if (!shapes.some((shape) => free(shape, ids) && shape.group)) return shapes
  return shapes.map((shape) => {
    if (!free(shape, ids) || !shape.group) return shape
    const { group: _, ...rest } = shape
    return rest as Shape
  })
}

export function setLocked(shapes: Shape[], ids: ReadonlySet<string>, locked: boolean): Shape[] {
  return shapes.map((shape) => {
    if (!ids.has(shape.id) || Boolean(shape.locked) === locked) return shape
    if (locked) return { ...shape, locked: true }
    const { locked: _, ...rest } = shape
    return rest as Shape
  })
}

// `outer` are the copies made so far: a line kept in the branch may end on any of them
function copiedFold(branch: Shape[], outer: Map<string, string>, id: () => string): Shape[] {
  const ids = new Map([...outer, ...branch.map((shape): [string, string] => [shape.id, id()])])
  return branch.map((shape) => {
    const copy = { ...shape, id: ids.get(shape.id)! }
    delete copy.key
    delete copy.table
    delete copy.group
    if (copy.folded) copy.folded = copiedFold(copy.folded as Shape[], ids, id)
    if (copy.type === 'arrow') {
      const from = copy.from && ids.get(copy.from)
      const to = copy.to && ids.get(copy.to)
      delete copy.from
      delete copy.to
      if (from) copy.from = from
      else delete copy.fromAt
      if (to) copy.to = to
      else delete copy.toAt
    }
    return copy as Shape
  })
}

/** Copies shifted by `offset` under new ids and groups; a connector stays attached to what is copied with it. */
export function copyShapes(
  items: readonly Shape[],
  offset: { x: number; y: number },
  id: () => string,
): Shape[] {
  const ids = new Map(items.map((shape) => [shape.id, id()]))
  const groups = new Map<string, string>()
  return items.map((shape) => {
    const copy = { ...shape, id: ids.get(shape.id)!, x: shape.x + offset.x, y: shape.y + offset.y }
    // the row of a table stays with the object drawn from it, not with a copy
    delete copy.key
    delete copy.table
    if (shape.group) {
      if (!groups.has(shape.group)) groups.set(shape.group, id())
      copy.group = groups.get(shape.group)
    }
    // a collapsed topic is copied with the branch it keeps, under ids of its own
    if (copy.folded) copy.folded = copiedFold(copy.folded as Shape[], ids, id)
    if (copy.type === 'arrow') {
      const from = copy.from && ids.get(copy.from)
      const to = copy.to && ids.get(copy.to)
      delete copy.from
      delete copy.to
      if (from) copy.from = from
      if (to) copy.to = to
      // an end copied without its object keeps no port on it
      if (!from) delete copy.fromAt
      if (!to) delete copy.toAt
    }
    return copy as Shape
  })
}
