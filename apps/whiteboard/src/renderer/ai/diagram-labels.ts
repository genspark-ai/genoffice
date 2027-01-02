import type { Point, Shape } from '../../shared/board'
import { connectable, midpoint } from '../connectors'
import { bounds, type Box } from '../geometry'
import { overhang } from '../shape-layout'

// the places along a line its label is tried at, those nearest to its middle first
const PLACES = Array.from({ length: 37 }, (_, i) => 0.05 + i * 0.025)
  .map((at) => Math.round(at * 1e3) / 1e3)
  .sort((a, b) => Math.abs(a - 0.5) - Math.abs(b - 0.5) || a - b)
// around the end of a line, for its head
const HEAD = 12
// What a label is worth moving for: words nobody can read count most, then words on an object,
// then another line that runs through them or turns under them, and seems to be theirs. A hidden
// head says nothing about where a line leads; a turn of its own or a place off the middle matters
// only among places that are free otherwise.
const COST = { label: 60, object: 30, line: 12, head: 12, turn: 2, off: 4 }

/** How much of the run from `a` to `b` lies in the box. */
function within(a: Point, b: Point, box: Box): number {
  let [from, to] = [0, 1]
  for (const [start, step, low, high] of [
    [a.x, b.x - a.x, box.x, box.x + box.width],
    [a.y, b.y - a.y, box.y, box.y + box.height],
  ]) {
    if (!step) {
      if (start <= low || start >= high) return 0
      continue
    }
    const [enter, leave] = [(low - start) / step, (high - start) / step].sort((p, q) => p - q)
    from = Math.max(from, enter)
    to = Math.min(to, leave)
  }
  return to > from ? (to - from) * Math.hypot(b.x - a.x, b.y - a.y) : 0
}

/** The share of `box` that `other` covers. */
function covered(box: Box, other: Box): number {
  const wide = Math.min(box.x + box.width, other.x + other.width) - Math.max(box.x, other.x)
  const high = Math.min(box.y + box.height, other.y + other.height) - Math.max(box.y, other.y)
  return wide > 0 && high > 0 ? (wide * high) / (box.width * box.height) : 0
}

/**
 * The labels of the lines `ids` moved along them to where they can be read: clear of the
 * objects, of each other, of the other lines and of the heads, and otherwise halfway. The lines
 * have their points already. Where a label stood before plays no part, so that the same board
 * always comes out the same; the list itself when nothing moves.
 */
export function placeLabels(shapes: Shape[], ids: ReadonlySet<string>): Shape[] {
  const lines = shapes
    .filter((shape) => shape.type === 'arrow')
    .map((shape) => {
      const path = shape.points.map((p) => ({ x: shape.x + p.x, y: shape.y + p.y }))
      return {
        shape,
        path,
        // a level line has no height, and still meets what lies over it
        box: bounds(path.map((p) => ({ x: p.x - 1, y: p.y - 1, width: 2, height: 2 }))),
        at: shape.labelAt,
        label: overhang(shape)[0] as Box | undefined,
        moves: ids.has(shape.id) && !shape.locked,
      }
    })
  const moving = lines.filter((line) => line.moves && line.label)
  if (!moving.length) return shapes
  const objects = shapes.filter((shape) => connectable(shape)).map((shape) => bounds([shape]))
  const sizes = new Map(moving.map((line) => [line, line.label!]))
  for (const line of moving) line.label = undefined

  const settle = (line: (typeof lines)[number]) => {
    const { width, height } = sizes.get(line)!
    const label = (at: number): Box => {
      const middle = midpoint(line.path, at)
      return { x: middle.x - width / 2, y: middle.y - height / 2, width, height }
    }
    const area = {
      x: line.box.x - width / 2,
      y: line.box.y - height / 2,
      width: line.box.width + width,
      height: line.box.height + height,
    }
    const meets = (box: Box) =>
      box.x < area.x + area.width &&
      area.x < box.x + box.width &&
      box.y < area.y + area.height &&
      area.y < box.y + box.height
    // what the line runs inside of is a backdrop, and no more covers its label than the line
    const tip = line.path[line.path.length - 1]
    const holds = (box: Box) =>
      [line.path[0], tip].every(
        (p) => p.x > box.x && p.x < box.x + box.width && p.y > box.y && p.y < box.y + box.height,
      )
    const near = objects.filter((box) => meets(box) && !holds(box))
    const others = lines.filter((other) => other !== line)
    const labels = others.flatMap((other) => (other.label && meets(other.label) ? other.label : []))
    const paths = others.filter((other) => meets(other.box))
    const turns = ({ shape, path }: (typeof lines)[number], box: Box) =>
      shape.route === 'curved'
        ? 0
        : path.slice(1, -1).filter((p) => covered({ ...p, width: 1, height: 1 }, box)).length
    const end = { x: tip.x - HEAD, y: tip.y - HEAD, width: HEAD * 2, height: HEAD * 2 }
    const cost = (at: number, box: Box) => {
      let sum = COST.off * Math.abs(at - 0.5) + COST.turn * turns(line, box)
      for (const other of labels) {
        const share = covered(box, other)
        if (share) sum += COST.label * (0.2 + share)
      }
      let cut = 0
      for (const object of near) {
        const share = covered(box, object)
        sum += COST.object * share
        cut = Math.max(cut, share)
      }
      // the deepest cut counts most: words wider than their gap lose a letter at both ends
      // rather than all of it at one
      if (cut) sum += COST.object * (0.2 + 4 * cut)
      for (const other of paths) {
        const length = other.path.reduce(
          (all, p, i) => (i ? all + within(other.path[i - 1], p, box) : 0),
          0,
        )
        if (length)
          sum += COST.line * (1 + length / Math.min(box.width, box.height) + turns(other, box))
      }
      return sum + COST.head * covered(end, box)
    }
    let best = { at: 0.5, label: label(0.5), sum: Infinity }
    for (const at of PLACES) {
      // those that follow are further off still
      if (COST.off * Math.abs(at - 0.5) >= best.sum) break
      const box = label(at)
      const sum = cost(at, box)
      if (sum < best.sum - 1e-6) best = { at, label: box, sum }
    }
    line.at = best.at === 0.5 ? undefined : best.at
    line.label = best.label
  }
  // the second time each knows where the others went
  for (let round = 0; round < 2; round++) moving.forEach(settle)

  const placed = new Map(moving.map((line) => [line.shape.id, line.at]))
  let changed = false
  const next = shapes.map((shape) => {
    if (shape.type !== 'arrow' || !placed.has(shape.id)) return shape
    const at = placed.get(shape.id)
    if (at === shape.labelAt) return shape
    changed = true
    const { labelAt: _, ...rest } = shape
    return at === undefined ? rest : { ...rest, labelAt: at }
  })
  return changed ? next : shapes
}
