import { turnOf, type Point, type Shape } from '../shared/board'
import { arrowThrough, centerOf } from './connectors'
import { bounds, turnedPoint } from './geometry'

const TURNS = new Set<Shape['type']>([
  'note',
  'text',
  'ellipse',
  'diamond',
  'comment',
  'rectangle',
  'image',
])

/** Whether the object can stand at an angle; a frame, a pool and its lanes stay upright. */
export function rotatable(shape: Shape): boolean {
  return TURNS.has(shape.type)
}

// a line no object holds is turned through its points
const loose = (shape: Shape) =>
  shape.type === 'pen' || (shape.type === 'arrow' && !shape.from && !shape.to)

// a line's box is never thinner than one unit, so its middle is that of its points
function middleOf(shape: Shape): Point {
  if (!('points' in shape)) return centerOf(shape)
  const box = bounds(shape.points.map((point) => ({ ...point, width: 0, height: 0 })))
  return { x: shape.x + box.x + box.width / 2, y: shape.y + box.y + box.height / 2 }
}

const whole = (degrees: number) => {
  const turn = Math.round(((degrees % 360) + 360) * 10) / 10
  return turn % 360
}

/** The object standing at `degrees` clockwise; upright carries no angle. */
export function withTurn(shape: Shape, degrees: number): Shape {
  if (!rotatable(shape)) return shape
  const { rotation: _, ...upright } = shape as Shape & { rotation?: number }
  const turn = whole(degrees)
  return (turn ? { ...upright, rotation: turn } : upright) as Shape
}

/** Where the point `u`, `v` of the object's box (0..1 across and down) is on the board. */
export function boxPoint(shape: Shape, u: number, v: number): Point {
  return turnedPoint(
    { x: shape.x + shape.width * u, y: shape.y + shape.height * v },
    centerOf(shape),
    turnOf(shape),
  )
}

/** The board point as the object's own upright box sees it. */
export function uprightPoint(shape: Shape, point: Point): Point {
  return turnedPoint(point, centerOf(shape), -turnOf(shape))
}

/**
 * Every unlocked object named turned by `degrees`: about `about` when given, as one piece,
 * or each about its own middle. The list itself when none of them turns.
 */
export function rotateShapes(
  shapes: Shape[],
  ids: ReadonlySet<string>,
  degrees: number,
  about?: Point,
): Shape[] {
  if (!whole(degrees)) return shapes
  let changed = false
  const next = shapes.map((shape) => {
    if (!ids.has(shape.id) || shape.locked) return shape
    if (rotatable(shape)) {
      changed = true
      const middle = turnedPoint(centerOf(shape), about ?? centerOf(shape), degrees)
      return withTurn(
        { ...shape, x: middle.x - shape.width / 2, y: middle.y - shape.height / 2 },
        turnOf(shape) + degrees,
      )
    }
    if (!loose(shape) || !('points' in shape)) return shape
    changed = true
    const middle = about ?? middleOf(shape)
    const points = shape.points.map((point) =>
      turnedPoint({ x: shape.x + point.x, y: shape.y + point.y }, middle, degrees),
    )
    if (shape.type === 'arrow') return arrowThrough(shape, points)
    const box = bounds(points.map((point) => ({ ...point, width: 0, height: 0 })))
    return {
      ...shape,
      x: box.x,
      y: box.y,
      width: Math.max(1, box.width),
      height: Math.max(1, box.height),
      points: points.map((point) => ({ x: point.x - box.x, y: point.y - box.y })),
    }
  })
  return changed ? next : shapes
}

/** The objects among these that a turn moves. */
export function turners(shapes: readonly Shape[]): Shape[] {
  return shapes.filter((shape) => !shape.locked && (rotatable(shape) || loose(shape)))
}

/** Whether any of the objects would turn. */
export function turnable(shapes: readonly Shape[]): boolean {
  return turners(shapes).length > 0
}

/** The middle a selection turns about: its own for one object, the middle of them all otherwise. */
export function pivot(shapes: readonly Shape[]): Point {
  const turning = turners(shapes)
  return turning.length === 1 ? middleOf(turning[0]) : centerOf(bounds(turning))
}

/**
 * The object with its far corner dragged by `dx`, `dy` on the board; the near corner stays
 * where it is, however the object stands.
 */
export function stretched(shape: Shape, dx: number, dy: number, size: (value: number) => number) {
  const turn = turnOf(shape)
  const by = turnedPoint({ x: dx, y: dy }, { x: 0, y: 0 }, -turn)
  if (!turn) return { ...shape, width: size(shape.width + dx), height: size(shape.height + dy) }
  const width = size(Math.round(shape.width + by.x))
  const height = size(Math.round(shape.height + by.y))
  const near = boxPoint(shape, 0, 0)
  const middle = turnedPoint({ x: near.x + width / 2, y: near.y + height / 2 }, near, turn)
  return { ...shape, x: middle.x - width / 2, y: middle.y - height / 2, width, height }
}

/** The angle a drag from `from` to `to` around `about` turns through, in degrees. */
export function dragTurn(about: Point, from: Point, to: Point): number {
  const angle = (point: Point) => Math.atan2(point.y - about.y, point.x - about.x)
  return ((angle(to) - angle(from)) * 180) / Math.PI
}

/** The angle settled on: steps of 15 when `stepped`, else whole degrees that catch on quarter turns. */
export function settled(degrees: number, stepped: boolean): number {
  if (stepped) return whole(Math.round(degrees / 15) * 15)
  const quarter = Math.round(degrees / 90) * 90
  return whole(Math.abs(degrees - quarter) <= 4 ? quarter : Math.round(degrees))
}

/** How far one press of a turning key goes: a step of 15, or a quarter turn when `quarter`. */
export function turnStep(clockwise: boolean, quarter: boolean): number {
  return (clockwise ? 1 : -1) * (quarter ? 90 : 15)
}
