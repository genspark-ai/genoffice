import { describe, expect, it } from 'vitest'
import { applyOps } from '../src/ops/board-ops'
import { avoidRoute, crosses } from '../src/renderer/avoid-route'
import { elbowRun, followConnectors } from '../src/renderer/connectors'
import { extent, type Box } from '../src/renderer/geometry'
import { lookOf, withStyle } from '../src/renderer/style'
import { shapeSchema, type ArrowShape, type Point, type Shape } from '../src/shared/board'

const box = (id: string, x: number, y: number, width = 100, height = 60): Shape =>
  ({ id, type: 'rectangle', color: '#ffffff', x, y, width, height }) as Shape
const line = (extra: Partial<ArrowShape> = {}): ArrowShape =>
  ({
    id: 'l',
    type: 'arrow',
    color: '#000000',
    x: 0,
    y: 0,
    width: 1,
    height: 1,
    points: [
      { x: 0, y: 0 },
      { x: 1, y: 1 },
    ],
    from: 'a',
    to: 'b',
    route: 'elbow',
    avoid: true,
    ...extra,
  }) as ArrowShape

const routed = (shapes: Shape[]) =>
  followConnectors(shapes).find((shape) => shape.id === 'l') as ArrowShape
const path = (arrow: ArrowShape): Point[] =>
  arrow.points.map((point) => ({ x: arrow.x + point.x, y: arrow.y + point.y }))
const said = (shapes: Shape[]) =>
  path(routed(shapes))
    .map((point) => `${point.x},${point.y}`)
    .join(' ')
const through = (points: Point[], shape: Shape) =>
  points.some((point, index) => index > 0 && crosses(extent(shape), points[index - 1], point))
const square = (points: Point[]) =>
  points.every(
    (point, index) => !index || point.x === points[index - 1].x || point.y === points[index - 1].y,
  )

describe('a connector that goes round the objects in its way', () => {
  const a = box('a', 0, 0)
  const b = box('b', 400, 0)
  const wall = box('c', 200, -20, 60, 100)

  it('lies as any elbow does while nothing is in its way', () => {
    expect(said([a, b, line()])).toBe(said([a, b, line({ avoid: undefined })]))
    // an object beside the line is not in its way
    const aside = box('c', 200, 100)
    expect(said([a, b, aside, line()])).toBe(said([a, b, line({ avoid: undefined })]))
  })

  it('goes round an object between its ends, clear of it, the shorter way', () => {
    expect(through(path(routed([a, b, wall, line({ avoid: undefined })])), wall)).toBe(true)
    expect(said([a, b, wall, line()])).toBe('50,-4 50,-36 450,-36 450,-4')
    // with the object further up, under it
    expect(said([a, b, box('c', 200, -60, 60, 100), line()])).toBe('50,64 50,76 450,76 450,64')
  })

  it('goes round every object in its way, and again as they move', () => {
    const far = box('b', 600, 0)
    const tall = box('d', 350, -100, 60, 300)
    const points = path(routed([a, far, wall, tall, line()]))
    expect(square(points)).toBe(true)
    expect([through(points, wall), through(points, tall)]).toEqual([false, false])
    const moved = followConnectors([
      a,
      far,
      wall,
      { ...tall, y: 400 },
      routed([a, far, wall, tall, line()]),
    ])
    // as it would lie drawn anew: where it lay before does not count
    expect(said(moved)).toBe(said([a, far, wall, { ...tall, y: 400 }, line()]))
    expect(path(routed(moved))).toHaveLength(4)
  })

  it('leaves and enters by the ports its ends are fixed to', () => {
    const under = line({ fromAt: { x: 0.5, y: 1 }, toAt: { x: 0.5, y: 1 } })
    expect(said([a, b, wall, under])).toBe('50,64 50,96 450,96 450,64')
    const points = path(
      routed([a, b, wall, line({ fromAt: { x: 1, y: 0.5 }, toAt: { x: 0, y: 0.5 } })]),
    )
    expect([points[0], points[points.length - 1]]).toEqual([
      { x: 104, y: 30 },
      { x: 396, y: 30 },
    ])
    expect([square(points), through(points, wall)]).toEqual([true, false])
  })

  it('leads a free end, and a curve, round as well', () => {
    const loose = line({
      to: undefined,
      points: [
        { x: 0, y: 0 },
        { x: 450, y: 30 },
      ],
    })
    expect(said([a, wall, loose])).toBe('50,-4 50,-36 450,-36 450,30')
    const curved = path(routed([a, b, wall, line({ route: 'curved' })]))
    expect(curved.length).toBeGreaterThan(4)
    expect(through(curved, wall)).toBe(false)
  })

  it('does not take an object its end lies on, a frame or another line for an obstacle', () => {
    const under = box('c', -50, -50, 300, 200)
    expect(said([under, a, b, line()])).toBe(said([a, b, line({ avoid: undefined })]))
    const frame = { ...wall, type: 'frame', text: '' } as Shape
    expect(said([a, b, frame, line()])).toBe(said([a, b, line({ avoid: undefined })]))
  })

  it('is left as it lies where there is no way round, and on a straight line', () => {
    // the end is shut in on every side
    const ring = [
      box('n', 380, -40, 140, 20),
      box('s', 380, 80, 140, 20),
      box('w', 360, -40, 20, 140),
      box('e', 520, -40, 20, 140),
    ]
    expect(said([a, b, ...ring, line()])).toBe(said([a, b, ...ring, line({ avoid: undefined })]))
    expect(said([a, b, wall, line({ route: 'straight' })])).toBe(
      said([a, b, wall, line({ route: 'straight', avoid: undefined })]),
    )
  })

  it('does not leave by a side with an object right outside it', () => {
    // close above the start: the room the line would leave through is that object's
    const near = box('n', 20, -14, 60, 8)
    const points = path(routed([a, b, wall, near, line()]))
    expect([through(points, wall), through(points, near)]).toEqual([false, false])
    expect(points[0]).toEqual({ x: 50, y: 64 })
  })

  it('goes by the curve as it is drawn, and keeps within the points a line holds', () => {
    // the elbow between them turns clear of the object; the curve cuts the corner through it
    const low = box('b', 400, 300)
    const corner = box('c', 150, 60, 60, 60)
    const plain = path(routed([a, low, corner, line({ route: 'curved', avoid: undefined })]))
    expect(through(path(routed([a, low, corner, line({ avoid: undefined })])), corner)).toBe(false)
    expect(through(plain, corner)).toBe(true)
    expect(through(path(routed([a, low, corner, line({ route: 'curved' })])), corner)).toBe(false)
    // walls reaching up and down by turns: a corner for each
    const far = box('b', 1400, 0)
    const walls = Array.from({ length: 6 }, (_, index) =>
      box(`w${index}`, 200 + index * 180, index % 2 ? -2000 : -40, 40, 2100),
    )
    for (const route of ['elbow', 'curved'] as const) {
      const made = routed([a, far, ...walls, line({ route })])
      expect(path(made).length).toBeGreaterThan(8)
      expect(shapeSchema.safeParse(made).success).toBe(true)
      expect(walls.some((shape) => through(path(made), shape))).toBe(false)
    }
  })

  it('leaves a turned object out of the side its port is on', () => {
    // near the end of the top side, which faces up whichever way the object leans
    for (const rotation of [30, -30]) {
      const turned = { ...box('a', 0, 0, 160, 60), rotation } as Shape
      const points = path(routed([turned, b, wall, line({ fromAt: { x: 0.9, y: 0 } })]))
      expect(points[1].x).toBeCloseTo(points[0].x)
      expect(points[1].y).toBeLessThan(points[0].y)
      expect(through(points, wall)).toBe(false)
    }
  })

  it('leaves a curve alone that passes beside an object without going through it', () => {
    // in the corner the curve bends away from: within the box round a step of it, not on it
    const low = box('b', 400, 300)
    const beside = box('c', 140, 90, 60, 60)
    const plain = path(routed([a, low, beside, line({ route: 'curved', avoid: undefined })]))
    expect(through(plain, beside)).toBe(false)
    expect(path(routed([a, low, beside, line({ route: 'curved' })]))).toEqual(plain)
    // a slanted run is through a box only where it is: not wherever the boxes round them meet
    const square = { x: 0, y: 0, width: 10, height: 10 }
    expect(crosses(square, { x: 8, y: 20 }, { x: 20, y: 8 })).toBe(false)
    expect(crosses(square, { x: 8, y: 11 }, { x: 11, y: 8 })).toBe(true)
    expect(crosses(square, { x: 0, y: 10 }, { x: 10, y: 20 })).toBe(false)
  })

  it('has a middle run to set aside only while it lies as an elbow does', () => {
    const byId = (shapes: Shape[]) => new Map(shapes.map((shape) => [shape.id, shape]))
    const low = box('b', 400, 200)
    expect(elbowRun(routed([a, low, line()]), byId([a, low]))).toBeDefined()
    const blocked = [a, low, box('c', 220, 0, 60, 300)]
    expect(elbowRun(routed([...blocked, line()]), byId(blocked))).toBeUndefined()
  })

  it('stays quick on a board of many objects', () => {
    const many = Array.from({ length: 2000 }, (_, index) =>
      box(`m${index}`, 150 + (index % 40) * 90, -2000 + Math.floor(index / 40) * 90, 50, 50),
    )
    const far = box('b', 4000, 0)
    const started = performance.now()
    const points = path(routed([a, far, ...many, line()]))
    expect(performance.now() - started).toBeLessThan(3000)
    expect(square(points)).toBe(true)
    expect(many.some((shape) => through(points, shape))).toBe(false)
  })
})

describe('the way round found by itself', () => {
  const wide: Box = { x: 100, y: -40, width: 50, height: 100 }

  it('keeps the margin from each obstacle and turns as few corners as it can', () => {
    const way = avoidRoute([{ exit: { x: 0, y: 0 } }], [{ exit: { x: 300, y: 0 } }], [wide], 10)!
    expect(way).toEqual([
      { x: 0, y: 0 },
      { x: 0, y: -50 },
      { x: 300, y: -50 },
      { x: 300, y: 0 },
    ])
  })

  it('finds none from inside an obstacle', () => {
    expect(
      avoidRoute([{ exit: { x: 120, y: 0 } }], [{ exit: { x: 300, y: 0 } }], [wide], 10),
    ).toBeUndefined()
  })
})

describe('turning it on and off', () => {
  it('is part of the look of an elbow or a curve, not of a straight line', () => {
    const on = withStyle(line({ avoid: undefined }), { avoid: true }) as ArrowShape
    expect(on.avoid).toBe(true)
    expect(shapeSchema.safeParse(on).success).toBe(true)
    expect('avoid' in withStyle(on, { avoid: false })!).toBe(false)
    expect(
      withStyle(line({ route: 'straight', avoid: undefined }), { avoid: true }),
    ).toBeUndefined()
    expect(lookOf(on).patch.avoid).toBe(true)
    expect('avoid' in lookOf(line({ route: 'straight' })).patch).toBe(false)
  })

  it('is set by an operation, kept from elbow to curve and dropped on a straight line', () => {
    const board = { shapes: [box('a', 0, 0), box('b', 400, 0), box('c', 200, -20, 60, 100)] }
    let next = 0
    const run = (shapes: Shape[], ops: unknown[]) =>
      applyOps({ shapes }, ops, { id: () => `n${next++}` })
    const made = run(board.shapes, [
      { op: 'connect', from: 'a', to: 'b', route: 'elbow', avoid: true },
    ])
    const arrow = made.board.shapes[3] as ArrowShape
    expect([arrow.avoid, through(path(arrow), board.shapes[2])]).toEqual([true, false])
    const curved = run(made.board.shapes, [{ op: 'update', id: [arrow.id], route: 'curved' }])
    expect((curved.board.shapes[3] as ArrowShape).avoid).toBe(true)
    const straight = run(made.board.shapes, [{ op: 'update', id: [arrow.id], route: 'straight' }])
    expect('avoid' in straight.board.shapes[3]).toBe(false)
    const off = run(made.board.shapes, [{ op: 'style', id: [arrow.id], avoid: false }])
    expect(through(path(off.board.shapes[3] as ArrowShape), board.shapes[2])).toBe(true)
    // on a straight line there is nothing for it to do
    const plain = run(board.shapes, [{ op: 'connect', from: 'a', to: 'b', avoid: true }])
    expect('avoid' in plain.board.shapes[3]).toBe(false)
  })
})
