import { describe, expect, it } from 'vitest'
import { boardSchema, type ArrowShape, type Shape } from '../src/shared/board'
import { onePage, pageShapes } from './one-page'
import {
  attachedArrow,
  connectTarget,
  followConnectors,
  midpoint,
  outlinePoint,
  removeShapes,
  arrowThrough,
  routePoints,
  SIDE_PORTS,
  elbowRun,
  sidePort,
  sidePortPoint,
  withPort,
  withRunAt,
} from '../src/renderer/connectors'
import {
  align,
  copyShapes,
  distribute,
  group,
  reorder,
  ungroup,
  withGroups,
} from '../src/renderer/arrange'
import { diagramShapes, layerNodes } from '../src/renderer/ai/diagram-layout'
import { makeReplyShapes, parseBoardReply } from '../src/renderer/ai/board-assistant'

const box = (id: string, x: number, y: number, extra: Partial<Shape> = {}): Shape =>
  ({
    id,
    type: 'rectangle',
    x,
    y,
    width: 100,
    height: 60,
    color: '#ffffff',
    text: id,
    ...extra,
  }) as Shape

const link = (from: string, to: string, extra: Partial<ArrowShape> = {}): ArrowShape => ({
  id: `${from}-${to}`,
  type: 'arrow',
  x: 0,
  y: 0,
  width: 1,
  height: 1,
  color: '#253247',
  points: [
    { x: 0, y: 0 },
    { x: 1, y: 1 },
  ],
  from,
  to,
  ...extra,
})

const ends = (arrow: Shape) => {
  if (arrow.type !== 'arrow') throw new Error('not an arrow')
  const p = arrow.points
  return [
    { x: arrow.x + p[0].x, y: arrow.y + p[0].y },
    { x: arrow.x + p[p.length - 1].x, y: arrow.y + p[p.length - 1].y },
  ]
}

describe('connectors', () => {
  it('meets the outline of rectangles, ellipses and diamonds on the line between centers', () => {
    expect(outlinePoint(box('a', 0, 0), { x: 500, y: 30 })).toEqual({ x: 104, y: 30 })
    const ellipse = box('e', 0, 0, { type: 'ellipse' })
    expect(outlinePoint(ellipse, { x: 50, y: 500 })).toEqual({ x: 50, y: 64 })
    const diamond = box('d', 0, 0, { type: 'diamond' })
    expect(outlinePoint(diamond, { x: -500, y: 30 })).toEqual({ x: -4, y: 30 })
  })

  it('follows both objects when one of them moves, and keeps the ends on their edges', () => {
    const shapes = followConnectors([box('a', 0, 0), box('b', 300, 0), link('a', 'b')])
    expect(ends(shapes[2])).toEqual([
      { x: 104, y: 30 },
      { x: 296, y: 30 },
    ])
    const moved = followConnectors([shapes[0], { ...shapes[1], y: 200 }, shapes[2]])
    const [start, end] = ends(moved[2])
    expect(end.y).toBeLessThan(200)
    expect(start.y).toBeGreaterThan(30)
    expect(pageShapes(moved)).toHaveLength(3)
  })

  it('keeps unchanged arrays and arrows as they were', () => {
    const shapes = followConnectors([box('a', 0, 0), box('b', 300, 0), link('a', 'b')])
    expect(followConnectors(shapes)).toBe(shapes)
  })

  it('lets go of a deleted object and keeps the last position of that end', () => {
    const shapes = followConnectors([box('a', 0, 0), box('b', 300, 0), link('a', 'b')])
    const [arrow] = followConnectors([shapes[0], shapes[2]]).slice(1) as ArrowShape[]
    expect(arrow.to).toBeUndefined()
    expect(arrow.from).toBe('a')
    expect(ends(arrow)[1]).toEqual({ x: 296, y: 30 })
  })

  it('routes an elbow connector with horizontal and vertical segments only', () => {
    const byId = new Map<string, Shape>([
      ['a', box('a', 0, 0)],
      ['b', box('b', 300, 200)],
    ])
    const points = routePoints(link('a', 'b', { route: 'elbow' }), byId)
    expect(points).toHaveLength(4)
    for (let i = 1; i < points.length; i++)
      expect(points[i].x === points[i - 1].x || points[i].y === points[i - 1].y).toBe(true)
  })

  it('routes a curved connector as a smooth line that leaves and enters as the elbow does', () => {
    const byId = new Map<string, Shape>([
      ['a', box('a', 0, 0)],
      ['b', box('b', 300, 200)],
    ])
    const corners = routePoints(link('a', 'b', { route: 'elbow' }), byId)
    const points = routePoints(link('a', 'b', { route: 'curved' }), byId)
    expect(points.length).toBeGreaterThan(8)
    expect(points[0]).toEqual(corners[0])
    expect(points[points.length - 1]).toEqual(corners[3])
    // level at both ends, and never turning by much from one step to the next
    expect(points[1].y - points[0].y).toBeLessThan(points[1].x - points[0].x)
    const headings = points.slice(1).map((p, i) => Math.atan2(p.y - points[i].y, p.x - points[i].x))
    for (let i = 1; i < headings.length; i++)
      expect(Math.abs(headings[i] - headings[i - 1])).toBeLessThan(0.2)
    expect(
      boardSchema.safeParse(
        onePage([
          ...byId.values(),
          followConnectors([...byId.values(), link('a', 'b', { route: 'curved' })])[2],
        ]),
      ).success,
    ).toBe(true)
  })

  it('keeps a curved connector between aligned objects straight, and bends a free one between its ends', () => {
    const byId = new Map<string, Shape>([
      ['a', box('a', 0, 0)],
      ['b', box('b', 300, 0)],
    ])
    expect(routePoints(link('a', 'b', { route: 'curved' }), byId)).toHaveLength(2)
    const free = routePoints(
      {
        ...link('a', 'b', { route: 'curved' }),
        from: undefined,
        to: undefined,
        points: [
          { x: 0, y: 0 },
          { x: 200, y: 120 },
        ],
      },
      new Map(),
    )
    expect(free[0]).toEqual({ x: 0, y: 0 })
    expect(free[free.length - 1]).toEqual({ x: 200, y: 120 })
    expect(free.length).toBeGreaterThan(8)
  })

  const world = (arrow: Shape) => {
    if (arrow.type !== 'arrow') throw new Error('not an arrow')
    return arrow.points.map((p) => ({ x: arrow.x + p.x, y: arrow.y + p.y }))
  }
  const bent = (from: string, to: string, bends: { x: number; y: number }[]) =>
    link(from, to, {
      points: [{ x: 50, y: 30 }, ...bends, { x: 350, y: 30 }],
    })

  it('keeps the bends of a held straight line while its objects move, and moves them with it', () => {
    const shapes = followConnectors([
      box('a', 0, 0),
      box('b', 300, 0),
      bent('a', 'b', [
        { x: 50, y: -80 },
        { x: 350, y: -80 },
      ]),
    ])
    // each end leaves toward its nearest bend: out of the top of each box
    expect(world(shapes[2])).toEqual([
      { x: 50, y: -4 },
      { x: 50, y: -80 },
      { x: 350, y: -80 },
      { x: 350, y: -4 },
    ])
    const moved = followConnectors([box('a', 0, 0), box('b', 300, 200), shapes[2]])
    expect(world(moved[2]).slice(1, 3)).toEqual([
      { x: 50, y: -80 },
      { x: 350, y: -80 },
    ])
    const arrow = moved[2] as ArrowShape
    const all = followConnectors([
      box('a', 0, 100),
      box('b', 300, 300),
      { ...arrow, y: arrow.y + 100 },
    ])
    expect(world(all[2]).slice(1, 3)).toEqual([
      { x: 50, y: 20 },
      { x: 350, y: 20 },
    ])
  })

  it('meets a port where it lies on the side of a box, and leaves straight out of it', () => {
    const port = link('a', 'b', { fromAt: { x: 1, y: 0.25 }, toAt: { x: 0, y: 0.75 } })
    const [start, end] = ends(followConnectors([box('a', 0, 0), box('b', 300, 200), port])[2])
    expect([start, end]).toEqual([
      { x: 104, y: 15 },
      { x: 296, y: 245 },
    ])
    // an elbow through ports leaves across the side the port is on and enters the same way
    const square = link('a', 'b', {
      route: 'elbow',
      fromAt: { x: 0.5, y: 1 },
      toAt: { x: 0.5, y: 0 },
    })
    const path = world(followConnectors([box('a', 0, 0), box('b', 300, 200), square])[2])
    expect(path).toEqual([
      { x: 50, y: 64 },
      { x: 50, y: 130 },
      { x: 350, y: 130 },
      { x: 350, y: 196 },
    ])
  })

  it('draws a line from an object back to itself round its top right corner', () => {
    const path = world(followConnectors([box('a', 0, 0), link('a', 'a')])[1])
    expect(path).toEqual([
      { x: 104, y: 18 },
      { x: 124, y: 18 },
      { x: 124, y: -24 },
      { x: 70, y: -24 },
      { x: 70, y: -4 },
    ])
  })

  it('draws a loop again round its object each time that moves or grows', () => {
    const first = followConnectors([box('a', 0, 0), link('a', 'a')])
    // routed once, the loop's corners are stored as inner points of the line; moved and routed
    // again, they are still the board's and go with the object
    const moved = followConnectors([box('a', 200, 100), first[1]])
    expect(world(moved[1])).toEqual([
      { x: 304, y: 118 },
      { x: 324, y: 118 },
      { x: 324, y: 76 },
      { x: 270, y: 76 },
      { x: 270, y: 96 },
    ])
    const grown = followConnectors([box('a', 200, 100, { width: 200, height: 100 }), moved[1]])
    expect(world(grown[1])).toEqual([
      { x: 404, y: 130 },
      { x: 424, y: 130 },
      { x: 424, y: 76 },
      { x: 340, y: 76 },
      { x: 340, y: 96 },
    ])
    // a corner the user moved makes the corners the user's: they stay where they are
    const [out, a, b, c, back] = world(moved[1])
    const own = link('a', 'a', { points: [out, a, { x: b.x + 40, y: b.y }, c, back] })
    const kept = followConnectors([box('a', 0, 0), own])
    expect(world(kept[1]).slice(1, -1)).toEqual([a, { x: b.x + 40, y: b.y }, c])
  })

  it('turns a loop with its object, and draws it again when the object turns', () => {
    const upright = world(followConnectors([box('a', 0, 0), link('a', 'a')])[1])
    const turned = followConnectors([box('a', 0, 0, { rotation: 90 }), link('a', 'a')])
    const center = { x: 50, y: 30 }
    const quarter = (p: { x: number; y: number }) => ({
      x: center.x - (p.y - center.y),
      y: center.y + (p.x - center.x),
    })
    world(turned[1]).forEach((point, index) => {
      expect(point.x).toBeCloseTo(quarter(upright[index]).x, 6)
      expect(point.y).toBeCloseTo(quarter(upright[index]).y, 6)
    })
    // the stored corners are still the board's after the object turns back
    const back = followConnectors([box('a', 0, 0), turned[1]])
    world(back[1]).forEach((point, index) => {
      expect(point.x).toBeCloseTo(upright[index].x, 6)
      expect(point.y).toBeCloseTo(upright[index].y, 6)
    })
  })

  it('turns a loop from a port with its object, and draws it again when the object turns back', () => {
    const ported = link('a', 'a', { fromAt: { x: 0, y: 0.5 } })
    const upright = world(followConnectors([box('a', 0, 0), ported])[1])
    const turned = followConnectors([box('a', 0, 0, { rotation: 90 }), ported])
    const center = { x: 50, y: 30 }
    world(turned[1]).forEach((point, index) => {
      expect(point.x).toBeCloseTo(center.x - (upright[index].y - center.y), 6)
      expect(point.y).toBeCloseTo(center.y + (upright[index].x - center.x), 6)
    })
    const back = followConnectors([box('a', 0, 0), turned[1]])
    world(back[1]).forEach((point, index) => {
      expect(point.x).toBeCloseTo(upright[index].x, 6)
      expect(point.y).toBeCloseTo(upright[index].y, 6)
    })
  })

  it('loops from a port when the other end comes onto the same object', () => {
    // a line out of a's left side into b; its end at b is dragged onto a
    const ported = link('a', 'b', { fromAt: { x: 0, y: 0.5 } })
    const dragged = attachedArrow(ported.id, { x: -4, y: 30 }, { x: 50, y: 30 }, 'a', 'a', ported)
    const [, loop] = followConnectors([box('a', 0, 0), dragged])
    // out of the left at its port, up past the top left corner, and down into the top: not
    // to a's middle
    expect(world(loop)).toEqual([
      { x: -4, y: 30 },
      { x: -24, y: 30 },
      { x: -24, y: -24 },
      { x: 70, y: -24 },
      { x: 70, y: -4 },
    ])
    expect((loop as ArrowShape).fromAt).toEqual({ x: 0, y: 0.5 })
    // routed again after a moves, it is still the board's loop and goes with a
    const [, moved] = followConnectors([box('a', 100, 50), loop])
    expect(world(moved)).toEqual(world(loop).map((p) => ({ x: p.x + 100, y: p.y + 50 })))
    // two ports on one side: out and back in as a U beside it
    const u = link('a', 'a', { fromAt: { x: 1, y: 0.25 }, toAt: { x: 1, y: 0.75 } })
    expect(world(followConnectors([box('a', 0, 0), u])[1])).toEqual([
      { x: 104, y: 15 },
      { x: 124, y: 15 },
      { x: 124, y: 45 },
      { x: 104, y: 45 },
    ])
  })

  it('keeps a loop round its object when it is made an elbow or a curve', () => {
    const plain = world(followConnectors([box('a', 0, 0), link('a', 'a')])[1])
    const elbowed = world(followConnectors([box('a', 0, 0), link('a', 'a', { route: 'elbow' })])[1])
    expect(elbowed).toEqual(plain)
    const curved = world(followConnectors([box('a', 0, 0), link('a', 'a', { route: 'curved' })])[1])
    // the same ends, apart, and the corners rounded on the way round
    expect([curved[0], curved[curved.length - 1]]).toEqual([plain[0], plain[plain.length - 1]])
    expect(curved.length).toBeGreaterThan(plain.length)
    expect(Math.max(...curved.map((p) => p.x))).toBeCloseTo(124)
    expect(Math.min(...curved.map((p) => p.y))).toBeCloseTo(-24)
  })

  it('lets go of the port of an end that meets another object or none', () => {
    const ported = link('a', 'b', { fromAt: { x: 1, y: 0.5 }, toAt: { x: 0, y: 0.5 } })
    // the end at b is dragged onto c: the port it had on b is not a place on c, so it goes,
    // and the start keeps its port on a
    const moved = attachedArrow(ported.id, { x: 104, y: 30 }, { x: 350, y: 230 }, 'a', 'c', ported)
    expect([moved.fromAt, moved.toAt]).toEqual([{ x: 1, y: 0.5 }, undefined])
    expect('toAt' in moved).toBe(false)
    // dragged into empty space, the end keeps no port to bring to the next object
    const loose = attachedArrow(
      ported.id,
      { x: 104, y: 30 },
      { x: 500, y: 500 },
      'a',
      undefined,
      ported,
    )
    expect(['fromAt' in loose, 'toAt' in loose]).toEqual([true, false])
    // a line copied without its objects, or whose object is deleted, keeps none either
    const [copy] = copyShapes([ported], { x: 10, y: 10 }, () => 'copy')
    expect(['fromAt' in copy, 'toAt' in copy]).toEqual([false, false])
    const [, , , orphan] = followConnectors([
      box('a', 0, 0),
      box('x', 300, 0),
      box('c', 300, 200),
      ported,
    ])
    expect(['fromAt' in orphan, 'toAt' in orphan]).toEqual([true, false])
  })

  it('fans out the straight lines two objects share, whichever way each runs', () => {
    const shapes = followConnectors([
      box('a', 0, 0),
      box('b', 300, 0),
      link('a', 'b', { id: 'one' }),
      link('a', 'b', { id: 'two' }),
      link('b', 'a', { id: 'back' }),
    ])
    const heights = shapes.slice(2).map((arrow) => world(arrow)[0].y)
    expect(new Set(heights).size).toBe(3)
    expect(heights).toEqual([16, 30, 44])
    // a lone line stays on the line between the middles
    expect(
      world(followConnectors([box('a', 0, 0), box('b', 300, 0), link('a', 'b')])[2])[0].y,
    ).toBe(30)
  })

  it('places a label along the line at its share of the way', () => {
    const points = [
      { x: 0, y: 0 },
      { x: 100, y: 0 },
      { x: 100, y: 100 },
    ]
    expect(midpoint(points)).toEqual({ x: 100, y: 0 })
    expect(midpoint(points, 0.25)).toEqual({ x: 50, y: 0 })
    expect(midpoint(points, 1)).toEqual({ x: 100, y: 100 })
    // the end stays the end past a rounding error and on a last run of no length
    expect(midpoint([...points, { x: 100, y: 100 }], 1)).toEqual({ x: 100, y: 100 })
    expect(midpoint(points, 1 + 1e-12)).toEqual({ x: 100, y: 100 })
  })

  it('joins the lines round a deleted object without the bends or ports it no longer fits', () => {
    const shapes = removeShapes(
      [
        box('a', 0, 0),
        box('m', 300, 0),
        box('b', 600, 0),
        bent('a', 'm', [{ x: 200, y: -100 }]),
        link('m', 'b', { toAt: { x: 0, y: 0.5 } }),
      ],
      new Set(['m']),
    )
    const joined = shapes.find((shape) => shape.type === 'arrow') as ArrowShape
    expect([joined.from, joined.to, joined.points.length, joined.toAt]).toEqual([
      'a',
      'b',
      2,
      { x: 0, y: 0.5 },
    ])
  })

  it('attaches to the topmost connectable object and never to frames or itself', () => {
    const frame = box('f', -50, -50, { type: 'frame', width: 400, height: 400 })
    const shapes = [frame, box('a', 0, 0), box('b', 20, 10)]
    expect(connectTarget(shapes, { x: 30, y: 30 })?.id).toBe('b')
    expect(connectTarget(shapes, { x: 30, y: 30 }, 'b')?.id).toBe('a')
    expect(connectTarget(shapes, { x: 300, y: 300 })).toBeUndefined()
  })
})

describe('arrange', () => {
  const shapes = [box('a', 0, 0), box('b', 200, 40), box('c', 500, 90)]

  it('aligns and distributes, moving a group as one block', () => {
    const all = new Set(['a', 'b', 'c'])
    expect(align(shapes, all, 'top').map((s) => s.y)).toEqual([0, 0, 0])
    expect(align(shapes, all, 'right').map((s) => s.x + s.width)).toEqual([600, 600, 600])
    const spread = distribute(shapes, all, 'horizontal')
    expect(spread.map((s) => s.x)).toEqual([0, 250, 500])
    const grouped = group(shapes, new Set(['a', 'b']), 'g')
    const aligned = align(grouped, all, 'left')
    expect(aligned[1].x - aligned[0].x).toBe(200)
  })

  it('leaves locked objects where they are', () => {
    const locked = [box('a', 0, 0), box('b', 200, 40, { locked: true }), box('c', 500, 90)]
    expect(align(locked, new Set(['a', 'b', 'c']), 'top')[1].y).toBe(40)
  })

  it('reorders layers and grows a selection to whole groups', () => {
    const ids = (list: Shape[]) => list.map((s) => s.id)
    expect(ids(reorder(shapes, new Set(['a']), 'front'))).toEqual(['b', 'c', 'a'])
    expect(ids(reorder(shapes, new Set(['c']), 'back'))).toEqual(['c', 'a', 'b'])
    expect(ids(reorder(shapes, new Set(['a']), 'forward'))).toEqual(['b', 'a', 'c'])
    expect(ids(reorder(shapes, new Set(['b', 'c']), 'forward'))).toEqual(['a', 'b', 'c'])
    const grouped = group(shapes, new Set(['a', 'c']), 'g')
    expect([...withGroups(grouped, ['a'])].sort()).toEqual(['a', 'c'])
    expect(ungroup(grouped, new Set(['a', 'c'])).every((s) => !s.group)).toBe(true)
  })
})

describe('AI diagrams', () => {
  const reply = {
    answer: 'Login flow',
    diagram: {
      direction: 'down',
      nodes: [
        { id: 's', text: 'Start', shape: 'ellipse' },
        { id: 'c', text: 'Signed in?', shape: 'diamond' },
        { id: 'y', text: 'Open home', shape: 'rectangle' },
        { id: 'n', text: 'Show login', shape: 'rectangle' },
      ],
      edges: [
        { from: 's', to: 'c' },
        { from: 'c', to: 'y', label: 'Yes' },
        { from: 'c', to: 'n', label: 'No' },
        { from: 'n', to: 'c' },
      ],
    },
  }

  it('ranks nodes by depth and ignores the back edge of a loop', () => {
    const parsed = parseBoardReply(JSON.stringify(reply))
    expect(layerNodes(parsed.diagram!)).toEqual([['s'], ['c'], ['y', 'n']])
  })

  it('turns a diagram reply into attached, labelled connectors and valid shapes', () => {
    let id = 0
    const shapes = makeReplyShapes(
      parseBoardReply(JSON.stringify(reply)),
      { x: 0, y: 0 },
      () => `n${++id}`,
    )
    const arrows = shapes.filter((s): s is ArrowShape => s.type === 'arrow')
    expect(arrows).toHaveLength(4)
    expect(arrows.every((a) => a.from && a.to && a.route === 'elbow')).toBe(true)
    expect(arrows.map((a) => a.label).filter(Boolean)).toEqual(['Yes', 'No'])
    expect(shapes.filter((s) => s.type === 'diamond')).toHaveLength(1)
    expect(pageShapes(shapes)).toHaveLength(8)
  })

  it('runs a loop back beside the column instead of through the nodes between', () => {
    let id = 0
    const shapes = makeReplyShapes(
      parseBoardReply(JSON.stringify(reply)),
      { x: 0, y: 0 },
      () => `n${++id}`,
    )
    const nodes = shapes.filter((s) => s.type !== 'arrow')
    const back = shapes.find((s): s is ArrowShape => s.type === 'arrow' && Boolean(s.detour))
    expect(back?.detour?.side).toBe('right')
    const right = Math.max(...nodes.map((s) => s.x + s.width))
    expect(back!.x + back!.width).toBeGreaterThan(right)
  })

  it('keeps loops and skipped layers clear of every node but their own ends', () => {
    const crosses = (a: { x: number; y: number }, b: { x: number; y: number }, n: Shape) => {
      const [x1, x2] = [Math.min(a.x, b.x), Math.max(a.x, b.x)]
      const [y1, y2] = [Math.min(a.y, b.y), Math.max(a.y, b.y)]
      return x1 < n.x + n.width && x2 > n.x && y1 < n.y + n.height && y2 > n.y
    }
    const spec = {
      nodes: ['a', 'b', 'c', 'd', 'e', 'f'].map((n) => ({ id: n, text: n })),
      edges: [
        { from: 'a', to: 'b' },
        { from: 'a', to: 'c' },
        { from: 'a', to: 'd' },
        { from: 'b', to: 'e' },
        { from: 'e', to: 'f' },
        { from: 'd', to: 'f' },
        { from: 'c', to: 'f' },
        { from: 'f', to: 'b' },
        { from: 'e', to: 'a' },
      ],
    }
    for (const direction of ['down', 'right']) {
      let id = 0
      const shapes = makeReplyShapes(
        parseBoardReply(JSON.stringify({ answer: '', diagram: { ...spec, direction } })),
        { x: 0, y: 0 },
        () => `k${++id}`,
      )
      const nodes = shapes.filter((s) => s.type !== 'arrow')
      const detours = shapes.filter((s): s is ArrowShape => s.type === 'arrow' && !!s.detour)
      expect(detours.length).toBeGreaterThan(0)
      for (const arrow of detours) {
        const pts = arrow.points.map((p) => ({ x: arrow.x + p.x, y: arrow.y + p.y }))
        for (const node of nodes) {
          if (node.id === arrow.from || node.id === arrow.to) continue
          for (let i = 1; i < pts.length; i++) expect(crosses(pts[i - 1], pts[i], node)).toBe(false)
        }
      }
    }
  })

  it('re-routes a detour around nodes that come close or stick out after edits', () => {
    // a loop from c back up to a, with b between them sticking out to the right
    // and n sitting 10px under c, closer than the stub
    const shapes = [
      box('a', 0, 0),
      box('b', 0, 150, { width: 400 }),
      box('c', 0, 300),
      box('n', 0, 370),
    ]
    const byId = new Map(shapes.map((s) => [s.id, s]))
    const corners = routePoints(
      link('c', 'a', { route: 'elbow', detour: { side: 'right', offset: 24 } }),
      byId,
    )
    // a curved one runs beside them the same way, with its corners rounded
    const bowed = routePoints(
      link('c', 'a', { route: 'curved', detour: { side: 'right', offset: 24 } }),
      byId,
    )
    expect(bowed.length).toBeGreaterThan(corners.length)
    expect(bowed.length).toBeLessThanOrEqual(64)
    expect([bowed[0], bowed[bowed.length - 1]]).toEqual([corners[0], corners[corners.length - 1]])
    // nor does a long run let its corners cut across a tall object it passes
    const tall = [box('a', 0, 0), box('b', 0, 150, { width: 400, height: 600 }), box('c', 0, 800)]
    const long = routePoints(
      link('c', 'a', { route: 'curved', detour: { side: 'right', offset: 24 } }),
      new Map(tall.map((s) => [s.id, s])),
    )
    for (let i = 1; i < long.length; i++) {
      const [p, q] = [long[i - 1], long[i]]
      expect(
        Math.min(p.x, q.x) < 400 &&
          Math.max(p.x, q.x) > 0 &&
          Math.min(p.y, q.y) < 750 &&
          Math.max(p.y, q.y) > 150,
      ).toBe(false)
    }
    for (const pts of [corners, bowed])
      for (const node of shapes.filter((s) => s.id === 'b' || s.id === 'n'))
        for (let i = 1; i < pts.length; i++) {
          const [p, q] = [pts[i - 1], pts[i]]
          expect(
            Math.min(p.x, q.x) < node.x + node.width &&
              Math.max(p.x, q.x) > node.x &&
              Math.min(p.y, q.y) < node.y + node.height &&
              Math.max(p.y, q.y) > node.y,
          ).toBe(false)
        }
  })

  it('leaves by another face when an object sits on the face a detour would use', () => {
    const hits = (pts: { x: number; y: number }[], node: Shape) =>
      pts.some((q, i) => {
        if (!i) return false
        const p = pts[i - 1]
        return (
          Math.min(p.x, q.x) < node.x + node.width &&
          Math.max(p.x, q.x) > node.x &&
          Math.min(p.y, q.y) < node.y + node.height &&
          Math.max(p.y, q.y) > node.y
        )
      })
    const loop = link('c', 'a', { route: 'elbow', detour: { side: 'right', offset: 24 } })
    const route = (extra: Shape[]) => {
      const shapes = [box('a', 0, 0), box('c', 0, 300), ...extra]
      const pts = routePoints(loop, new Map(shapes.map((s) => [s.id, s])))
      for (const node of extra) expect(hits(pts, node), node.id).toBe(false)
      return pts
    }
    // nothing in the way: out of the top of c, into the bottom of a
    expect(route([])[0]).toEqual({ x: 50, y: 296 })
    // n lies over the top edge of c, m 2px under a: closer than the gap an end keeps
    const side = route([box('n', 0, 280, { height: 40 }), box('m', 0, 62, { height: 40 })])
    expect(side[0]).toEqual({ x: 104, y: 330 })
    expect(side[side.length - 1]).toEqual({ x: 104, y: 30 })
    // r also walls off the right of c: out of the bottom, around both
    const behind = route([box('n', 0, 280, { height: 40 }), box('r', 102, 300)])
    expect(behind[0]).toEqual({ x: 50, y: 364 })
    // a stack to the right of the column, clear of the center line, is still stepped past
    const past = route([box('s', 60, 250, { width: 200 })])
    expect(past[0]).toEqual({ x: 50, y: 296 })
    expect(past[1].y).toBeLessThan(250)
    // the same on the other axis
    const across = routePoints(
      link('c', 'a', { route: 'elbow', detour: { side: 'bottom', offset: 24 } }),
      new Map(
        [box('a', 0, 0), box('c', 300, 0), box('n', 280, 0, { width: 40 })].map((s) => [s.id, s]),
      ),
    )
    expect(across[0]).toEqual({ x: 350, y: 64 })
  })

  it('accepts unknown node shapes as rectangles and rejects duplicate node ids', () => {
    const odd = { answer: '', diagram: { nodes: [{ id: 'a', text: 'A', shape: 'blob' }] } }
    expect(parseBoardReply(JSON.stringify(odd)).diagram?.nodes[0].shape).toBe('rectangle')
    const dup = {
      answer: '',
      diagram: {
        nodes: [
          { id: 'a', text: 'A' },
          { id: 'a', text: 'B' },
        ],
      },
    }
    expect(() => parseBoardReply(JSON.stringify(dup))).toThrow()
  })

  it('lays out a right-pointing mind map without overlapping nodes', () => {
    let id = 0
    const shapes = diagramShapes(
      {
        direction: 'right',
        nodes: ['root', 'a', 'b', 'c'].map((n) => ({ id: n, text: n, shape: 'rectangle' })),
        edges: ['a', 'b', 'c'].map((n) => ({ from: 'root', to: n })),
      },
      { x: 0, y: 0 },
      () => `m${++id}`,
    ).filter((s) => s.type !== 'arrow')
    for (const a of shapes)
      for (const b of shapes)
        if (a !== b)
          expect(
            a.x + a.width <= b.x ||
              b.x + b.width <= a.x ||
              a.y + a.height <= b.y ||
              b.y + b.height <= a.y,
          ).toBe(true)
  })
})

describe('an end fixed to a side, and an elbow run set aside', () => {
  const a = box('a', 0, 0)
  const b = box('b', 300, 200)
  const byId = new Map([a, b].map((shape) => [shape.id, shape]))
  const route = (arrow: ArrowShape) => routePoints(arrow, byId)

  it('offers the middle of each side, where a line meets the outline, on a round object too', () => {
    expect(SIDE_PORTS.map((at) => sidePortPoint(a, at))).toEqual([
      { x: 50, y: -4 },
      { x: 104, y: 30 },
      { x: 50, y: 64 },
      { x: -4, y: 30 },
    ])
    const round = box('r', 0, 0, { type: 'ellipse' } as Partial<Shape>)
    const top = sidePortPoint(round, SIDE_PORTS[0])
    expect(top.x).toBeCloseTo(50)
    expect(top.y).toBeCloseTo(-4)
  })

  it('takes the nearest side port within reach, and none beyond it', () => {
    expect(sidePort(a, { x: 53, y: 4 }, 10)).toBe(SIDE_PORTS[0])
    expect(sidePort(a, { x: 96, y: 34 }, 10)).toBe(SIDE_PORTS[1])
    expect(sidePort(a, { x: 75, y: 15 }, 10)).toBeUndefined()
  })

  it('leaves and enters by the sides the ends are fixed to, wherever the objects are', () => {
    const free = route(link('a', 'b', { route: 'elbow' }))
    expect(free[0]).toEqual({ x: 104, y: 30 })
    const fixed = withPort(
      withPort(link('a', 'b', { route: 'elbow' }), 'start', SIDE_PORTS[2]),
      'end',
      SIDE_PORTS[0],
    )
    expect(fixed.fromAt).toEqual({ x: 0.5, y: 1 })
    const points = route(fixed)
    expect(points[0]).toEqual({ x: 50, y: 64 })
    expect(points.at(-1)).toEqual({ x: 350, y: 196 })
    expect(boardSchema.safeParse(onePage([a, b, arrowThrough(fixed, points)])).success).toBe(true)
  })

  it('keeps a port only on an end that holds an object, and frees it again', () => {
    const loose = withPort({ ...link('a', 'b'), to: undefined }, 'end', SIDE_PORTS[0])
    expect(loose.toAt).toBeUndefined()
    const fixed = withPort(link('a', 'b'), 'end', SIDE_PORTS[0])
    expect(withPort(fixed, 'end').toAt).toBeUndefined()
    expect('toAt' in withPort(fixed, 'end')).toBe(false)
  })

  it('sets the middle run of an elbow aside, and back within the slack', () => {
    const arrow = link('a', 'b', { route: 'elbow' })
    const run = elbowRun(arrow, byId)!
    expect(run.upright).toBe(true)
    expect(run.a.x).toBe(200)
    const moved = withRunAt(arrow, [a, b], { x: 140, y: 500 }, 6)
    expect(moved.shift).toEqual({ x: -60 })
    expect(route(moved).map((p) => p.x)).toEqual([104, 140, 140, 296])
    expect(elbowRun(moved, byId)!.a.x).toBe(140)
    const again = withRunAt(moved, [a, b], { x: 260, y: 0 }, 6)
    expect(again.shift).toEqual({ x: 60 })
    const back = withRunAt(again, [a, b], { x: 203, y: 0 }, 6)
    expect('shift' in back).toBe(false)
    expect(boardSchema.safeParse(onePage([a, b, arrowThrough(moved, route(moved))])).success).toBe(
      true,
    )
  })

  it('keeps a run that was set out past an object where it was set', () => {
    const past = withRunAt(link('a', 'b', { route: 'elbow' }), [a, b], { x: -40, y: 0 }, 6)
    expect(past.shift).toEqual({ x: -240 })
    expect(route(past)[1].x).toBe(-40)
  })

  it('follows its objects with the run still set aside by as much', () => {
    const moved = withRunAt(link('a', 'b', { route: 'elbow' }), [a, b], { x: 140, y: 0 }, 6)
    const far = box('b', 500, 200)
    const [, next] = followConnectors([a, far, moved]).slice(1) as ArrowShape[]
    expect(routePoints(next, new Map([a, far].map((s) => [s.id, s])))[1].x).toBe(240)
  })

  it('applies the offset only while the run goes the way it was set for', () => {
    const moved = withRunAt(link('a', 'b', { route: 'elbow' }), [a, b], { x: 140, y: 0 }, 6)
    // the other object now below rather than beside: the run goes across, at its own halfway
    const below = box('b', 40, 400)
    const under = new Map([a, below].map((shape) => [shape.id, shape]))
    const run = elbowRun(moved, under)!
    expect(run.upright).toBe(false)
    expect(run.a.y).toBe(230)
    // set there, the offset is that run's, and the old one is gone
    expect(withRunAt(moved, [a, below], { x: 0, y: 300 }, 6).shift).toEqual({ y: 70 })
    // back beside it, the run is where it was set
    expect(elbowRun(moved, byId)!.a.x).toBe(140)
  })

  it('has no run to set aside on a straight line, a single corner, a detour or a loop', () => {
    expect(elbowRun(link('a', 'b'), byId)).toBeUndefined()
    const corner = withPort(link('a', 'b', { route: 'elbow' }), 'end', SIDE_PORTS[0])
    expect(route(corner)).toHaveLength(3)
    expect(elbowRun(corner, byId)).toBeUndefined()
    expect(withRunAt(corner, [a, b], { x: 0, y: 0 }, 6)).toBe(corner)
    const beside = link('a', 'b', { route: 'elbow', detour: { side: 'right', offset: 24 } })
    expect(elbowRun(beside, byId)).toBeUndefined()
    expect(elbowRun(link('a', 'a', { route: 'elbow' }), byId)).toBeUndefined()
  })

  it('takes an end near a side port that lies outside the object, within reach', () => {
    expect(connectTarget([a, b], { x: 50, y: -14 }, undefined)).toBeUndefined()
    expect(connectTarget([a, b], { x: 50, y: -14 }, undefined, 20)).toBe(a)
    expect(connectTarget([a, b], { x: 150, y: -14 }, undefined, 20)).toBeUndefined()
  })

  it('takes the object the end is on before a port of another nearby', () => {
    const under = box('under', 0, 70)
    const over = box('over', 0, 0)
    // on `under`, and within reach of the bottom port of `over`, which is drawn above it
    expect(connectTarget([under, over], { x: 50, y: 72 }, undefined, 20)).toBe(under)
  })

  it('keeps the run offset of an end that lets go, and drops it from a line joined over one', () => {
    const moved = withRunAt(link('a', 'b', { route: 'elbow' }), [a, b], { x: 140, y: 0 }, 6)
    const placed = followConnectors([a, b, moved])[2] as ArrowShape
    const [left] = followConnectors([a, placed]).slice(1) as ArrowShape[]
    expect(left.to).toBeUndefined()
    // the line stays as it lay
    expect(left.shift).toEqual({ x: -60 })
    expect(routePoints(left, new Map([[a.id, a]]))[1].x).toBe(140)
    const [copy] = copyShapes([placed], { x: 0, y: 0 }, () => 'n') as ArrowShape[]
    expect(copy.shift).toEqual({ x: -60 })
    const c = box('c', 600, 200)
    const on = withRunAt(link('b', 'c', { route: 'elbow' }), [b, c], { x: 500, y: 300 }, 6)
    const healed = removeShapes(followConnectors([a, b, c, placed, on]), new Set(['b']))
    const joined = healed.filter((shape): shape is ArrowShape => shape.type === 'arrow')
    expect(joined).toHaveLength(1)
    expect([joined[0].from, joined[0].to]).toEqual(['a', 'c'])
    expect('shift' in joined[0]).toBe(false)
  })

  it('drops the run offset when an end goes to another object', () => {
    const moved = withRunAt(link('a', 'b', { route: 'elbow' }), [a, b], { x: 140, y: 0 }, 6)
    const [start, end] = [route(moved)[0], route(moved).at(-1)!]
    expect(attachedArrow(moved.id, start, end, 'a', 'b', moved).shift).toEqual({ x: -60 })
    expect('shift' in attachedArrow(moved.id, start, end, 'a', 'c', moved)).toBe(false)
  })
})
