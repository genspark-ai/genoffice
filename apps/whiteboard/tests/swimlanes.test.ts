import { describe, expect, it } from 'vitest'
import { blankBoard, boardSchema, type ArrowShape, type Shape } from '../src/shared/board'
import { connectable, connectTarget, followConnectors } from '../src/renderer/connectors'
import {
  align,
  copyShapes,
  distribute,
  group as groupShapes,
  ungroup,
  withGroups,
} from '../src/renderer/arrange'
import { bounds, overlaps } from '../src/renderer/geometry'
import {
  POOL_TITLE,
  addLane,
  copyOffset,
  laneEditorBox,
  poolGroup,
  poolLanes,
  removeLane,
  resizeLane,
  removeWithPools,
  swimlaneShapes,
  withPoolLinks,
  withPools,
} from '../src/renderer/swimlanes'

const ids = () => {
  let next = 0
  return () => `s${++next}`
}
const pool = (orientation: 'horizontal' | 'vertical' = 'horizontal') =>
  swimlaneShapes(
    {
      title: 'Orders',
      lanes: ['Customer', 'Sales', 'Warehouse'],
      orientation,
      origin: { x: 100, y: 50 },
    },
    ids(),
  )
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
const link = (from: string, to: string): ArrowShape => ({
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
})
const pick = (shapes: Shape[], id: string) => shapes.find((shape) => shape.id === id)!
const group = (shapes: Shape[]) => shapes[0].group!

// lanes edge to edge, one length, the title bar exactly across them
function aligned(shapes: Shape[]) {
  const lanes = poolLanes(shapes, group(shapes))
  const title = shapes.find((shape) => shape.type === 'pool')!
  const vertical = Boolean(lanes[0].vertical)
  lanes.slice(1).forEach((lane, index) => {
    const before = lanes[index]
    if (vertical) {
      expect(lane.x).toBe(before.x + before.width)
      expect([lane.y, lane.height]).toEqual([before.y, before.height])
    } else {
      expect(lane.y).toBe(before.y + before.height)
      expect([lane.x, lane.width]).toEqual([before.x, before.width])
    }
  })
  const last = lanes[lanes.length - 1]
  expect(title.x).toBe(lanes[0].x)
  expect(title.y + title.height).toBe(lanes[0].y)
  expect(title.x + title.width).toBe(last.x + last.width)
  return lanes
}

describe('swimlanes', () => {
  it('builds a pool as a title bar over grouped lanes that touch', () => {
    const shapes = pool()
    expect(shapes.map((shape) => shape.type)).toEqual(['pool', 'lane', 'lane', 'lane'])
    expect(new Set(shapes.map((shape) => shape.group)).size).toBe(1)
    expect(shapes[0]).toMatchObject({ x: 100, y: 50, height: POOL_TITLE, text: 'Orders' })
    const lanes = aligned(shapes)
    expect(lanes.map((lane) => lane.text)).toEqual(['Customer', 'Sales', 'Warehouse'])
    expect(lanes.every((lane) => !lane.vertical)).toBe(true)
    expect(boardSchema.parse({ ...blankBoard('x'), shapes }).shapes).toEqual(shapes)
    expect(shapes.some(connectable)).toBe(false)
    expect(connectTarget(shapes, { x: 400, y: 200 })).toBeUndefined()
    expect(poolGroup(shapes)).toBe(group(shapes))
    expect(poolGroup([...shapes, box('a', 0, 0)])).toBeUndefined()
  })

  it('builds columns for a vertical pool and leaves the title out when there is none', () => {
    const lanes = aligned(pool('vertical'))
    expect(lanes.every((lane) => lane.vertical)).toBe(true)
    expect(lanes[1].x).toBeGreaterThan(lanes[0].x)
    const bare = swimlaneShapes(
      {
        lanes: ['A', 'B'],
        orientation: 'horizontal',
        origin: { x: 0, y: 0 },
        laneSize: { length: 400, thickness: [100, 140] },
      },
      ids(),
    )
    expect(bare.map((shape) => [shape.type, shape.y, shape.height])).toEqual([
      ['lane', 0, 100],
      ['lane', 100, 140],
    ])
  })

  it('keeps the lanes aligned when one is resized, and carries what the later lanes hold', () => {
    const lanes = poolLanes(pool(), 's1')
    const shapes = [
      ...pool(),
      box('first', 200, lanes[0].y + 20),
      box('third', 200, lanes[2].y + 20),
      box('outside', 2000, 2000),
    ]
    const next = resizeLane(shapes, lanes[1].id, 60, 45)
    const after = aligned(next)
    expect(after[1].height).toBe(lanes[1].height + 45)
    expect(after[2].y).toBe(lanes[2].y + 45)
    expect(after.every((lane) => lane.width === lanes[0].width + 60)).toBe(true)
    expect(pick(next, 'first')).toBe(pick(shapes, 'first'))
    expect(pick(next, 'third').y).toBe(pick(shapes, 'third').y + 45)
    expect(pick(next, 'outside')).toBe(pick(shapes, 'outside'))
    const tiny = aligned(resizeLane(shapes, lanes[0].id, -5000, -5000))
    expect(tiny[0].height).toBe(60)
    expect(tiny[0].width).toBe(160)
    expect(boardSchema.parse({ ...blankBoard('x'), shapes: next })).toBeTruthy()
  })

  it('resizes the columns of a vertical pool the same way', () => {
    const shapes = pool('vertical')
    const lanes = poolLanes(shapes, group(shapes))
    const after = aligned(resizeLane(shapes, lanes[0].id, 30, 80))
    expect(after[0].width).toBe(lanes[0].width + 30)
    expect(after[1].x).toBe(lanes[1].x + 30)
    expect(after.every((lane) => lane.height === lanes[0].height + 80)).toBe(true)
  })

  it('adds a lane after the given one and removes a lane with what it holds', () => {
    const start = pool()
    const lanes = poolLanes(start, group(start))
    const shapes = followConnectors([
      ...start,
      box('a', 200, lanes[0].y + 20),
      box('b', 400, lanes[1].y + 20),
      box('c', 600, lanes[2].y + 20),
      link('a', 'b'),
      link('b', 'c'),
    ])
    const added = addLane(shapes, group(start), lanes[0].id, 'new', 'Lane')
    const four = aligned(added)
    expect(four.map((lane) => lane.id)).toEqual([lanes[0].id, 'new', lanes[1].id, lanes[2].id])
    expect(four[1]).toMatchObject({ text: 'Lane', height: lanes[0].height, group: group(start) })
    expect(pick(added, 'b').y).toBe(pick(shapes, 'b').y + lanes[0].height)
    expect(pick(added, 'a')).toBe(pick(shapes, 'a'))
    expect(boardSchema.parse({ ...blankBoard('x'), shapes: added })).toBeTruthy()
    expect(aligned(addLane(shapes, group(start), undefined, 'end', 'Lane'))[3].id).toBe('end')

    const removed = followConnectors(removeLane(shapes, lanes[1].id))
    const two = aligned(removed)
    expect(two.map((lane) => lane.id)).toEqual([lanes[0].id, lanes[2].id])
    expect(removed.some((shape) => shape.id === 'b')).toBe(false)
    expect(pick(removed, 'c').y).toBe(pick(shapes, 'c').y - lanes[1].height)
    const healed = removed.filter((shape): shape is ArrowShape => shape.type === 'arrow')
    expect(healed.map((arrow) => [arrow.from, arrow.to])).toEqual([['a', 'c']])
    const one = removeLane(removeLane(shapes, lanes[1].id), lanes[2].id)
    expect(removeLane(one, lanes[0].id)).toBe(one)
  })

  const filled = () => {
    const start = pool()
    const lanes = poolLanes(start, group(start))
    const shapes = followConnectors([
      ...start,
      box('a', 200, lanes[0].y + 20),
      box('b', 400, lanes[1].y + 20),
      box('c', 600, lanes[2].y + 20),
      link('a', 'b'),
      link('b', 'c'),
      box('far', 5000, 0),
      link('c', 'far'),
    ])
    return { start, lanes, shapes }
  }
  const parts = (shapes: Shape[]) => new Set(shapes.map((shape) => shape.id))

  it('moves what sits in the lanes with the pool, but not what is locked, attached or outside', () => {
    const start = pool()
    const lanes = poolLanes(start, group(start))
    const shapes = [
      ...start,
      box('in', 300, lanes[1].y + 30),
      box('held', 500, lanes[1].y + 30, { locked: true }),
      box('out', 5000, 0),
      link('in', 'out'),
      {
        ...link('x', 'y'),
        id: 'loose',
        x: 350,
        y: lanes[2].y + 40,
        from: undefined,
        to: undefined,
      },
    ]
    const picked = parts(start)
    const moving = withPools(shapes, picked)
    expect([...moving].filter((id) => !picked.has(id)).sort()).toEqual(['in', 'loose'])
    const alone = new Set(['in'])
    expect(withPools(shapes, alone)).toBe(alone)
  })

  it('acts on the whole pool when only one lane of it is picked', () => {
    const { start, lanes, shapes } = filled()
    const one = withPools(shapes, new Set([lanes[1].id]))
    expect([...one].sort()).toEqual([...parts(start), 'a', 'b', 'c'].sort())
    expect(withPools(shapes, new Set([start[0].id]))).toEqual(one)
    // selecting from a list resolves a lane to its pool the way a click on the board does
    expect(withGroups(shapes, [lanes[1].id])).toEqual(parts(start))
  })

  it('copies a pool with what sits in its lanes and the connectors between them, clear of the original', () => {
    const { start, shapes } = filled()
    const ids = withPoolLinks(shapes, parts(start))
    expect([...ids].filter((id) => !parts(start).has(id)).sort()).toEqual([
      'a',
      'a-b',
      'b',
      'b-c',
      'c',
    ])
    const items = shapes.filter((shape) => ids.has(shape.id))
    const offset = copyOffset(shapes, items)
    let next = 0
    const copies = copyShapes(items, offset, () => `copy${++next}`)
    const board = followConnectors([...shapes, ...copies])
    const made = board.slice(shapes.length)
    expect(made.map((shape) => shape.type).sort()).toEqual(items.map((shape) => shape.type).sort())
    expect(
      new Set(made.filter((s) => s.type === 'lane' || s.type === 'pool').map((s) => s.group)).size,
    ).toBe(1)
    expect(made[0].group).not.toBe(group(start))
    const byText = (text: string) => made.find((shape) => 'text' in shape && shape.text === text)!
    const arrows = made.filter((shape): shape is ArrowShape => shape.type === 'arrow')
    expect(arrows.map((arrow) => [arrow.from, arrow.to])).toEqual([
      [byText('a').id, byText('b').id],
      [byText('b').id, byText('c').id],
    ])
    for (const copy of made.filter((shape) => shape.type !== 'arrow'))
      for (const lane of poolLanes(shapes, group(start))) expect(overlaps(copy, lane)).toBe(false)
    // moving the copy takes its own contents, never the original's
    const copyParts = parts(made.filter((s) => s.type === 'lane' || s.type === 'pool'))
    const moving = withPools(board, copyParts)
    expect([...moving].filter((id) => !copyParts.has(id)).sort()).toEqual(
      ['a', 'b', 'c'].map((text) => byText(text).id).sort(),
    )
    // a second copy lands past the first
    const again = copyOffset(board, items)
    expect(again.y).toBeGreaterThan(offset.y)
    expect(copyOffset(shapes, [box('n', 0, 0)])).toEqual({ x: 24, y: 24 })
    expect(boardSchema.parse({ ...blankBoard('x'), shapes: board })).toBeTruthy()
  })

  it('copies a connector with one free end along with the pool, but not one that leaves it', () => {
    const { start, shapes } = filled()
    const stub: ArrowShape = { ...link('a', 'x'), id: 'stub', to: undefined }
    const ids = withPoolLinks([...shapes, stub], parts(start))
    expect(ids.has('stub')).toBe(true)
    expect(ids.has('c-far')).toBe(false)
  })

  it('aligns and distributes a pool by its own box and takes its contents along', () => {
    const { start, lanes, shapes } = filled()
    const board = [...shapes, box('ref', -400, 900)]
    const picked = new Set([...parts(start), 'ref'])
    const before = bounds(start)
    const aligned = align(board, picked, 'left')
    const dx = -400 - before.x
    expect(bounds(aligned.filter((s) => parts(start).has(s.id))).x).toBe(-400)
    for (const id of ['a', 'b', 'c']) expect(pick(aligned, id).x).toBe(pick(board, id).x + dx)
    expect(pick(aligned, 'far')).toBe(pick(board, 'far'))
    // one lane picked: the whole pool still moves as one
    const partial = align(board, new Set([lanes[2].id, 'ref']), 'left')
    expect(partial.map((s) => [s.id, s.x, s.y])).toEqual(aligned.map((s) => [s.id, s.x, s.y]))
    // a shape inside the pool that is picked too rides with the pool instead of lining up alone
    const both = align(board, new Set([...picked, 'a']), 'left')
    expect(pick(both, 'a').x).toBe(pick(board, 'a').x + dx)

    const row = [...shapes, box('l', -900, 0), box('r', 4000, 0)]
    const spread = distribute(row, new Set([...parts(start), 'l', 'r']), 'horizontal')
    const moved = bounds(spread.filter((s) => parts(start).has(s.id))).x - before.x
    expect(moved).not.toBe(0)
    for (const id of ['a', 'b', 'c']) expect(pick(spread, id).x).toBe(pick(row, id).x + moved)
  })

  it('removes a lane the same way whichever path takes it: contents go, the pool closes', () => {
    const { lanes, shapes } = filled()
    const viaDelete = followConnectors(removeWithPools(shapes, new Set([lanes[1].id])))
    expect(viaDelete).toEqual(followConnectors(removeLane(shapes, lanes[1].id)))
    const two = aligned(viaDelete)
    expect(two.map((lane) => lane.id)).toEqual([lanes[0].id, lanes[2].id])
    expect(viaDelete.some((shape) => shape.id === 'b')).toBe(false)
    expect(pick(viaDelete, 'c').y).toBe(pick(shapes, 'c').y - lanes[1].height)
    const first = removeWithPools(shapes, new Set([lanes[0].id]))
    expect(aligned(first)[0].id).toBe(lanes[1].id)
    expect(first.some((shape) => shape.id === 'a')).toBe(false)
  })

  it('takes the title away with the last lane, and leaves locked contents on the board', () => {
    const { start, lanes, shapes } = filled()
    const held = shapes.map((s) => (s.id === 'b' ? { ...s, locked: true } : s)) as Shape[]
    const lanesOnly = new Set(lanes.map((lane) => lane.id))
    const solid = (list: Shape[]) => list.filter((s) => s.type !== 'arrow').map((s) => s.id)
    expect(solid(removeWithPools(held, lanesOnly))).toEqual(['b', 'far'])
    expect(solid(removeWithPools(shapes, parts(start)))).toEqual(['far'])
    const left = removeWithPools(shapes, parts(start))
    expect(left.map((s) => s.id).sort()).toEqual(['a-b', 'far'])
    expect(left.find((s) => s.id === 'a-b')).toMatchObject({ to: 'far' })
    const titleId = start.find((s) => s.type === 'pool')!.id
    const fixed = shapes.map((s) => (s.id === titleId ? { ...s, locked: true } : s)) as Shape[]
    expect(solid(removeWithPools(fixed, lanesOnly))).toEqual([titleId, 'far'])
    const plain = [box('x', 0, 0), box('y', 200, 0)]
    expect(removeWithPools(plain, new Set(['x']))).toEqual([plain[1]])
  })

  it('leaves a pool with a locked lane as it is when another lane goes', () => {
    const start = pool()
    const lanes = poolLanes(start, group(start))
    const shapes = start.map((s) => (s.id === lanes[2].id ? { ...s, locked: true } : s)) as Shape[]
    const after = removeWithPools(shapes, new Set([lanes[1].id]))
    expect(after.map((s) => s.id)).toEqual(
      shapes.filter((s) => s.id !== lanes[1].id).map((s) => s.id),
    )
    for (const s of after) expect(s).toEqual(shapes.find((item) => item.id === s.id))
  })

  it('rejoins a flow that ran through a removed lane', () => {
    const start = pool()
    const lanes = poolLanes(start, group(start))
    const shapes = followConnectors([
      ...start,
      box('in', 5000, 0),
      box('a', 200, lanes[1].y + 20),
      box('b', 400, lanes[1].y + 20),
      box('out', 5000, 400),
      link('in', 'a'),
      link('a', 'b'),
      link('b', 'out'),
    ])
    const arrows = removeWithPools(shapes, new Set([lanes[1].id])).filter(
      (s): s is ArrowShape => s.type === 'arrow',
    )
    expect(arrows.map((s) => [s.from, s.to])).toEqual([['in', 'out']])
  })

  it('steps a pool copy by the pool, not by what else is copied with it', () => {
    const start = pool()
    const far = box('far', 9000, 9000)
    expect(copyOffset([...start, far], [...start, far])).toEqual({
      x: 0,
      y: bounds(start).height + 48,
    })
  })

  it('keeps the rename field within a short lane', () => {
    const start = pool()
    const lane = { ...poolLanes(start, group(start))[0], height: 60 }
    const field = laneEditorBox(lane, { x: 0, y: 0, zoom: 0.5 })
    expect(field.width).toBe(30)
    expect(field.height).toBeLessThan(30)
    expect(field.fontSize).toBeLessThan(field.height)
    expect(field).toMatchObject({
      padding: '0 4px',
      borderWidth: 0,
      lineHeight: `${field.height}px`,
    })
    expect(field.transform).toBe('rotate(-90deg)')
  })

  it('places a pool copy clear of another pool, title bar included', () => {
    const start = pool()
    const box0 = bounds(start)
    const step = box0.height + 48
    const other = swimlaneShapes(
      {
        title: 'Other',
        lanes: ['One'],
        orientation: 'horizontal',
        origin: { x: 100, y: box0.y + step + box0.height - POOL_TITLE / 2 },
      },
      () => `o${Math.random()}`,
    )
    const title = other.find((s) => s.type === 'pool')!
    const offset = copyOffset([...start, ...other], start)
    expect(overlaps({ ...box0, y: box0.y + offset.y }, title)).toBe(false)
    expect(offset.y).toBeGreaterThan(step)
  })

  it('keeps a pool one group through Group and Ungroup', () => {
    const { start, shapes } = filled()
    const grouped = groupShapes(shapes, new Set([...parts(start), 'a', 'far']), 'g2')
    expect(poolLanes(grouped, group(start))).toHaveLength(3)
    expect([pick(grouped, 'a').group, pick(grouped, 'far').group]).toEqual(['g2', 'g2'])
    expect(groupShapes(shapes, new Set([...parts(start), 'a']), 'g2')).toBe(shapes)
    const other = swimlaneShapes(
      { title: 'Two', lanes: ['X'], orientation: 'horizontal', origin: { x: 0, y: 2000 } },
      () => `t${Math.random()}`,
    )
    const merged = groupShapes(
      [...shapes, ...other],
      new Set([...parts(start), ...parts(other)]),
      'g3',
    )
    expect(poolLanes(merged, group(start))).toHaveLength(3)
    expect(ungroup(shapes, parts(start))).toEqual(shapes)
  })

  it('puts the rename field on the lane header, turned for a row lane', () => {
    const row = poolLanes(pool(), 's1')[1]
    const camera = { x: 10, y: 20, zoom: 2 }
    const field = laneEditorBox(row, camera)
    expect(field.transform).toBe('rotate(-90deg)')
    // turned a quarter, its long side runs down the header and its short side spans it
    expect(field.width).toBe(row.height * 2)
    expect(field.height).toBe(72)
    expect(field.left + field.width / 2).toBe(row.x * 2 + 10 + 36)
    expect(field.top + field.height / 2).toBe(row.y * 2 + 20 + row.height)
    const column = poolLanes(pool('vertical'), 's1')[0]
    const top = laneEditorBox(column, camera)
    expect(top.transform).toBeUndefined()
    expect([top.left, top.top, top.width, top.height]).toEqual([
      column.x * 2 + 10,
      column.y * 2 + 20,
      column.width * 2,
      72,
    ])
  })
})
