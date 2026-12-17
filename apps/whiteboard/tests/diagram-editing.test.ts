import { describe, expect, it } from 'vitest'
import { blankBoard, boardSchema, type ArrowShape, type Shape } from '../src/shared/board'
import { followConnectors, removeShapes } from '../src/renderer/connectors'
import { snapCorner, snapMove, snapTargets } from '../src/renderer/guides'
import { relayout } from '../src/renderer/ai/diagram-layout'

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

const row = (...ids: string[]) => ids.map((id, index) => box(id, index * 200, 0))
const links = (shapes: Shape[]) =>
  shapes
    .filter((s): s is ArrowShape => s.type === 'arrow')
    .map((a) => `${a.id}:${a.from ?? ''}>${a.to ?? ''}`)
const remove = (shapes: Shape[], ...ids: string[]) => removeShapes(shapes, new Set(ids))

describe('deleting a node between connectors', () => {
  it('leaves a locked connector where it is instead of joining through it', () => {
    const shapes = [...row('a', 'b', 'c'), link('a', 'b', { locked: true }), link('b', 'c')]
    expect(links(remove(shapes, 'b'))).toEqual(['a-b:a>b', 'b-c:b>c'])
  })

  it('takes the outgoing label when the incoming one was cleared', () => {
    const shapes = [
      ...row('a', 'b', 'c'),
      link('a', 'b', { label: '' }),
      link('b', 'c', { label: 'yes' }),
    ]
    const [joined] = remove(shapes, 'b').filter((s): s is ArrowShape => s.type === 'arrow')
    expect(joined).toMatchObject({ id: 'a-b', from: 'a', to: 'c', label: 'yes' })
  })

  it('joins one connector in and one out, keeping the incoming one as it was drawn', () => {
    const before = [
      ...row('a', 'b', 'c'),
      link('a', 'b', { color: '#ef4444', route: 'elbow', label: 'go' }),
      link('b', 'c', { label: 'then' }),
    ]
    const after = remove(before, 'b')
    expect(after.map((s) => s.id)).toEqual(['a', 'c', 'a-b'])
    expect(after[2]).toMatchObject({
      from: 'a',
      to: 'c',
      color: '#ef4444',
      route: 'elbow',
      label: 'go',
    })
    expect(boardSchema.parse({ ...blankBoard('x'), shapes: followConnectors(after) })).toBeTruthy()
  })

  it('hands the label of the dropped connector to an unlabelled one', () => {
    const after = remove(
      [...row('a', 'b', 'c'), link('a', 'b'), link('b', 'c', { label: 'ok' })],
      'b',
    )
    expect(after[2]).toMatchObject({ id: 'a-b', to: 'c', label: 'ok' })
  })

  it('fans one connector in out to every successor', () => {
    const before = [...row('a', 'b', 'c', 'd'), link('a', 'b'), link('b', 'c'), link('b', 'd')]
    expect(links(remove(before, 'b'))).toEqual(['a-b:a>c', 'b-d:a>d'])
  })

  it('leads every predecessor to the one successor', () => {
    const before = [...row('a', 'b', 'c', 'd'), link('a', 'c'), link('b', 'c'), link('c', 'd')]
    expect(links(remove(before, 'c'))).toEqual(['a-c:a>d', 'b-c:b>d'])
  })

  it('leaves many in and many out as loose ends', () => {
    const before = [
      ...row('a', 'b', 'm', 'c', 'd'),
      link('a', 'm'),
      link('b', 'm'),
      link('m', 'c'),
      link('m', 'd'),
    ]
    const after = remove(before, 'm')
    expect(links(after)).toEqual(['a-m:a>m', 'b-m:b>m', 'm-c:m>c', 'm-d:m>d'])
    expect(links(followConnectors(after))).toEqual(['a-m:a>', 'b-m:b>', 'm-c:>c', 'm-d:>d'])
  })

  it('heals a chain across several deleted nodes in either order', () => {
    const before = [...row('a', 'b', 'c', 'd'), link('a', 'b'), link('b', 'c'), link('c', 'd')]
    expect(links(remove(before, 'b', 'c'))).toEqual(['a-b:a>d'])
    expect(links(remove(before, 'c', 'b'))).toEqual(['a-b:a>d'])
  })

  it('never joins a shape to itself', () => {
    const before = [...row('a', 'b'), link('a', 'b'), link('b', 'a')]
    expect(links(remove(before, 'b'))).toEqual([])
    const fan = [...row('a', 'b', 'c'), link('a', 'b'), link('b', 'a'), link('b', 'c')]
    expect(links(remove(fan, 'b'))).toEqual(['a-b:a>c'])
  })

  it('never doubles a connector that is already there', () => {
    const before = [...row('a', 'b', 'c'), link('a', 'b'), link('b', 'c'), link('a', 'c')]
    expect(links(remove(before, 'b'))).toEqual(['a-c:a>c'])
    const reverse = [...row('a', 'b', 'c'), link('a', 'b'), link('b', 'c'), link('c', 'a')]
    expect(links(remove(reverse, 'b'))).toEqual(['a-b:a>c', 'c-a:c>a'])
  })

  it('leaves loose arrows, half-attached arrows and arrows to missing ids alone', () => {
    const loose = link('a', 'b', { id: 'loose' })
    delete loose.from
    delete loose.to
    const half = link('a', 'b', { id: 'half' })
    delete half.from
    const stale = link('ghost', 'b', { id: 'stale' })
    const before = [...row('a', 'b', 'c'), loose, half, stale, link('b', 'c')]
    const after = remove(before, 'b')
    expect(after.slice(2)).toEqual([loose, half, stale, before[6]])
  })

  it('does not heal through a connector that is deleted with the node', () => {
    const before = [...row('a', 'b', 'c'), link('a', 'b'), link('b', 'c')]
    expect(links(remove(before, 'b', 'a-b'))).toEqual(['b-c:b>c'])
    expect(remove(before, 'nothing')).toBe(before)
  })
})

describe('alignment guides', () => {
  const others = [box('t', 300, 100), box('locked', 300, 400, { locked: true })]
  const all = [
    box('me', 0, 0),
    ...others,
    link('me', 't'),
    box('pen', 0, 300, { type: 'pen' } as Partial<Shape>),
  ]
  const targets = snapTargets(all, new Set(['me']))

  it('lines up edges and centers and reports the guide through both objects', () => {
    const left = snapMove({ x: 296, y: 300, width: 100, height: 60 }, targets, 6)
    expect(left).toMatchObject({ x: 4, y: 0 })
    expect(left.guides).toContainEqual({ x1: 300, y1: 100, x2: 300, y2: 360 })
    const center = snapMove({ x: 310, y: 300, width: 80, height: 60 }, targets, 6)
    expect(center.x).toBe(0)
    expect(center.guides).toEqual([{ x1: 350, y1: 100, x2: 350, y2: 360 }])
    const edge = snapMove({ x: 500, y: 157, width: 100, height: 60 }, targets, 6)
    expect(edge).toMatchObject({ x: 0, y: 3 })
    expect(edge.guides).toEqual([{ x1: 300, y1: 160, x2: 600, y2: 160 }])
  })

  it('reaches as far as the screen threshold at the current zoom', () => {
    const at = { x: 290, y: 300, width: 100, height: 60 }
    expect(snapMove(at, targets, 6).x).toBe(0)
    expect(snapMove(at, targets, 6 / 0.5).x).toBe(10)
    expect(snapMove({ ...at, x: 297 }, targets, 6 / 4).x).toBe(0)
    expect(snapMove({ ...at, x: 299 }, targets, 6 / 4).x).toBe(1)
  })

  it('ignores the dragged, locked, connector and pen objects, and objects out of view', () => {
    expect(targets.boxes.map((b) => (b as Shape).id)).toEqual(['t'])
    expect(snapMove({ x: 2, y: 2, width: 100, height: 60 }, targets, 6)).toMatchObject({
      x: 0,
      y: 0,
    })
    expect(snapMove({ x: 500, y: 402, width: 50, height: 50 }, targets, 6).guides).toEqual([])
    const view = { x: 0, y: 0, width: 200, height: 200 }
    expect(snapTargets(all, new Set(), view).boxes.map((b) => (b as Shape).id)).toEqual(['me'])
  })

  it('snaps the dragged corner of a new or resized box by its edge or its center', () => {
    const edge = snapCorner({ x: 0, y: 300 }, { x: 403, y: 380 }, targets, 6)
    expect(edge.point).toEqual({ x: 400, y: 380 })
    expect(edge.guides).toEqual([{ x1: 400, y1: 100, x2: 400, y2: 380 }])
    const center = snapCorner({ x: 200, y: 300 }, { x: 497, y: 380 }, targets, 6)
    expect(center.point.x).toBe(500)
    expect(center.guides).toEqual([{ x1: 350, y1: 100, x2: 350, y2: 380 }])
  })

  it('offers equal spacing between and beside neighbours when no edge lines up', () => {
    const spaced = snapTargets([box('p', 0, 0), box('q', 150, 5), box('r', 500, 3)], new Set())
    const beside = snapMove({ x: 303, y: 12, width: 90, height: 6 }, spaced, 6)
    expect(beside.x).toBe(-3)
    expect(beside.guides).toEqual([
      { x1: 100, y1: 15, x2: 150, y2: 15 },
      { x1: 250, y1: 15, x2: 300, y2: 15 },
    ])
    const between = snapMove({ x: 333, y: 12, width: 90, height: 6 }, spaced, 6)
    expect(between.x).toBe(-3)
    expect(between.guides).toHaveLength(2)
  })
})

describe('re-layout', () => {
  const messy = () =>
    followConnectors([
      box('a', 400, 300, { width: 160, height: 50, color: '#fef08a' }),
      box('b', 90, 520, { type: 'diamond' }),
      box('c', 700, 480),
      box('d', 410, 900),
      box('alone', 1200, 40),
      link('a', 'b', { route: 'elbow', label: 'yes' }),
      link('a', 'c'),
      link('b', 'd', { route: 'elbow' }),
      link('c', 'd'),
      link('d', 'a', { route: 'elbow' }),
    ])
  const none = new Set<string>()
  const pick = (shapes: Shape[], id: string) => shapes.find((s) => s.id === id)!

  it('moves the nodes into layers and keeps their ids, sizes, text and colors', () => {
    const before = messy()
    const after = relayout(before, none)
    expect(after.map((s) => s.id)).toEqual(before.map((s) => s.id))
    for (const shape of before.filter((s) => s.type !== 'arrow')) {
      const { x: _x, y: _y, ...was } = shape
      expect(pick(after, shape.id)).toMatchObject(was)
    }
    expect(pick(after, 'b').y).toBe(pick(after, 'c').y)
    expect(pick(after, 'a').y).toBeLessThan(pick(after, 'b').y)
    expect(pick(after, 'b').y).toBeLessThan(pick(after, 'd').y)
    expect(pick(after, 'b').x).toBeLessThan(pick(after, 'c').x)
    expect(boardSchema.parse({ ...blankBoard('x'), shapes: after })).toBeTruthy()
  })

  it('keeps the top-left corner and leaves unconnected shapes where they were', () => {
    const before = messy()
    const after = relayout(before, none)
    const corner = (shapes: Shape[]) => {
      const nodes = shapes.filter((s) => ['a', 'b', 'c', 'd'].includes(s.id))
      return [Math.min(...nodes.map((s) => s.x)), Math.min(...nodes.map((s) => s.y))]
    }
    expect(corner(after)).toEqual(corner(before))
    expect(pick(after, 'alone')).toBe(pick(before, 'alone'))
  })

  it('re-routes the connectors onto the moved nodes and runs the loop beside them', () => {
    const after = relayout(messy(), none)
    expect(after).toEqual(followConnectors(after))
    const loop = pick(after, 'd-a') as ArrowShape
    expect(loop.detour?.side).toBe('right')
    expect((pick(after, 'a-b') as ArrowShape).label).toBe('yes')
    expect((pick(after, 'a-c') as ArrowShape).route).toBeUndefined()
    const yes = pick(after, 'a-b') as ArrowShape
    expect(yes.y).toBeGreaterThanOrEqual(pick(after, 'a').y + 50)
  })

  it('follows the direction the diagram already runs in unless told otherwise', () => {
    const wide = followConnectors([
      box('a', 0, 40),
      box('b', 300, 0),
      box('c', 650, 90),
      link('a', 'b'),
      link('b', 'c'),
    ])
    const kept = relayout(wide, none)
    expect(new Set(['a', 'b', 'c'].map((id) => pick(kept, id).y)).size).toBe(1)
    expect(pick(kept, 'a').x).toBeLessThan(pick(kept, 'b').x)
    const turned = relayout(wide, none, 'down')
    expect(new Set(['a', 'b', 'c'].map((id) => pick(turned, id).x)).size).toBe(1)
  })

  it('leaves locked shapes and what only they connect to in place', () => {
    const before = messy().map((s) => (s.id === 'd' ? { ...s, locked: true } : s)) as Shape[]
    const after = relayout(before, none, 'down')
    expect(pick(after, 'd')).toBe(pick(before, 'd'))
    expect(pick(after, 'b').y).toBe(pick(after, 'c').y)
    const lone = [box('a', 0, 0), box('b', 300, 200, { locked: true }), link('a', 'b')]
    expect(relayout(lone, none)).toBe(lone)
  })

  it('lays out the whole diagram around a single selected shape, and only the selection otherwise', () => {
    const second = [box('p', 2000, 0), box('q', 2300, 300), link('p', 'q')]
    const before = followConnectors([...messy(), ...second])
    const one = relayout(before, new Set(['b']))
    expect(pick(one, 'd').x).not.toBe(pick(before, 'd').x)
    expect(pick(one, 'q')).toBe(pick(before, 'q'))
    const two = relayout(before, new Set(['a', 'c', 'alone']), 'down')
    expect(pick(two, 'b')).toBe(pick(before, 'b'))
    expect(pick(two, 'alone')).toBe(pick(before, 'alone'))
    expect(pick(two, 'c').x).toBe(pick(two, 'a').x + 30)
    expect(relayout(before, new Set(['alone']))).toBe(before)
  })

  it('moves a group as one block and ignores connectors to missing shapes', () => {
    const before = followConnectors([
      box('a', 0, 0),
      box('b', 500, 400, { group: 'g' }),
      box('badge', 580, 380, { group: 'g', width: 40, height: 40 }),
      link('a', 'b'),
      link('ghost', 'a'),
    ])
    const after = relayout(before, none)
    expect(pick(after, 'badge').x - pick(after, 'b').x).toBe(80)
    expect(pick(after, 'badge').y - pick(after, 'b').y).toBe(-20)
    expect(pick(after, 'ghost-a')).toMatchObject({ x: 0, y: 0 })
  })
})
