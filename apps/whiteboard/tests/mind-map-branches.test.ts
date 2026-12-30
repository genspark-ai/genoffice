import { describe, expect, it } from 'vitest'
import type { ArrowShape, Shape } from '../src/shared/board'
import { diagramShapes, tidied } from '../src/renderer/ai/diagram-layout'
import { followConnectors } from '../src/renderer/connectors'
import { asMindMaps, mindMapOf, withTopic } from '../src/renderer/mind-map'

const ids = (prefix: string) => {
  let next = 0
  return () => `${prefix}${++next}`
}
const map = () =>
  diagramShapes(
    {
      layout: 'mindmap',
      nodes: ['Plan', 'A', 'B', 'C', 'A1'].map((text) => ({ id: text, text, shape: 'rounded' })),
      edges: [
        { from: 'Plan', to: 'A' },
        { from: 'Plan', to: 'B' },
        { from: 'Plan', to: 'C' },
        { from: 'A', to: 'A1' },
      ],
    },
    { x: 0, y: 0 },
    ids('n'),
  )
const named = (shapes: readonly Shape[], text: string) =>
  shapes.find((shape) => 'text' in shape && shape.text === text)!
const lines = (shapes: readonly Shape[]) =>
  shapes.filter((shape): shape is ArrowShape => shape.type === 'arrow')
const middle = (shape: Shape) => shape.x + shape.width / 2
const box = (id: string, x: number, y: number): Shape => ({
  id,
  type: 'rectangle',
  x,
  y,
  width: 120,
  height: 40,
  color: '#ffffff',
  text: id,
})
const line = (id: string, from: string, to: string, extra: Partial<ArrowShape> = {}): Shape => ({
  id,
  type: 'arrow',
  x: 0,
  y: 0,
  width: 1,
  height: 1,
  color: '#000000',
  points: [
    { x: 0, y: 0 },
    { x: 1, y: 1 },
  ],
  from,
  to,
  ...extra,
})

describe('the branches of a mind map', () => {
  it('are the lines marked as such, whatever heads they carry', () => {
    const headed = map().map((shape): Shape => {
      if (shape.type !== 'arrow') return shape
      const { ends: _, ...arrow } = shape
      return arrow
    })
    expect(lines(headed).every((arrow) => arrow.branch && arrow.ends === undefined)).toBe(true)
    const found = mindMapOf(headed, named(headed, 'A1').id)!
    expect(found.root).toBe(named(headed, 'Plan').id)
    const made = withTopic(headed, named(headed, 'A1').id, false, ids('t'))!
    expect(mindMapOf(made.shapes, made.topic)?.lines).toHaveLength(5)
    // the new branch is drawn as the others are
    const added = lines(made.shapes).find((arrow) => arrow.to === made.topic)!
    expect(added).toMatchObject({ branch: true })
    expect(added.ends).toBeUndefined()
  })

  it('keep a map whose main topics are all on one side going that way', () => {
    const shapes = map()
    const center = named(shapes, 'Plan')
    const oneSided = followConnectors(
      shapes.map((shape) =>
        shape.type !== 'arrow' && shape !== center && middle(shape) < middle(center)
          ? { ...shape, x: center.x + center.width + 400 }
          : shape,
      ),
    )
    const tidy = tidied(oneSided, new Set([center.id])) ?? oneSided
    const made = withTopic(tidy, center.id, false, ids('t'))!
    const root = named(made.shapes, 'Plan')
    for (const kid of mindMapOf(made.shapes, root.id)!.children.get(root.id)!)
      expect(middle(made.shapes.find((shape) => shape.id === kid)!)).toBeGreaterThan(middle(root))
  })

  it('are not found in a tree of plain lines drawn by hand', () => {
    const drawn = [
      box('root', 0, 0),
      box('right', 400, 0),
      box('left', -400, 0),
      line('l1', 'root', 'right', { ends: 'none' }),
      line('l2', 'root', 'left', { ends: 'none' }),
    ]
    expect(mindMapOf(drawn, 'root')).toBeUndefined()
    expect(withTopic(drawn, 'root', false, ids('t'))).toBeUndefined()
  })

  it('leave any other line between topics, or out of the map, a relationship', () => {
    const shapes = map()
    const other = [box('x', 2000, 0), box('y', 2400, 0), line('xy', 'x', 'y')]
    const tied = followConnectors([
      ...shapes,
      ...other,
      line('tie', named(shapes, 'A1').id, named(shapes, 'C').id),
      line('out', named(shapes, 'B').id, 'x'),
    ])
    expect(mindMapOf(tied, named(tied, 'B').id)?.lines).toHaveLength(4)
    const made = withTopic(tied, named(tied, 'B').id, false, ids('t'))!
    // the drawing the relationship leads to stays where it is
    expect(named(made.shapes, 'x')).toMatchObject({ x: 2000, y: 0 })
    expect(named(made.shapes, 'y')).toMatchObject({ x: 2400, y: 0 })
  })
})

describe('a map with one main topic', () => {
  const single = () =>
    diagramShapes(
      {
        layout: 'mindmap',
        nodes: ['Plan', 'A'].map((text) => ({ id: text, text, shape: 'rounded' })),
        edges: [{ from: 'Plan', to: 'A' }],
      },
      { x: 0, y: 0 },
      ids('n'),
    )

  it('starts its other side beside that topic, unless a relationship leads off the map there', () => {
    const shapes = single()
    const a = named(shapes, 'A').id
    expect(withTopic(shapes, a, true, ids('t'))).toBeDefined()
    const off = followConnectors([
      ...shapes,
      box('x', -600, 0),
      line('out', named(shapes, 'Plan').id, 'x'),
    ])
    expect(mindMapOf(off, a)?.pinned).toBe(true)
    expect(withTopic(off, a, true, ids('t'))).toBeUndefined()
  })
})

describe('a drawing from another app', () => {
  it('has a tree that spreads out from its root read as a mind map, arrows and all', () => {
    const radial = [
      box('root', 0, 0),
      box('up', 0, -200),
      box('right', 300, 0),
      box('down', 0, 200),
      line('a', 'root', 'up'),
      line('b', 'root', 'right'),
      line('c', 'root', 'down'),
    ]
    expect(lines(asMindMaps(radial)).every((arrow) => arrow.branch)).toBe(true)
    expect(mindMapOf(asMindMaps(radial), 'up')?.root).toBe('root')
  })

  it('leaves a chart that goes down from its top, a loop and a pair as they are', () => {
    const chart = [
      box('boss', 0, 0),
      box('one', -200, 200),
      box('two', 200, 200),
      line('a', 'boss', 'one'),
      line('b', 'boss', 'two'),
    ]
    const loop = [...chart, line('c', 'one', 'two'), line('d', 'two', 'boss')]
    const pair = [box('p', 0, 0), box('q', 300, 0), line('pq', 'p', 'q')]
    for (const drawing of [chart, loop, pair])
      expect(lines(asMindMaps(drawing)).some((arrow) => arrow.branch)).toBe(false)
  })
})
