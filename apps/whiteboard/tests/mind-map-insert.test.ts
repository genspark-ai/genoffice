import { describe, expect, it } from 'vitest'
import { boardSchema, type ArrowShape, type Shape } from '../src/shared/board'
import { diagramShapes } from '../src/renderer/ai/diagram-layout'
import {
  asMindMap,
  canBeMindMap,
  mindMapOf,
  withBoundary,
  withFold,
  withParent,
  withRelationship,
  withTopic,
} from '../src/renderer/mind-map'
import { onePage } from './one-page'

const ids = (prefix: string) => {
  let next = 0
  return () => `${prefix}${++next}`
}
const map = () =>
  diagramShapes(
    {
      layout: 'mindmap',
      nodes: ['Plan', 'A', 'B', 'C', 'A1', 'A2'].map((text) => ({
        id: text,
        text,
        shape: 'rounded',
      })),
      edges: [
        { from: 'Plan', to: 'A' },
        { from: 'Plan', to: 'B' },
        { from: 'Plan', to: 'C' },
        { from: 'A', to: 'A1' },
        { from: 'A', to: 'A2' },
      ],
    },
    { x: 0, y: 0 },
    ids('n'),
  )
const named = (shapes: readonly Shape[], text: string) =>
  shapes.find((shape) => 'text' in shape && shape.text === text)!
const valid = (shapes: Shape[]) => expect(boardSchema.safeParse(onePage(shapes)).success).toBe(true)
const wholly = (frame: Shape, shape: Shape) =>
  shape.x >= frame.x &&
  shape.y >= frame.y &&
  shape.x + shape.width <= frame.x + frame.width &&
  shape.y + shape.height <= frame.y + frame.height
const middle = (shape: Shape) => shape.x + shape.width / 2

describe('a parent topic', () => {
  it('goes between a topic and the one it hung from, and takes all under it one level down', () => {
    const shapes = map()
    const a = named(shapes, 'A')
    const made = withParent(shapes, a.id, ids('t'))!
    valid(made.shapes)
    const next = mindMapOf(made.shapes, a.id)!
    expect(next.parent.get(a.id)).toBe(made.topic)
    expect(next.parent.get(made.topic)).toBe(named(shapes, 'Plan').id)
    expect(next.parent.get(named(shapes, 'A1').id)).toBe(a.id)
    expect(next.lines).toHaveLength(6)
    const [center, parent, topic, deep] = [
      named(made.shapes, 'Plan'),
      made.shapes.find((shape) => shape.id === made.topic)!,
      named(made.shapes, 'A'),
      named(made.shapes, 'A1'),
    ]
    // each a step further out on the side the topic was on
    const out = Math.sign(middle(a) - middle(named(shapes, 'Plan')))
    expect(Math.sign(middle(parent) - middle(center))).toBe(out)
    expect(Math.sign(middle(topic) - middle(parent))).toBe(out)
    expect(Math.sign(middle(deep) - middle(topic))).toBe(out)
    expect(parent).toMatchObject({ text: '', color: a.color })
  })

  it('is not given to the central topic or to an object off a mind map', () => {
    const shapes = map()
    expect(withParent(shapes, named(shapes, 'Plan').id, ids('t'))).toBeUndefined()
    const loose: Shape = { ...named(shapes, 'B'), id: 'loose', x: 5000 }
    expect(withParent([...shapes, loose], 'loose', ids('t'))).toBeUndefined()
  })
})

describe('a relationship', () => {
  it('joins a topic to another object once, and leaves the map a mind map', () => {
    const shapes = map()
    const [from, to] = [named(shapes, 'A1').id, named(shapes, 'C').id]
    const made = withRelationship(shapes, from, to, ids('t'))!
    valid(made.shapes)
    const line = made.shapes.find((shape) => shape.id === made.line) as ArrowShape
    expect(line).toMatchObject({ from, to, dash: 'dash', route: 'curved' })
    expect(line.branch).toBeUndefined()
    expect(mindMapOf(made.shapes, from)?.lines).toHaveLength(5)
    expect(withRelationship(made.shapes, to, from, ids('u'))).toBeUndefined()
    expect(withRelationship(shapes, from, from, ids('u'))).toBeUndefined()
    // a topic takes a subtopic as before
    expect(withTopic(made.shapes, to, false, ids('v'))).toBeDefined()
  })
})

describe('a boundary', () => {
  it('is a named frame around the topics picked and all under them', () => {
    const shapes = map()
    const made = withBoundary(shapes, [named(shapes, 'A').id], ids('t'), 'First')!
    valid(made.shapes)
    const frame = made.shapes.find((shape) => shape.id === made.frame)!
    expect(frame).toMatchObject({ type: 'frame', text: 'First' })
    for (const text of ['A', 'A1', 'A2']) expect(wholly(frame, named(shapes, text))).toBe(true)
    for (const text of ['Plan', 'B', 'C']) expect(wholly(frame, named(shapes, text))).toBe(false)
    // and goes on around them when one takes a subtopic
    const grown = withTopic(made.shapes, named(shapes, 'A1').id, false, ids('u'))!
    const after = grown.shapes.find((shape) => shape.id === made.frame)!
    expect(
      wholly(
        after,
        grown.shapes.find((shape) => shape.id === grown.topic)!,
      ),
    ).toBe(true)
  })

  it('is not drawn around objects that are not topics of one mind map', () => {
    const shapes = map()
    const loose: Shape = { ...named(shapes, 'B'), id: 'loose', x: 5000 }
    expect(
      withBoundary([...shapes, loose], [named(shapes, 'A').id, 'loose'], ids('t')),
    ).toBeUndefined()
  })
})

describe('a tree drawn by hand', () => {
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
  const line = (id: string, from: string, to: string): Shape => ({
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
  })
  const drawn = [
    box('root', 0, 0),
    box('one', 300, -60),
    box('two', 300, 60),
    line('a', 'root', 'one'),
    line('b', 'root', 'two'),
  ]
  const all = new Set(drawn.map((shape) => shape.id))

  it('is made a mind map, its lines the branches', () => {
    expect(canBeMindMap(drawn, all)).toBe(true)
    const made = asMindMap(drawn, all)!
    expect(mindMapOf(made, 'one')?.root).toBe('root')
    expect(withTopic(made, 'one', false, ids('t'))).toBeDefined()
    // once it is one there is nothing more to make of it
    expect(canBeMindMap(made, all)).toBe(false)
  })

  it('is not when the objects picked are no tree', () => {
    expect(canBeMindMap(drawn, new Set(['one', 'two']))).toBe(false)
    const loop = [...drawn, line('c', 'one', 'two')]
    expect(canBeMindMap(loop, new Set(loop.map((shape) => shape.id)))).toBe(false)
    expect(asMindMap(loop, new Set(loop.map((shape) => shape.id)))).toBeUndefined()
  })

  it('goes on around a topic that was collapsed when it was drawn, once that is expanded', () => {
    const shapes = map()
    const folded = withFold(shapes, named(shapes, 'A').id, true)!
    const made = withBoundary(folded, [named(folded, 'A').id], ids('f'))!
    const open = withFold(made.shapes, named(made.shapes, 'A').id, false)!
    const frame = open.find((shape) => shape.id === made.frame)!
    for (const text of ['A', 'A1', 'A2']) {
      const topic = named(open, text)
      expect(topic.x).toBeGreaterThanOrEqual(frame.x)
      expect(topic.y).toBeGreaterThanOrEqual(frame.y)
      expect(topic.x + topic.width).toBeLessThanOrEqual(frame.x + frame.width)
      expect(topic.y + topic.height).toBeLessThanOrEqual(frame.y + frame.height)
    }
    const b = named(open, 'B')
    expect(b.y + b.height <= frame.y || b.y >= frame.y + frame.height).toBe(true)

    // a frame that also holds an object off the map stays as it is drawn
    const a = named(folded, 'A')
    const loose: Shape = { ...a, id: 'loose', text: 'Loose', x: a.x + 4, y: a.y + 4 }
    const mixed = withBoundary(folded, [a.id], ids('g'))!
    const kept = withFold([...mixed.shapes, loose], a.id, false)!
    const size = (shapes: Shape[]) => {
      const { width, height } = shapes.find((shape) => shape.id === mixed.frame)!
      return { width, height }
    }
    expect(size(kept)).toEqual(size(mixed.shapes))
  })
})
