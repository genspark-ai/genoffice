import { describe, expect, it } from 'vitest'
import type { Shape } from '../src/shared/board'
import { diagramShapes } from '../src/renderer/ai/diagram-layout'
import {
  branchWith,
  dropUnder,
  mindMapOf,
  neighbour,
  withDrop,
  withFold,
} from '../src/renderer/mind-map'

const ids = (prefix: string) => {
  let next = 0
  return () => `${prefix}${++next}`
}
const map = () =>
  diagramShapes(
    {
      layout: 'mindmap',
      nodes: ['Plan', 'A', 'B', 'C', 'D', 'A1', 'A2', 'A11', 'B1'].map((text) => ({
        id: text,
        text,
        shape: 'rounded',
      })),
      edges: [
        { from: 'Plan', to: 'A' },
        { from: 'Plan', to: 'B' },
        { from: 'Plan', to: 'C' },
        { from: 'Plan', to: 'D' },
        { from: 'A', to: 'A1' },
        { from: 'A', to: 'A2' },
        { from: 'A1', to: 'A11' },
        { from: 'B', to: 'B1' },
      ],
    },
    { x: 0, y: 0 },
    ids('n'),
  )
const named = (shapes: readonly Shape[], text: string) =>
  shapes.find((shape) => 'text' in shape && shape.text === text)!
const mid = (shape: Shape) => ({ x: shape.x + shape.width / 2, y: shape.y + shape.height / 2 })
const kidsOf = (shapes: readonly Shape[], text: string) => {
  const tree = mindMapOf(shapes, named(shapes, text).id)!
  return tree.children
    .get(named(shapes, text).id)!
    .map((id) => shapes.find((shape) => shape.id === id)!)
    .sort((a, b) => mid(a).y - mid(b).y)
    .map((shape) => ('text' in shape ? shape.text : ''))
}
const outward = (shapes: readonly Shape[], text: string, by = 60) => {
  const shape = named(shapes, text)
  const left = mid(shape).x < mid(named(shapes, 'Plan')).x
  return { x: left ? shape.x - by : shape.x + shape.width + by, y: mid(shape).y }
}

describe('a topic of a mind map dragged and dropped', () => {
  it('lays the map out as drawn', () => {
    const shapes = map()
    const side = (text: string) =>
      mid(named(shapes, text)).x < mid(named(shapes, 'Plan')).x ? 'L' : 'R'
    expect(['A', 'B', 'C', 'D'].map(side).join('')).toMatch(/^[LR]{4}$/)
  })

  it('hangs under the topic it is dropped beside, with all under it', () => {
    const shapes = map()
    const a1 = named(shapes, 'A1')
    const at = outward(shapes, 'B')
    expect(dropUnder(shapes, a1.id, at)).toBe(named(shapes, 'B').id)
    const next = withDrop(shapes, a1.id, at)!
    expect(kidsOf(next, 'A')).toEqual(['A2'])
    expect(kidsOf(next, 'B').sort()).toEqual(['A1', 'B1'])
    expect(kidsOf(next, 'A1')).toEqual(['A11'])
    // what is under it stands outward of it again
    const [topic, kid, center] = [named(next, 'A1'), named(next, 'A11'), named(next, 'Plan')]
    expect(Math.abs(mid(kid).x - mid(center).x)).toBeGreaterThan(
      Math.abs(mid(topic).x - mid(center).x),
    )
    expect(next).toHaveLength(shapes.length)
  })

  it('takes its place among the subtopics where it is dropped', () => {
    const shapes = map()
    const [a1, a2] = [named(shapes, 'A1'), named(shapes, 'A2')]
    expect(kidsOf(shapes, 'A')).toEqual(['A1', 'A2'])
    const next = withDrop(shapes, a1.id, { x: mid(a2).x, y: a2.y + a2.height })!
    expect(kidsOf(next, 'A')).toEqual(['A2', 'A1'])
  })

  it('becomes a main topic on the side of the central topic it is dropped on', () => {
    const shapes = map()
    const center = named(shapes, 'Plan')
    const b1 = named(shapes, 'B1')
    const wasLeft = mid(b1).x < mid(center).x
    const at = { x: wasLeft ? center.x + center.width + 90 : center.x - 90, y: mid(center).y + 5 }
    const next = withDrop(shapes, b1.id, at)!
    expect(kidsOf(next, 'Plan')).toContain('B1')
    expect(mid(named(next, 'B1')).x < mid(named(next, 'Plan')).x).toBe(!wasLeft)
  })

  it('hangs from the collapsed topic it is dropped on, which opens to take it', () => {
    const shapes = withFold(map(), named(map(), 'A').id, true)!
    const b1 = named(shapes, 'B1')
    const at = outward(shapes, 'A', 20)
    expect(dropUnder(shapes, b1.id, at)).toBe(named(shapes, 'A').id)
    const next = withDrop(shapes, b1.id, at)!
    expect(kidsOf(next, 'A').sort()).toEqual(['A1', 'A2', 'B1'])
    expect(kidsOf(next, 'B')).toEqual([])
  })

  it('is not dropped under itself, what is under it, or far from the map', () => {
    const shapes = map()
    const a = named(shapes, 'A')
    expect(dropUnder(shapes, a.id, outward(shapes, 'A11'))).not.toBe(named(shapes, 'A11').id)
    expect(dropUnder(shapes, a.id, { x: 9000, y: 9000 })).toBeUndefined()
    expect(withDrop(shapes, a.id, { x: 9000, y: 9000 })).toBeUndefined()
    expect(dropUnder(shapes, named(shapes, 'Plan').id, outward(shapes, 'B'))).toBeUndefined()
  })
})

describe('a topic of a mind map picked up', () => {
  it('takes along all under it and the lines among them, and the central topic nothing', () => {
    const shapes = map()
    const branch = branchWith(shapes, named(shapes, 'A').id)!
    const texts = shapes.flatMap((shape) =>
      branch.has(shape.id) && 'text' in shape ? [shape.text] : [],
    )
    expect(texts.sort()).toEqual(['A', 'A1', 'A11', 'A2'])
    // the three lines of the branch, and not the one it hangs by
    expect(branch.size).toBe(7)
    expect(branchWith(shapes, named(shapes, 'Plan').id)).toBeUndefined()
  })
})

describe('the arrow keys on a topic of a mind map', () => {
  it('go out to a subtopic, back to the topic above, and up and down the same depth', () => {
    const shapes = map()
    const id = (text: string) => named(shapes, text).id
    const left = mid(named(shapes, 'A')).x < mid(named(shapes, 'Plan')).x
    const [out, back] = left ? (['left', 'right'] as const) : (['right', 'left'] as const)
    expect(neighbour(shapes, id('Plan'), out)).toBeDefined()
    expect(neighbour(shapes, id('A'), back)).toBe(id('Plan'))
    expect([id('A1'), id('A2')]).toContain(neighbour(shapes, id('A'), out))
    expect(neighbour(shapes, id('A1'), 'down')).toBe(id('A2'))
    expect(neighbour(shapes, id('A2'), 'up')).toBe(id('A1'))
    expect(neighbour(shapes, id('A11'), out)).toBeUndefined()
    expect(neighbour(shapes, id('Plan'), 'up')).toBeUndefined()
  })
})
