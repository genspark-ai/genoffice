import { describe, expect, it } from 'vitest'
import type { Shape } from '../src/shared/board'
import { diagramShapes, tidied } from '../src/renderer/ai/diagram-layout'
import {
  copiedWith,
  mindMapOf,
  relationship,
  withBoundary,
  withoutBranches,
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
  shapes.find((shape) => shape.type !== 'arrow' && shape.text === text)!
const texts = (shapes: readonly Shape[]) =>
  shapes
    .filter((shape) => shape.type !== 'arrow' && shape.type !== 'frame')
    .map((shape) => shape.text)
    .sort()
const dangling = (shapes: readonly Shape[]) => {
  const have = new Set(shapes.map((shape) => shape.id))
  return shapes.filter(
    (shape) =>
      shape.type === 'arrow' &&
      ((shape.from && !have.has(shape.from)) || (shape.to && !have.has(shape.to))),
  )
}

describe('deleting topics of a mind map', () => {
  it('takes all under the topic and leaves the rest one map', () => {
    const shapes = map()
    const a = named(shapes, 'A')
    const out = withoutBranches(shapes, new Set([a.id]))!
    expect(texts(out.shapes)).toEqual(['B', 'B1', 'C', 'D', 'Plan'])
    expect(dangling(out.shapes)).toEqual([])
    expect(out.rest.size).toBe(0)
    const left = mindMapOf(out.shapes, named(out.shapes, 'Plan').id)!
    expect(left.parent.size).toBe(4)
    expect(out.shapes.filter((shape) => shape.type === 'arrow')).toHaveLength(4)
  })

  it('goes to the nearest topic beside the one deleted, or the one it hung from', () => {
    const shapes = map()
    const a1 = named(shapes, 'A1')
    const out = withoutBranches(shapes, new Set([a1.id]))!
    expect(out.next).toBe(named(shapes, 'A2').id)
    const b1 = named(shapes, 'B1')
    expect(withoutBranches(shapes, new Set([b1.id]))!.next).toBe(named(shapes, 'B').id)
  })

  it('closes the map up over the gap', () => {
    const shapes = map()
    const out = withoutBranches(shapes, new Set([named(shapes, 'A').id]))!
    const again = tidied(out.shapes, new Set([named(shapes, 'Plan').id])) ?? out.shapes
    expect(again).toEqual(out.shapes)
    const moved = out.shapes.filter((shape) => {
      const was = shapes.find((each) => each.id === shape.id)!
      return shape.type !== 'arrow' && (was.x !== shape.x || was.y !== shape.y)
    })
    expect(moved.length).toBeGreaterThan(0)
  })

  it('leaves the central topic while a topic still hangs from it', () => {
    const shapes = map()
    const plan = named(shapes, 'Plan')
    const alone = withoutBranches(shapes, new Set([plan.id]))!
    expect(alone.shapes).toBe(shapes)
    expect(alone.rest.size).toBe(0)
    const some = withoutBranches(shapes, new Set([plan.id, named(shapes, 'A').id]))!
    expect(texts(some.shapes)).toContain('Plan')
    const main = ['A', 'B', 'C', 'D'].map((text) => named(shapes, text).id)
    const all = withoutBranches(shapes, new Set([plan.id, ...main]))!
    expect(all.shapes).toEqual([])
    expect(withoutBranches(shapes, new Set([plan.id]), true)!.shapes).toEqual([])
  })

  it('takes the relationships of a deleted topic and the frame left around nothing', () => {
    const base = map()
    const a1 = named(base, 'A1')
    const a2 = named(base, 'A2')
    const b1 = named(base, 'B1')
    const framed = withBoundary(base, [a1.id, a2.id], () => 'frame')!.shapes
    const shapes = [...framed, relationship('rel', a2.id, b1.id)]
    expect(shapes.some((shape) => shape.type === 'frame')).toBe(true)
    const one = withoutBranches(shapes, new Set([a2.id]))!
    expect(one.shapes.some((shape) => shape.id === 'rel')).toBe(false)
    expect(one.shapes.some((shape) => shape.type === 'frame')).toBe(true)
    const both = withoutBranches(shapes, new Set([named(shapes, 'A').id]))!
    expect(both.shapes.some((shape) => shape.type === 'frame')).toBe(false)
    expect(dangling(both.shapes)).toEqual([])
  })

  it('hands back what is no topic of a map', () => {
    const shapes: Shape[] = [
      ...map(),
      { ...named(map(), 'C'), id: 'loose', x: 2000, y: 2000, text: 'Loose' },
    ]
    expect(withoutBranches(shapes, new Set(['loose']))).toBeUndefined()
    const out = withoutBranches(shapes, new Set(['loose', named(shapes, 'D').id]))!
    expect([...out.rest]).toEqual(['loose'])
    expect(texts(out.shapes)).not.toContain('D')
  })

  it('stays on the side of the central topic when a main topic goes', () => {
    const shapes = map()
    const plan = named(shapes, 'Plan')
    const left = (text: string) => named(shapes, text).x < plan.x
    const main = ['A', 'B', 'C', 'D']
    for (const text of main) {
      const next = withoutBranches(shapes, new Set([named(shapes, text).id]))!.next
      const mates = main.filter((other) => other !== text && left(other) === left(text))
      expect(mates.length ? mates.map((mate) => named(shapes, mate).id) : [plan.id]).toContain(next)
    }
  })

  it('copies a topic with all under it, its lines and the frame around nothing else', () => {
    const base = map()
    const [a1, a2] = [named(base, 'A1'), named(base, 'A2')]
    const shapes = [
      ...withBoundary(base, [a1.id, a2.id], () => 'frame')!.shapes,
      relationship('rel', a2.id, named(base, 'B1').id),
    ]
    const took = (text: string) => {
      const ids = copiedWith(shapes, new Set([named(shapes, text).id]))
      return shapes.filter((shape) => ids.has(shape.id))
    }
    const branch = took('A')
    expect(texts(branch)).toEqual(['A', 'A1', 'A11', 'A2'])
    expect(branch.filter((shape) => shape.type === 'arrow')).toHaveLength(3)
    expect(branch.some((shape) => shape.id === 'frame')).toBe(true)
    expect(took('A1').some((shape) => shape.id === 'frame')).toBe(false)
    expect(took('Plan')).toHaveLength(shapes.length)
    expect(copiedWith(shapes, new Set(['loose'])).has('loose')).toBe(true)
  })
})
