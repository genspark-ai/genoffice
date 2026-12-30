import { describe, expect, it } from 'vitest'
import { applyOps } from '../src/ops'
import { withFold, withTopicBeside } from '../src/renderer/mind-map'
import { outlineOf } from '../src/renderer/outline'
import type { Shape } from '../src/shared/board'
import { pageWith } from './one-page'

const named = (shapes: readonly Shape[], text: string) =>
  shapes.find((shape) => shape.type !== 'arrow' && 'text' in shape && shape.text === text)!
const shapes = applyOps(
  pageWith([]),
  [
    {
      op: 'diagram',
      layout: 'mindmap',
      nodes: ['Plan', 'A', 'B', 'A1', 'A2'].map((id) => ({ id, text: id, shape: 'rounded' })),
      edges: [
        { from: 'Plan', to: 'A' },
        { from: 'Plan', to: 'B' },
        { from: 'A', to: 'A1' },
        { from: 'A', to: 'A2' },
      ],
    },
  ],
  {
    id: (() => {
      let n = 0
      return () => `o${++n}`
    })(),
  },
).board.shapes

describe('the outline of a mind map', () => {
  it('lists the topics from the central one down, each under the topic it hangs from', () => {
    const rows = outlineOf(shapes, named(shapes, 'A2').id)!
    expect(rows.map((row) => [row.text, row.depth])).toEqual([
      ['Plan', 0],
      ['A', 1],
      ['A1', 2],
      ['A2', 2],
      ['B', 1],
    ])
    expect(rows.every((row) => row.folded === 0)).toBe(true)
  })

  it('tells how many topics a collapsed topic keeps, and lists none of them', () => {
    const folded = withFold(shapes, named(shapes, 'A').id, true)!
    expect(outlineOf(folded, named(folded, 'B').id)!.map((row) => [row.text, row.folded])).toEqual([
      ['Plan', 0],
      ['A', 2],
      ['B', 0],
    ])
  })

  it('is nothing for an object of no mind map', () => {
    expect(outlineOf([{ ...named(shapes, 'B'), id: 'alone' }], 'alone')).toBeUndefined()
  })
})

describe('a topic put right before or after another', () => {
  const lines = (all: Shape[]) =>
    outlineOf(all, named(all, 'Plan').id)!.map((row) => `${'-'.repeat(row.depth)}${row.text}`)

  it('changes places among the topics beside it', () => {
    const next = withTopicBeside(shapes, named(shapes, 'A2').id, named(shapes, 'A1').id, false)!
    expect(lines(next)).toEqual(['Plan', '-A', '--A2', '--A1', '-B'])
    const back = withTopicBeside(next, named(next, 'A2').id, named(next, 'A1').id, true)!
    expect(lines(back)).toEqual(['Plan', '-A', '--A1', '--A2', '-B'])
  })

  it('goes to another level with all under it', () => {
    const out = withTopicBeside(shapes, named(shapes, 'A1').id, named(shapes, 'B').id, true)!
    expect(lines(out)).toEqual(['Plan', '-A', '--A2', '-B', '-A1'])
    const whole = withTopicBeside(shapes, named(shapes, 'A').id, named(shapes, 'B').id, true)!
    expect(lines(whole)).toEqual(['Plan', '-B', '-A', '--A1', '--A2'])
    const into = withTopicBeside(shapes, named(shapes, 'B').id, named(shapes, 'A2').id, false)!
    expect(lines(into)).toEqual(['Plan', '-A', '--A1', '--B', '--A2'])
  })

  it('is nothing beside the central topic, itself or a topic under it', () => {
    const id = (text: string) => named(shapes, text).id
    expect(withTopicBeside(shapes, id('A'), id('Plan'), true)).toBeUndefined()
    expect(withTopicBeside(shapes, id('A'), id('A'), true)).toBeUndefined()
    expect(withTopicBeside(shapes, id('A'), id('A1'), true)).toBeUndefined()
    expect(withTopicBeside(shapes, id('Plan'), id('A'), true)).toBeUndefined()
  })
  it('stands where it was put beside a topic with labels under it', () => {
    const a1 = named(shapes, 'A1')
    const labelled = applyOps(
      pageWith(shapes),
      [{ op: 'label', id: a1.id, labels: ['one', 'two'] }],
      {
        id: () => 'x',
      },
    ).board.shapes
    const id = (text: string) => named(labelled, text).id
    const before = withTopicBeside(labelled, id('A2'), id('A1'), false)!
    expect(lines(before)).toEqual(['Plan', '-A', '--A2', '--A1', '-B'])
    const after = withTopicBeside(before, id('A2'), id('A1'), true)!
    expect(lines(after)).toEqual(['Plan', '-A', '--A1', '--A2', '-B'])
    const other = withTopicBeside(after, id('A1'), id('A2'), true)!
    expect(lines(other)).toEqual(['Plan', '-A', '--A2', '--A1', '-B'])
  })
})
