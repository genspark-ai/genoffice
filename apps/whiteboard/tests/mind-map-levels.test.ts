import { describe, expect, it } from 'vitest'
import { boardSchema, type ArrowShape, type Shape } from '../src/shared/board'
import { relayout } from '../src/renderer/ai/diagram-layout'
import { makeReplyShapes, parseBoardReply } from '../src/renderer/ai/board-assistant'
import { hasLevel, mindMapOf, withLevel } from '../src/renderer/mind-map'
import { onePage } from './one-page'

const drawn = (nodes: [string, string][], edges: [string, string][]) => {
  let next = 0
  return makeReplyShapes(
    parseBoardReply(
      JSON.stringify({
        answer: '',
        groups: [],
        diagram: {
          layout: 'mindmap',
          nodes: nodes.map(([id, text]) => ({ id, text })),
          edges: edges.map(([from, to]) => ({ from, to })),
        },
      }),
    ),
    { x: 100, y: 50 },
    () => `n${++next}`,
  )
}
const named = (shapes: Shape[], text: string) =>
  shapes.find((shape) => 'text' in shape && shape.text === text)!
const middle = (shape: Shape) => ({ x: shape.x + shape.width / 2, y: shape.y + shape.height / 2 })
const parentOf = (shapes: Shape[], text: string) => {
  const line = shapes.find(
    (shape): shape is ArrowShape => shape.type === 'arrow' && shape.to === named(shapes, text).id,
  )!
  const from = shapes.find((shape) => shape.id === line.from)!
  return 'text' in from ? from.text : undefined
}
const side = (shapes: Shape[], text: string) =>
  Math.sign(middle(named(shapes, text)).x - middle(named(shapes, 'Launch')).x)
const level = (shapes: Shape[], text: string, up: boolean) =>
  withLevel(shapes, named(shapes, text).id, up)
const sound = (shapes: Shape[], text: string) => {
  expect(boardSchema.safeParse(onePage(shapes)).success).toBe(true)
  expect(mindMapOf(shapes, named(shapes, text).id)).toBeTruthy()
  // laid out again it is as it is
  expect(relayout(shapes, new Set())).toBe(shapes)
}

describe('a topic of a mind map moved a level', () => {
  const map = () =>
    drawn(
      [
        ['r', 'Launch'],
        ['a', 'Market'],
        ['b', 'Build'],
        ['c', 'Sell'],
        ['a1', 'Ads'],
        ['a2', 'Event'],
        ['a11', 'Search'],
      ],
      [
        ['r', 'a'],
        ['r', 'b'],
        ['r', 'c'],
        ['a', 'a1'],
        ['a', 'a2'],
        ['a1', 'a11'],
      ],
    )

  it('goes up right after the topic it was under, with its own subtopics', () => {
    const before = map()
    const shapes = level(before, 'Ads', true)!
    expect(shapes).toHaveLength(before.length)
    sound(shapes, 'Ads')
    expect(parentOf(shapes, 'Ads')).toBe('Launch')
    expect(parentOf(shapes, 'Search')).toBe('Ads')
    expect(parentOf(shapes, 'Event')).toBe('Market')
    expect(side(shapes, 'Ads')).toBe(side(shapes, 'Market'))
    expect(side(shapes, 'Search')).toBe(side(shapes, 'Ads'))
    expect(middle(named(shapes, 'Ads')).y).toBeGreaterThan(middle(named(shapes, 'Market')).y)
    const main = ['Market', 'Build', 'Sell'].filter(
      (text) => side(shapes, text) === side(shapes, 'Ads'),
    )
    for (const text of main.filter((text) => text !== 'Market'))
      expect(middle(named(shapes, text)).y).toBeGreaterThan(middle(named(shapes, 'Ads')).y)
  })

  it('goes down as the last subtopic of the topic above it', () => {
    const before = map()
    const shapes = level(before, 'Event', false)!
    sound(shapes, 'Event')
    expect(parentOf(shapes, 'Event')).toBe('Ads')
    expect(named(shapes, 'Event').x).toBe(named(shapes, 'Search').x)
    expect(middle(named(shapes, 'Event')).y).toBeGreaterThan(middle(named(shapes, 'Search')).y)
    // and back up it stands under the topic it came from
    const back = level(shapes, 'Event', true)!
    sound(back, 'Event')
    expect(parentOf(back, 'Event')).toBe('Market')
    expect(middle(named(back, 'Event')).y).toBeGreaterThan(middle(named(back, 'Ads')).y)
  })

  it('takes a main topic under the one above it on its side only', () => {
    const before = map()
    const pair = ['Market', 'Build', 'Sell'].filter(
      (text) => side(before, text) === side(before, 'Market'),
    )
    expect(pair).toHaveLength(2)
    const [first, second] = pair.sort(
      (a, b) => middle(named(before, a)).y - middle(named(before, b)).y,
    )
    const shapes = level(before, second, false)!
    sound(shapes, second)
    expect(parentOf(shapes, second)).toBe(first)
    const alone = ['Market', 'Build', 'Sell'].find((text) => !pair.includes(text))!
    expect(level(before, alone, false)).toBeUndefined()
  })

  it('has no level to go to at the ends', () => {
    const before = map()
    expect(level(before, 'Launch', true)).toBeUndefined()
    expect(level(before, 'Launch', false)).toBeUndefined()
    expect(level(before, 'Market', true)).toBeUndefined()
    expect(level(before, 'Ads', false)).toBeUndefined()
    expect(level(before, 'Search', false)).toBeUndefined()
    for (const text of ['Launch', 'Market', 'Ads', 'Event', 'Search', 'Build', 'Sell'])
      for (const up of [true, false])
        expect(hasLevel(before, named(before, text).id, up)).toBe(Boolean(level(before, text, up)))
  })

  it('starts the other side out of the one main topic of a single branch', () => {
    const one = drawn(
      [
        ['r', 'Launch'],
        ['a', 'Market'],
        ['a1', 'Ads'],
        ['a11', 'Search'],
      ],
      [
        ['r', 'a'],
        ['a', 'a1'],
        ['a1', 'a11'],
      ],
    )
    const shapes = level(one, 'Ads', true)!
    sound(shapes, 'Ads')
    expect(parentOf(shapes, 'Ads')).toBe('Launch')
    expect(side(shapes, 'Ads')).toBe(-side(shapes, 'Market'))
    expect(side(shapes, 'Search')).toBe(side(shapes, 'Ads'))
    // where a locked branch may stand on that side the map is left as it is
    const held = drawn(
      [
        ['r', 'Launch'],
        ['a', 'Market'],
        ['b', 'Build'],
        ['a1', 'Ads'],
      ],
      [
        ['r', 'a'],
        ['r', 'b'],
        ['a', 'a1'],
      ],
    ).map((shape) =>
      'text' in shape && shape.text === 'Build' ? { ...shape, locked: true } : shape,
    )
    if (mindMapOf(held, named(held, 'Ads').id)?.pinned)
      expect(level(held, 'Ads', true)).toBeUndefined()
    else expect(mindMapOf(held, named(held, 'Ads').id)).toBeUndefined()
  })
})
