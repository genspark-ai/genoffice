import { describe, expect, it } from 'vitest'
import { styleOf } from '../src/renderer/style'
import { shapeSchema, type Shape } from '../src/shared/board'
import { diagramShapes } from '../src/renderer/ai/diagram-layout'
import { withBoundary, withLabels, withStructure, withTopic } from '../src/renderer/mind-map'
import { bracePath, drawnBounds, layoutOf, overhang } from '../src/renderer/shape-layout'

const ids = (prefix: string) => {
  let next = 0
  return () => `${prefix}${++next}`
}
const map = () =>
  diagramShapes(
    {
      layout: 'mindmap',
      nodes: ['Plan', 'A', 'B', 'C', 'D', 'A1', 'A2'].map((text) => ({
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
      ],
    },
    { x: 0, y: 0 },
    ids('n'),
  )
const named = (shapes: readonly Shape[], text: string) =>
  shapes.find((shape) => shape.type !== 'arrow' && shape.type !== 'frame' && shape.text === text)!
const summaryOf = (shapes: readonly Shape[]) =>
  shapes.find((shape) => shape.type === 'frame' && shape.summary)! as Extract<
    Shape,
    { type: 'frame' }
  >
const summed = (text: string) => {
  const shapes = map()
  return withBoundary(shapes, [named(shapes, text).id], ids('f'), 'Sum', true)!.shapes
}

describe('the summary of topics of a mind map', () => {
  it('is a brace on the outer side of its topics, a boundary an outline around them', () => {
    const right = summaryOf(summed('A'))
    expect(right).toMatchObject({ summary: 'right', text: 'Sum' })
    expect(shapeSchema.safeParse(right).success).toBe(true)
    // D stands to the left of the central topic
    const shapes = map()
    expect(named(shapes, 'D').x).toBeLessThan(named(shapes, 'Plan').x)
    expect(summaryOf(summed('D')).summary).toBe('left')
    const boundary = withBoundary(shapes, [named(shapes, 'A').id], ids('f'), 'Later')!
    expect(boundary.shapes.find((shape) => shape.id === boundary.frame)).not.toHaveProperty(
      'summary',
    )
  })

  it('writes its name beyond the point of the brace', () => {
    const right = summaryOf(summed('A'))
    const area = layoutOf(right).area
    expect(area.x).toBeGreaterThan(right.width)
    expect(area.y + area.height / 2).toBe(right.height / 2)
    expect(layoutOf(right).nameSide).toBe('left')
    const left = summaryOf(summed('D'))
    expect(layoutOf(left).area.x + layoutOf(left).area.width).toBeLessThan(0)
    expect(layoutOf(left).nameSide).toBe('right')
    // the brace runs the length of the side and points away from it
    const numbers = (path: string) => path.match(/-?\d+(?:\.\d+)?/g)!.map(Number)
    const xs = numbers(bracePath('right', 100, 60)).filter((_, index) => index % 2 === 0)
    const ys = numbers(bracePath('right', 100, 60)).filter((_, index) => index % 2 === 1)
    expect([Math.min(...ys), Math.max(...ys)]).toEqual([0, 60])
    expect(Math.min(...xs)).toBeGreaterThan(100)
    const down = numbers(bracePath('down', 100, 60))
    expect(Math.min(...down.filter((_, index) => index % 2 === 1))).toBeGreaterThan(60)
    // a picture of the board takes the brace and the name in
    const [out] = overhang(right)
    expect(out.x + out.width).toBeGreaterThan(right.x + right.width + 20)
    const all = drawnBounds(summed('A'))
    expect(all.x + all.width).toBe(out.x + out.width)
  })

  it('keeps to the outer side when the map is laid out in another structure', () => {
    const shapes = summed('D')
    const plan = named(shapes, 'Plan').id
    const org = withStructure(shapes, plan, 'org')!
    expect(summaryOf(org).summary).toBe('down')
    const frame = summaryOf(org)
    const d = named(org, 'D')
    expect(d.x >= frame.x && d.x + d.width <= frame.x + frame.width).toBe(true)
    const right = withStructure(org, plan, 'right')!
    expect(summaryOf(right).summary).toBe('right')
    const back = withStructure(right, plan, 'left')!
    expect(summaryOf(back).summary).toBe('left')
    expect(summaryOf(withStructure(back, plan, 'tree')!).summary).toBe('right')
    // along a timeline or a fishbone the next topics stand beside: over or under them
    const a1 = summed('A1')
    for (const structure of ['timeline', 'fishbone'] as const) {
      const laid = withStructure(a1, plan, structure)!
      const [around, home] = [summaryOf(laid), named(laid, 'Plan')]
      expect(around.summary).toBe(around.y < home.y ? 'up' : 'down')
      expect(['up', 'down']).toContain(summaryOf(withStructure(back, plan, structure)!).summary)
    }
  })

  it('sets its name from the brace wherever the name is read', () => {
    const left = summaryOf(summed('D'))
    expect(styleOf(left).align).toBe('right')
    expect(styleOf({ ...left, align: 'center' }).align).toBe('center')
    expect(styleOf(summaryOf(summed('A'))).align).toBe('left')
  })

  it('writes a long name on past its place, away from the brace', () => {
    const long = {
      ...summaryOf(summed('A')),
      text: 'a name of many more words than one line holds '.repeat(3),
    }
    const [one] = overhang(summaryOf(summed('A')))
    const [out] = overhang(long)
    expect(out.y + out.height).toBeGreaterThan(one.y + one.height)
    expect(layoutOf({ ...long, summary: 'down' }).vertical).toBe('top')
    expect(layoutOf({ ...long, summary: 'up' }).vertical).toBe('bottom')
    const [under] = overhang({ ...long, summary: 'down' })
    expect(under.y).toBe(long.y)
    expect(under.y + under.height).toBeGreaterThan(long.y + long.height + 60)
  })

  it('keeps its side along a timeline and a fishbone when the central topic has labels', () => {
    const labels = Array.from({ length: 12 }, (_, index) => `label ${index}`)
    for (const structure of ['timeline', 'fishbone'] as const)
      for (const text of ['A', 'B', 'C', 'A1']) {
        const shapes = summed(text)
        const plan = named(shapes, 'Plan').id
        const labelled = withLabels(shapes, [plan], labels)!
        expect(summaryOf(withStructure(labelled, plan, structure)!).summary).toBe(
          summaryOf(withStructure(shapes, plan, structure)!).summary,
        )
      }
  })

  it('goes on around a topic added under one of its topics', () => {
    const shapes = summed('A')
    const more = withTopic(shapes, named(shapes, 'A1').id, true, ids('new'))!
    const frame = summaryOf(more.shapes)
    const added = more.shapes.find((shape) => shape.id === more.topic)!
    expect(added.y >= frame.y && added.y + added.height <= frame.y + frame.height).toBe(true)
    expect(frame.summary).toBe('right')
  })
})
