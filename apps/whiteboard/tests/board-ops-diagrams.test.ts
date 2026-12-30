import { describe, expect, it } from 'vitest'
import { applyOps, describeBoard } from '../src/ops'
import { mindMapOf, structureOf } from '../src/renderer/mind-map'
import { boardSchema, type Page, type Shape } from '../src/shared/board'
import { onePage, pageWith } from './one-page'

let made = 0
const run = (page: Page, ops: unknown[]) => applyOps(page, ops, { id: () => `new${++made}` })
const valid = (page: Page) => boardSchema.safeParse(onePage(page.shapes)).success
const named = (page: Page, text: string) =>
  page.shapes.find((shape) => shape.type !== 'arrow' && 'text' in shape && shape.text === text)!
const MAP = {
  op: 'diagram',
  layout: 'mindmap',
  nodes: ['Plan', 'A', 'B', 'A1', 'A2'].map((id) => ({ id, text: id, shape: 'rounded' })),
  edges: [
    { from: 'Plan', to: 'A' },
    { from: 'Plan', to: 'B' },
    { from: 'A', to: 'A1' },
    { from: 'A', to: 'A2' },
  ],
}
const overlapping = (shapes: readonly Shape[]) => {
  const boxes = shapes.filter((shape) => shape.type !== 'arrow' && shape.type !== 'frame')
  return boxes.some((a, i) =>
    boxes
      .slice(i + 1)
      .some(
        (b) =>
          a.x < b.x + b.width &&
          b.x < a.x + a.width &&
          a.y < b.y + b.height &&
          b.y < a.y + a.height,
      ),
  )
}

describe('operations that draw a whole diagram', () => {
  it.each([
    { lanes: [1, 2].map((n) => ({ id: `l${n}`, label: `Lane ${n}` })) },
    { layout: 'layered', tiers: [1, 2].map((n) => ({ id: `t${n}`, label: `Tier ${n}` })) },
    { layout: 'mindmap' },
    { layout: 'tree' },
    {},
  ])('names each node for later operations whatever else it draws: %j', (extra) => {
    const where = (n: number) =>
      'lanes' in extra ? { lane: `l${n}` } : 'tiers' in extra ? { tier: `t${n}` } : {}
    const { board, rejected } = run(pageWith([]), [
      {
        op: 'diagram',
        title: 'Named',
        ...extra,
        nodes: [
          { id: 'a', text: 'AAA', shape: 'database', ...where(1) },
          { id: 'b', text: 'BBB', shape: 'user', ...where(2) },
          { id: 'c', text: 'CCC', shape: 'decision', ...where(2) },
        ],
        edges: [
          { from: 'a', to: 'b' },
          { from: 'a', to: 'c' },
        ],
      },
      { op: 'update', id: 'c', text: 'HIT' },
    ])
    expect(rejected).toEqual([])
    const texts = board.shapes.flatMap((shape) =>
      'text' in shape && shape.text ? [shape.text] : [],
    )
    expect(texts.filter((text) => /^(AAA|BBB|CCC|HIT)$/.test(text)).sort()).toEqual([
      'AAA',
      'BBB',
      'HIT',
    ])
  })

  it('lays a flow out from its nodes and edges, and names the nodes for the rest of the list', () => {
    const { board, applied, rejected } = run(pageWith([]), [
      {
        op: 'diagram',
        nodes: [
          { id: 'start', text: 'Start', shape: 'terminator' },
          { id: 'check', text: 'Valid?', shape: 'decision' },
          { id: 'done', text: 'Done', shape: 'terminator' },
        ],
        edges: [
          { from: 'start', to: 'check' },
          { from: 'check', to: 'done', label: 'Yes' },
        ],
      },
      { op: 'update', id: 'check', color: '#bfdbfe' },
      { op: 'connect', from: 'done', to: 'start', label: 'Again' },
    ])
    expect(rejected).toEqual([])
    expect(applied.map((item) => item.op)).toEqual(['diagram', 'update', 'connect'])
    expect(board.shapes.filter((shape) => shape.type === 'arrow')).toHaveLength(3)
    expect(named(board, 'Valid?')).toMatchObject({ type: 'diamond', color: '#bfdbfe' })
    expect(named(board, 'Start').y).toBeLessThan(named(board, 'Valid?').y)
    expect(overlapping(board.shapes)).toBe(false)
    expect(valid(board)).toBe(true)
  })

  it('puts a diagram at the corner given, or clear of what the page holds', () => {
    const one = run(pageWith([]), [{ ...MAP, x: 400, y: 300 }]).board
    const left = Math.min(...one.shapes.map((shape) => shape.x))
    expect(Math.min(...one.shapes.map((shape) => shape.y))).toBeGreaterThanOrEqual(300)
    expect(left).toBeGreaterThanOrEqual(400)
    const two = run(one, [{ op: 'diagram', nodes: [{ id: 'x', text: 'Other' }] }]).board
    const below = Math.max(...one.shapes.map((shape) => shape.y + shape.height))
    expect(named(two, 'Other').y).toBeGreaterThan(below)
  })

  it('refuses an edge to a node the diagram has not, a corner half given, and twins', () => {
    const node = { id: 'a', text: 'A' }
    const { applied, rejected } = run(pageWith([]), [
      { op: 'diagram', nodes: [node], edges: [{ from: 'a', to: 'nowhere' }] },
      { op: 'diagram', nodes: [node], x: 10 },
      { op: 'diagram', nodes: [node, node] },
      {
        op: 'sequence',
        participants: [{ id: 'u', label: 'User' }],
        messages: [{ from: 'u', to: 'x' }],
      },
    ])
    expect(applied).toEqual([])
    expect(rejected.map((item) => item.reason)).toEqual([
      'invalid',
      'invalid',
      'invalid',
      'invalid',
    ])
  })

  it('draws a sequence diagram as one group', () => {
    const { board, rejected } = run(pageWith([]), [
      {
        op: 'sequence',
        participants: [
          { id: 'u', label: 'User' },
          { id: 's', label: 'Server' },
        ],
        messages: [
          { from: 'u', to: 's', text: 'Sign in' },
          { from: 's', to: 'u', text: 'Token', kind: 'reply' },
        ],
      },
    ])
    expect(rejected).toEqual([])
    expect(new Set(board.shapes.map((shape) => shape.group)).size).toBe(1)
    expect(named(board, 'User').x).toBeLessThan(named(board, 'Server').x)
    expect(valid(board)).toBe(true)
  })
})

describe('operations on a mind map', () => {
  const map = () => run(pageWith([]), [MAP]).board

  it('draws a mind map whose lines are its branches, and reads it back as one', () => {
    const board = map()
    const plan = named(board, 'Plan')
    expect(mindMapOf(board.shapes, plan.id)?.root).toBe(plan.id)
    const seen = describeBoard(board)
    expect(seen.find((item) => item.id === plan.id)).toMatchObject({ mindMap: 'map' })
    expect(seen.find((item) => item.text === 'A1')).toMatchObject({ parent: named(board, 'A').id })
    expect(seen.filter((item) => item.branch)).toHaveLength(4)
  })

  it('adds a subtopic and a topic beside, named for the rest of the list', () => {
    const board = map()
    const [a, a1] = [named(board, 'A').id, named(board, 'A1').id]
    const grown = run(board, [
      { op: 'topic', under: a, text: 'A3', id: 'third' },
      { op: 'topic', beside: a1, text: 'A1b' },
      { op: 'topic', under: 'third', text: 'Deep' },
      { op: 'topic', beside: named(board, 'Plan').id },
      { op: 'topic', under: 'nobody' },
    ])
    expect(grown.rejected).toEqual([
      { index: 3, op: 'topic', reason: 'unsupported' },
      { index: 4, op: 'topic', reason: 'missing' },
    ])
    const tree = mindMapOf(grown.board.shapes, a)!
    const text = (id: string) => named(grown.board, id).id
    expect(tree.children.get(a)).toEqual(expect.arrayContaining([text('A3'), text('A1b')]))
    expect(tree.parent.get(text('Deep'))).toBe(text('A3'))
    expect(overlapping(grown.board.shapes)).toBe(false)
    expect(valid(grown.board)).toBe(true)
  })

  it('hangs a topic from another with all under it, and not from one of its own', () => {
    const board = map()
    const [a, b, a1] = ['A', 'B', 'A1'].map((text) => named(board, text).id)
    const moved = run(board, [
      { op: 'reparent', id: a, under: b },
      { op: 'reparent', id: b, under: a1 },
      { op: 'reparent', id: a, under: b },
    ])
    expect(moved.rejected.map((item) => item.index)).toEqual([1, 2])
    const tree = mindMapOf(moved.board.shapes, a)!
    expect(tree.parent.get(a)).toBe(b)
    expect(tree.parent.get(a1)).toBe(a)
    expect(overlapping(moved.board.shapes)).toBe(false)
  })

  it('makes a tree of connected objects a mind map, and lays a map out in another structure', () => {
    const drawn = run(pageWith([]), [
      { op: 'add', shape: 'rounded', x: 0, y: 0, text: 'Root', id: 'r' },
      { op: 'add', shape: 'rounded', x: 300, y: 0, text: 'One', id: 'one' },
      { op: 'add', shape: 'rounded', x: 300, y: 200, text: 'Two', id: 'two' },
      { op: 'connect', from: 'r', to: 'one' },
      { op: 'connect', from: 'r', to: 'two' },
    ]).board
    const root = named(drawn, 'Root').id
    expect(mindMapOf(drawn.shapes, root)).toBeUndefined()
    const made = run(drawn, [
      { op: 'mindmap', id: named(drawn, 'Two').id },
      { op: 'structure', id: named(drawn, 'One').id, structure: 'org' },
      { op: 'structure', id: root, structure: 'org' },
      { op: 'mindmap', id: root },
    ])
    expect(made.rejected.map((item) => [item.index, item.reason])).toEqual([
      [2, 'unsupported'],
      [3, 'unsupported'],
    ])
    expect(mindMapOf(made.board.shapes, root)?.root).toBe(root)
    expect(structureOf(made.board.shapes, root)).toBe('org')
    expect(named(made.board, 'One').y).toBeGreaterThan(named(made.board, 'Root').y)
  })

  it('sets markers and labels whole, one marker of a group', () => {
    const board = map()
    const a = named(board, 'A').id
    const marked = run(board, [
      { op: 'mark', id: a, markers: ['priority-1', 'priority-2', 'flag-red'] },
      { op: 'label', id: a, labels: ['urgent', 'q3'] },
      { op: 'mark', id: a, markers: ['not-a-marker'] },
    ])
    expect(marked.rejected).toEqual([{ index: 2, op: 'mark', reason: 'invalid' }])
    expect(describeBoard(marked.board).find((item) => item.id === a)).toMatchObject({
      markers: ['priority-2', 'flag-red'],
      labels: ['urgent', 'q3'],
    })
    const bare = run(marked.board, [
      { op: 'mark', id: a, markers: [] },
      { op: 'label', id: a, labels: [] },
    ]).board
    const now = bare.shapes.find((shape) => shape.id === a)!
    expect(now.marks ?? now.labels).toBeUndefined()
    expect(now.width).toBe(named(board, 'A').width)
  })

  it('collapses and opens a topic, and tells how much a collapsed one keeps', () => {
    const board = map()
    const a = named(board, 'A').id
    const shut = run(board, [{ op: 'fold', id: a }]).board
    expect(shut.shapes.some((shape) => 'text' in shape && shape.text === 'A1')).toBe(false)
    expect(describeBoard(shut).find((item) => item.id === a)?.folded).toBe(4)
    const open = run(shut, [{ op: 'fold', id: a, open: true }]).board
    expect(named(open, 'A1')).toBeDefined()
    expect(run(open, [{ op: 'fold', id: a, open: true }]).rejected).toHaveLength(1)
  })

  it('puts a boundary and a summary around topics, and a relationship between two', () => {
    const board = map()
    const [a, b, a1] = ['A', 'B', 'A1'].map((text) => named(board, text).id)
    const done = run(board, [
      { op: 'boundary', id: [a], title: 'First' },
      { op: 'summary', id: [a1], title: 'Sum' },
      { op: 'relate', from: a1, to: b, label: 'feeds' },
      { op: 'relate', from: a1, to: b },
      { op: 'summary', id: ['nobody'], title: 'x' },
    ])
    expect(done.rejected.map((item) => [item.index, item.reason])).toEqual([
      [3, 'unsupported'],
      [4, 'missing'],
    ])
    const seen = describeBoard(done.board)
    expect(seen.find((item) => item.text === 'Sum')).toMatchObject({
      type: 'frame',
      summary: 'right',
    })
    expect(seen.find((item) => item.text === 'First')?.summary).toBeUndefined()
    const line = done.board.shapes.find(
      (shape) => shape.type === 'arrow' && shape.label === 'feeds',
    )
    expect(line).toMatchObject({ from: a1, to: b })
    expect(seen.find((item) => item.id === line!.id)?.branch).toBeUndefined()
    expect(valid(done.board)).toBe(true)
  })

  it('deletes a topic with all under it', () => {
    const board = map()
    const { board: left, applied } = run(board, [{ op: 'delete', id: named(board, 'A').id }])
    expect(
      left.shapes.filter((shape) => shape.type !== 'arrow').map((s) => 'text' in s && s.text),
    ).toEqual(expect.arrayContaining(['Plan', 'B']))
    expect(left.shapes.filter((shape) => shape.type !== 'arrow')).toHaveLength(2)
    expect(left.shapes.filter((shape) => shape.type === 'arrow')).toHaveLength(1)
    expect(applied[0].ids).toHaveLength(6)
  })
})

describe('mind map operations at their edges', () => {
  it('sizes a new topic to the words it is made with, and the others make room', () => {
    const map = run(pageWith([]), [MAP]).board
    const words = Array.from({ length: 30 }, (_, n) => `word${n}`).join(' ')
    const { board, rejected } = run(map, [
      { op: 'topic', beside: named(map, 'A1').id, text: words, id: 'long' },
      { op: 'topic', beside: 'long', text: 'Short' },
    ])
    expect(rejected).toEqual([])
    expect(named(board, words).height).toBeGreaterThan(named(board, 'Short').height * 2)
    expect(overlapping(board.shapes)).toBe(false)
    const order = ['A1', words, 'Short', 'A2'].map((text) => named(board, text).y)
    expect(order).toEqual([...order].sort((a, b) => a - b))
  })

  it('gives no name to the nodes of a diagram that is not drawn', () => {
    const full = pageWith(
      Array.from({ length: 4999 }, (_, n) => ({
        id: n === 0 ? 'Plan' : `s${n}`,
        type: 'note' as const,
        x: n * 10,
        y: 0,
        width: 8,
        height: 8,
        color: '#fef08a',
        text: '',
      })),
    )
    const { board, applied, rejected } = run(full, [MAP, { op: 'update', id: 'Plan', text: 'Hit' }])
    expect(rejected).toEqual([{ index: 0, op: 'diagram', reason: 'limit' }])
    expect(applied.map((done) => done.ids)).toEqual([['Plan']])
    expect(board.shapes[0]).toMatchObject({ id: 'Plan', text: 'Hit' })
  })

  it('reports the topics a fold changed, and reads a collapsed central topic as a mind map', () => {
    const map = run(pageWith([]), [MAP]).board
    const [root, a, b] = ['Plan', 'A', 'B'].map((text) => named(map, text).id)
    const some = run(map, [{ op: 'fold', id: [a, b] }])
    expect(some.applied[0].ids).toEqual([a])
    const all = run(map, [{ op: 'fold', id: [root] }]).board
    expect(describeBoard(all)).toEqual([
      expect.objectContaining({ id: root, mindMap: 'map', folded: 8 }),
    ])
  })

  it('does not open a collapsed topic past what a page holds', () => {
    const map = run(pageWith([]), [MAP, { op: 'fold', id: 'A' }]).board
    const filler = Array.from({ length: 4999 - map.shapes.length }, (_, n) => ({
      id: `s${n}`,
      type: 'note' as const,
      x: n * 10,
      y: 4000,
      width: 8,
      height: 8,
      color: '#fef08a',
      text: '',
    }))
    const full = pageWith([...map.shapes, ...filler])
    const { rejected } = run(full, [{ op: 'topic', under: named(map, 'A').id, text: 'More' }])
    expect(rejected).toEqual([{ index: 0, op: 'topic', reason: 'limit' }])
  })
})
