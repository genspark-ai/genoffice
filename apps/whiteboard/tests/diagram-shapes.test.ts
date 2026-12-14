import { describe, expect, it } from 'vitest'
import {
  blankBoard,
  boardSchema,
  type ArrowShape,
  type Board,
  type Shape,
} from '../src/shared/board'
import { followConnectors } from '../src/renderer/connectors'
import { libraryShape } from '../src/renderer/shape-library'
import { laneAt, poolLanes, swimlaneShapes } from '../src/renderer/swimlanes'
import { NODE_SHAPES, relayout, treeOf, treePlace } from '../src/renderer/ai/diagram-layout'
import {
  BOARD_SYSTEM_PROMPT,
  buildBoardPrompt,
  makeReplyShapes,
  parseBoardReply,
} from '../src/renderer/ai/board-assistant'

const ids = (prefix = 'n') => {
  let next = 0
  return () => `${prefix}${++next}`
}
const insert = (reply: unknown, origin = { x: 0, y: 0 }) =>
  makeReplyShapes(parseBoardReply(JSON.stringify(reply)), origin, ids())
const nodes = (shapes: Shape[]) =>
  shapes.filter((s) => s.type !== 'arrow' && s.type !== 'lane' && s.type !== 'pool')
const arrows = (shapes: Shape[]) => shapes.filter((s): s is ArrowShape => s.type === 'arrow')
const named = (shapes: Shape[], text: string) =>
  shapes.find((shape) => 'text' in shape && shape.text === text)!
const middle = (shape: Shape) => shape.x + shape.width / 2
const apart = (shapes: Shape[]) => {
  for (const a of shapes)
    for (const b of shapes)
      if (a !== b)
        expect(
          a.x + a.width <= b.x ||
            b.x + b.width <= a.x ||
            a.y + a.height <= b.y ||
            b.y + b.height <= a.y,
        ).toBe(true)
}
const graph = (names: string, ...edges: string[]) => ({
  nodes: names.split('').map((id) => ({ id })),
  edges: edges.map((edge) => ({ from: edge[0], to: edge[1] })),
})

describe('tree layout', () => {
  it('sees a tree only in a single root with one parent for every other node', () => {
    expect(treeOf(graph('abcd', 'ab', 'ac', 'cd'))?.root).toBe('a')
    expect(treeOf(graph('a'))?.root).toBe('a')
    expect(treeOf(graph('abc', 'ab'))).toBeUndefined()
    expect(treeOf(graph('abcd', 'ab', 'ac', 'bd', 'cd'))).toBeUndefined()
    expect(treeOf(graph('abc', 'ab', 'bc', 'ca'))).toBeUndefined()
    expect(treeOf(graph('abcd', 'ab', 'cd', 'dc'))).toBeUndefined()
    expect(treeOf(graph('ab', 'ab', 'ab', 'aa', 'ax'))?.children.get('a')).toEqual(['b'])
  })

  it('centers every parent over its children and keeps subtrees apart', () => {
    const tree = treeOf(graph('abcdefg', 'ab', 'ac', 'ad', 'be', 'bf', 'dg'))!
    const wide = new Set(['a', 'g'])
    const { at, layers } = treePlace(tree, (id) => ({
      across: wide.has(id) ? 260 : 100,
      along: 60,
    }))
    expect(layers).toEqual([['a'], ['b', 'c', 'd'], ['e', 'f', 'g']])
    const mid = (id: string) => at.get(id)!.x + at.get(id)!.width / 2
    expect(mid('a')).toBe((mid('b') + mid('d')) / 2)
    expect(mid('b')).toBe((mid('e') + mid('f')) / 2)
    expect(mid('d')).toBe(mid('g'))
    for (const layer of layers) {
      expect(new Set(layer.map((id) => at.get(id)!.y)).size).toBe(1)
      layer.slice(1).forEach((id, index) => {
        const before = at.get(layer[index])!
        expect(at.get(id)!.x).toBeGreaterThanOrEqual(before.x + before.width + 56)
      })
    }
    expect(at.get('e')!.x - at.get('f')!.x).toBe(-156)
    expect(Math.min(...[...at.values()].map((box) => box.x))).toBe(0)
    expect(at.get('b')!.y).toBeGreaterThan(at.get('a')!.y + 60)
  })

  it('shifts children under a parent wider than all of them', () => {
    const tree = treeOf(graph('ab', 'ab'))!
    const { at } = treePlace(tree, (id) => ({ across: id === 'a' ? 300 : 100, along: 60 }))
    expect(at.get('a')!.x).toBe(0)
    expect(at.get('b')!.x).toBe(100)
  })
})

const orgReply = {
  answer: 'Org chart',
  groups: [],
  diagram: {
    direction: 'down',
    layout: 'tree',
    nodes: [
      { id: 'ceo', text: 'Ada\nChief executive', shape: 'rounded' },
      { id: 'cto', text: 'Lin\nEngineering', shape: 'rounded' },
      { id: 'cfo', text: 'Sam\nFinance', shape: 'rounded' },
      { id: 'dev1', text: 'Ravi\nDeveloper', shape: 'rounded' },
      { id: 'dev2', text: 'Mia\nDeveloper', shape: 'rounded' },
      { id: 'dev3', text: 'Tom\nDesigner', shape: 'rounded' },
    ],
    edges: [
      { from: 'ceo', to: 'cto' },
      { from: 'ceo', to: 'cfo' },
      { from: 'cto', to: 'dev1' },
      { from: 'cto', to: 'dev2' },
      { from: 'cto', to: 'dev3' },
    ],
  },
}

describe('AI org chart', () => {
  it('lands as a tree with elbow connectors from each manager down to their reports', () => {
    const shapes = insert(orgReply, { x: 40, y: 20 })
    const boxes = nodes(shapes)
    expect(boxes).toHaveLength(6)
    expect(boxes.every((s) => s.type === 'rectangle' && s.shape === 'rounded')).toBe(true)
    const at = (text: string) => named(shapes, text)
    expect(middle(at('Lin\nEngineering'))).toBe(middle(at('Mia\nDeveloper')))
    expect(middle(at('Ada\nChief executive'))).toBe(
      (middle(at('Lin\nEngineering')) + middle(at('Sam\nFinance'))) / 2,
    )
    expect(at('Ada\nChief executive').y).toBe(20)
    expect(at('Sam\nFinance').y).toBe(at('Lin\nEngineering').y)
    expect(at('Ravi\nDeveloper').y).toBeGreaterThan(at('Lin\nEngineering').y)
    expect(Math.min(...boxes.map((s) => s.x))).toBe(40)
    apart(boxes)
    const links = arrows(shapes)
    expect(links).toHaveLength(5)
    expect(links.every((a) => a.from && a.to && a.route === 'elbow' && !a.detour)).toBe(true)
    for (const link of links) {
      const from = shapes.find((s) => s.id === link.from)!
      const to = shapes.find((s) => s.id === link.to)!
      expect(link.y).toBe(from.y + from.height + 4)
      expect(link.y + link.height).toBe(to.y - 4)
    }
    expect(boardSchema.parse({ ...blankBoard('x'), shapes }).shapes).toHaveLength(11)
  })

  it('runs left to right when asked, and falls back to layers when the edges are no tree', () => {
    const right = nodes(
      insert({ ...orgReply, diagram: { ...orgReply.diagram, direction: 'right' } }),
    )
    apart(right)
    const mid = (text: string) => named(right, text).y + named(right, text).height / 2
    expect(mid('Lin\nEngineering')).toBe(mid('Mia\nDeveloper'))
    expect(named(right, 'Lin\nEngineering').x).toBeGreaterThan(
      named(right, 'Ada\nChief executive').x,
    )
    const tangled = {
      ...orgReply,
      diagram: {
        ...orgReply.diagram,
        edges: [...orgReply.diagram.edges, { from: 'cfo', to: 'dev1' }],
      },
    }
    const shapes = insert(tangled)
    apart(nodes(shapes))
    expect(arrows(shapes)).toHaveLength(6)
  })
})

const laneReply = {
  answer: 'Order handling',
  groups: [],
  diagram: {
    title: 'Order handling',
    lanes: [
      { id: 'customer', label: 'Customer' },
      { id: 'sales', label: 'Sales' },
      { id: 'warehouse', label: 'Warehouse' },
    ],
    nodes: [
      { id: 'start', text: 'Place order', shape: 'terminator', lane: 'customer' },
      { id: 'check', text: 'Check order', shape: 'process', lane: 'sales' },
      { id: 'ok', text: 'In stock?', shape: 'decision', lane: 'warehouse' },
      { id: 'stock', text: 'Stock records', shape: 'database', lane: 'warehouse' },
      { id: 'ship', text: 'Ship order', shape: 'process', lane: 'warehouse' },
      { id: 'refund', text: 'Refund', shape: 'process', lane: 'sales' },
      { id: 'end', text: 'Order closed', shape: 'terminator', lane: 'customer' },
    ],
    edges: [
      { from: 'start', to: 'check' },
      { from: 'check', to: 'ok' },
      { from: 'ok', to: 'ship', label: 'Yes' },
      { from: 'ok', to: 'refund', label: 'No' },
      { from: 'ok', to: 'stock' },
      { from: 'ship', to: 'end' },
      { from: 'refund', to: 'end' },
    ],
  },
}

describe('AI swimlane diagram', () => {
  it('lands as a pool with every node inside its lane, in flow order, with the right shapes', () => {
    const shapes = insert(laneReply, { x: 10, y: 10 })
    const [title, ...rest] = shapes
    expect(title).toMatchObject({ type: 'pool', text: 'Order handling', x: 10, y: 10 })
    const lanes = poolLanes(shapes, title.group!)
    expect(lanes.map((lane) => lane.text)).toEqual(['Customer', 'Sales', 'Warehouse'])
    expect(rest.slice(0, 3).map((s) => s.type)).toEqual(['lane', 'lane', 'lane'])
    const home = (text: string) => laneAt(lanes, named(shapes, text))?.text
    for (const node of laneReply.diagram.nodes)
      expect(home(node.text)).toBe(laneReply.diagram.lanes.find((l) => l.id === node.lane)!.label)
    for (const node of nodes(shapes)) {
      const lane = laneAt(lanes, node)!
      expect(node.x).toBeGreaterThanOrEqual(lane.x + 36)
      expect(node.x + node.width).toBeLessThanOrEqual(lane.x + lane.width)
      expect(node.y).toBeGreaterThanOrEqual(lane.y)
      expect(node.y + node.height).toBeLessThanOrEqual(lane.y + lane.height)
      expect(node.group).toBeUndefined()
    }
    const x = (text: string) => named(shapes, text).x
    expect(x('Place order')).toBeLessThan(x('Check order'))
    expect(x('Check order')).toBeLessThan(x('In stock?'))
    expect(x('In stock?')).toBeLessThan(x('Ship order'))
    expect(x('Ship order')).toBe(x('Refund'))
    expect(x('Ship order')).toBeLessThan(x('Order closed'))
    apart(nodes(shapes))
    expect(named(shapes, 'Place order')).toMatchObject({ type: 'rectangle', shape: 'terminator' })
    expect(named(shapes, 'In stock?').type).toBe('diamond')
    expect(named(shapes, 'Stock records')).toMatchObject({ type: 'rectangle', shape: 'database' })
    expect(named(shapes, 'Check order')).not.toHaveProperty('shape')
    const links = arrows(shapes)
    expect(links).toHaveLength(7)
    expect(links.every((a) => a.from && a.to && a.route === 'elbow')).toBe(true)
    expect(links.map((a) => a.label).filter(Boolean)).toEqual(['Yes', 'No'])
    expect(shapes).toEqual(followConnectors(shapes))
    expect(boardSchema.parse({ ...blankBoard('x'), shapes }).shapes).toHaveLength(shapes.length)
    // the lanes sit under what is in them
    expect(shapes.findIndex((s) => s.type === 'lane')).toBeLessThan(
      shapes.findIndex((s) => s.type === 'arrow'),
    )
  })

  it('stands the lanes up as columns when the flow runs down', () => {
    const shapes = insert({ ...laneReply, diagram: { ...laneReply.diagram, direction: 'down' } })
    const lanes = poolLanes(shapes, shapes[0].group!)
    expect(lanes.every((lane) => lane.vertical)).toBe(true)
    for (const node of laneReply.diagram.nodes)
      expect(laneAt(lanes, named(shapes, node.text))?.text).toBe(
        laneReply.diagram.lanes.find((l) => l.id === node.lane)!.label,
      )
    expect(named(shapes, 'Place order').y).toBeLessThan(named(shapes, 'Check order').y)
    expect(named(shapes, 'Place order').y).toBeGreaterThanOrEqual(lanes[0].y + 36)
    apart(nodes(shapes))
  })

  it('degrades a sloppy reply instead of failing it', () => {
    const sloppy = {
      answer: '',
      diagram: {
        direction: 'sideways',
        layout: 'spiral',
        title: 42,
        lanes: [
          { id: 'a', label: 'Team A' },
          { id: 'a', label: 'Again' },
          { label: 'No id' },
          'nonsense',
          { id: 'b', label: 'Team B' },
        ],
        nodes: [
          { id: '1', text: 'One', shape: 'terminator', lane: 'a' },
          { id: '2', text: 'Two', shape: 'hologram', lane: 'nowhere' },
          { id: '3', text: 'Three', lane: 7 },
          { id: '4', text: 'Four', shape: 'cloud', lane: 'b' },
        ],
        edges: [
          { from: '1', to: '2' },
          { from: '2', to: 'ghost' },
          { from: '3' },
          { from: '2', to: '3', label: 'x'.repeat(61) },
          { from: '3', to: '4', label: 3 },
          'nonsense',
        ],
      },
    }
    const reply = parseBoardReply(JSON.stringify(sloppy))
    expect(reply.diagram).toMatchObject({
      direction: undefined,
      layout: undefined,
      title: undefined,
    })
    expect(reply.diagram!.lanes!.map((lane) => lane.id)).toEqual(['a', 'a', 'b'])
    expect(reply.diagram!.nodes.map((node) => node.shape)).toEqual([
      'terminator',
      'rectangle',
      'rectangle',
      'cloud',
    ])
    const shapes = makeReplyShapes(reply, { x: 0, y: 0 }, ids())
    expect(shapes.filter((s) => s.type === 'pool')).toHaveLength(0)
    const lanes = poolLanes(shapes, shapes[0].group!)
    expect(lanes.map((lane) => lane.text)).toEqual(['Again', 'Team B'])
    const home = (text: string) => laneAt(lanes, named(shapes, text))?.text
    expect([home('One'), home('Two'), home('Three'), home('Four')]).toEqual([
      'Again',
      'Again',
      'Again',
      'Team B',
    ])
    expect(arrows(shapes).map((a) => a.label)).toEqual([undefined, undefined, undefined])
    expect(named(shapes, 'Four')).toMatchObject({ shape: 'cloud', width: 120 })
    expect(boardSchema.parse({ ...blankBoard('x'), shapes })).toBeTruthy()

    const noLanes = {
      answer: '',
      diagram: { lanes: 'none', edges: 'none', nodes: [{ id: 'a', text: 'A' }] },
    }
    const plain = insert(noLanes)
    expect(plain.map((s) => s.type)).toEqual(['rectangle'])
    const edgeless = insert({
      answer: '',
      diagram: { layout: 'tree', lanes: [], nodes: [{ id: 'a', text: 'A', lane: 'x' }] },
    })
    expect(edgeless).toHaveLength(1)
    expect(() => parseBoardReply(JSON.stringify({ answer: '', diagram: { nodes: [] } }))).toThrow()
  })

  it('tells the model every shape name within the size the app accepts for a system prompt', () => {
    expect(BOARD_SYSTEM_PROMPT.length).toBeLessThan(6000)
    for (const name of NODE_SHAPES) expect(BOARD_SYSTEM_PROMPT).toContain(name)
    expect(BOARD_SYSTEM_PROMPT).toContain('"lanes"')
    expect(BOARD_SYSTEM_PROMPT).toContain('"tree"')
  })
})

describe('board context for the model', () => {
  it('names the library shape and the lane of each object, and still relates connectors', () => {
    const pool = swimlaneShapes(
      {
        title: 'Support',
        lanes: ['Agent', 'Engineer'],
        orientation: 'horizontal',
        origin: { x: 0, y: 0 },
      },
      ids('p'),
    )
    const lanes = poolLanes(pool, pool[0].group!)
    const at = (
      name: Parameters<typeof libraryShape>[0],
      id: string,
      x: number,
      y: number,
      text: string,
    ) => ({
      ...libraryShape(name, id, { x, y, width: 120, height: 60 }),
      text,
    })
    const board: Board = {
      ...blankBoard('Flow'),
      shapes: followConnectors([
        ...pool,
        at('terminator', 'a', 100, lanes[0].y + 20, 'Ticket opened'),
        at('database', 'b', 300, lanes[1].y + 20, 'Bug tracker'),
        at('decision', 'c', 500, lanes[1].y + 20, 'Fixed?'),
        { ...at('rectangle', 'd', 3000, 3000, 'Elsewhere'), shape: 'hologram' },
        {
          id: 'ab',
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
          from: 'a',
          to: 'b',
          label: 'file',
        },
      ] as Shape[]),
    }
    const { objects } = JSON.parse(buildBoardPrompt(board, new Set(), 'board', 'Explain', [])).board
    type Sent = { type: string; lane?: string; text?: string; from?: string; to?: string }
    const words = (objects as Sent[]).map(({ type, lane, text, from, to }) =>
      JSON.parse(JSON.stringify({ type, lane, text, from, to })),
    )
    expect(words).toEqual([
      { type: 'pool', text: 'Support' },
      { type: 'lane', text: 'Agent' },
      { type: 'lane', text: 'Engineer' },
      { type: 'terminator', lane: 'Agent', text: 'Ticket opened' },
      { type: 'database', lane: 'Engineer', text: 'Bug tracker' },
      { type: 'diamond', lane: 'Engineer', text: 'Fixed?' },
      { type: 'rectangle', text: 'Elsewhere' },
      { type: 'arrow', from: 'o4', to: 'o5', text: 'file' },
    ])
  })
})

describe('re-layout of trees and pools', () => {
  const box = (id: string, x: number, y: number, width = 100): Shape => ({
    id,
    type: 'rectangle',
    x,
    y,
    width,
    height: 60,
    color: '#ffffff',
    text: id,
  })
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
    route: 'elbow',
  })
  const pick = (shapes: Shape[], id: string) => shapes.find((shape) => shape.id === id)!

  it('lays a tree-shaped diagram out as a tree, keeping the order of siblings', () => {
    const before = followConnectors([
      box('boss', 400, 0, 240),
      box('right', 700, 130),
      box('left', 10, 260),
      box('leaf1', 300, 300),
      box('leaf2', 20, 500),
      link('boss', 'right'),
      link('boss', 'left'),
      link('left', 'leaf1'),
      link('left', 'leaf2'),
    ])
    const after = relayout(before, new Set(), 'down')
    const at = (id: string) => pick(after, id)
    expect(middle(at('left'))).toBe((middle(at('leaf1')) + middle(at('leaf2'))) / 2)
    expect(middle(at('boss'))).toBe((middle(at('left')) + middle(at('right'))) / 2)
    expect(at('leaf2').x).toBeLessThan(at('leaf1').x)
    expect(at('left').x).toBeLessThan(at('right').x)
    expect(at('left').y).toBe(at('right').y)
    expect(at('leaf1').y).toBe(at('leaf2').y)
    apart(after.filter((s) => s.type !== 'arrow'))
    expect(after).toEqual(followConnectors(after))
    // a layered layout would center the three rows on each other instead
    expect(middle(at('boss'))).not.toBe(middle(at('left')))
    expect(relayout(after, new Set(), 'down')).toBe(after)
  })

  it('keeps an elbow on its axis only while the two objects are apart along it', () => {
    const down = { ...link('a', 'b'), axis: 'vertical' as const }
    const route = (b: Shape) => {
      const [, arrow] = followConnectors([box('a', 0, 0), down, b])
      return (arrow as ArrowShape).points.map((p) => [arrow.x + p.x, arrow.y + p.y])
    }
    // far to the side but below: still leaves through the bottom
    expect(route(box('b', 600, 150))[0]).toEqual([50, 64])
    expect(route(box('b', 600, 150)).at(-1)).toEqual([650, 146])
    // level with it: nothing to run down to, so it leaves through the side
    expect(route(box('b', 600, 20))[0]).toEqual([104, 30])
    expect(
      boardSchema.parse({ ...blankBoard('x'), shapes: [box('a', 0, 0), box('b', 9, 99), down] }),
    ).toBeTruthy()
  })

  it('re-lays out a diagram in a pool inside its lanes and fits the lanes to it', () => {
    const inserted = insert(laneReply)
    const moved = followConnectors(
      inserted.map((shape) =>
        'text' in shape && shape.text === 'Check order'
          ? { ...shape, x: shape.x + 90, y: shape.y + 25 }
          : 'text' in shape && shape.text === 'Ship order'
            ? { ...shape, x: shape.x - 60 }
            : shape,
      ),
    )
    const after = relayout(moved, new Set())
    for (const text of ['Check order', 'Ship order', 'Place order', 'Order closed'])
      expect(named(after, text)).toMatchObject({
        x: named(inserted, text).x,
        y: named(inserted, text).y,
      })
    const lanes = poolLanes(after, after[0].group!)
    expect(lanes.map((lane) => [lane.y, lane.height, lane.width])).toEqual(
      poolLanes(inserted, inserted[0].group!).map((lane) => [lane.y, lane.height, lane.width]),
    )
    expect(boardSchema.parse({ ...blankBoard('x'), shapes: after })).toBeTruthy()
  })
})
