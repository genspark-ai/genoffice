import { describe, expect, it } from 'vitest'
import { boardSchema, type ArrowShape, type Shape } from '../src/shared/board'
import { applyReply } from '../src/renderer/ai/apply-reply'
import { relayout } from '../src/renderer/ai/diagram-layout'
import { followConnectors } from '../src/renderer/connectors'
import { mindMapOf, withTopic } from '../src/renderer/mind-map'
import {
  BOARD_SYSTEM_PROMPT,
  makeReplyShapes,
  parseBoardReply,
} from '../src/renderer/ai/board-assistant'
import { onePage, pageWith } from './one-page'

const ids = () => {
  let next = 0
  return () => `n${++next}`
}
const insert = (reply: unknown) =>
  makeReplyShapes(parseBoardReply(JSON.stringify(reply)), { x: 100, y: 50 }, ids())
const arrows = (shapes: Shape[]) => shapes.filter((s): s is ArrowShape => s.type === 'arrow')
const named = (shapes: Shape[], text: string) =>
  shapes.find((shape) => 'text' in shape && shape.text === text)!
const arrowEnds = (arrow: ArrowShape) =>
  [arrow.points[0], arrow.points.at(-1)!].map((p) => ({ x: arrow.x + p.x, y: arrow.y + p.y }))
const middle = (shape: Shape) => shape.x + shape.width / 2
const overlap = (a: Shape, b: Shape) =>
  a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + b.height && b.y < a.y + a.height
const valid = (shapes: Shape[]) => expect(boardSchema.safeParse(onePage(shapes)).success).toBe(true)
const node = (id: string, text: string, extra: object = {}) => ({ id, text, ...extra })
const edge = (from: string, to: string, label?: string) => ({ from, to, label })

describe('mind map', () => {
  const map = {
    answer: '',
    groups: [],
    diagram: {
      layout: 'mindmap',
      nodes: [
        node('r', 'Launch'),
        node('a', 'Market'),
        node('b', 'Build'),
        node('c', 'Sell'),
        node('d', 'Support'),
        node('a1', 'Ads'),
        node('a2', 'Event'),
        node('d1', 'Docs'),
      ],
      edges: [
        edge('r', 'a'),
        edge('r', 'b'),
        edge('r', 'c'),
        edge('r', 'd'),
        edge('a', 'a1'),
        edge('a', 'a2'),
        edge('d', 'd1'),
      ],
    },
  }

  it('puts the topic in the middle with branches on both sides', () => {
    const shapes = insert(map)
    valid(shapes)
    const root = named(shapes, 'Launch')
    expect(root.type).toBe('ellipse')
    for (const text of ['Market', 'Build', 'Ads', 'Event'])
      expect(named(shapes, text).x).toBeGreaterThanOrEqual(root.x + root.width)
    for (const text of ['Sell', 'Support', 'Docs']) {
      const topic = named(shapes, text)
      expect(topic.x + topic.width).toBeLessThanOrEqual(root.x)
    }
    expect(named(shapes, 'Ads').x).toBeGreaterThan(named(shapes, 'Market').x)
    expect(named(shapes, 'Docs').x).toBeLessThan(named(shapes, 'Support').x)
    const topics = shapes.filter((shape) => shape.type !== 'arrow')
    for (const a of topics) for (const b of topics) if (a !== b) expect(overlap(a, b)).toBe(false)
    expect(Math.min(...shapes.filter((s) => s.type !== 'arrow').map((s) => s.x))).toBe(100)
  })

  it('colors a branch as a whole and joins the topics without arrowheads', () => {
    const shapes = insert(map)
    const color = (text: string) => named(shapes, text).color
    expect(color('Ads')).toBe(color('Market'))
    expect(color('Event')).toBe(color('Market'))
    expect(color('Docs')).toBe(color('Support'))
    expect(new Set(['Market', 'Build', 'Sell', 'Support'].map(color)).size).toBe(4)
    expect(arrows(shapes)).toHaveLength(7)
    for (const arrow of arrows(shapes)) {
      expect(arrow.ends).toBe('none')
      expect(arrow.from && arrow.to).toBeTruthy()
    }
  })

  it('falls back to the layered layout when the nodes are not a tree', () => {
    const shapes = insert({
      ...map,
      diagram: { ...map.diagram, edges: [...map.diagram.edges, edge('b', 'a1')] },
    })
    valid(shapes)
    expect(named(shapes, 'Launch').type).not.toBe('ellipse')
    expect(arrows(shapes).every((arrow) => arrow.ends !== 'none')).toBe(true)
  })
  it('stays a mind map when it is laid out again', () => {
    const drawn = insert(map)
    expect(relayout(drawn, new Set())).toBe(drawn)
    const root = named(drawn, 'Launch')
    const side = (shapes: Shape[], text: string) =>
      Math.sign(middle(named(shapes, text)) - middle(named(shapes, 'Launch')))
    const texts = ['Market', 'Build', 'Sell', 'Support', 'Ads', 'Event', 'Docs']
    const messy = followConnectors(
      drawn.map((shape) =>
        'text' in shape && shape.text === 'Ads'
          ? { ...shape, x: shape.x + 60, y: shape.y - 35 }
          : 'text' in shape && shape.text === 'Docs'
            ? { ...shape, x: shape.x - 45, y: shape.y + 50 }
            : shape,
      ),
    )
    const after = relayout(messy, new Set())
    expect(after).not.toBe(messy)
    valid(after)
    expect(texts.map((text) => side(after, text))).toEqual(texts.map((text) => side(drawn, text)))
    expect(new Set(texts.map((text) => side(after, text))).size).toBe(2)
    for (const text of ['Launch', ...texts]) {
      expect(named(after, text).x - named(after, 'Launch').x).toBe(named(drawn, text).x - root.x)
      expect(named(after, text).y - named(after, 'Launch').y).toBe(named(drawn, text).y - root.y)
    }
    expect(arrows(after).every((arrow) => arrow.axis === 'horizontal' && !arrow.detour)).toBe(true)
  })
})

describe('a mind map grown by hand', () => {
  const reply = {
    answer: '',
    groups: [],
    diagram: {
      layout: 'mindmap',
      nodes: [
        node('r', 'Launch'),
        node('a', 'Market'),
        node('b', 'Build'),
        node('c', 'Sell'),
        node('a1', 'Ads'),
        node('a2', 'Event'),
      ],
      edges: [edge('r', 'a'), edge('r', 'b'), edge('r', 'c'), edge('a', 'a1'), edge('a', 'a2')],
    },
  }
  const side = (shapes: Shape[], shape: Shape) =>
    Math.sign(middle(shape) - middle(named(shapes, 'Launch')))
  let made = 0
  const fresh = () => `m${++made}`
  const grown = (shapes: Shape[], text: string, sibling = false) => {
    const added = withTopic(shapes, named(shapes, text).id, sibling, fresh)!
    return { shapes: added.shapes, topic: added.shapes.find((s) => s.id === added.topic)! }
  }

  it("adds a subtopic under the last of a topic's own, looking like them", () => {
    const drawn = insert(reply)
    expect(mindMapOf(drawn, named(drawn, 'Ads').id)?.root).toBe(named(drawn, 'Launch').id)
    const { shapes, topic } = grown(drawn, 'Market')
    valid(shapes)
    expect(shapes).toHaveLength(drawn.length + 2)
    const event = named(shapes, 'Event')
    expect(topic).toMatchObject({
      text: '',
      type: event.type,
      color: event.color,
      width: event.width,
      height: event.height,
    })
    expect(topic.x).toBe(event.x)
    expect(topic.y).toBeGreaterThan(event.y + event.height)
    const line = arrows(shapes).find((arrow) => arrow.to === topic.id)!
    expect(line).toMatchObject({ from: named(shapes, 'Market').id, ends: 'none' })
    // laid out again it is as it is: the new topic was placed by the layout
    expect(relayout(shapes, new Set())).toBe(shapes)
    expect(mindMapOf(shapes, topic.id)).toBeTruthy()
  })

  it('adds the first subtopic of a topic on its side of the centre', () => {
    const drawn = insert(reply)
    for (const text of ['Build', 'Sell', 'Ads']) {
      const { shapes, topic } = grown(drawn, text)
      valid(shapes)
      expect(side(shapes, topic)).toBe(side(shapes, named(shapes, text)))
      expect(Math.abs(middle(topic) - middle(named(shapes, 'Launch')))).toBeGreaterThan(
        Math.abs(middle(named(shapes, text)) - middle(named(shapes, 'Launch'))),
      )
    }
  })

  it('adds a main topic on the side with fewer, in a colour of its own', () => {
    const drawn = insert(reply)
    const main = ['Market', 'Build', 'Sell']
    const sides = (shapes: Shape[]) => main.map((text) => side(shapes, named(shapes, text)))
    const fewer = -Math.sign(sides(drawn).reduce((sum, at) => sum + at, 0))
    const { shapes, topic } = grown(drawn, 'Launch')
    valid(shapes)
    expect(side(shapes, topic)).toBe(fewer)
    expect(sides(shapes)).toEqual(sides(drawn))
    expect(topic.type).toBe('rectangle')
    expect(main.map((text) => named(shapes, text).color)).not.toContain(topic.color)
  })

  it('adds a topic beside one, right after it, and none beside the centre', () => {
    const drawn = insert(reply)
    const { shapes, topic } = grown(drawn, 'Ads', true)
    valid(shapes)
    const order = ['Ads', '', 'Event'].map((text) => named(shapes, text).y)
    expect(order).toEqual([...order].sort((a, b) => a - b))
    expect(arrows(shapes).find((arrow) => arrow.to === topic.id)!.from).toBe(
      named(shapes, 'Market').id,
    )
    expect(withTopic(drawn, named(drawn, 'Launch').id, true, ids())).toBeUndefined()
  })

  it('starts the other side beside the one main topic of a single branch, and stays a mind map', () => {
    const one = insert({
      answer: '',
      groups: [],
      diagram: {
        layout: 'mindmap',
        nodes: [node('r', 'Launch'), node('a', 'Market'), node('a1', 'Ads')],
        edges: [edge('r', 'a'), edge('a', 'a1')],
      },
    })
    const { shapes, topic } = grown(one, 'Market', true)
    valid(shapes)
    expect(side(shapes, topic)).toBe(-side(shapes, named(shapes, 'Market')))
    expect(topic.color).not.toBe(named(shapes, 'Market').color)
    expect(mindMapOf(shapes, topic.id)).toBeTruthy()
    expect(relayout(shapes, new Set())).toBe(shapes)
    // and takes more topics on either side after that
    expect(grown(shapes, 'Market', true).shapes).toHaveLength(shapes.length + 2)
  })

  it('gives a picture among the topics a plain topic, not a picture without its file', () => {
    const drawn = insert(reply)
    const pictured = drawn.map((shape) =>
      shape.id === named(drawn, 'Event').id || shape.id === named(drawn, 'Build').id
        ? ({ ...shape, type: 'image', src: 'data:image/png;base64,AAAA' } as Shape)
        : shape,
    )
    valid(pictured)
    const at = (text: string) => pictured.find((shape) => shape.id === named(drawn, text).id)!
    const add = (text: string, sibling = false) => {
      const added = withTopic(pictured, at(text).id, sibling, fresh)!
      valid(added.shapes)
      return added.shapes.find((shape) => shape.id === added.topic)!
    }
    // under a topic whose last subtopic is a picture: like the worded one before it
    expect(add('Market')).toMatchObject({ type: 'rectangle', color: at('Ads').color })
    // under a picture: the map's plain topic, in a branch colour of its own as a main topic is
    const under = add('Build')
    expect(under).toMatchObject({ type: 'rectangle', text: '' })
    // beside a picture that is a main topic: a main topic in the next branch colour
    const main = add('Build', true)
    expect(main.type).toBe('rectangle')
    expect(main.color).not.toBe('#ffffff')
    // beside a picture deeper in: like the worded topic it stands with
    expect(add('Event', true)).toMatchObject({ type: 'rectangle', color: at('Ads').color })
  })

  it('leaves a single branch alone where a locked branch may stand on the other side', () => {
    const drawn = insert(reply)
    // of three main topics two are locked: the map reads as one branch, the others stay put
    const held = drawn.map((shape) =>
      ['Build', 'Sell'].includes('text' in shape ? shape.text : '')
        ? { ...shape, locked: true }
        : shape,
    )
    expect(mindMapOf(held, named(held, 'Market').id)?.pinned).toBe(true)
    expect(withTopic(held, named(held, 'Market').id, true, fresh)).toBeUndefined()
    // a subtopic is still added on its branch
    expect(withTopic(held, named(held, 'Market').id, false, fresh)).toBeTruthy()
  })

  it('leaves a flowchart, a lone object and a locked topic alone', () => {
    const flow = insert({
      answer: '',
      groups: [],
      diagram: {
        nodes: [node('s', 'Start'), node('t', 'Step'), node('e', 'End')],
        edges: [edge('s', 't'), edge('t', 'e')],
      },
    })
    expect(withTopic(flow, named(flow, 'Step').id, false, ids())).toBeUndefined()
    const drawn = insert(reply)
    const alone = [{ ...named(drawn, 'Ads'), id: 'alone' }]
    expect(withTopic(alone, 'alone', false, ids())).toBeUndefined()
    const locked = drawn.map((shape) =>
      shape.id === named(drawn, 'Ads').id ? { ...shape, locked: true } : shape,
    )
    expect(withTopic(locked, named(drawn, 'Ads').id, false, ids())).toBeUndefined()
  })
})

describe('mind map with one branch', () => {
  it('stays to the right of its topic when laid out again', () => {
    const drawn = insert({
      answer: '',
      groups: [],
      diagram: {
        layout: 'mindmap',
        nodes: [node('r', 'Topic'), node('a', 'Only'), node('a1', 'Leaf 1'), node('a2', 'Leaf 2')],
        edges: [edge('r', 'a'), edge('a', 'a1'), edge('a', 'a2')],
      },
    })
    expect(relayout(drawn, new Set())).toBe(drawn)
    const messy = followConnectors(
      drawn.map((shape) =>
        'text' in shape && shape.text === 'Leaf 1' ? { ...shape, y: shape.y - 40 } : shape,
      ),
    )
    const after = relayout(messy, new Set())
    for (const text of ['Only', 'Leaf 1', 'Leaf 2']) {
      expect(named(after, text).x - named(after, 'Topic').x).toBe(
        named(drawn, text).x - named(drawn, 'Topic').x,
      )
      expect(named(after, text).y - named(after, 'Topic').y).toBe(
        named(drawn, text).y - named(drawn, 'Topic').y,
      )
    }
    expect(arrows(after).every((arrow) => arrow.axis === 'horizontal')).toBe(true)
  })
})

describe('tiered architecture', () => {
  const arch = {
    answer: '',
    groups: [],
    diagram: {
      tiers: [
        { id: 'c', label: 'Clients' },
        { id: 'x', label: 'Unused' },
        { id: 's', label: 'Services' },
        { id: 'd', label: 'Data' },
      ],
      nodes: [
        node('web', 'Web app', { shape: 'laptop', tier: 'c' }),
        node('auth', 'Auth', { shape: 'process', tier: 's' }),
        node('ord', 'Orders', { shape: 'process', tier: 's' }),
        node('pay', 'Payments', { shape: 'process' }),
        node('q', 'Queue', { shape: 'queue', tier: 'nope' }),
        node('db', 'Orders DB', { shape: 'database', tier: 'd' }),
      ],
      edges: [
        edge('web', 'auth'),
        edge('web', 'ord', 'HTTPS'),
        edge('ord', 'q'),
        edge('ord', 'db'),
        edge('web', 'db'),
      ],
    },
  }

  it('frames every tier that has nodes, top to bottom, all as wide as the widest', () => {
    const shapes = insert(arch)
    valid(shapes)
    const frames = shapes.filter((shape) => shape.type === 'frame')
    expect(frames.map((frame) => 'text' in frame && frame.text)).toEqual([
      'Clients',
      'Services',
      'Data',
    ])
    expect(new Set(frames.map((frame) => frame.width)).size).toBe(1)
    expect(frames[0].x).toBe(100)
    expect(frames[0].y).toBe(50)
    frames.slice(1).forEach((frame, index) => {
      expect(frame.y).toBeGreaterThan(frames[index].y + frames[index].height)
    })
    const inside = (text: string, frame: Shape) => {
      const shape = named(shapes, text)
      return (
        shape.x >= frame.x &&
        shape.y >= frame.y &&
        shape.x + shape.width <= frame.x + frame.width &&
        shape.y + shape.height <= frame.y + frame.height
      )
    }
    expect(inside('Web app', frames[0])).toBe(true)
    // a node without a known tier stays with the node before it
    for (const text of ['Auth', 'Orders', 'Payments', 'Queue'])
      expect(inside(text, frames[1])).toBe(true)
    expect(inside('Orders DB', frames[2])).toBe(true)
  })

  it('seats the nodes of a tier side by side, joined ones next to each other', () => {
    const shapes = insert(arch)
    const row = ['Auth', 'Orders', 'Payments', 'Queue']
      .map((text) => named(shapes, text))
      .sort((a, b) => a.x - b.x)
    row.slice(1).forEach((shape, index) => {
      expect(shape.x).toBeGreaterThan(row[index].x + row[index].width)
      expect(Math.abs(middle(shape) - middle(row[index]))).toBeGreaterThan(0)
    })
    const names = row.map((shape) => 'text' in shape && shape.text)
    expect(Math.abs(names.indexOf('Orders') - names.indexOf('Queue'))).toBe(1)
  })

  it('runs a call that skips a tier outside the frames', () => {
    const shapes = insert(arch)
    const frame = shapes.find((shape) => shape.type === 'frame')!
    const id = (text: string) => named(shapes, text).id
    const skip = arrows(shapes).find((a) => a.from === id('Web app') && a.to === id('Orders DB'))!
    expect(skip.detour).toBeDefined()
    const xs = skip.points.map((point) => skip.x + point.x)
    expect(
      Math.max(...xs) > frame.x + frame.width || Math.min(...xs) < frame.x,
      'the skipping call leaves the frames',
    ).toBe(true)
    const near = arrows(shapes).find((a) => a.from === id('Web app') && a.to === id('Orders'))!
    expect(near.detour).toBeUndefined()
    expect(near.label).toBe('HTTPS')
    const mates = arrows(shapes).find((a) => a.from === id('Orders') && a.to === id('Queue'))!
    expect(mates.detour).toBeUndefined()
  })

  it('brings joined nodes of a tier too big for one row into the same row, side by side', () => {
    const many = Array.from({ length: 9 }, (_, index) =>
      node(`s${index}`, `Service ${index}`, { shape: 'process', tier: 's' }),
    )
    const shapes = insert({
      answer: '',
      groups: [],
      diagram: {
        tiers: [{ id: 's', label: 'Services' }],
        nodes: many,
        edges: [edge('s0', 's8'), edge('s2', 's7')],
      },
    })
    valid(shapes)
    for (const [a, b] of [
      ['Service 0', 'Service 8'],
      ['Service 2', 'Service 7'],
    ]) {
      const from = named(shapes, a)
      const to = named(shapes, b)
      expect(from.y, `${a} and ${b} share a row`).toBe(to.y)
      const between = shapes.filter(
        (shape) =>
          shape.type !== 'arrow' &&
          shape.type !== 'frame' &&
          shape.y === from.y &&
          middle(shape) > Math.min(middle(from), middle(to)) &&
          middle(shape) < Math.max(middle(from), middle(to)),
      )
      expect(between, `nothing sits between ${a} and ${b}`).toHaveLength(0)
    }
    expect(shapes.filter((shape) => shape.type === 'rectangle')).toHaveLength(9)
  })

  it('keeps a joined set of a big tier in one row even when it starts late in the tier', () => {
    const many = Array.from({ length: 9 }, (_, index) =>
      node(`s${index}`, `Service ${index}`, { shape: 'process', tier: 's' }),
    )
    const shapes = insert({
      answer: '',
      groups: [],
      diagram: {
        tiers: [{ id: 's', label: 'Services' }],
        nodes: many,
        edges: [edge('s4', 's5'), edge('s5', 's6'), edge('s6', 's7')],
      },
    })
    valid(shapes)
    const set = [4, 5, 6, 7].map((index) => named(shapes, `Service ${index}`))
    expect(new Set(set.map((shape) => shape.y)).size).toBe(1)
    const frame = shapes.find((shape) => shape.type === 'frame')!
    for (const shape of shapes.filter((item) => item.type === 'rectangle')) {
      expect(shape.x).toBeGreaterThanOrEqual(frame.x)
      expect(shape.x + shape.width).toBeLessThanOrEqual(frame.x + frame.width)
    }
  })

  it('runs a skipping call outside the frames even when nothing stands in its way', () => {
    const wide = (tier: string) =>
      [0, 1, 2].map((index) =>
        node(`${tier}${index}`, `${tier}${index}`, { shape: 'process', tier }),
      )
    const shapes = insert({
      answer: '',
      groups: [],
      diagram: {
        tiers: ['t', 'm', 'b'].map((id) => ({ id, label: id })),
        nodes: [...wide('t'), node('mid', 'mid', { shape: 'process', tier: 'm' }), ...wide('b')],
        edges: [edge('t0', 'b0'), edge('t1', 'mid')],
      },
    })
    const frames = shapes.filter((shape) => shape.type === 'frame')
    const from = named(shapes, 't0')
    const mid = named(shapes, 'mid')
    // the way straight down is clear of the one node in the tier between
    expect(from.x + from.width).toBeLessThan(mid.x)
    const skip = arrows(shapes).find((arrow) => arrow.from === from.id)!
    expect(skip.detour).toBeDefined()
    const xs = skip.points.map((point) => skip.x + point.x)
    expect(
      Math.min(...xs) < frames[1].x || Math.max(...xs) > frames[1].x + frames[1].width,
      'the call goes round the tier it skips',
    ).toBe(true)
  })

  it('keeps every node in its tier, and the frames around them, when laid out again', () => {
    const drawn = insert(arch)
    const tierOf = (shapes: Shape[], text: string) => {
      const shape = named(shapes, text)
      const frame = shapes.find(
        (f) =>
          f.type === 'frame' &&
          shape.x >= f.x &&
          shape.y >= f.y &&
          shape.x + shape.width <= f.x + f.width &&
          shape.y + shape.height <= f.y + f.height,
      )
      return frame && 'text' in frame ? frame.text : undefined
    }
    const texts = ['Web app', 'Auth', 'Orders', 'Payments', 'Queue', 'Orders DB']
    const before = texts.map((text) => tierOf(drawn, text))
    expect(relayout(drawn, new Set())).toBe(drawn)

    // nodes shuffled inside their tiers, one tier given a second, unjoined node
    const messy = followConnectors(
      drawn.map((shape) =>
        'text' in shape && shape.text === 'Auth'
          ? { ...shape, x: shape.x + 30, y: shape.y + 12 }
          : 'text' in shape && shape.text === 'Orders DB'
            ? { ...shape, x: shape.x - 40 }
            : shape,
      ),
    )
    const after = relayout(messy, new Set())
    expect(after).not.toBe(messy)
    valid(after)
    expect(texts.map((text) => tierOf(after, text))).toEqual(before)
    const frames = after.filter((shape) => shape.type === 'frame')
    expect(new Set(frames.map((frame) => frame.width)).size).toBe(1)
    frames.slice(1).forEach((frame, index) => {
      expect(frame.y).toBeGreaterThan(frames[index].y + frames[index].height)
    })
    const row = ['Auth', 'Orders', 'Payments', 'Queue'].map((text) => named(after, text))
    expect(new Set(row.map((shape) => shape.y + shape.height / 2)).size).toBe(1)
    const id = (text: string) => named(after, text).id
    const skip = arrows(after).find((a) => a.from === id('Web app') && a.to === id('Orders DB'))!
    expect(skip.detour).toBeDefined()
    expect(relayout(after, new Set())).toBe(after)

    // curved connectors are led beside the tiers as elbows are
    const bowed = followConnectors(
      after.map((shape) => {
        if (shape.type !== 'arrow') return shape
        const { detour: _detour, axis: _axis, ...rest } = shape
        return { ...rest, route: 'curved' as const }
      }),
    )
    const again = arrows(relayout(bowed, new Set())).find((a) => a.id === skip.id)!
    expect(again).toMatchObject({ route: 'curved', detour: skip.detour, axis: skip.axis })
  })

  it('lays out only the picked objects, leaving the tiers and the rest as they are', () => {
    const drawn = insert(arch)
    const id = (text: string) => named(drawn, text).id
    // two joined nodes in different tiers, one nudged out of line, and one not picked nudged too
    const moved = followConnectors(
      drawn.map((shape) =>
        shape.id === id('Orders') || shape.id === id('Auth') ? { ...shape, y: shape.y + 9 } : shape,
      ),
    )
    const after = relayout(moved, new Set([id('Web app'), id('Orders')]))
    expect(after).not.toBe(moved)
    const rest = ['Auth', 'Payments', 'Queue', 'Orders DB']
    for (const shape of moved)
      if (shape.type === 'frame' || rest.includes('text' in shape ? shape.text : ''))
        expect(after.find((item) => item.id === shape.id)).toBe(shape)
  })

  it('leaves the tiers alone when a node or a frame in them is locked', () => {
    const drawn = insert(arch)
    const shuffled = (lock: (shape: Shape) => boolean) =>
      followConnectors(
        drawn.map((shape) =>
          lock(shape)
            ? { ...shape, locked: true }
            : 'text' in shape && shape.text === 'Auth'
              ? { ...shape, x: shape.x + 30 }
              : shape,
        ),
      )
    const node = shuffled((shape) => 'text' in shape && shape.text === 'Payments')
    expect(relayout(node, new Set())).toBe(node)
    const frame = shuffled((shape) => shape.type === 'frame' && shape.text === 'Data')
    expect(relayout(frame, new Set())).toBe(frame)
  })

  it('leaves tiers that stand in a frame of their own to the usual layout', () => {
    const drawn = insert(arch)
    const all = drawn.filter((shape) => shape.type === 'frame')
    const outer: Shape = {
      id: 'outer',
      type: 'frame',
      x: all[0].x - 40,
      y: all[0].y - 40,
      width: all[0].width + 80,
      height: 2000,
      color: '#ffffff',
      text: 'System',
    }
    const board = followConnectors([
      outer,
      ...drawn.map((shape) =>
        // wider, so that tiers laid out again would outgrow the frame around them
        'text' in shape && shape.text === 'Auth' ? { ...shape, width: shape.width + 300 } : shape,
      ),
    ])
    const after = relayout(board, new Set())
    for (const frame of board.filter((shape) => shape.type === 'frame'))
      expect(after.find((shape) => shape.id === frame.id)).toBe(frame)
  })

  it('joins a skipping call directly when its lane would be further than the board holds', () => {
    const wide = Array.from({ length: 6 }, (_, index) =>
      node(`w${index}`, `w${index}`, { shape: 'process', tier: 't' }),
    )
    const drawn = insert({
      answer: '',
      groups: [],
      diagram: {
        tiers: ['t', 'm', 'b'].map((id) => ({ id, label: id })),
        nodes: [
          ...wide,
          node('mid', 'mid', { shape: 'process', tier: 'm' }),
          node('low', 'low', { shape: 'process', tier: 'b' }),
        ],
        edges: [edge('w0', 'mid'), edge('mid', 'low'), edge('w0', 'low')],
      },
    })
    // the top tier stretched far wider than the nodes the call passes
    const left = drawn.find((shape) => shape.type === 'frame')!.x
    const stretched = followConnectors(
      drawn.map((shape) => {
        if (shape.type === 'frame') return { ...shape, width: 60000 }
        const wide = shape.type === 'rectangle' ? /^w([1-5])$/.exec(shape.text) : null
        return wide
          ? { ...shape, x: left + 300 + (Number(wide[1]) - 1) * 9100, width: 9000 }
          : shape
      }),
    )
    const after = relayout(stretched, new Set())
    expect(after).not.toBe(stretched)
    valid(after)
    // a capped lane would run inside the wide tier
    const skip = arrows(after).find(
      (arrow) => arrow.from === named(after, 'w0').id && arrow.to === named(after, 'low').id,
    )!
    expect(skip.detour).toBeUndefined()
    expect(skip.axis).toBe('vertical')
  })

  it('lays a flowchart that merely stands in frames out as a flowchart', () => {
    const box = (id: string, x: number, y: number): Shape => ({
      id,
      type: 'rectangle',
      x,
      y,
      width: 160,
      height: 70,
      color: '#ffffff',
      text: id,
    })
    const frame = (id: string, x: number, y: number, width: number, height: number): Shape => ({
      id,
      type: 'frame',
      x,
      y,
      width,
      height,
      color: '#ffffff',
      text: id,
    })
    const link = (from: string, to: string): Shape =>
      ({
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
      }) as Shape
    // two frames of different sizes, side by side but not in line: not tiers
    const board = followConnectors([
      frame('one', 0, 0, 420, 520),
      frame('two', 500, 140, 300, 300),
      box('a', 40, 60),
      box('b', 210, 300),
      box('c', 560, 200),
      link('a', 'b'),
      link('b', 'c'),
    ])
    const after = relayout(board, new Set())
    const pick = (id: string) => after.find((shape) => shape.id === id)!
    expect(pick('one')).toBe(board[0])
    expect(pick('two')).toBe(board[1])
    // it runs to the right: one line of three, as any flowchart is laid out
    const line = ['a', 'b', 'c'].map(pick)
    expect(new Set(line.map((shape) => shape.y)).size).toBe(1)
    expect(line[1].x).toBeGreaterThan(line[0].x + line[0].width)
    expect(line[2].x).toBeGreaterThan(line[1].x + line[1].width)
  })

  it('lays the tiers out as columns when the diagram runs to the right', () => {
    const shapes = insert({ ...arch, diagram: { ...arch.diagram, direction: 'right' } })
    valid(shapes)
    const frames = shapes.filter((shape) => shape.type === 'frame')
    expect(new Set(frames.map((frame) => frame.height)).size).toBe(1)
    frames.slice(1).forEach((frame, index) => {
      expect(frame.x).toBeGreaterThan(frames[index].x + frames[index].width)
    })
  })

  it('ignores tiers in a swimlane diagram and without any node in a known tier', () => {
    const plain = insert({
      ...arch,
      diagram: {
        ...arch.diagram,
        nodes: arch.diagram.nodes.map(({ tier: _, ...rest }) => rest),
        tiers: [],
      },
    })
    expect(plain.some((shape) => shape.type === 'frame')).toBe(false)
    const pooled = insert({
      ...arch,
      diagram: { ...arch.diagram, lanes: [{ id: 'l', label: 'Team' }] },
    })
    expect(pooled.some((shape) => shape.type === 'frame')).toBe(false)
    expect(pooled.some((shape) => shape.type === 'lane')).toBe(true)
  })
})

describe('sequence diagram', () => {
  const seq = {
    answer: '',
    groups: [],
    sequence: {
      title: 'Checkout',
      participants: [
        { id: 'u', label: 'Customer', shape: 'user' },
        { id: 'w', label: 'Web app' },
        { id: 'a', label: 'Order API', shape: 'no-such-shape' },
        { id: 'w', label: 'Twice' },
      ],
      messages: [
        { from: 'u', to: 'w', text: 'Place order' },
        { from: 'w', to: 'a', text: 'POST /orders' },
        { from: 'a', to: 'a', text: 'Validate' },
        { from: 'a', to: 'ghost', text: 'Lost' },
        { from: 'a', to: 'w', text: '201', kind: 'reply' },
        { from: 'w', to: 'u', text: 'Email', kind: 'async' },
      ],
    },
  }

  it('parses a reply that has only a sequence', () => {
    const reply = parseBoardReply(JSON.stringify(seq))
    expect(reply.sequence?.participants).toHaveLength(4)
    expect(reply.sequence?.messages).toHaveLength(6)
    expect(() =>
      parseBoardReply(JSON.stringify({ answer: '', groups: [], sequence: { participants: [] } })),
    ).toThrow()
    expect(BOARD_SYSTEM_PROMPT).toContain('"sequence"')
    expect(BOARD_SYSTEM_PROMPT).toContain('"mindmap"')
    expect(BOARD_SYSTEM_PROMPT).toContain('"tiers"')
  })

  it('draws the participants in a row with a lifeline under each', () => {
    const shapes = insert(seq)
    valid(shapes)
    expect(new Set(shapes.map((shape) => shape.group)).size).toBe(1)
    expect(shapes[0].group).toBeTruthy()
    expect(named(shapes, 'Twice')).toBeUndefined()
    const heads = ['Customer', 'Web app', 'Order API'].map((text) => named(shapes, text))
    expect(middle(heads[1]) - middle(heads[0])).toBe(middle(heads[2]) - middle(heads[1]))
    expect(new Set(heads.map((head) => head.y + head.height)).size).toBe(1)
    expect(heads.map((head) => 'shape' in head && head.shape)).toEqual(['user', false, false])
    // an outline from the library is drawn as itself, at the size of the other heads
    const stored = insert({
      ...seq,
      sequence: {
        participants: [
          { id: 'a', label: 'API' },
          { id: 'd', label: 'Orders DB', shape: 'database' },
          { id: 'x', label: 'Done?', shape: 'decision' },
        ],
        messages: [{ from: 'a', to: 'd', text: 'save' }],
      },
    })
    valid(stored)
    const [api, db, ask] = ['API', 'Orders DB', 'Done?'].map((text) => named(stored, text))
    expect(db).toMatchObject({ type: 'rectangle', shape: 'database' })
    expect(ask.type).toBe('diamond')
    expect([db.width, db.height]).toEqual([api.width, api.height])
    expect(db.color).not.toBe(api.color)
    const lifelines = arrows(shapes).filter((arrow) => arrow.ends === 'none')
    expect(lifelines).toHaveLength(3)
    lifelines.forEach((line, index) => {
      const [top, bottom] = arrowEnds(line)
      expect(top.x).toBe(middle(heads[index]))
      expect(bottom.x).toBe(top.x)
      expect(top.y).toBeGreaterThan(heads[index].y + heads[index].height)
      expect(line.dash).toBe('dash')
    })
    const title = named(shapes, 'Checkout')
    expect(title.y).toBe(50)
    expect(title.y + title.height).toBeLessThanOrEqual(Math.min(...heads.map((head) => head.y)))
  })

  it('draws the messages top to bottom between the lifelines', () => {
    const shapes = insert(seq)
    const heads = ['Customer', 'Web app', 'Order API'].map((text) => middle(named(shapes, text)))
    const messages = arrows(shapes).filter((arrow) => arrow.ends !== 'none')
    expect(messages.map((arrow) => arrow.label)).toEqual([
      'Place order',
      'POST /orders',
      'Validate',
      '201',
      'Email',
    ])
    const ends = messages.map((arrow) => arrowEnds(arrow))
    expect(ends.map(([from, to]) => [from.x, to.x])).toEqual([
      [heads[0], heads[1]],
      [heads[1], heads[2]],
      [heads[2], heads[2]],
      [heads[2], heads[1]],
      [heads[1], heads[0]],
    ])
    ends.slice(1).forEach(([from], index) => {
      expect(from.y).toBeGreaterThan(ends[index][1].y)
    })
    for (const [from, to] of [ends[0], ends[1], ends[3], ends[4]]) expect(from.y).toBe(to.y)
    // a step a participant does alone loops out of its lifeline and back
    expect(ends[2][1].y).toBeGreaterThan(ends[2][0].y)
    expect(Math.max(...messages[2].points.map((p) => messages[2].x + p.x))).toBeGreaterThan(
      heads[2],
    )
    expect(messages.map((arrow) => arrow.dash)).toEqual([
      undefined,
      undefined,
      undefined,
      'dash',
      undefined,
    ])
    expect(messages.map((arrow) => arrow.head)).toEqual([
      'triangle',
      'triangle',
      'triangle',
      undefined,
      undefined,
    ])
    const bottom = Math.max(
      ...arrows(shapes)
        .filter((arrow) => arrow.ends === 'none')
        .map((line) => arrowEnds(line)[1].y),
    )
    expect(bottom).toBeGreaterThan(ends[4][0].y)
  })

  it('is inserted beside what is on the board, alongside any edits', () => {
    const board = pageWith([
      {
        id: 'old',
        type: 'rectangle',
        x: 0,
        y: 0,
        width: 100,
        height: 60,
        color: '#ffffff',
        text: 'Old',
      } as Shape,
    ])
    const reply = parseBoardReply(JSON.stringify(seq))
    const outcome = applyReply(board, reply, () => ({ x: 400, y: 0 }), ids())!
    expect(outcome.generated.length).toBeGreaterThan(8)
    expect(outcome.board.shapes).toHaveLength(1 + outcome.generated.length)
    expect(Math.min(...outcome.generated.map((shape) => shape.x))).toBeGreaterThanOrEqual(400)
    const edited = applyReply(
      board,
      { ...reply, ops: [{ op: 'update', id: 'old', text: 'New' }] },
      () => ({ x: 400, y: 0 }),
      ids(),
    )!
    expect(edited.generated.length).toBe(outcome.generated.length)
  })
})
