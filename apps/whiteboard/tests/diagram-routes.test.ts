import { describe, expect, it } from 'vitest'
import type { ArrowShape, Shape } from '../src/shared/board'
import { diagramShapes, relayout } from '../src/renderer/ai/diagram-layout'
import { elbowRun, followConnectors, removeShapes, withRunAt } from '../src/renderer/connectors'
import { overhang } from '../src/renderer/shape-layout'

const none: ReadonlySet<string> = new Set()
const words = ['a', 'Check the order', 'A longer text that takes several rows in its box to fit']
const kinds = ['rectangle', 'diamond', 'rounded', 'ellipse', 'note'] as const
type Spec = Parameters<typeof diagramShapes>[0]

// repeatable random flows: every object is reached, some lines skip rows or lead back
function flows(count: number): Spec[] {
  let seed = 7
  const int = (below: number) => {
    seed = (seed * 1103515245 + 12345) & 0x7fffffff
    return Math.floor((seed / 0x80000000) * below)
  }
  return Array.from({ length: count }, (_, turn) => {
    const size = 2 + int(14)
    const lanes = turn % 4 === 0 ? ['x', 'y', 'z'] : undefined
    return {
      direction: int(2) ? 'right' : 'down',
      nodes: Array.from({ length: size }, (_, i) => ({
        id: `${i}`,
        text: words[int(words.length)],
        shape: kinds[int(kinds.length)],
        ...(lanes ? { lane: lanes[int(3)] } : {}),
      })),
      edges: Array.from({ length: size + int(4) }, (_, i) => ({
        from: `${i < size - 1 ? int(i + 1) : int(size)}`,
        to: `${i < size - 1 ? i + 1 : int(size)}`,
        ...(int(3) ? {} : { label: words[int(2)] }),
      })),
      ...(lanes ? { lanes: lanes.map((id) => ({ id, label: id })) } : {}),
    } as Spec
  })
}

function draw(spec: Spec): Shape[] {
  let n = 0
  return diagramShapes(spec, { x: 0, y: 0 }, () => `s${++n}`)
}

const arrows = (shapes: Shape[]) => shapes.filter((s): s is ArrowShape => s.type === 'arrow')

function behind(shapes: Shape[]): string[] {
  const boxes = shapes.filter((s) => !['arrow', 'lane', 'pool'].includes(s.type))
  return arrows(shapes)
    .filter((line) => {
      const points = line.points.map((p) => ({ x: line.x + p.x, y: line.y + p.y }))
      return boxes.some(
        (box) =>
          box.id !== line.from &&
          box.id !== line.to &&
          points.slice(1).some((b, i) => {
            const a = points[i]
            return (
              Math.min(a.x, b.x) < box.x + box.width - 1 &&
              Math.max(a.x, b.x) > box.x + 1 &&
              Math.min(a.y, b.y) < box.y + box.height - 1 &&
              Math.max(a.y, b.y) > box.y + 1
            )
          }),
      )
    })
    .map((line) => line.id)
}

describe('lines of a laid out diagram', () => {
  it('never run behind an object', () => {
    flows(300).forEach((spec, turn) => {
      const shapes = draw(spec)
      expect({ turn, behind: behind(shapes) }).toEqual({ turn, behind: [] })
      expect({ turn, behind: behind(relayout(shapes, none)) }).toEqual({ turn, behind: [] })
    })
  })

  const loop: Spec = {
    nodes: ['a', 'b', 'c'].map((id) => ({ id, text: id })),
    edges: [
      { from: 'a', to: 'b' },
      { from: 'b', to: 'c' },
      { from: 'c', to: 'b' },
    ],
  }

  it('lead a loop beside the line it goes back along', () => {
    const [, forth, back] = arrows(draw(loop))
    expect(back.x + back.width).toBeGreaterThan(forth.x + forth.width + 50)
  })

  it('keep the ends someone put on a point when the diagram is tidied', () => {
    const shapes = draw(loop)
    const line = arrows(shapes)[0]
    const placed = { fromAt: { x: 0, y: 0.5 }, toAt: { x: 0.25, y: 0 } }
    const after = relayout(
      shapes.map((s) => (s.id === line.id ? { ...s, ...placed } : { ...s, x: s.x + 7 })) as Shape[],
      none,
    )
    expect(after.find((s) => s.id === line.id)).toMatchObject(placed)
  })

  it('go round an object that is moved into their way', () => {
    const shapes = draw({ ...loop, edges: [...loop.edges.slice(0, 2), { from: 'c', to: 'a' }] })
    const moved = shapes.map((s) => ('text' in s && s.text === 'b' ? { ...s, x: s.x + 60 } : s))
    expect(behind(followConnectors(moved as Shape[]))).toEqual([])
  })

  it('stay beside an end that is moved, curved lines too', () => {
    for (const route of ['elbow', 'curved'] as const) {
      const moved = draw(loop).map((s) => {
        if (s.type === 'arrow') return { ...s, route }
        return s.text === 'c' ? { ...s, x: s.x + 150 } : s
      }) as Shape[]
      const after = followConnectors(moved)
      const c = after.find((s) => 'text' in s && s.text === 'c')!
      const back = arrows(after)[2]
      expect(back.x + back.points[0].x).toBeGreaterThan(c.x + c.width)
      expect(back.x + back.width).toBeGreaterThan(c.x + c.width + 20)
    }
  })

  it('go round the objects of a row they skip when they are curved', () => {
    const pairs = ['start work', 'start note', 'work check', 'check done', 'work done']
    const shapes = draw({
      nodes: ['start', 'work', 'note', 'check', 'done'].map((id) => ({ id, text: id })),
      edges: pairs.map((pair) => ({ from: pair.split(' ')[0], to: pair.split(' ')[1] })),
    })
    const curved = shapes.map((s) => (s.type === 'arrow' ? { ...s, route: 'curved' } : s))
    expect(behind(followConnectors(curved as Shape[]))).toEqual([])
  })

  it('keep their arrowheads clear of the labels when they are level or curved', () => {
    const fork: Spec = {
      nodes: loop.nodes,
      edges: [
        { from: 'a', to: 'b', label: 'yes please' },
        { from: 'a', to: 'c', label: 'no' },
      ],
    }
    const clear = (shapes: Shape[]) => {
      for (const line of arrows(shapes)) {
        const [label] = overhang(line)
        const tip = line.points[line.points.length - 1]
        const [x, y] = [line.x + tip.x, line.y + tip.y]
        const inside =
          x > label.x && x < label.x + label.width && y > label.y && y < label.y + label.height
        expect(inside).toBe(false)
      }
    }
    clear(draw({ ...fork, direction: 'right' }))
    const curved = draw(fork).map((s) => (s.type === 'arrow' ? { ...s, route: 'curved' } : s))
    clear(relayout(curved as Shape[], none))
  })

  it.each([
    [
      'a line that skips a row and the one it joins',
      'claim-small, small-pay:below 100, small-check:more, check-pay:approved, check-refuse:rejected',
    ],
    [
      'a line that comes down between two others',
      'ask-score, score-approve:high, score-check:middle, score-reject:low, check-pay:accepted, ' +
        'approve-pay, check-reject:declined',
    ],
    [
      'a straight line across a fan of others',
      'customer-address:has, customer-order:places, order-line:contains, line-product:refers to, ' +
        'category-product:groups, order-payment:paid by, order-shipment:sent in, shipment-address:goes to',
    ],
    [
      'lines that skip rows to one object',
      'site-users, site-orders, site-search, orders-queue:events, queue-worker, worker-base:status, ' +
        'worker-mail:email, users-base:reads profile, orders-base:writes order, search-base:queries',
    ],
  ])('keep the labels apart of %s', (_, spec) => {
    const edges = spec.split(', ').map((edge) => {
      const [, from, to, label] = /^(\w+)-(\w+):?(.*)$/.exec(edge)!
      return { from, to, ...(label ? { label } : {}) }
    })
    const ids = [...new Set(edges.flatMap((edge) => [edge.from, edge.to]))]
    for (const direction of ['down', 'right'] as const) {
      const lines = arrows(draw({ direction, nodes: ids.map((id) => ({ id, text: id })), edges }))
      const boxes = lines.flatMap((line) => overhang(line))
      const covered = boxes.filter((a, i) =>
        boxes.some(
          (b, j) =>
            j !== i &&
            Math.abs(a.x + a.width / 2 - b.x - b.width / 2) < (a.width + b.width) / 4 &&
            Math.abs(a.y + a.height / 2 - b.y - b.height / 2) < (a.height + b.height) / 4,
        ),
      )
      expect(covered).toEqual([])
    }
  })

  it('turn between two objects that are moved together', () => {
    const fork = draw({
      nodes: loop.nodes,
      edges: [
        { from: 'a', to: 'b', label: 'yes' },
        { from: 'a', to: 'c', label: 'no' },
      ],
    })
    const near = fork.map((s) => ('text' in s && s.text === 'b' ? { ...s, y: s.y - 60 } : s))
    const after = followConnectors(near as Shape[])
    const a = after.find((s) => 'text' in s && s.text === 'a')!
    for (const line of arrows(after)) expect(line.y).toBeGreaterThanOrEqual(a.y + a.height)
  })

  it('join the objects plainly when the step a loop came from is deleted', () => {
    const shapes = draw(loop)
    const last = shapes.find((s) => 'text' in s && s.text === 'c')!
    const after = followConnectors(removeShapes(shapes, new Set([last.id])))
    const a = after.find((s) => 'text' in s && s.text === 'a')!
    for (const line of arrows(after)) expect(line.y).toBeGreaterThanOrEqual(a.y + a.height)
  })

  it('keep a run where it is drawn when it is dragged past an object', () => {
    const shapes = draw({
      nodes: loop.nodes,
      edges: [0, 1].map((i) => ({ from: 'a', to: 'bc'[i] })),
    })
    const far = withRunAt(arrows(shapes)[0], shapes, { x: 0, y: 900 }, 4)
    const near = withRunAt(far, shapes, { x: 0, y: 120 }, 0)
    const run = elbowRun(near, new Map(shapes.map((s) => [s.id, s])))
    expect(run?.a.y).toBeCloseTo(120)
  })

  it('stay within what a board stores in a very wide diagram', () => {
    const ids = Array.from({ length: 200 }, (_, i) => `${i}`)
    const lines = arrows(
      draw({
        nodes: ['top', ...ids].map((id) => ({ id, text: id })),
        edges: [...ids.map((to) => ({ from: 'top', to })), { from: '100', to: 'top' }],
      }),
    )
    for (const line of lines)
      expect(Math.abs(line.shift?.x ?? line.detour?.offset ?? 0)).toBeLessThanOrEqual(20000)
  })

  it('give a loop new ends when the diagram is tidied in the other direction', () => {
    const back = arrows(relayout(draw(loop), none, 'right'))[2]
    expect(back.detour?.side).toBe('bottom')
  })

  it('give words that need more rows a taller box', () => {
    const [short, long] = draw({
      nodes: [
        { id: 'a', text: words[0] },
        { id: 'b', text: `${words[2]} ${words[2]}` },
      ],
      edges: [],
    })
    expect(long.height).toBeGreaterThan(short.height)
  })
})
