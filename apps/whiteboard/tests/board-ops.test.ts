import { describe, expect, it } from 'vitest'
import { applyOps, describeBoard, opCatalogText, OP_CATALOG, parseOps } from '../src/ops'
import { swimlaneShapes } from '../src/renderer/swimlanes'
import { boardSchema, type Page, type Shape } from '../src/shared/board'
import { onePage, pageWith } from './one-page'

const box = (id: string, x: number, y: number, extra: Partial<Shape> = {}): Shape =>
  ({
    id,
    type: 'note',
    x,
    y,
    width: 100,
    height: 80,
    color: '#fef08a',
    text: id,
    ...extra,
  }) as Shape
const link = (id: string, from: string, to: string, extra: object = {}): Shape => ({
  id,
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
  ...extra,
})
const boardOf = (...shapes: Shape[]): Page => pageWith(shapes)
const valid = (page: Page) => boardSchema.safeParse(onePage(page.shapes)).success
const ids = () => {
  let n = 0
  return () => `new${++n}`
}
const run = (board: Page, ops: unknown[], alias?: Map<string, string>) =>
  applyOps(board, ops, { id: ids(), alias })
const get = (board: Page, id: string) => board.shapes.find((shape) => shape.id === id)!

describe('Board operations', () => {
  const base = boardOf(box('a', 0, 0), box('b', 300, 0), box('c', 600, 0, { locked: true }))

  it('moves what lies inside a frame along with the frame', () => {
    const frame = {
      id: 'f',
      type: 'frame',
      x: -20,
      y: -20,
      width: 250,
      height: 200,
      color: '#64748b',
    }
    const board = boardOf(frame as Shape, box('a', 0, 0), box('b', 300, 0))
    const moved = run(board, [{ op: 'move', id: 'f', dx: 40, dy: 10 }]).board
    expect(get(moved, 'f')).toMatchObject({ x: 20, y: -10 })
    expect(get(moved, 'a')).toMatchObject({ x: 40, y: 10 })
    expect(get(moved, 'b')).toMatchObject({ x: 300, y: 0 })
  })

  it('leaves the input board untouched and returns it when nothing applies', () => {
    const frozen = JSON.stringify(base)
    const moved = run(base, [{ op: 'move', id: 'a', dx: 10, dy: 5 }])
    expect(JSON.stringify(base)).toBe(frozen)
    expect(moved.board).not.toBe(base)
    expect(run(base, [{ op: 'move', id: 'nope', dx: 1 }]).board).toBe(base)
    expect(valid(moved.board)).toBe(true)
  })

  it('adds basic and library shapes with their defaults, text and color', () => {
    const { board, applied } = run(base, [
      { op: 'add', shape: 'note', x: 10, y: 20, text: 'Idea' },
      { op: 'add', shape: 'decision', x: 0, y: 400, text: 'Ok?', color: '#EF4444' },
      { op: 'add', shape: 'frame', x: 0, y: 0, width: 900, height: 500, text: 'Area' },
    ])
    expect(applied.map((item) => item.ids[0])).toEqual(['new1', 'new2', 'new3'])
    expect(get(board, 'new1')).toMatchObject({
      type: 'note',
      width: 180,
      height: 150,
      text: 'Idea',
    })
    expect(get(board, 'new2')).toMatchObject({ text: 'Ok?', color: '#EF4444' })
    expect(get(board, 'new3')).toMatchObject({ type: 'frame', width: 900, height: 500 })
    expect(valid(board)).toBe(true)
  })

  it('names an added object for later operations in the same list', () => {
    const { board, rejected } = run(base, [
      { op: 'add', shape: 'process', x: 0, y: 300, text: 'Next', id: 'n' },
      { op: 'connect', from: 'a', to: 'n', label: 'then' },
    ])
    expect(rejected).toEqual([])
    expect(get(board, 'new2')).toMatchObject({
      type: 'arrow',
      from: 'a',
      to: 'new1',
      label: 'then',
    })
  })

  it('updates text, color and a connector label and route', () => {
    const board = boardOf(...base.shapes, link('l', 'a', 'b'))
    const next = run(board, [
      { op: 'update', id: ['a', 'b'], color: '#bfdbfe' },
      { op: 'update', id: 'a', text: 'Renamed' },
      { op: 'update', id: 'l', text: 'yes', route: 'elbow' },
    ]).board
    expect(get(next, 'a')).toMatchObject({ text: 'Renamed', color: '#bfdbfe' })
    expect(get(next, 'b')).toMatchObject({ color: '#bfdbfe' })
    expect(get(next, 'l')).toMatchObject({ label: 'yes', route: 'elbow' })
  })

  it('bends a free line between its own ends when its route is set, and straightens it again', () => {
    const { from: _from, to: _to, ...free } = link('l', 'a', 'b') as Shape & { from: string }
    const line = {
      ...free,
      x: 10,
      y: 20,
      width: 200,
      height: 120,
      points: [
        { x: 0, y: 0 },
        { x: 200, y: 120 },
      ],
    } as Shape
    const world = (shape: Shape) =>
      'points' in shape ? shape.points.map((p) => ({ x: shape.x + p.x, y: shape.y + p.y })) : []
    const bent = run(boardOf(line), [{ op: 'update', id: 'l', route: 'curved' }]).board
    const curve = world(get(bent, 'l'))
    expect(curve.length).toBeGreaterThan(8)
    expect([curve[0], curve[curve.length - 1]]).toEqual(world(line))
    expect(valid(bent)).toBe(true)
    const back = run(bent, [{ op: 'update', id: 'l', route: 'straight' }]).board
    expect(world(get(back, 'l'))).toEqual(world(line))
  })

  it('straightens an attached elbow to its two ends, not through its old corners', () => {
    const board = run(boardOf(box('a', 0, 0), box('b', 300, 200), link('l', 'a', 'b')), [
      { op: 'update', id: 'l', route: 'elbow' },
    ]).board
    const elbow = get(board, 'l') as Shape & { points: unknown[] }
    expect(elbow.points.length).toBeGreaterThan(2)
    const straight = run(board, [{ op: 'update', id: 'l', route: 'straight' }]).board
    const line = get(straight, 'l') as Shape & { points: unknown[]; from?: string; to?: string }
    expect([line.points.length, line.from, line.to]).toEqual([2, 'a', 'b'])
    // the same route again changes nothing, bends included
    const bent = {
      ...line,
      points: [
        { x: 0, y: 0 },
        { x: 0, y: -50 },
        { x: 1, y: 1 },
      ],
    } as Shape
    const again = run(boardOf(box('a', 0, 0), box('b', 300, 200), bent), [
      { op: 'update', id: 'l', route: 'straight' },
    ]).board
    expect((get(again, 'l') as Shape & { points: unknown[] }).points.length).toBe(3)
  })

  it('moves to a place or by an offset, and attached connectors follow', () => {
    const board = run(boardOf(...base.shapes, link('l', 'a', 'b')), []).board
    const first = run(board, [{ op: 'connect', from: 'a', to: 'b' }]).board
    const before = get(first, 'new1')
    const next = run(first, [
      { op: 'move', id: 'b', x: 300, y: 400 },
      { op: 'move', id: 'a', dx: -50 },
    ]).board
    expect(get(next, 'b')).toMatchObject({ x: 300, y: 400 })
    expect(get(next, 'a')).toMatchObject({ x: -50, y: 0 })
    expect(get(next, 'new1')).not.toEqual(before)
    expect(get(next, 'new1')).toMatchObject({ from: 'a', to: 'b' })
  })

  it('does not move an attached connector itself', () => {
    const board = boardOf(...base.shapes, link('l', 'a', 'b'))
    const { rejected, applied } = run(board, [{ op: 'move', id: 'l', dx: 40 }])
    expect(applied).toEqual([])
    expect(rejected).toEqual([{ index: 0, op: 'move', reason: 'unsupported' }])
  })

  it('resizes objects but not connectors', () => {
    const board = boardOf(...base.shapes, link('l', 'a', 'b'))
    const result = run(board, [
      { op: 'resize', id: 'a', width: 240, height: 120 },
      { op: 'resize', id: 'l', width: 10, height: 10 },
    ])
    expect(get(result.board, 'a')).toMatchObject({ width: 240, height: 120 })
    expect(result.rejected).toEqual([{ index: 1, op: 'resize', reason: 'unsupported' }])
  })

  it('deletes objects and rejoins the flow that ran through them', () => {
    const board = boardOf(
      box('a', 0, 0),
      box('b', 300, 0),
      box('d', 600, 0),
      link('ab', 'a', 'b'),
      link('bd', 'b', 'd'),
    )
    const next = run(board, [{ op: 'delete', id: 'b' }]).board
    const arrows = next.shapes.filter((shape) => shape.type === 'arrow')
    expect(next.shapes.some((shape) => shape.id === 'b')).toBe(false)
    expect(arrows).toHaveLength(1)
    expect(arrows[0]).toMatchObject({ from: 'a', to: 'd' })
  })

  it('connects with an attached, routed line and disconnects in either direction', () => {
    const made = run(base, [
      { op: 'connect', from: 'a', to: 'b', route: 'elbow', color: '#ef4444' },
    ])
    const arrow = get(made.board, 'new1')
    expect(arrow).toMatchObject({
      type: 'arrow',
      from: 'a',
      to: 'b',
      route: 'elbow',
      color: '#ef4444',
    })
    expect(arrow.x).toBeGreaterThanOrEqual(100)
    expect(valid(made.board)).toBe(true)
    const cut = run(made.board, [{ op: 'disconnect', from: 'b', to: 'a' }])
    expect(cut.board.shapes.some((shape) => shape.type === 'arrow')).toBe(false)
    expect(run(cut.board, [{ op: 'disconnect', from: 'a', to: 'b' }]).rejected[0].reason).toBe(
      'missing',
    )
  })

  it('refuses to connect an object to itself, to a frame or to nothing', () => {
    const board = boardOf(...base.shapes, box('f', 0, 300, { type: 'frame' } as Partial<Shape>))
    const { rejected, board: next } = run(board, [
      { op: 'connect', from: 'a', to: 'a' },
      { op: 'connect', from: 'a', to: 'f' },
      { op: 'connect', from: 'a', to: 'ghost' },
    ])
    expect(next).toBe(board)
    expect(rejected.map((item) => item.reason)).toEqual(['invalid', 'unsupported', 'missing'])
  })

  it('leaves locked objects alone until an unlock comes first', () => {
    const held = run(base, [
      { op: 'move', id: 'c', dx: 50 },
      { op: 'delete', id: 'c' },
      { op: 'update', id: 'c', color: '#ffffff' },
      { op: 'resize', id: 'c', width: 10, height: 10 },
    ])
    expect(held.board).toBe(base)
    expect(held.rejected.map((item) => item.reason)).toEqual(Array(4).fill('locked'))
    const freed = run(base, [
      { op: 'unlock', id: 'c' },
      { op: 'move', id: 'c', dx: 50 },
      { op: 'lock', id: 'a' },
    ])
    expect(freed.rejected).toEqual([])
    expect(get(freed.board, 'c')).toMatchObject({ x: 650 })
    expect(get(freed.board, 'c').locked).toBeUndefined()
    expect(get(freed.board, 'a').locked).toBe(true)
  })

  it('applies to the objects it can and reports the rest of the same operation', () => {
    const { board, applied, rejected } = run(base, [{ op: 'move', id: ['a', 'c', 'zz'], dy: 30 }])
    expect(get(board, 'a').y).toBe(30)
    expect(get(board, 'c').y).toBe(0)
    expect(applied).toEqual([{ index: 0, op: 'move', ids: ['a'] }])
    expect(rejected).toEqual([{ index: 0, op: 'move', reason: 'locked' }])
  })

  it('moves a lane with its pool and what sits in it', () => {
    const pool = swimlaneShapes(
      { title: 'Team', lanes: ['One', 'Two'], orientation: 'horizontal', origin: { x: 0, y: 0 } },
      ids(),
    )
    const lane = pool.find((shape) => shape.type === 'lane')!
    const rider = box('rider', lane.x + 80, lane.y + 10, { width: 40, height: 20 })
    const board = boardOf(...pool, rider, box('far', 5000, 5000))
    const next = run(board, [{ op: 'move', id: lane.id, dx: 100, dy: 50 }]).board
    for (const part of pool)
      expect(get(next, part.id)).toMatchObject({ x: part.x + 100, y: part.y + 50 })
    expect(get(next, 'rider')).toMatchObject({ x: rider.x + 100, y: rider.y + 50 })
    expect(get(next, 'far')).toMatchObject({ x: 5000, y: 5000 })
  })

  it('changes stacking order', () => {
    const next = run(base, [{ op: 'order', id: 'a', to: 'front' }]).board
    expect(next.shapes.map((shape) => shape.id)).toEqual(['b', 'c', 'a'])
  })

  it('drops what is not an operation and keeps the rest', () => {
    const { board, applied, rejected } = run(base, [
      { op: 'explode', id: 'a' },
      'move a',
      { op: 'move', id: 'a' },
      { op: 'update', id: 'a', color: 'red' },
      { op: 'add', shape: 'spaceship', x: 0, y: 0 },
      { op: 'add', shape: 'text', x: 0, y: 0 },
      { op: 'move', id: 'a', x: 1e9, y: 0 },
      { op: 'move', id: 'a', dx: 2e7 },
      { op: 'move', id: 'a', dx: 7 },
    ])
    expect(applied).toEqual([{ index: 8, op: 'move', ids: ['a'] }])
    expect(rejected.map((item) => [item.index, item.op, item.reason])).toEqual([
      [0, 'explode', 'invalid'],
      [1, undefined, 'invalid'],
      [2, 'move', 'invalid'],
      [3, 'update', 'invalid'],
      [4, 'add', 'invalid'],
      [5, 'add', 'invalid'],
      [6, 'move', 'invalid'],
      [7, 'move', 'invalid'],
    ])
    expect(get(board, 'a').x).toBe(7)
  })

  it('stops at the object and operation limits', () => {
    const full = boardOf(...Array.from({ length: 5000 }, (_, i) => box(`s${i}`, i, 0)))
    const result = run(full, [
      { op: 'add', shape: 'note', x: 0, y: 0 },
      { op: 'connect', from: 's0', to: 's1' },
    ])
    expect(result.board).toBe(full)
    expect(result.rejected.map((item) => item.reason)).toEqual(['limit', 'limit'])
    const many = Array.from({ length: 201 }, () => ({ op: 'move', id: 'a', dx: 1 }))
    const capped = run(base, many)
    expect(get(capped.board, 'a').x).toBe(200)
    expect(capped.rejected).toEqual([{ index: 200, op: 'move', reason: 'limit' }])
  })

  it('resolves the ids a caller handed out', () => {
    const alias = new Map([['o1', 'a']])
    expect(get(run(base, [{ op: 'move', id: 'o1', dx: 5 }], alias).board, 'a').x).toBe(5)
  })

  it('counts what a list will do before it is applied', () => {
    const { ops, rejected } = parseOps([{ op: 'delete', id: 'a' }, { op: 'nope' }])
    expect(ops.map((item) => item.op.op)).toEqual(['delete'])
    expect(rejected).toHaveLength(1)
  })
})

describe('Board description', () => {
  it('lists every object with its place, kind, words and links, but no picture data', () => {
    const board = boardOf(
      box('a', 0.4, 0),
      box('c', 600, 0, { locked: true }),
      link('l', 'a', 'c', { label: 'go' }),
      {
        id: 'img',
        type: 'image',
        x: 0,
        y: 0,
        width: 5,
        height: 5,
        color: '#ffffff',
        src: 'data:image/png;base64,AAAA',
      },
      {
        id: 'r',
        type: 'rectangle',
        x: 0,
        y: 0,
        width: 5,
        height: 5,
        color: '#ffffff',
        text: '',
        shape: 'decision',
      },
    )
    const objects = describeBoard(board)
    expect(objects[0]).toEqual({
      id: 'a',
      type: 'note',
      x: 0,
      y: 0,
      width: 100,
      height: 80,
      color: '#fef08a',
      text: 'a',
    })
    expect(objects[1].locked).toBe(true)
    expect(objects[2]).toMatchObject({ type: 'arrow', from: 'a', to: 'c', text: 'go' })
    expect(JSON.stringify(objects)).not.toContain('base64')
    expect(objects[4].type).toBe('decision')
    expect(describeBoard(board, { ids: new Set(['c']) }).map((item) => item.id)).toEqual(['c'])
    expect(describeBoard(board, { maxObjects: 2 })).toHaveLength(2)
  })

  it('bounds the text it carries', () => {
    const board = boardOf(
      box('a', 0, 0, { text: 'x'.repeat(5000) } as Partial<Shape>),
      box('b', 0, 0),
    )
    const [first, second] = describeBoard(board, { maxText: 1000 })
    expect(first.text).toHaveLength(1000)
    expect(second.text).toBeUndefined()
  })
})

describe('Look and arrangement operations', () => {
  const rect = (id: string, x: number, y: number, extra: object = {}) =>
    box(id, x, y, { type: 'rectangle', ...extra } as Partial<Shape>)

  it('styles each object with the parts it shows', () => {
    const board = boardOf(rect('a', 0, 0), box('n', 300, 0), link('l', 'a', 'n'))
    const { board: next, applied } = run(board, [
      {
        op: 'style',
        id: ['a', 'n', 'l'],
        bold: true,
        fontSize: 20,
        stroke: '#ef4444',
        strokeWidth: 4,
        dash: 'dash',
        ends: 'both',
        head: 'triangle',
      },
    ])
    expect(applied[0]!.ids).toEqual(['a', 'n', 'l'])
    expect(get(next, 'a')).toMatchObject({
      bold: true,
      fontSize: 20,
      roomy: true,
      stroke: '#ef4444',
      strokeWidth: 4,
      dash: 'dash',
    })
    expect(get(next, 'a')).not.toHaveProperty('ends')
    // a note has no outline
    expect(get(next, 'n')).toMatchObject({ bold: true, fontSize: 20 })
    expect(get(next, 'n')).not.toHaveProperty('stroke')
    expect(get(next, 'l')).not.toHaveProperty('bold')
    expect(get(next, 'l')).toMatchObject({
      strokeWidth: 4,
      dash: 'dash',
      ends: 'both',
      head: 'triangle',
    })
    expect(get(next, 'l')).not.toHaveProperty('stroke')
    expect(valid(next)).toBe(true)
  })

  it('sets a font by its family name, and takes no name that would end its quotes', () => {
    const board = boardOf(rect('a', 0, 0), link('l', 'a', 'a', { label: 'calls' }))
    const set = run(board, [{ op: 'style', id: ['a', 'l'], font: 'Microsoft YaHei' }])
    expect(set.rejected).toEqual([])
    expect(get(set.board, 'a').font).toBe('Microsoft YaHei')
    expect(get(set.board, 'l').font).toBe('Microsoft YaHei')
    expect(describeBoard(set.board)[0]).toMatchObject({ font: 'Microsoft YaHei' })
    expect(valid(set.board)).toBe(true)
    const back = run(set.board, [{ op: 'style', id: 'a', font: '' }]).board
    expect(get(back, 'a')).not.toHaveProperty('font')
    for (const font of ['a"; fill: red', "x'", 'a;b', '<b>', 'x'.repeat(81)])
      expect(run(board, [{ op: 'style', id: 'a', font }]).applied).toEqual([])
  })

  it('drops a look set back to the default and keeps an imported text block', () => {
    const board = boardOf(
      rect('a', 0, 0, { bold: true, dash: 'dot', noFill: true, fontSize: 9 }),
      link('l', 'a', 'a', { ends: 'both', head: 'oval' }),
    )
    const sheer = run(board, [{ op: 'style', id: 'a', fillOpacity: 0.5 }]).board
    expect(get(sheer, 'a')).toMatchObject({ fillOpacity: 0.5 })
    expect(valid(sheer)).toBe(true)
    const next = run(sheer, [
      {
        op: 'style',
        id: 'a',
        bold: false,
        dash: 'solid',
        noFill: false,
        fontSize: 11,
        fillOpacity: 1,
      },
      { op: 'style', id: 'l', ends: 'end', head: 'open' },
    ]).board
    expect(get(next, 'a')).toEqual({ ...rect('a', 0, 0), fontSize: 11 })
    expect(get(next, 'l')).not.toHaveProperty('ends')
    expect(get(next, 'l')).not.toHaveProperty('head')
  })

  it('rejects a look nothing named shows, a locked object and an empty style', () => {
    const board = boardOf(box('n', 0, 0), rect('k', 300, 0, { locked: true }))
    const result = run(board, [
      { op: 'style', id: 'n', ends: 'both' },
      { op: 'style', id: 'k', bold: true },
      { op: 'style', id: 'n' },
      { op: 'style', id: 'n', strokeWidth: 99 },
      { op: 'style', id: 'n', fillOpacity: 1.5 },
    ])
    expect(result.board).toBe(board)
    expect(result.rejected.map((item) => item.reason).sort()).toEqual([
      'invalid',
      'invalid',
      'invalid',
      'locked',
      'unsupported',
    ])
  })

  it('aligns, distributes, groups and ungroups', () => {
    const board = boardOf(rect('a', 0, 0), rect('b', 300, 40), rect('c', 900, 90))
    const next = run(board, [
      { op: 'align', id: ['a', 'b', 'c'], edge: 'top' },
      { op: 'distribute', id: ['a', 'b', 'c'], axis: 'horizontal' },
      { op: 'group', id: ['a', 'b'] },
    ]).board
    expect(next.shapes.map((shape) => shape.y)).toEqual([0, 0, 0])
    expect(next.shapes.map((shape) => shape.x)).toEqual([0, 450, 900])
    expect(get(next, 'a').group).toBe('new1')
    expect(get(next, 'b').group).toBe('new1')
    expect(get(next, 'c').group).toBeUndefined()
    const apart = run(next, [{ op: 'ungroup', id: 'a' }]).board
    expect(apart.shapes.every((shape) => !shape.group)).toBe(true)
    const loose = run(board, [{ op: 'ungroup', id: ['a', 'b'] }])
    expect(loose.board).toBe(board)
    expect(loose.applied).toEqual([])
    expect(loose.rejected.map((item) => item.reason)).toEqual(['unsupported'])
    const few = run(board, [
      { op: 'align', id: 'a', edge: 'left' },
      { op: 'distribute', id: ['a', 'b'], axis: 'vertical' },
      { op: 'group', id: 'a' },
    ])
    expect(few.board).toBe(board)
    expect(few.rejected.map((item) => item.reason)).toEqual([
      'unsupported',
      'unsupported',
      'unsupported',
    ])
  })

  it('keeps a group whole when one of its members is named', () => {
    const board = boardOf(
      rect('a', 0, 0, { group: 'g' }),
      rect('b', 0, 200, { group: 'g' }),
      rect('c', 500, 500),
      rect('d', 900, 40),
    )
    const { board: lined, applied } = run(board, [{ op: 'align', id: ['a', 'c'], edge: 'left' }])
    // the group is one block from 0 to 280 tall, so nothing in it moves apart
    expect(get(lined, 'b').y - get(lined, 'a').y).toBe(200)
    expect(get(lined, 'b').x).toBe(get(lined, 'a').x)
    expect(applied[0]!.ids).toEqual(['a', 'c', 'b'])
    const spread = run(board, [{ op: 'distribute', id: ['a', 'c', 'd'], axis: 'horizontal' }]).board
    expect(get(spread, 'b').x).toBe(get(spread, 'a').x)
    const joined = run(board, [{ op: 'group', id: ['a', 'c'] }]).board
    expect(new Set(['a', 'b', 'c'].map((id) => get(joined, id).group)).size).toBe(1)
    expect(get(joined, 'd').group).toBeUndefined()
  })

  it('turns objects to an angle, or together by one', () => {
    const board = boardOf(
      rect('a', 0, 0),
      rect('b', 400, 0, { group: 'g' }),
      rect('c', 400, 300, { group: 'g' }),
      rect('lock', 0, 600, { locked: true }),
      { ...rect('f', 0, 900), type: 'frame' } as Shape,
      link('ab', 'a', 'b'),
    )
    const {
      board: next,
      applied,
      rejected,
    } = run(board, [
      { op: 'rotate', id: ['a', 'lock'], angle: -90 },
      { op: 'rotate', id: 'b', by: 90 },
      { op: 'rotate', id: ['f', 'ab'], by: 90 },
      { op: 'rotate', id: 'a' },
      { op: 'rotate', id: 'a', angle: 10, by: 10 },
    ])
    expect(get(next, 'a')).toMatchObject({ x: 0, y: 0, rotation: 270 })
    // the group turns about the middle of both members
    expect(applied[1]!.ids).toEqual(['b', 'c'])
    expect(get(next, 'b')).toMatchObject({ rotation: 90, y: 150 })
    expect(get(next, 'c')).toMatchObject({ rotation: 90, y: 150 })
    expect(get(next, 'b').x - get(next, 'c').x).toBe(300)
    expect(get(next, 'ab')).not.toBe(get(board, 'ab'))
    expect(rejected.map((item) => [item.index, item.reason])).toEqual([
      [0, 'locked'],
      [2, 'unsupported'],
      [3, 'invalid'],
      [4, 'invalid'],
    ])
    expect(describeBoard(next).find((item) => item.id === 'a')).toMatchObject({ rotation: 270 })
    expect(get(run(next, [{ op: 'rotate', id: 'a', angle: 0 }]).board, 'a')).not.toHaveProperty(
      'rotation',
    )
  })

  it('applies a layout that finds the diagram tidy already', () => {
    const board = boardOf(rect('a', 0, 0), rect('b', 40, 10), link('ab', 'a', 'b'))
    const once = run(board, [{ op: 'layout', direction: 'right' }]).board
    const again = run(once, [{ op: 'layout', direction: 'right' }])
    expect(again.board).toBe(once)
    expect(again.rejected).toEqual([])
    expect(again.applied.map((item) => item.op)).toEqual(['layout'])
  })

  it('re-lays out a connected diagram and reports what moved', () => {
    const board = boardOf(
      rect('a', 0, 0),
      rect('b', 40, 10),
      rect('c', 20, 30),
      link('ab', 'a', 'b'),
      link('bc', 'b', 'c'),
      rect('alone', 2000, 2000),
    )
    const { board: next, applied } = run(board, [{ op: 'layout', direction: 'right' }])
    const [a, b, c] = ['a', 'b', 'c'].map((id) => get(next, id))
    expect(a!.x + a!.width).toBeLessThan(b!.x)
    expect(b!.x + b!.width).toBeLessThan(c!.x)
    expect(get(next, 'alone')).toBe(get(board, 'alone'))
    expect(applied[0]!.ids).not.toContain('alone')
    const none = run(boardOf(rect('a', 0, 0), rect('b', 300, 0)), [{ op: 'layout' }])
    expect(none.rejected.map((item) => item.reason)).toEqual(['unsupported'])
  })
})

describe('Operation catalog', () => {
  it('documents every operation the schema accepts', () => {
    const text = opCatalogText(undefined, true)
    // the ones that draw a whole diagram are for a reader with no other way to ask for one
    expect(opCatalogText()).not.toContain('{"op":"diagram"')
    for (const entry of OP_CATALOG) {
      expect(text).toContain(`{"op":"${entry.name}"`)
      const sample = {
        op: entry.name,
        id: 'a',
        from: 'a',
        to: 'b',
        shape: 'note',
        x: 0,
        y: 0,
        width: 5,
        height: 5,
        text: 't',
        bold: true,
        edge: 'left',
        axis: 'horizontal',
        under: 'a',
        structure: 'org',
        theme: 'fresh',
        markers: ['flag-red'],
        labels: ['l'],
        title: 't',
        nodes: [{ id: 'n', text: 't' }],
        participants: [{ id: 'p', label: 'P' }],
        lanes: ['l'],
        after: 'a',
        src: 'data:image/png;base64,AAAA',
        rows: [
          ['a', 'b'],
          ['c', 'd'],
        ],
        ...(entry.name === 'rotate' ? { angle: 90 } : {}),
      }
      expect(
        parseOps([
          entry.name === 'order'
            ? { ...sample, to: 'front' }
            : entry.name === 'link'
              ? { ...sample, to: 'example.com' }
              : sample,
        ]).ops,
      ).toHaveLength(1)
    }
  })
})
