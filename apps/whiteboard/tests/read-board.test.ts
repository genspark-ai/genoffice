import { describe, expect, it } from 'vitest'
import { boardSchema, boardV1Schema, type ArrowShape, type Shape } from '../src/shared/board'
import { pagedBoard, readBoard } from '../src/shared/read-board'
import { onePage } from './one-page'

const frame = (id: string, x: number, page?: boolean, extra: object = {}) => ({
  id,
  type: 'frame',
  x,
  y: 50,
  width: 400,
  height: 300,
  color: '#ffffff',
  text: id,
  ...(page ? { page } : {}),
  ...extra,
})
const box = (id: string, x: number, y: number) => ({
  id,
  type: 'rectangle',
  x,
  y,
  width: 40,
  height: 40,
  color: '#ffffff',
  text: '',
})
const arrow = (id: string, from: string, to: string, x: number, y: number, dx: number) => ({
  id,
  type: 'arrow',
  x,
  y,
  width: Math.abs(dx),
  height: 1,
  color: '#253247',
  points: [
    { x: 0, y: 0 },
    { x: dx, y: 0 },
  ],
  from,
  to,
  route: 'straight',
})
const v1 = (shapes: unknown[], extra: object = {}) => ({
  format: 'genoffice-whiteboard',
  version: 1,
  title: 'Pages',
  ...extra,
  shapes,
})
const framed = () =>
  v1(
    [
      // stacked the other way round: a page sent to the front is still the page it was
      frame('two', 500, true, { width: 600, height: 450 }),
      frame('drawn', 50),
      frame('one', 0, true),
      box('in-one', 100, 100),
      box('also-in-one', 300, 100),
      box('in-two', 600, 100),
      box('between', 440, 100),
      box('far', 5000, 2000),
      arrow('within', 'in-one', 'also-in-one', 140, 120, 160),
      arrow('across', 'in-one', 'in-two', 140, 130, 460),
    ],
    { lineJumps: { style: 'gap' } },
  )
const ids = (board: { pages: { shapes: { id: string }[] }[] }) =>
  board.pages.map((page) => page.shapes.map((shape) => shape.id))

describe('readBoard', () => {
  it('reads a board with pages as it is', () => {
    const board = boardSchema.parse({
      ...onePage([box('a', 10, 20)], 'Now'),
      pages: [
        { id: 'first', name: 'First', lineJumps: { style: 'arc' }, shapes: [box('a', 10, 20)] },
        { id: 'second', size: { width: 800, height: 600 }, shapes: [box('b', 10, 20)] },
      ],
    })
    expect(readBoard(JSON.parse(JSON.stringify(board)))).toEqual(board)
  })

  it('throws on a version it does not know, and on a board that is not sound', () => {
    expect(() => readBoard({ ...onePage(), version: 3 })).toThrow()
    expect(() => readBoard({ ...v1([]), version: 0 })).toThrow()
    expect(() => readBoard({ format: 'genoffice-whiteboard', title: 'None', shapes: [] })).toThrow()
    expect(() => readBoard(null)).toThrow()
    // one version's fields under the other's number
    expect(() => readBoard({ ...onePage(), version: 1 })).toThrow()
    expect(() => readBoard({ ...v1([]), version: 2 })).toThrow()
    expect(() => readBoard(v1([box('a', 0, 0), box('a', 100, 0)]))).toThrow()
  })
})

describe('a board saved before boards had pages', () => {
  it('becomes one page that keeps its objects and line jumps', () => {
    const old = v1([frame('drawn', 50), box('a', 100, 100), box('b', -300, 900)], {
      lineJumps: { style: 'square', on: 'horizontal' },
    })
    const board = readBoard(old)
    expect(board).toEqual({
      format: 'genoffice-whiteboard',
      version: 2,
      title: 'Pages',
      branches: true,
      pages: [
        {
          id: 'page-1',
          lineJumps: { style: 'square', on: 'horizontal' },
          shapes: boardV1Schema.parse(old).shapes,
        },
      ],
    })
    expect(readBoard(v1([])).pages).toEqual([{ id: 'page-1', shapes: [] }])
  })

  it('becomes its page frames as pages, left to right whatever their stacking', () => {
    const board = readBoard(framed())
    expect(board.pages).toMatchObject([
      { id: 'page-1', name: 'one', size: { width: 400, height: 300 } },
      { id: 'page-2', name: 'two', size: { width: 600, height: 450 } },
    ])
    expect(board.pages.map((page) => page.lineJumps)).toEqual([{ style: 'gap' }, { style: 'gap' }])
    expect(board.title).toBe('Pages')
  })

  it('names a page after the words of its frame, and leaves one without words unnamed', () => {
    const board = readBoard(
      v1([
        frame('a', 0, true, { text: '  Overview ' }),
        frame('b', 500, true, { text: ' ' }),
        frame('c', 1000, true, { text: 'n'.repeat(150) }),
      ]),
    )
    expect(board.pages[0].name).toBe('Overview')
    expect(board.pages[1]).not.toHaveProperty('name')
    expect(board.pages[2].name).toBe('n'.repeat(100))
  })

  it('puts every other object on the page it lay on, or the nearest one', () => {
    expect(ids(readBoard(framed()))).toEqual([
      ['drawn', 'in-one', 'also-in-one', 'within', 'across'],
      ['in-two', 'between', 'far'],
    ])
  })

  it('drops the page frames and keeps a frame the user drew as an object', () => {
    const shapes = readBoard(framed()).pages.flatMap((page) => page.shapes)
    expect(shapes.filter((shape) => shape.type === 'frame')).toMatchObject([
      { id: 'drawn', text: 'drawn', x: 50, y: 0, width: 400, height: 300 },
    ])
    expect(shapes.some((shape) => 'page' in shape && shape.page)).toBe(false)
  })

  it('measures the objects of a page from the corner of its frame', () => {
    const [one, two] = readBoard(framed()).pages
    const at = (page: typeof one, id: string) => {
      const { x, y } = page.shapes.find((shape) => shape.id === id)!
      return { x, y }
    }
    expect(at(one, 'in-one')).toEqual({ x: 100, y: 50 })
    expect(at(one, 'also-in-one')).toEqual({ x: 300, y: 50 })
    expect(at(two, 'in-two')).toEqual({ x: 100, y: 50 })
    expect(at(two, 'between')).toEqual({ x: -60, y: 50 })
    expect(at(two, 'far')).toEqual({ x: 4500, y: 1950 })
  })

  it('leaves loose the end of a connector attached to an object on another page', () => {
    const [one] = readBoard(framed()).pages
    const line = (id: string) => one.shapes.find((shape) => shape.id === id) as ArrowShape
    expect(line('within')).toMatchObject({ from: 'in-one', to: 'also-in-one' })
    const across = line('across')
    expect(across.from).toBe('in-one')
    expect(across.to).toBeUndefined()
    // the loose end stays where it was drawn
    const last = across.points.at(-1)!
    expect({ x: across.x + last.x, y: across.y + last.y }).toEqual({ x: 600, y: 80 })
  })

  it('opens with the most pages a board holds when it has more page frames than that', () => {
    const board = readBoard(
      v1(Array.from({ length: 203 }, (_, i) => frame(`f${i}`, i * 1000, true))),
    )
    expect(board.pages).toHaveLength(200)
    expect(board.pages[199].shapes.map((shape) => shape.id)).toEqual(['f200', 'f201', 'f202'])
  })

  it('stays one page when an object would leave the board measured from its page frame', () => {
    const old = v1([frame('f', 9_000_000, true), box('far', -9_000_000, 0)])
    const board = readBoard(old)
    expect(board.pages).toHaveLength(1)
    expect(board.pages[0].shapes.map((shape) => shape.id)).toEqual(['f', 'far'])
  })

  it('gives the same pages each time it is read', () => {
    expect(readBoard(framed())).toEqual(readBoard(framed()))
    expect({ ...pagedBoard(boardV1Schema.parse(framed())), branches: true }).toEqual(
      readBoard(framed()),
    )
    const plain = v1([box('a', 0, 0)])
    expect(readBoard(plain)).toEqual(readBoard(plain))
    // what it becomes is a board with pages, which reads back as itself
    expect(readBoard(readBoard(framed()))).toEqual(readBoard(framed()))
  })
})

describe('a board saved before the branches of a mind map were marked', () => {
  const line = (id: string, from: string, to: string, extra: object = {}) => ({
    id,
    type: 'arrow',
    x: 0,
    y: 0,
    width: 1,
    height: 1,
    color: '#000000',
    points: [
      { x: 0, y: 0 },
      { x: 1, y: 1 },
    ],
    from,
    to,
    ends: 'none',
    ...extra,
  })
  const unmarked = (shapes: unknown[]) => {
    const { branches: _, ...old } = onePage(shapes as Shape[])
    return old
  }
  const marks = (shapes: Shape[]) =>
    shapes.flatMap((shape) => (shape.type === 'arrow' && shape.branch ? [shape.id] : []))

  it('has the lines of a tree that looked like a mind map marked, and no others', () => {
    const map = [
      box('root', 0, 0),
      box('right', 400, 0),
      box('left', -400, 0),
      box('deep', 800, 0),
      line('l1', 'root', 'right'),
      line('l2', 'root', 'left'),
      line('l3', 'right', 'deep'),
      // a relationship between two of its topics
      line('tie', 'deep', 'left', { ends: undefined }),
      // a tree to one side only, and a chain of arrows
      box('p', 0, 2000),
      box('q', 400, 1900),
      box('r', 400, 2100),
      line('o1', 'p', 'q'),
      line('o2', 'p', 'r'),
      box('s', 0, 4000),
      box('t', 400, 4000),
      line('a1', 's', 't', { ends: undefined }),
    ]
    const board = readBoard(unmarked(map))
    expect(board.branches).toBe(true)
    expect(marks(board.pages[0].shapes)).toEqual(['l1', 'l2', 'l3'])
    // read again, as the app saves it, nothing more is looked for
    const again = readBoard(JSON.parse(JSON.stringify(board)))
    expect(again).toEqual(board)
  })

  it('leaves a board that says its branches are marked as it is', () => {
    const tree = [
      box('root', 0, 0),
      box('right', 400, 0),
      box('left', -400, 0),
      line('l1', 'root', 'right'),
      line('l2', 'root', 'left'),
    ]
    expect(marks(readBoard(onePage(tree as Shape[])).pages[0].shapes)).toEqual([])
  })
})
