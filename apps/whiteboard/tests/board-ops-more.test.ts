import { deflateSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { applyBoardOps, applyOps, describeBoard } from '../src/ops'
import { pictureSize } from '../src/shared/picture-size'
import { boardSchema, linkedPage, type Page, type Shape } from '../src/shared/board'
import { onePage, pageWith } from './one-page'

let made = 0
const id = () => `more${++made}`
const run = (page: Page, ops: unknown[]) => applyOps(page, ops, { id })
const valid = (page: Page) => boardSchema.safeParse(onePage(page.shapes)).success
const named = (page: Page, text: string) =>
  page.shapes.filter((shape) => 'text' in shape && shape.text === text)

// a PNG of one colour, as small as its size allows
function png(width: number, height: number): string {
  const chunk = (type: string, data: Buffer) => {
    const head = Buffer.alloc(8)
    head.writeUInt32BE(data.length)
    head.write(type, 4, 'latin1')
    return Buffer.concat([head, data, Buffer.alloc(4)])
  }
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(width, 0)
  ihdr.writeUInt32BE(height, 4)
  ihdr.set([8, 2, 0, 0, 0], 8)
  const bytes = Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(Buffer.alloc((width * 3 + 1) * height))),
    chunk('IEND', Buffer.alloc(0)),
  ])
  return `data:image/png;base64,${bytes.toString('base64')}`
}

const FLOW = [
  { op: 'add', shape: 'rectangle', x: 0, y: 0, text: 'Collect', id: 'a' },
  { op: 'add', shape: 'rectangle', x: 400, y: 0, text: 'Review', id: 'b' },
  { op: 'connect', from: 'a', to: 'b', label: 'then' },
]

describe('operations that copy, link and reshape', () => {
  it('copies objects with the line between them, and leaves a line to one not copied', () => {
    const { board, applied, rejected } = run(pageWith([]), [
      ...FLOW,
      { op: 'copy', id: ['a', 'b'], dy: 300 },
      { op: 'copy', id: 'a' },
    ])
    expect(rejected).toEqual([])
    expect(valid(board)).toBe(true)
    expect(applied[3].ids).toHaveLength(3)
    expect(applied[4].ids).toHaveLength(1)
    expect(named(board, 'Collect').map((shape) => [shape.x, shape.y])).toEqual([
      [0, 0],
      [0, 300],
      [24, 24],
    ])
    const lines = board.shapes.filter((shape) => shape.type === 'arrow')
    expect(lines).toHaveLength(2)
    expect(lines[1]).toMatchObject({
      from: named(board, 'Collect')[1].id,
      to: named(board, 'Review')[1].id,
      label: 'then',
    })
  })

  it('links an object to an address or a page, and takes the link off', () => {
    const base = onePage([])
    const two = { ...base, pages: [...base.pages, { id: 'second', shapes: [] }] }
    const out = applyBoardOps(
      two,
      undefined,
      [
        ...FLOW,
        { op: 'link', id: 'a', to: 'example.com/docs' },
        { op: 'link', id: 'b', page: 2 },
        { op: 'link', id: 'b', page: 9 },
        { op: 'link', id: 'a', to: 'javascript:alert(1)' },
      ],
      { id },
    )
    expect(out.rejected.map((item) => [item.index, item.reason])).toEqual([
      [5, 'missing'],
      [6, 'invalid'],
    ])
    const [a, b] = out.board.pages[0].shapes
    expect(a.link).toBe('https://example.com/docs')
    expect(linkedPage(b.link)).toBe('second')
    const read = describeBoard(out.board.pages[0], { pages: out.board.pages.map((p) => p.id) })
    expect(read[0]).toMatchObject({ link: 'https://example.com/docs' })
    expect(read[1]).toMatchObject({ page: 2 })
    // read without the pages, the link is still told
    expect(describeBoard(out.board.pages[0])[1]).toMatchObject({ link: '#page=second' })
    const off = applyOps(out.board.pages[0], [{ op: 'link', id: [a.id, b.id] }], { id })
    expect(off.board.shapes.some((shape) => shape.link)).toBe(false)
    // a page is not known to a list run on one page alone
    expect(run(out.board.pages[0], [{ op: 'link', id: a.id, page: 1 }]).rejected[0].reason).toBe(
      'unsupported',
    )
  })

  it('makes a shape another kind in place, with its words, colour and lines', () => {
    const { board, rejected } = run(pageWith([]), [
      ...FLOW,
      { op: 'update', id: 'a', color: '#bbf7d0' },
      { op: 'style', id: 'a', bold: true },
      { op: 'reshape', id: 'a', shape: 'diamond' },
      { op: 'reshape', id: 'b', shape: 'database' },
    ])
    expect(rejected).toEqual([])
    expect(valid(board)).toBe(true)
    const [a, b, line] = board.shapes as [Shape, Shape, Shape]
    expect(a).toMatchObject({ type: 'diamond', text: 'Collect', color: '#bbf7d0', bold: true })
    expect(a).not.toHaveProperty('shape')
    expect(b).toMatchObject({ type: 'rectangle', shape: 'database', text: 'Review' })
    expect(line).toMatchObject({ from: a.id, to: b.id })
    expect(run(board, [{ op: 'reshape', id: line.id, shape: 'note' }]).rejected[0].reason).toBe(
      'unsupported',
    )
  })
})

describe('operations that add a picture, swimlanes and a diagram from a table', () => {
  it('reads the size of a picture from its bytes', () => {
    const bytes = Buffer.from(png(640, 480).split(',')[1], 'base64')
    expect(pictureSize(bytes)).toEqual({ kind: 'png', width: 640, height: 480 })
    expect(pictureSize(Buffer.from('GIF89a\x10\x00\x08\x00', 'latin1'))).toEqual({
      kind: 'gif',
      width: 16,
      height: 8,
    })
    const jpeg = Buffer.from([
      0xff, 0xd8, 0xff, 0xe0, 0x00, 0x04, 0x00, 0x00, 0xff, 0xc0, 0x00, 0x11, 0x08, 0x00, 0x20,
      0x00, 0x40, 0x03,
    ])
    expect(pictureSize(jpeg)).toEqual({ kind: 'jpeg', width: 64, height: 32 })
    expect(pictureSize(Buffer.from('not a picture at all, only words'))).toBeUndefined()
    // fill bytes before a marker, and a head that ends before the size it promises
    const filled = Buffer.concat([jpeg.subarray(0, 8), Buffer.from([0xff, 0xff]), jpeg.subarray(8)])
    expect(pictureSize(filled)).toEqual({ kind: 'jpeg', width: 64, height: 32 })
    const webp = Buffer.alloc(30)
    webp.write('RIFF', 0, 'latin1')
    webp.write('WEBPVP8X', 8, 'latin1')
    expect(pictureSize(webp)).toBeUndefined()
    expect(pictureSize(Buffer.concat([webp, Buffer.from([0])]))).toEqual({
      kind: 'webp',
      width: 1,
      height: 1,
    })
  })

  it('places a picture at its own size, no longer than 400 px, or at the size given', () => {
    const { board, rejected } = run(pageWith([]), [
      { op: 'picture', src: png(800, 200), x: 10, y: 20, id: 'logo' },
      { op: 'picture', src: png(30, 20), x: 0, y: 400, width: 90, height: 60 },
      { op: 'move', id: 'logo', dx: 5, dy: 0 },
      { op: 'picture', src: 'data:image/png;base64,AAAA', x: 0, y: 0 },
      { op: 'picture', src: png(30, 20).replace('png', 'jpeg'), x: 0, y: 0 },
      { op: 'picture', src: 'data:image/png;base64,AAAAA', x: 0, y: 0 },
    ])
    expect(rejected.map((item) => [item.index, item.reason])).toEqual([
      [3, 'invalid'],
      [4, 'invalid'],
      [5, 'invalid'],
    ])
    expect(valid(board)).toBe(true)
    expect(board.shapes).toMatchObject([
      { type: 'image', x: 15, y: 20, width: 400, height: 100 },
      { type: 'image', width: 90, height: 60 },
    ])
    expect(describeBoard(board).map((object) => object.type)).toEqual(['image', 'image'])
    // data written without its padding is the same picture
    const bare = png(31, 20).replace(/=+$/, '')
    expect(bare.length % 4).not.toBe(png(31, 20).length % 4)
    const unpadded = run(pageWith([]), [{ op: 'picture', src: bare, x: 0, y: 0 }])
    expect(unpadded.rejected).toEqual([])
    expect(unpadded.board.shapes).toMatchObject([{ width: 31, height: 20 }])
  })

  it('draws swimlanes, adds a lane, and an object reads the lane it stands in', () => {
    const { board, applied, rejected } = run(pageWith([]), [
      { op: 'pool', title: 'Order', lanes: ['Customer', 'Shop'], x: 0, y: 0, names: ['c', 's'] },
      { op: 'lane', after: 's', text: 'Courier', id: 'k' },
      { op: 'add', shape: 'rectangle', x: 200, y: 60, width: 120, height: 60, text: 'Pay' },
      { op: 'add', shape: 'rectangle', x: 200, y: 370, width: 120, height: 60, text: 'Deliver' },
      { op: 'update', id: 'k', color: '#bfdbfe' },
    ])
    expect(rejected).toEqual([])
    expect(valid(board)).toBe(true)
    expect(applied[0].ids).toHaveLength(2)
    const read = describeBoard(board)
    expect(read.filter((object) => object.type === 'lane').map((lane) => lane.text)).toEqual([
      'Customer',
      'Shop',
      'Courier',
    ])
    expect(read.find((object) => object.text === 'Pay')).toMatchObject({ lane: 'Customer' })
    expect(read.find((object) => object.text === 'Deliver')).toMatchObject({ lane: 'Courier' })
    expect(read.find((object) => object.text === 'Courier')).toMatchObject({ color: '#bfdbfe' })
    const locked = run(board, [
      { op: 'lock', id: read.find((object) => object.type === 'pool')!.id },
      { op: 'lane', after: read.find((object) => object.text === 'Shop')!.id, text: 'More' },
    ])
    expect(locked.rejected).toEqual([{ index: 1, op: 'lane', reason: 'locked' }])
    expect(locked.board.shapes.filter((shape) => shape.type === 'lane')).toHaveLength(3)
  })

  it('draws a pool without a title up to the last object a page holds', () => {
    const filler = Array.from({ length: 4998 }, (_, n) => ({
      id: `f${n}`,
      type: 'note' as const,
      x: n * 10,
      y: 2000,
      width: 8,
      height: 8,
      color: '#fef08a',
      text: '',
    }))
    const fits = run(pageWith(filler), [{ op: 'pool', lanes: ['A', 'B'] }])
    expect(fits.rejected).toEqual([])
    expect(run(pageWith(filler), [{ op: 'pool', lanes: ['A', 'B'], title: 'T' }]).rejected).toEqual(
      [{ index: 0, op: 'pool', reason: 'limit' }],
    )
  })

  it('draws the diagram a table describes', () => {
    const { board, rejected } = run(pageWith([]), [
      {
        op: 'table',
        rows: [
          ['ID', 'Text', 'Next', 'Shape'],
          ['1', 'Start', '2', 'terminator'],
          ['2', 'Check', '3', 'decision'],
          ['3', 'Done', '', 'terminator'],
        ],
      },
      { op: 'table', rows: [['only'], ['one']] },
    ])
    expect(rejected.map((item) => item.index)).toEqual([1])
    expect(valid(board)).toBe(true)
    const read = describeBoard(board)
    expect(read.filter((object) => object.type !== 'arrow').map((object) => object.text)).toEqual(
      expect.arrayContaining(['Start', 'Check', 'Done']),
    )
    expect(read.filter((object) => object.type === 'arrow')).toHaveLength(2)
  })
})

describe('what a board reads as', () => {
  it('tells the look of an object, the frame it stands in and the ends of a line', () => {
    const { board } = run(pageWith([]), [
      { op: 'add', shape: 'frame', x: 0, y: 0, width: 600, height: 400, text: 'Phase', id: 'f' },
      ...FLOW.map((op) => ('x' in op ? { ...op, x: op.x + 20, y: 50 } : op)),
      { op: 'add', shape: 'note', x: 900, y: 0, text: 'Out' },
      {
        op: 'style',
        id: 'a',
        stroke: '#ff0000',
        strokeWidth: 3,
        dash: 'dash',
        textColor: '#111111',
      },
    ])
    const line = board.shapes.find((shape) => shape.type === 'arrow')!
    const styled = run(board, [
      { op: 'style', id: line.id, startHead: 'oval', endHead: 'triangle' },
      { op: 'update', id: line.id, route: 'elbow' },
    ]).board
    const read = describeBoard(styled)
    const of = (text: string) => read.find((object) => object.text === text)!
    expect(of('Collect')).toMatchObject({
      frame: of('Phase').id,
      stroke: '#ff0000',
      strokeWidth: 3,
      dash: 'dash',
      textColor: '#111111',
    })
    expect(of('Out')).not.toHaveProperty('frame')
    expect(of('Phase')).not.toHaveProperty('frame')
    // as the board has it: in a frame is wholly inside it, not with its middle there
    const half = run(styled, [{ op: 'move', id: of('Collect').id, x: -100, y: 50 }]).board
    expect(describeBoard(half).find((object) => object.text === 'Collect')).not.toHaveProperty(
      'frame',
    )
    expect(of('then')).toMatchObject({ route: 'elbow', startHead: 'oval', endHead: 'triangle' })
    expect(of('then')).not.toHaveProperty('start')
    const free: Shape = {
      id: 'free',
      type: 'arrow',
      x: 100,
      y: 200,
      width: 50,
      height: 10,
      color: '#000000',
      points: [
        { x: 0, y: 0 },
        { x: 50, y: 10 },
      ],
    }
    expect(describeBoard(pageWith([free]))[0]).toMatchObject({
      start: { x: 100, y: 200 },
      end: { x: 150, y: 210 },
    })
  })
})
