import { describe, expect, it } from 'vitest'
import { readVsdx, writeVsdx } from '@genoffice/vsdx-reader'
import { boardToVisio } from '../src/main/board-to-visio'
import { svgPath } from '../src/main/svg-path'
import { visioToBoard } from '../src/main/visio-to-board'
import { boardSchema, type Board, type Page, type Shape } from '../src/shared/board'
import { onePage } from './one-page'

const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='

function board(shapes: unknown[]): Board {
  return boardSchema.parse(onePage(shapes as Shape[], 'Flow'))
}

async function reopened(source: Board): Promise<Page[]> {
  const bytes = await writeVsdx(boardToVisio(source).pages, { title: source.title })
  const doc = await readVsdx(bytes)
  expect(doc.warnings).toEqual([])
  return visioToBoard(doc, { title: source.title }).board.pages
}

const roundTrip = async (source: Board): Promise<Shape[]> => (await reopened(source))[0].shapes

const node = (id: string, x: number, y: number, extra: object = {}) => ({
  id,
  type: 'rectangle',
  x,
  y,
  width: 150,
  height: 100,
  color: '#ffffff',
  text: id,
  ...extra,
})

describe('svgPath', () => {
  it('makes every command absolute moves, lines and cubics', () => {
    expect(svgPath('M10 10h20v10H10z')).toEqual([
      ['M', 10, 10],
      ['L', 30, 10],
      ['L', 30, 20],
      ['L', 10, 20],
      ['Z'],
    ])
    const circle = svgPath('M0 5a5 5 0 1 0 10 0 5 5 0 0 0-10 0')
    expect(circle.filter((segment) => segment[0] === 'C')).toHaveLength(4)
    const last = circle[circle.length - 1] as number[]
    expect(last.slice(-2)).toEqual([0, 5])
    const smooth = svgPath('M0 0Q10 10 20 0T40 0')
    expect((smooth[2] as number[]).slice(-2)).toEqual([40, 0])
    // the mirrored control point sits below the line
    expect((smooth[2] as number[])[2]).toBeLessThan(0)
  })
})

describe('boardToVisio', () => {
  it('keeps a line attached to a class that went out as its sections', async () => {
    const shapes = await roundTrip(
      board([
        node('k', 0, 0, { shape: 'umlClass', text: 'Order\n---\n+ id: int', height: 120 }),
        node('b', 400, 0),
        {
          id: 'l',
          type: 'arrow',
          x: 150,
          y: 50,
          width: 250,
          height: 1,
          color: '#334155',
          points: [
            { x: 0, y: 0 },
            { x: 250, y: 0 },
          ],
          from: 'k',
          to: 'b',
        },
      ]),
    )
    const line = shapes.find((shape) => shape.type === 'arrow') as Extract<Shape, { type: 'arrow' }>
    expect(shapes.map((shape) => shape.id)).toContain(line.from)
    expect(shapes.map((shape) => shape.id)).toContain(line.to)
  })

  it('keeps underlined words underlined, in a shape and on a line', async () => {
    const [box, line] = await roundTrip(
      board([
        node('a', 0, 0, { underline: true }),
        {
          id: 'l',
          type: 'arrow',
          x: 0,
          y: 300,
          width: 200,
          height: 1,
          color: '#334155',
          points: [
            { x: 0, y: 0 },
            { x: 200, y: 0 },
          ],
          label: 'sends',
          underline: true,
        },
      ]),
    )
    expect(box).toMatchObject({ text: 'a', underline: true })
    expect(JSON.stringify(line)).toContain('"underline":true')
  })

  it('keeps the family text is set in, and names none where the board uses its own', async () => {
    const [set, plain, line] = await roundTrip(
      board([
        node('a', 0, 0, { font: 'Georgia' }),
        node('b', 300, 0),
        {
          id: 'l',
          type: 'arrow',
          x: 0,
          y: 300,
          width: 200,
          height: 1,
          color: '#334155',
          points: [
            { x: 0, y: 0 },
            { x: 200, y: 0 },
          ],
          label: 'sends',
          font: 'Microsoft YaHei',
        },
      ]),
    )
    expect(set).toMatchObject({ text: 'a', font: 'Georgia' })
    expect(plain).not.toHaveProperty('font')
    expect(JSON.stringify(line)).toContain('"font":"Microsoft YaHei"')
  })

  it("keeps a page's line jumps as the Visio page's, and a line's own over them", async () => {
    const line = (id: string, x: number, y: number, dx: number, dy: number, extra = {}) => ({
      id,
      type: 'arrow',
      x,
      y,
      width: Math.max(1, dx),
      height: Math.max(1, dy),
      color: '#253247',
      points: [
        { x: 0, y: 0 },
        { x: dx, y: dy },
      ],
      ...extra,
    })
    const drawn = board([
      line('down', 200, 0, 0, 300),
      line('never', 0, 100, 400, 0, { jump: 'never' }),
      line('own', 0, 200, 400, 0, { jump: 'sharp' }),
    ])
    const jumping = (lineJumps: Page['lineJumps']): Board => ({
      ...drawn,
      pages: [{ ...drawn.pages[0], lineJumps }],
    })
    const [back] = await reopened(jumping({ style: 'square', on: 'horizontal' }))
    expect(back.lineJumps).toEqual({ style: 'square', on: 'horizontal' })
    const arrows = back.shapes.filter((shape) => shape.type === 'arrow')
    expect(arrows.map((a) => a.jump)).toEqual([undefined, 'never', 'sharp'])
    // hidden line jumps are not drawn on the page either
    const [shown] = await reopened(jumping({ style: 'square', on: 'horizontal', hidden: true }))
    expect(shown.lineJumps).toBeUndefined()
    // and neither are a line's own: the app draws none of them while the board hides jumps
    expect(shown.shapes.filter((shape) => shape.type === 'arrow').map((a) => a.jump)).toEqual([
      undefined,
      undefined,
      undefined,
    ])
  })

  it('keeps the angle an object stands at', async () => {
    const shapes = await roundTrip(
      board([
        node('a', 0, 0, { rotation: 30 }),
        { ...node('b', 400, 0, { rotation: 300 }), type: 'ellipse' },
        {
          id: 'i',
          type: 'image',
          x: 0,
          y: 400,
          width: 64,
          height: 48,
          color: '#ffffff',
          rotation: 45,
          src: `data:image/png;base64,${PNG}`,
        },
        node('c', 400, 400),
      ]),
    )
    expect(shapes.map((shape) => ('rotation' in shape ? shape.rotation : undefined))).toEqual([
      30,
      300,
      45,
      undefined,
    ])
    expect(shapes[0]).toMatchObject({ type: 'rectangle', width: 150, height: 100, text: 'a' })
    expect(shapes[1]).toMatchObject({ type: 'ellipse', width: 150, height: 100 })
    expect(shapes[2]).toMatchObject({ type: 'image', width: 64, height: 48 })
  })

  it('keeps shapes, their size, colors and text, and what connects to what', async () => {
    const shapes = await roundTrip(
      board([
        node('a', -400, -300, { color: '#dbeafe', stroke: '#1d4ed8', strokeWidth: 2 }),
        { ...node('b', 0, -300), type: 'diamond' },
        { ...node('c', 0, 0), type: 'ellipse', textColor: '#b91c1c', fontSize: 20 },
        {
          id: 'ab',
          type: 'arrow',
          x: -250,
          y: -250,
          width: 250,
          height: 1,
          color: '#253247',
          points: [
            { x: 0, y: 0 },
            { x: 250, y: 0 },
          ],
          from: 'a',
          to: 'b',
          route: 'straight',
          label: 'yes',
        },
        {
          id: 'bc',
          type: 'arrow',
          x: 75,
          y: -200,
          width: 1,
          height: 200,
          color: '#253247',
          points: [
            { x: 0, y: 0 },
            { x: 0, y: 200 },
          ],
          from: 'b',
          to: 'c',
          route: 'elbow',
          ends: 'both',
        },
      ]),
    )
    const named = (text: string) => shapes.find((shape) => 'text' in shape && shape.text === text)!
    const [a, b, c] = [named('a'), named('b'), named('c')]
    expect(a).toMatchObject({
      width: 150,
      height: 100,
      color: '#dbeafe',
      stroke: '#1d4ed8',
      strokeWidth: 2,
    })
    expect(b.type).toBe('diamond')
    expect(c).toMatchObject({ type: 'ellipse', textColor: '#b91c1c', fontSize: 20 })
    expect(b.x - a.x).toBe(400)
    expect(c.y - b.y).toBe(300)
    const arrows = shapes.filter((shape) => shape.type === 'arrow')
    expect(arrows).toHaveLength(2)
    expect(arrows[0]).toMatchObject({ from: a.id, to: b.id, route: 'straight', label: 'yes' })
    expect(arrows[1]).toMatchObject({ from: b.id, to: c.id, route: 'elbow', ends: 'both' })
  })

  it('keeps a curved connector curved', async () => {
    const shapes = await roundTrip(
      board([
        node('a', 0, 0),
        node('b', 400, 300),
        {
          id: 'ab',
          type: 'arrow',
          x: 150,
          y: 50,
          width: 250,
          height: 300,
          color: '#253247',
          points: [
            { x: 0, y: 0 },
            { x: 60, y: 10 },
            { x: 125, y: 150 },
            { x: 190, y: 290 },
            { x: 250, y: 300 },
          ],
          from: 'a',
          to: 'b',
          route: 'curved',
        },
      ]),
    )
    const [arrow] = shapes.filter((shape) => shape.type === 'arrow')
    expect(arrow).toMatchObject({ route: 'curved', axis: 'horizontal' })
    expect(arrow.from && arrow.to).toBeTruthy()
  })

  it('draws library shapes, symbols and imported outlines as their own outlines', async () => {
    const source = board([
      node('doc', 0, 0, { shape: 'document' }),
      node('db', 200, 0, { shape: 'database' }),
      node('srv', 400, 0, { shape: 'server', width: 96, height: 112, color: '#dbeafe' }),
      node('own', 600, 0, {
        text: '',
        outline: [
          { d: 'M0 0L1 0L1 1L0 1Z', fill: '#ff0000' },
          { d: 'M0.2 0.2L0.8 0.2L0.8 0.8Z', fill: '#00ff00' },
        ],
      }),
    ])
    const { pages } = boardToVisio(source)
    const [doc, db, srv, own] = pages[0].items as { paths?: unknown[]; children?: unknown[] }[]
    expect(doc.paths).toHaveLength(1)
    expect(db.paths).toHaveLength(2)
    expect(srv.paths).toHaveLength(2)
    // two fills cannot share one Visio shape
    expect(own.children).toHaveLength(2)
    const shapes = await roundTrip(source)
    expect(shapes.filter((shape) => shape.type === 'rectangle' && shape.outline)).not.toHaveLength(
      0,
    )
    expect(shapes.some((shape) => 'text' in shape && shape.text === 'srv')).toBe(true)
  })

  it('keeps pictures, notes, free text, pen strokes and swimlanes', async () => {
    const source = board([
      {
        id: 'p',
        type: 'pool',
        group: 'g',
        x: 0,
        y: 0,
        width: 600,
        height: 40,
        color: '#e2e8f0',
        text: 'Pool',
      },
      {
        id: 'l1',
        type: 'lane',
        group: 'g',
        x: 0,
        y: 40,
        width: 600,
        height: 150,
        color: '#f1f5f9',
        text: 'Sales',
      },
      {
        id: 'n',
        type: 'note',
        x: 60,
        y: 60,
        width: 160,
        height: 100,
        color: '#fef3c7',
        text: 'note',
      },
      {
        id: 't',
        type: 'text',
        x: 300,
        y: 60,
        width: 200,
        height: 40,
        color: '#ffffff',
        text: 'free text',
      },
      {
        id: 'i',
        type: 'image',
        x: 300,
        y: 110,
        width: 64,
        height: 48,
        color: '#ffffff',
        src: `data:image/png;base64,${PNG}`,
      },
      {
        id: 'w',
        type: 'image',
        x: 400,
        y: 110,
        width: 64,
        height: 48,
        color: '#ffffff',
        src: 'data:image/webp;base64,AAAA',
      },
      {
        id: 'pen',
        type: 'pen',
        x: 60,
        y: 170,
        width: 100,
        height: 10,
        color: '#ef4444',
        points: [
          { x: 0, y: 0 },
          { x: 50, y: 10 },
          { x: 100, y: 0 },
        ],
      },
    ])
    expect(boardToVisio(source).skippedPictures).toBe(1)
    const shapes = await roundTrip(source)
    const texts = shapes.flatMap((shape) => ('text' in shape && shape.text ? [shape.text] : []))
    expect(texts).toEqual(expect.arrayContaining(['Pool', 'Sales', 'note', 'free text']))
    expect(shapes.find((shape) => shape.type === 'image')).toMatchObject({ width: 64, height: 48 })
    expect(shapes.find((shape) => shape.type === 'pen')).toMatchObject({ color: '#ef4444' })
    // a note's words start at its top left, so they come back as text of their own over it
    const note = shapes.find((shape) => shape.type === 'rectangle' && shape.color === '#fef3c7')
    expect(note).toMatchObject({ width: 160, height: 100, stroke: 'none' })
  })

  it('keeps bold and italic text, dashes, see-through and graded fills, and arrow heads', async () => {
    const gradient = {
      kind: 'radial',
      cx: 0,
      cy: 0,
      stops: [
        { offset: 0, color: '#ffffff' },
        { offset: 1, color: '#c0c0c0' },
      ],
    }
    const shapes = await roundTrip(
      board([
        node('a', 0, 0, {
          bold: true,
          italic: true,
          dash: 'dash',
          fillOpacity: 0.6,
          stroke: '#000000',
        }),
        node('b', 300, 0, { gradient, stroke: '#000000' }),
        {
          id: 'c',
          type: 'arrow',
          x: 150,
          y: 50,
          width: 150,
          height: 1,
          color: '#253247',
          points: [
            { x: 0, y: 0 },
            { x: 150, y: 0 },
          ],
          from: 'a',
          to: 'b',
          route: 'straight',
          head: 'triangle',
          dash: 'dot',
        },
      ]),
    )
    expect(shapes.find((shape) => 'text' in shape && shape.text === 'a')).toMatchObject({
      bold: true,
      italic: true,
      dash: 'dash',
      fillOpacity: 0.6,
    })
    expect(shapes.find((shape) => 'text' in shape && shape.text === 'b')).toMatchObject({
      gradient,
    })
    expect(shapes.find((shape) => shape.type === 'arrow')).toMatchObject({
      head: 'triangle',
      dash: 'dot',
    })
  })

  it('writes an empty board as an empty page', async () => {
    const { pages } = boardToVisio(board([]))
    expect(pages[0].items).toEqual([])
    expect((await readVsdx(await writeVsdx(pages))).pages[0].shapes).toEqual([])
  })
})

describe('a board with pages', () => {
  const SIZE = { width: 800, height: 600 }
  const pages = (...held: Partial<Page>[]): Board =>
    boardSchema.parse({
      format: 'genoffice-whiteboard',
      version: 2,
      title: 'Flow',
      pages: held.map((page, index) => ({ id: `p${index + 1}`, shapes: [], ...page })),
    })
  const frame = {
    id: 'f',
    type: 'frame',
    x: 100,
    y: 100,
    width: 300,
    height: 200,
    color: '#ffffff',
    text: 'Group',
  } as Shape
  const paged = pages(
    {
      name: 'Overview',
      size: SIZE,
      shapes: [
        node('a', 100, 100),
        node('b', 400, 300),
        {
          id: 'ab',
          type: 'arrow',
          x: 0,
          y: 0,
          width: 1,
          height: 1,
          color: '#334155',
          points: [
            { x: 250, y: 150 },
            { x: 400, y: 350 },
          ],
        },
      ] as Shape[],
    },
    {
      name: 'Detail',
      size: SIZE,
      lineJumps: { style: 'gap' },
      // the second lies off the page
      shapes: [node('c', 100, 200), node('d', 940, 200)] as Shape[],
    },
  )

  it('writes each page as its own Visio page, at the page size and from its corner', () => {
    const { pages: drawn } = boardToVisio(paged)
    expect(drawn.map(({ name, width, height }) => ({ name, width, height }))).toEqual([
      { name: 'Overview', width: 800, height: 600 },
      { name: 'Detail', width: 800, height: 600 },
    ])
    expect(drawn.map((page) => page.items.length)).toEqual([3, 2])
    expect(drawn[0].items[0]).toMatchObject({ box: { x: 100, y: 100 } })
    expect(drawn[1].items[0]).toMatchObject({ box: { x: 100, y: 200 } })
    expect(drawn[1].items[1]).toMatchObject({ box: { x: 940, y: 200 } })
    expect(drawn.map((page) => page.lineJumps)).toEqual([undefined, { style: 'gap' }])
  })

  it('opens again as the same pages with the same objects on each', async () => {
    const again = await reopened(paged)
    expect(again).toMatchObject([
      { name: 'Overview', size: SIZE },
      { name: 'Detail', size: SIZE, lineJumps: { style: 'gap' } },
    ])
    expect(again[0]).not.toHaveProperty('lineJumps')
    const at = (page: Page, text: string) =>
      page.shapes.find((shape) => 'text' in shape && shape.text === text)
    expect(at(again[0], 'a')).toMatchObject({ x: 100, y: 100 })
    expect(at(again[0], 'b')).toMatchObject({ x: 400, y: 300 })
    expect(at(again[1], 'c')).toMatchObject({ x: 100, y: 200 })
    expect(at(again[1], 'd')).toMatchObject({ x: 940, y: 200 })
    expect(
      again.map((page) => page.shapes.filter((shape) => shape.type === 'arrow').length),
    ).toEqual([1, 0])
    expect(again.flatMap((page) => page.shapes).some((shape) => shape.type === 'frame')).toBe(false)
  })

  it('tells pages of one name apart, and leaves a frame the user drew on its page', () => {
    const { pages: drawn } = boardToVisio(
      pages(
        { name: 'Page', size: SIZE, shapes: [frame] },
        { name: 'Page', size: SIZE },
        { name: 'Page (2)', size: SIZE },
      ),
    )
    expect(drawn.map((page) => page.name)).toEqual(['Page', 'Page (2)', 'Page (2) (2)'])
    expect(drawn.map((page) => page.items.length)).toEqual([1, 0, 0])
  })

  it('numbers the pages that have no name', () => {
    const { pages: drawn } = boardToVisio(pages({}, { name: 'Detail' }, { name: ' ' }))
    expect(drawn.map((page) => page.name)).toEqual(['Page-1', 'Detail', 'Page-3'])
  })

  it('sizes a page that has no size around its objects, each page by its own', () => {
    const { pages: drawn } = boardToVisio(
      pages({ shapes: [node('a', 500, -700)] as Shape[] }, { size: SIZE }, {}),
    )
    expect(drawn.map(({ width, height }) => ({ width, height }))).toEqual([
      { width: 320, height: 200 },
      SIZE,
      { width: 320, height: 200 },
    ])
    expect(drawn[0].items[0]).toMatchObject({ box: { x: 32, y: 32 } })
  })

  it('writes a painted frame as its box and its title bar', () => {
    const painted = {
      ...frame,
      container: { fill: '#cadbea', heading: { height: 40, color: '#315575' } },
    }
    const [page] = boardToVisio(board([painted])).pages
    expect(page.items).toMatchObject([
      { fill: '#cadbea', box: { width: 300, height: 200 }, line: { weight: 1 } },
      { fill: '#315575', box: { width: 300, height: 40 }, text: { value: 'Group' } },
    ])
    expect(page.items[0]).not.toHaveProperty('text')
    expect(page.items[0]).not.toHaveProperty('line.dash')
    // no room is kept above for a name that is in the title bar
    expect(page).toMatchObject({ width: 364, height: 264 })
  })

  it('keeps a board without pages as one page around its objects', () => {
    const { pages: drawn } = boardToVisio(board([frame]))
    expect(drawn).toHaveLength(1)
    expect(drawn[0].name).toBe('Flow')
    expect(drawn[0]).toMatchObject({ width: 364, height: 292 })
  })
})
