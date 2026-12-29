import { describe, expect, it } from 'vitest'
import {
  readVsdx,
  type VisioConnector,
  type VisioDocument,
  type VisioPage,
  type VisioShape,
  type VisioShapeKind,
} from '@genoffice/vsdx-reader'
import {
  PNG,
  box,
  buildVsdx,
  connect,
  geometry,
  imageRel,
  shape as xmlShape,
} from '../../../packages/vsdx-reader/tests/fixture'
import { undrawnPictures, visioToBoard } from '../src/main/visio-to-board'
import { boardSchema, lineEnds, type ArrowShape, type Shape } from '../src/shared/board'
import { NO_PEN, brush, emf, rectangle, select } from './emf-fixture'

const style = {
  size: 16,
  bold: false,
  italic: false,
  color: '#000000',
  colorThemed: false,
  align: 'center' as const,
  vertical: 'middle' as const,
}
const line = { color: '#000000', themed: false, weight: 1, dash: 'solid' as const, pattern: 1 }

function shape(id: string, over: Partial<VisioShape> = {}): VisioShape {
  const box = over.box ?? { x: 0, y: 0, width: 120, height: 80 }
  return {
    id,
    name: '',
    masterName: null,
    kind: 'rectangle',
    parentId: null,
    box,
    textBox: box,
    paths: [],
    rotation: 0,
    flipX: false,
    flipY: false,
    text: '',
    textStyle: style,
    fill: { color: '#ffffff', themed: false },
    line,
    rounding: 0,
    container: null,
    visible: true,
    layers: [],
    image: null,
    ...over,
  }
}

function connector(id: string, over: Partial<VisioConnector> = {}): VisioConnector {
  const begin = over.begin ?? { x: 120, y: 40 }
  const end = over.end ?? { x: 300, y: 40 }
  return {
    id,
    name: '',
    masterName: null,
    parentId: null,
    begin,
    end,
    points: [begin, end],
    beginShapeId: null,
    endShapeId: null,
    routing: 'straight',
    beginArrow: false,
    endArrow: true,
    line,
    text: '',
    textStyle: style,
    visible: true,
    layers: [],
    ...over,
  }
}

function page(over: Partial<VisioPage> = {}): VisioPage {
  return {
    id: '0',
    name: 'Page-1',
    width: 816,
    height: 1056,
    shapes: [],
    connectors: [],
    backgroundPageId: null,
    ...over,
  }
}

function convert(doc: Partial<VisioDocument> | Partial<VisioPage>, options = {}) {
  const document: VisioDocument =
    'pages' in doc
      ? { backgrounds: [], warnings: [], pages: [], ...doc }
      : { pages: [page(doc as Partial<VisioPage>)], backgrounds: [], warnings: [] }
  const { board, notes } = visioToBoard(document, { title: 'Drawing', ...options })
  expect(boardSchema.safeParse(board).success).toBe(true)
  // most drawings here have one page: `board` reads as that page under the board's title
  return { board: { title: board.title, ...board.pages[0] }, pages: board.pages, notes }
}

const types = (shapes: Shape[]) =>
  shapes.map((item) => (item.type === 'rectangle' ? (item.shape ?? 'rectangle') : item.type))
const arrows = (shapes: Shape[]) =>
  shapes.filter((item): item is ArrowShape => item.type === 'arrow')

describe('visioToBoard shapes', () => {
  it('maps every Visio kind to its closest board object', () => {
    const kinds: [VisioShapeKind, string][] = [
      ['rectangle', 'rectangle'],
      ['roundedRectangle', 'rounded'],
      ['ellipse', 'ellipse'],
      ['diamond', 'diamond'],
      ['terminator', 'terminator'],
      ['parallelogram', 'data'],
      ['document', 'document'],
      ['cylinder', 'database'],
      ['hexagon', 'preparation'],
      ['triangle', 'triangle'],
      ['cloud', 'cloud'],
      ['container', 'frame'],
      ['unknown', 'rectangle'],
    ]
    const { board, notes } = convert({
      shapes: kinds.map(([kind], index) =>
        shape(String(index), { kind, box: { x: index * 200, y: 0, width: 120, height: 80 } }),
      ),
    })
    expect(types(board.shapes)).toEqual(kinds.map(([, type]) => type))
    expect(board.title).toBe('Drawing')
    expect(notes).toEqual([{ kind: 'boxes', count: 1 }])
  })

  it('keeps box, fill, outline and text at the size the drawing has them', () => {
    const { board, notes } = convert({
      shapes: [
        shape('1', {
          text: 'Review',
          textStyle: { ...style, size: 10.667, color: '#595959' },
          fill: { color: '#FFE699', themed: true },
          line: { ...line, color: '#73ae42', weight: 0.667 },
          box: { x: 40, y: 60, width: 150, height: 90 },
        }),
      ],
    })
    expect(board.shapes).toEqual([
      {
        id: 'v1',
        type: 'rectangle',
        x: 40,
        y: 60,
        width: 150,
        height: 90,
        color: '#ffe699',
        text: 'Review',
        stroke: '#73ae42',
        strokeWidth: 0.67,
        fontSize: 10.5,
        textColor: '#595959',
      },
    ])
    expect(notes).toEqual([])
  })

  it('leaves a shape with no fill hollow and one with no line unstroked', () => {
    const { board } = convert({
      shapes: [
        shape('1', { fill: { color: null, themed: false }, text: 'Plain' }),
        shape('2', { line: { ...line, color: null }, fill: { color: '#1f2937', themed: false } }),
      ],
    })
    expect(board.shapes[0]).toMatchObject({ noFill: true, stroke: '#000000' })
    expect(board.shapes[1]).toMatchObject({ color: '#1f2937', stroke: 'none' })
    expect(board.shapes[1]).not.toHaveProperty('noFill')
  })

  it('writes text that would vanish against its background in the board ink', () => {
    const pale = { ...style, color: '#feffff' }
    const { board } = convert({
      shapes: [
        shape('1', { text: 'On white', textStyle: pale }),
        shape('2', { text: 'On blue', textStyle: pale, fill: { color: '#315575', themed: true } }),
      ],
    })
    expect(board.shapes[0]).not.toHaveProperty('textColor')
    expect(board.shapes[1]).toMatchObject({ textColor: '#feffff' })
  })

  it('turns text-only shapes into text in their text block', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'text',
          text: 'A caption',
          textStyle: { ...style, size: 32, align: 'left' },
          fill: { color: null, themed: false },
          box: { x: 100, y: 100, width: 300, height: 60 },
        }),
        shape('2', { kind: 'text', text: '  ' }),
      ],
    })
    expect(board.shapes).toEqual([
      {
        id: 'v1',
        type: 'text',
        x: 100,
        y: 100,
        width: 300,
        height: 60,
        color: '#ffffff',
        text: 'A caption',
        align: 'left',
        fontSize: 32,
        textColor: '#000000',
      },
    ])
  })

  it('puts words that sit outside the middle of a shape beside it, in one group', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          text: 'Below',
          box: { x: 0, y: 0, width: 60, height: 60 },
          textBox: { x: -20, y: 60, width: 100, height: 24 },
        }),
        shape('2', {
          text: 'Title',
          textStyle: { ...style, vertical: 'top' },
          box: { x: 200, y: 0, width: 300, height: 400 },
        }),
      ],
    })
    const [icon, label, box, title] = board.shapes
    expect(icon).toMatchObject({ type: 'rectangle', text: '' })
    expect(label).toMatchObject({ type: 'text', text: 'Below', x: -20, y: 60, width: 100 })
    expect(label.group).toBe(icon.group)
    expect(icon.group).toBeTruthy()
    expect(box).toMatchObject({ text: '' })
    expect(title).toMatchObject({ type: 'text', text: 'Title', x: 200, y: 0, width: 300 })
    expect(title.height).toBeLessThan(40)
  })

  it('keeps light words that sit on a dark shape, and inks them beside it', () => {
    const dark = { color: '#1f2937', themed: false }
    const light = { ...style, color: '#ffffff', vertical: 'top' as const }
    const { board } = convert({
      shapes: [
        shape('1', {
          text: 'On',
          fill: dark,
          textStyle: light,
          box: { x: 0, y: 0, width: 300, height: 400 },
        }),
        shape('2', {
          text: 'Off',
          fill: dark,
          textStyle: light,
          box: { x: 400, y: 0, width: 60, height: 60 },
          textBox: { x: 380, y: 60, width: 100, height: 24 },
        }),
      ],
    })
    const [, on, , off] = board.shapes
    expect(on).toMatchObject({ type: 'text', text: 'On', textColor: '#ffffff' })
    expect(off).toMatchObject({ type: 'text', text: 'Off' })
    expect(off).not.toHaveProperty('textColor')
  })

  it('finds the fill behind the words of a turned shape where the shape really lies', () => {
    const dark = { color: '#1f2937', themed: false }
    const light = { ...style, color: '#ffffff', vertical: 'top' as const }
    const tall = { x: 0, y: 150, width: 400, height: 100 }
    const { board } = convert({
      shapes: [
        shape('1', {
          text: 'On',
          fill: dark,
          textStyle: light,
          rotation: 90,
          box: tall,
          textBox: { x: 170, y: 20, width: 60, height: 20 },
        }),
        shape('2', {
          text: 'Off',
          fill: dark,
          textStyle: light,
          rotation: 90,
          box: { ...tall, y: 650 },
          textBox: { x: 20, y: 690, width: 60, height: 20 },
        }),
      ],
    })
    const words = board.shapes.filter((item) => item.type === 'text')
    expect(words[0]).toMatchObject({ text: 'On', textColor: '#ffffff' })
    expect(words[1]).toMatchObject({ text: 'Off' })
    expect(words[1]).not.toHaveProperty('textColor')
  })

  it('letters the words of a single part as that part does', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          masterName: 'Widget',
          kind: 'group',
          box: { x: 0, y: 0, width: 60, height: 60 },
        }),
        shape('2', {
          parentId: '1',
          kind: 'text',
          text: 'db-1',
          textStyle: { ...style, size: 9, align: 'left' },
          box: { x: 0, y: 60, width: 60, height: 20 },
          textBox: { x: -10, y: 62, width: 80, height: 16 },
        }),
      ],
    })
    const label = board.shapes.find((item) => item.type === 'text')
    expect(label).toMatchObject({
      text: 'db-1',
      x: -10,
      y: 62,
      width: 80,
      fontSize: 9,
      align: 'left',
    })
  })

  it('draws a shape the board has no shape for from its own outlines', () => {
    const star = {
      filled: true,
      stroked: true,
      segments: [
        ['M', 110, 100],
        ['L', 120, 140],
        ['L', 100, 140],
        ['Z'],
      ] as VisioShape['paths'][number]['segments'],
    }
    const { board, notes } = convert({
      shapes: [
        shape('1', {
          kind: 'unknown',
          masterName: '5-Point Star',
          fill: { color: '#5b9bd5', themed: true },
          paths: [star],
          box: { x: 100, y: 100, width: 20, height: 40 },
        }),
      ],
    })
    expect(board.shapes).toEqual([
      {
        id: 'v1',
        type: 'rectangle',
        x: 100,
        y: 100,
        width: 20,
        height: 40,
        color: '#5b9bd5',
        text: '',
        stroke: '#000000',
        strokeWidth: 1,
        outline: [{ d: 'M0.5 0L1 1L0 1Z' }],
      },
    ])
    expect(notes).toEqual([])
  })

  it('turns the shape of the board instead of drawing a turned outline', () => {
    const turned = {
      filled: true,
      stroked: true,
      segments: [
        ['M', 50, 0],
        ['L', 100, 50],
        ['L', 50, 100],
        ['L', 0, 50],
        ['Z'],
      ] as VisioShape['paths'][number]['segments'],
    }
    const { board, notes } = convert({
      shapes: [
        shape('1', { rotation: 45, paths: [turned], box: { x: 15, y: 15, width: 70, height: 70 } }),
      ],
    })
    expect(board.shapes[0]).toMatchObject({ x: 15, y: 15, width: 70, height: 70, rotation: 45 })
    expect(board.shapes[0]).not.toHaveProperty('outline')
    expect(notes).toEqual([])
  })

  it('keeps each part of a stencil its own color', () => {
    const part = (x: number): VisioShape['paths'] => [
      {
        filled: true,
        stroked: false,
        segments: [['M', x, 0], ['L', x + 10, 0], ['L', x + 10, 10], ['Z']],
      },
    ]
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'group',
          masterName: 'Badge',
          fill: { color: null, themed: false },
          line: { ...line, color: null },
        }),
        shape('2', {
          parentId: '1',
          kind: 'unknown',
          paths: part(0),
          fill: { color: '#ff0000', themed: false },
        }),
        shape('3', {
          parentId: '1',
          kind: 'unknown',
          paths: part(10),
          fill: { color: '#00ff00', themed: false },
        }),
      ],
    })
    expect(board.shapes).toHaveLength(1)
    expect(board.shapes[0]).toMatchObject({
      x: 0,
      width: 20,
      outline: [
        { fill: '#ff0000', stroke: 'none' },
        { fill: '#00ff00', stroke: 'none' },
      ],
    })
  })

  it('does not read a stencil name inside a longer word', () => {
    const { board } = convert({
      shapes: [shape('1', { masterName: 'com.example.RectangleBlock21', text: 'Role' })],
    })
    expect(types(board.shapes)).toEqual(['rectangle'])
  })

  it('drops undrawn shapes with nothing to show', () => {
    const none = { color: null, themed: false }
    const { board, notes } = convert({
      shapes: [shape('1', { kind: 'unknown', fill: none, line: { ...line, color: null } })],
    })
    expect(board.shapes).toEqual([])
    expect(notes).toEqual([])
  })

  it('keeps only the words of a group that draws nothing', () => {
    const none = { color: null, themed: false }
    const { board, notes } = convert({
      shapes: [
        shape('1', { kind: 'group', text: 'Title', fill: none, line: { ...line, color: null } }),
      ],
    })
    expect(types(board.shapes)).toEqual(['text'])
    expect(notes).toEqual([])
  })

  it('uses stencil names the library has a shape for', () => {
    const { board, notes } = convert({
      shapes: [
        shape('1', { masterName: 'Predefined process' }),
        shape('2', { masterName: 'Off-page reference', kind: 'unknown' }),
        shape('3', {
          masterName: 'Server.12',
          kind: 'group',
          fill: { color: null, themed: false },
        }),
      ],
    })
    expect(types(board.shapes)).toEqual(['predefined', 'offPage', 'server'])
    expect(board.shapes[2].color).toBe('#dbeafe')
    expect(notes).toEqual([])
  })

  it('draws an on-page reference as the circle the library draws', () => {
    const { board, notes } = convert({
      shapes: [shape('1', { masterName: 'On-page reference', kind: 'unknown', text: 'A' })],
    })
    expect(board.shapes[0]).toMatchObject({ type: 'ellipse', text: 'A' })
    expect(notes).toEqual([])
  })

  it('skips hidden shapes and everything inside them', () => {
    const { board } = convert({
      shapes: [
        shape('1', { visible: false, layers: ['Notes'] }),
        shape('2', { kind: 'group', visible: false }),
        shape('3', { parentId: '2' }),
        shape('4', { text: 'Shown' }),
      ],
      connectors: [connector('5', { visible: false })],
    })
    expect(board.shapes.map((item) => ('text' in item ? item.text : ''))).toEqual(['Shown'])
  })

  it('follows document order', () => {
    const { board } = convert({
      shapes: [
        shape('9', { text: 'back' }),
        shape('2', { text: 'middle' }),
        shape('5', { text: 'front' }),
      ],
      connectors: [connector('1')],
    })
    expect(board.shapes.map((item) => ('text' in item ? item.text : item.type))).toEqual([
      'back',
      'middle',
      'front',
      'arrow',
    ])
  })
})

describe('visioToBoard rotation', () => {
  it('swaps the sides of a quarter-turned box about its centre', () => {
    const { board, notes } = convert({
      shapes: [shape('1', { rotation: 90, box: { x: 100, y: 100, width: 200, height: 40 } })],
    })
    expect(board.shapes[0]).toMatchObject({ x: 180, y: 20, width: 40, height: 200 })
    expect(notes).toEqual([])
  })

  it('keeps a half turn of a shape that looks the same and a circle at any angle', () => {
    const { notes } = convert({
      shapes: [
        shape('1', { kind: 'terminator', rotation: 180 }),
        shape('2', { kind: 'ellipse', rotation: 33, box: { x: 0, y: 0, width: 80, height: 80 } }),
      ],
    })
    expect(notes).toEqual([])
  })

  it('turns the unrotated box and counts what the board cannot stand the same way', () => {
    const { board, notes } = convert({
      shapes: [
        shape('1', { rotation: 30, box: { x: 100, y: 100, width: 200, height: 40 } }),
        shape('2', { kind: 'triangle', rotation: 90 }),
        shape('3', { kind: 'triangle', flipY: true }),
        shape('4', { kind: 'cylinder', rotation: 180 }),
        shape('5', { kind: 'container', rotation: 30 }),
        shape('6', { kind: 'image', rotation: 45, image: { bytes: PNG, mime: 'image/png' } }),
      ],
    })
    expect(board.shapes[0]).toMatchObject({ x: 100, y: 100, width: 200, height: 40, rotation: 30 })
    expect(board.shapes[1]).toMatchObject({ shape: 'triangle', rotation: 90 })
    expect(board.shapes[2]).not.toHaveProperty('rotation')
    expect(board.shapes[3]).toMatchObject({ rotation: 180 })
    expect(board.shapes[4]).toMatchObject({ type: 'frame' })
    expect(board.shapes[4]).not.toHaveProperty('rotation')
    expect(board.shapes[5]).toMatchObject({ type: 'image', rotation: 45 })
    expect(notes).toEqual([{ kind: 'rotated', count: 2 }])
  })

  it('lifts the words of a turned shape where a line crosses them as they stand', () => {
    const box = { x: 100, y: 100, width: 200, height: 40 }
    const line = (y: number, from: number, to: number) =>
      connector('2', {
        order: 2,
        begin: { x: from, y },
        end: { x: to, y },
        points: [
          { x: from, y },
          { x: to, y },
        ],
      })
    const turned = shape('1', { order: 1, rotation: 90, box, text: 'Turned' })
    // the words run down the bar: this line misses them lying level, and meets them standing
    const crossed = convert({ shapes: [turned], connectors: [line(105, 0, 400)] })
    expect(types(crossed.board.shapes)).toEqual(['rectangle', 'arrow', 'text'])
    const words = crossed.board.shapes[2]!
    expect(words).toMatchObject({ text: 'Turned', rotation: 90 })
    expect(words.x + words.width / 2).toBeCloseTo(200)
    expect(words.y + words.height / 2).toBeCloseTo(120)
    // and this one stops short of them standing, though it would run into them lying level
    const clear = convert({ shapes: [turned], connectors: [line(120, 100, 188)] })
    expect(types(clear.board.shapes)).toEqual(['rectangle', 'arrow'])
  })

  it('stands the words one part lends a stencil the way that part has them', () => {
    const box = { x: 100, y: 100, width: 200, height: 40 }
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'group',
          masterName: 'Widget',
          fill: { color: null, themed: false },
          box,
        }),
        shape('2', { parentId: '1', box }),
        shape('3', {
          parentId: '1',
          kind: 'text',
          box,
          textBox: { x: 180, y: 20, width: 40, height: 200 },
          textRotation: 90,
          text: 'Side',
        }),
      ],
    })
    expect(board.shapes.find((item) => item.type === 'text')).toMatchObject({
      text: 'Side',
      rotation: 90,
    })
  })

  it('turns the words with the shape, or sets them level beside it', () => {
    const box = { x: 100, y: 100, width: 200, height: 40 }
    const { board } = convert({
      shapes: [
        shape('1', { rotation: 30, box, text: 'Turned' }),
        shape('2', { rotation: 30, textRotation: 0, box, text: 'Level' }),
        shape('3', { kind: 'text', rotation: 90, box, textBox: box, text: 'Side' }),
      ],
    })
    expect(board.shapes[0]).toMatchObject({ type: 'rectangle', rotation: 30, text: 'Turned' })
    expect(board.shapes[1]).toMatchObject({ type: 'rectangle', rotation: 30, text: '' })
    expect(board.shapes[2]).toMatchObject({ type: 'text', text: 'Level' })
    expect(board.shapes[2]).not.toHaveProperty('rotation')
    expect(board.shapes[2]!.group).toBe(board.shapes[1]!.group)
    // the reader reports a quarter-turned block on its side: 40 wide, 200 tall about 200, 120
    const side = { x: 180, y: 20, width: 40, height: 200 }
    const turned = convert({
      shapes: [shape('3', { kind: 'text', rotation: 90, box, textBox: side, text: 'Side' })],
    })
    expect(turned.board.shapes[0]).toMatchObject({ type: 'text', rotation: 90, width: 200 })
    expect(turned.board.shapes[0]!.x + 100).toBeCloseTo(200)
    expect(turned.notes).toEqual([])
  })

  it('counts a turn or flip of a shape drawn from its stencil name', () => {
    const tall = { x: 100, y: 100, width: 200, height: 40 }
    const { board, notes } = convert({
      shapes: [
        shape('1', { masterName: 'Server', kind: 'group', rotation: 90, box: tall }),
        shape('2', { masterName: 'Manual input', flipY: true }),
        shape('3', { masterName: 'Predefined process', rotation: 180, flipX: true }),
        shape('4', { masterName: 'On-page reference', rotation: 90, box: tall }),
      ],
    })
    expect(board.shapes[0]).toMatchObject({ ...tall, rotation: 90 })
    expect(board.shapes[3]).toMatchObject({ x: 180, y: 20, width: 40, height: 200 })
    expect(notes).toEqual([{ kind: 'rotated', count: 1 }])
  })
})

describe('visioToBoard connectors', () => {
  const nodes = [
    shape('1', { text: 'A' }),
    shape('2', { text: 'B', kind: 'diamond', box: { x: 300, y: 200, width: 120, height: 80 } }),
  ]

  it('attaches a glued right-angle connector as an elbow arrow with its label', () => {
    const { board } = convert({
      shapes: nodes,
      connectors: [
        connector('3', {
          beginShapeId: '1',
          endShapeId: '2',
          routing: 'rightAngle',
          text: ' Yes ',
          begin: { x: 60, y: 80 },
          end: { x: 360, y: 200 },
          points: [
            { x: 60, y: 80 },
            { x: 60, y: 140 },
            { x: 360, y: 140 },
            { x: 360, y: 200 },
          ],
        }),
      ],
    })
    const [arrow] = arrows(board.shapes)
    expect(arrow).toMatchObject({
      from: 'v1',
      to: 'v2',
      route: 'elbow',
      axis: 'vertical',
      label: 'Yes',
    })
    const start = { x: arrow.x + arrow.points[0].x, y: arrow.y + arrow.points[0].y }
    expect(start.x).toBeCloseTo(60)
    expect(start.y).toBeGreaterThanOrEqual(80)
  })

  it('keeps the bends of a line that loops back round the outside of its two shapes', () => {
    const { board } = convert({
      shapes: [
        shape('1', { text: 'Step' }),
        shape('2', { text: 'Check', box: { x: 0, y: 200, width: 120, height: 80 } }),
      ],
      connectors: [
        connector('3', {
          beginShapeId: '2',
          endShapeId: '1',
          routing: 'rightAngle',
          begin: { x: 0, y: 240 },
          end: { x: 0, y: 40 },
          points: [
            { x: 0, y: 240 },
            { x: -24, y: 240 },
            { x: -24, y: 40 },
            { x: 0, y: 40 },
          ],
        }),
      ],
    })
    const [arrow] = arrows(board.shapes)
    expect(arrow).toMatchObject({ from: 'v2', to: 'v1', route: 'straight' })
    expect(arrow.axis).toBeUndefined()
    const path = arrow.points.map((p) => ({ x: arrow.x + p.x, y: arrow.y + p.y }))
    expect(path).toHaveLength(4)
    expect(path[1].x).toBeCloseTo(path[2].x)
    expect(path[1].x).toBeLessThan(0)
  })

  it('routes a line that only reaches past the box a turned shape is kept in', () => {
    const { board } = convert({
      shapes: [
        shape('1', { box: { x: 0, y: 0, width: 160, height: 40 }, rotation: 30 }),
        shape('2', { box: { x: 300, y: 200, width: 120, height: 80 } }),
      ],
      connectors: [
        connector('3', {
          beginShapeId: '1',
          endShapeId: '2',
          routing: 'rightAngle',
          begin: { x: 80, y: -30 },
          end: { x: 300, y: 240 },
          points: [
            { x: 80, y: -30 },
            { x: 200, y: -30 },
            { x: 200, y: 240 },
            { x: 300, y: 240 },
          ],
        }),
      ],
    })
    expect(board.shapes[0]).toMatchObject({ rotation: expect.any(Number) })
    expect(arrows(board.shapes)[0]).toMatchObject({ from: 'v1', to: 'v2', route: 'elbow' })
  })

  it('attaches a glued connector drawn as a bow as a curved arrow', () => {
    const { board } = convert({
      shapes: nodes,
      connectors: [
        connector('3', {
          beginShapeId: '1',
          endShapeId: '2',
          routing: 'curved',
          begin: { x: 60, y: 80 },
          end: { x: 360, y: 200 },
          points: [
            { x: 60, y: 80 },
            { x: 80, y: 150 },
            { x: 340, y: 130 },
            { x: 360, y: 200 },
          ],
        }),
      ],
    })
    const [arrow] = arrows(board.shapes)
    expect(arrow).toMatchObject({ from: 'v1', to: 'v2', route: 'curved', axis: 'vertical' })
    expect(arrow.points.length).toBeGreaterThan(4)
  })

  it('attaches a glued connector drawn straight as a straight arrow, whatever its routing', () => {
    const { board } = convert({
      shapes: nodes,
      connectors: [
        connector('3', { beginShapeId: '1', endShapeId: '2' }),
        connector('4', { beginShapeId: '2', endShapeId: '1', routing: 'curved' }),
        connector('5', {
          beginShapeId: '1',
          endShapeId: '2',
          routing: 'curved',
          begin: { x: 60, y: 80 },
          end: { x: 360, y: 200 },
        }),
      ],
    })
    expect(arrows(board.shapes).map((arrow) => [arrow.from, arrow.to, arrow.route])).toEqual([
      ['v1', 'v2', 'straight'],
      ['v2', 'v1', 'straight'],
      ['v1', 'v2', 'straight'],
    ])
  })

  it('keeps a hairline thin, down to what still shows', () => {
    const { board } = convert({
      shapes: [shape('1', { line: { ...line, weight: 0.133 } })],
      connectors: [connector('2', { line: { ...line, weight: 0.32 } })],
    })
    expect(board.shapes.map((item) => item.strokeWidth)).toEqual([0.5, 0.5])
  })

  it('lets go of the end that would bend a right-angle line drawn straight', () => {
    const boxes = [
      shape('1', { box: { x: 0, y: 0, width: 80, height: 60 } }),
      shape('2', { box: { x: 0, y: 110, width: 190, height: 100 } }),
    ]
    const drawn = {
      begin: { x: 38, y: 62 },
      end: { x: 38, y: 110 },
      routing: 'rightAngle' as const,
    }
    const { board } = convert({
      shapes: boxes,
      connectors: [
        connector('3', { ...drawn, beginShapeId: '1', endShapeId: '2' }),
        connector('4', {
          begin: { x: 40, y: 62 },
          end: { x: 95, y: 110 },
          points: [
            { x: 40, y: 62 },
            { x: 40, y: 86 },
            { x: 95, y: 86 },
            { x: 95, y: 110 },
          ],
          routing: 'rightAngle',
          beginShapeId: '1',
          endShapeId: '2',
        }),
      ],
    })
    const [straight, stepped] = arrows(board.shapes)
    expect([straight.from, straight.to]).toEqual(['v1', undefined])
    expect(straight.points).toHaveLength(2)
    expect(straight.points[0].x).toBe(straight.points[1].x)
    expect([stepped.from, stepped.to]).toEqual(['v1', 'v2'])
  })

  it('reads the axis of a straight line from the whole line, not its first step', () => {
    const { board } = convert({
      shapes: [
        shape('1', { box: { x: 0, y: 0, width: 80, height: 60 } }),
        shape('2', { box: { x: 130, y: 0, width: 190, height: 100 } }),
      ],
      connectors: [
        connector('3', {
          begin: { x: 82, y: 28 },
          end: { x: 130, y: 28 },
          points: [
            { x: 82, y: 28 },
            { x: 82.5, y: 28 },
            { x: 130, y: 28 },
          ],
          routing: 'rightAngle',
          beginShapeId: '1',
          endShapeId: '2',
        }),
      ],
    })
    const [line] = arrows(board.shapes)
    expect([line.from, line.to]).toEqual(['v1', undefined])
    expect(line.points).toHaveLength(2)
    expect(line.points[0].y).toBe(line.points[1].y)
    expect(line.x + line.points[1].x).toBe(130)
  })

  it('keeps a straight line with one glued end straight', () => {
    const { board } = convert({
      shapes: [shape('1', { box: { x: 0, y: 0, width: 80, height: 60 } })],
      connectors: [
        connector('2', {
          begin: { x: 38, y: 62 },
          end: { x: 38, y: 160 },
          routing: 'rightAngle',
          beginShapeId: '1',
        }),
      ],
    })
    const [line] = arrows(board.shapes)
    expect(line.from).toBe('v1')
    expect(line.points).toHaveLength(2)
    expect(line.points[0].x).toBe(line.points[1].x)
  })

  it('keeps an unglued connector as a free arrow through its points', () => {
    const points = [
      { x: 10, y: 10 },
      { x: 10, y: 90 },
      { x: 200, y: 90 },
    ]
    const { board } = convert({
      connectors: [
        connector('1', { begin: points[0], end: points[2], points, routing: 'rightAngle' }),
      ],
    })
    const [arrow] = arrows(board.shapes)
    expect(arrow.from ?? arrow.to ?? arrow.route).toBeUndefined()
    expect(arrow.points.map((p) => ({ x: p.x + arrow.x, y: p.y + arrow.y }))).toEqual(points)
  })

  it('points the arrow the way the only arrowhead points', () => {
    const { board } = convert({
      shapes: nodes,
      connectors: [
        connector('3', { beginShapeId: '1', endShapeId: '2', beginArrow: true, endArrow: false }),
      ],
    })
    expect(arrows(board.shapes)[0]).toMatchObject({ from: 'v2', to: 'v1' })
  })

  it('draws an unglued line with no arrowheads as a plain line', () => {
    const { board } = convert({ connectors: [connector('1', { endArrow: false })] })
    expect(board.shapes[0]).toMatchObject({
      type: 'pen',
      x: 120,
      y: 40,
      points: [
        { x: 0, y: 0 },
        { x: 180, y: 0 },
      ],
    })
  })

  it('leaves an end free when it is glued to something arrows cannot attach to', () => {
    const { board } = convert({
      shapes: [
        nodes[0],
        shape('2', { kind: 'container', box: { x: 300, y: 0, width: 300, height: 300 } }),
      ],
      connectors: [connector('3', { beginShapeId: '1', endShapeId: '2' })],
    })
    const [arrow] = arrows(board.shapes)
    expect(arrow.from).toBe('v1')
    expect(arrow.to).toBeUndefined()
  })

  it('thins a path with more points than an arrow holds', () => {
    const points = Array.from({ length: 200 }, (_, index) => ({ x: index * 5, y: index % 2 }))
    const { board } = convert({
      connectors: [connector('1', { begin: points[0], end: points[199], points })],
    })
    const [arrow] = arrows(board.shapes)
    expect(arrow.points).toHaveLength(64)
    expect(arrow.points[63].x + arrow.x).toBe(995)
  })
})

describe('visioToBoard text in several sizes and lines across words', () => {
  const run = (text: string, size: number) => ({
    text,
    size,
    bold: false,
    italic: false,
    color: '#000000',
  })

  it('writes each size as an object of its own, stacked from the top of the text block', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'text',
          text: 'Name\nmodel\nplace',
          textStyle: { ...style, size: 20, align: 'right', vertical: 'top' },
          textRuns: [run('Name\n', 20), run('model\n', 10), run('place', 10)],
          box: { x: 0, y: 0, width: 200, height: 30 },
        }),
      ],
    })
    expect(board.shapes).toMatchObject([
      { type: 'text', text: 'Name', fontSize: 20, align: 'right', y: 0, height: 27 },
      { type: 'text', text: 'model\nplace', fontSize: 10, align: 'right', y: 27, height: 27 },
    ])
    expect(board.shapes[0].group).toBe(board.shapes[1].group)
  })

  it('underlines only the lines that are underlined', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'text',
          text: 'Name\nplace',
          textStyle: { ...style, size: 10, underline: true, vertical: 'top' },
          textRuns: [{ ...run('Name\n', 10), underline: true }, run('place', 10)],
          box: { x: 0, y: 0, width: 200, height: 30 },
        }),
      ],
    })
    expect(board.shapes).toMatchObject([{ text: 'Name', underline: true }, { text: 'place' }])
    expect('underline' in board.shapes[1]).toBe(false)
  })

  it('keeps text taller than its block against the edge it is set to', () => {
    const tall = (vertical: 'top' | 'bottom') =>
      convert({
        shapes: [
          shape('1', {
            kind: 'text',
            text: 'one\ntwo\nthree',
            textStyle: { ...style, size: 10, vertical },
            box: { x: 0, y: 100, width: 200, height: 20 },
          }),
        ],
      }).board.shapes[0]
    expect(tall('top')).toMatchObject({ y: 100, height: 40.5 })
    expect(tall('bottom')).toMatchObject({ y: 79.5, height: 40.5 })
  })

  it('lets text taller than its block run past it evenly when it is centred', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'text',
          text: 'Name\nmodel',
          textRuns: [run('Name\n', 20), run('model', 10)],
          box: { x: 0, y: 100, width: 200, height: 20 },
        }),
      ],
    })
    expect(board.shapes.map((item) => [item.y, item.height])).toEqual([
      [89.75, 27],
      [116.75, 13.5],
    ])
  })

  it('keeps a line under the shape drawn after it', () => {
    const { board } = convert({
      shapes: [
        shape('1', { order: 1, box: { x: 0, y: 0, width: 100, height: 40 } }),
        shape('3', { order: 3, text: 'cloud', box: { x: 0, y: 100, width: 100, height: 60 } }),
      ],
      connectors: [
        connector('2', {
          order: 2,
          endArrow: false,
          begin: { x: 50, y: 40 },
          end: { x: 50, y: 300 },
        }),
      ],
    })
    expect(types(board.shapes)).toEqual(['rectangle', 'pen', 'rectangle'])
  })

  it('lifts words a line crosses over the line, on the fill behind them', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          order: 1,
          fill: { color: '#d9d9d9', themed: false },
          box: { x: 0, y: 0, width: 300, height: 200 },
        }),
        shape('2', {
          order: 2,
          kind: 'text',
          text: 'Area one',
          box: { x: 0, y: 20, width: 300, height: 30 },
        }),
        shape('3', {
          order: 3,
          kind: 'text',
          text: 'aside',
          box: { x: 200, y: 150, width: 80, height: 30 },
        }),
      ],
      connectors: [
        connector('4', {
          order: 4,
          endArrow: false,
          begin: { x: 150, y: 0 },
          end: { x: 150, y: 200 },
        }),
      ],
    })
    expect(board.shapes.map((item) => ('text' in item && item.text) || item.type)).toEqual([
      'rectangle',
      'aside',
      'pen',
      'Area one',
    ])
    expect(board.shapes[3]).toMatchObject({ halo: '#d9d9d9' })
    expect(board.shapes[1].halo).toBeUndefined()
  })

  it('writes lines that all took the larger size in that size', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'text',
          text: 'Name a\nName b',
          textStyle: { ...style, size: 10 },
          textRuns: [run('Name ', 10), run('a\n', 20), run('Name ', 10), run('b', 20)],
          box: { x: 0, y: 0, width: 200, height: 60 },
        }),
      ],
    })
    expect(board.shapes).toMatchObject([{ type: 'text', text: 'Name a\nName b', fontSize: 20 }])
  })

  it('keeps the sizes of the one part whose words a stencil group takes', () => {
    const { board } = convert({
      shapes: [
        shape('1', { kind: 'group', masterName: 'Widget', text: '' }),
        shape('2', {
          parentId: '1',
          text: 'Name\nmodel',
          textRuns: [run('Name\n', 20), run('model', 10)],
        }),
      ],
    })
    expect(
      board.shapes.filter((item) => item.type === 'text').map((item) => item.fontSize),
    ).toEqual([20, 10])
  })

  it('leaves a line glued to words in several objects where it was drawn', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'text',
          text: 'Name\nmodel',
          textRuns: [run('Name\n', 20), run('model', 10)],
          box: { x: 0, y: 0, width: 200, height: 40 },
        }),
        shape('2', { box: { x: 0, y: 200, width: 100, height: 40 } }),
      ],
      connectors: [
        connector('3', {
          beginShapeId: '1',
          endShapeId: '2',
          begin: { x: 100, y: 40 },
          end: { x: 50, y: 200 },
        }),
      ],
    })
    const arrow = board.shapes.find((item) => item.type === 'arrow')
    expect(arrow).toMatchObject({ to: board.shapes.find((item) => item.type === 'rectangle')!.id })
    expect(arrow && 'from' in arrow ? arrow.from : undefined).toBeUndefined()
  })

  it('takes the words out of a shape a later line runs across', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          order: 1,
          text: 'Core',
          fill: { color: '#d9d9d9', themed: false },
          box: { x: 0, y: 0, width: 300, height: 200 },
        }),
      ],
      connectors: [
        connector('2', {
          order: 2,
          endArrow: false,
          begin: { x: 150, y: 0 },
          end: { x: 150, y: 200 },
        }),
      ],
    })
    expect(board.shapes).toMatchObject([
      { type: 'rectangle', text: '' },
      { type: 'pen' },
      { type: 'text', text: 'Core', halo: '#d9d9d9' },
    ])
    expect(board.shapes[0].group).toBe(board.shapes[2].group)
  })

  it('keeps the words in a shape whose own arrow ends on it', () => {
    const { board } = convert({
      shapes: [
        shape('1', { order: 1, text: 'Core', box: { x: 0, y: 0, width: 60, height: 40 } }),
        shape('2', { order: 2, box: { x: 300, y: 0, width: 100, height: 40 } }),
      ],
      connectors: [
        connector('3', {
          order: 3,
          beginShapeId: '1',
          endShapeId: '2',
          begin: { x: 30, y: 20 },
          end: { x: 350, y: 20 },
        }),
      ],
    })
    expect(board.shapes).toMatchObject([
      { type: 'rectangle', text: 'Core' },
      { type: 'rectangle' },
      { type: 'arrow' },
    ])
  })

  it('lifts words where the routed line runs, not where it was drawn', () => {
    const { board } = convert({
      shapes: [
        shape('1', { order: 1, box: { x: 0, y: 0, width: 100, height: 40 } }),
        shape('2', { order: 2, box: { x: 400, y: 0, width: 100, height: 40 } }),
        shape('3', {
          order: 3,
          kind: 'text',
          text: 'between',
          box: { x: 200, y: 5, width: 100, height: 30 },
        }),
      ],
      connectors: [
        connector('4', {
          order: 4,
          beginShapeId: '1',
          endShapeId: '2',
          begin: { x: 50, y: 40 },
          end: { x: 450, y: 40 },
          points: [
            { x: 50, y: 40 },
            { x: 50, y: 300 },
            { x: 450, y: 300 },
            { x: 450, y: 40 },
          ],
        }),
      ],
    })
    expect(types(board.shapes)).toEqual(['rectangle', 'rectangle', 'arrow', 'text'])
    expect(board.shapes[3].halo).toBe('#ffffff')
  })

  it('leaves words under the shape drawn over them', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          order: 1,
          kind: 'text',
          text: 'hidden',
          box: { x: 100, y: 80, width: 100, height: 30 },
        }),
        shape('2', {
          order: 2,
          fill: { color: '#d9d9d9', themed: false },
          box: { x: 0, y: 0, width: 300, height: 200 },
        }),
      ],
      connectors: [
        connector('3', {
          order: 3,
          endArrow: false,
          begin: { x: 150, y: 0 },
          end: { x: 150, y: 200 },
        }),
      ],
    })
    expect(types(board.shapes)).toEqual(['text', 'rectangle', 'pen'])
    expect(board.shapes[0].halo).toBeUndefined()
  })

  it('takes a fill nothing shows of as no cover for words or lines, and no ground', () => {
    const gone = { color: '#1f3864', themed: false, opacity: 0 }
    const line = connector('9', {
      order: 9,
      endArrow: false,
      begin: { x: 150, y: 0 },
      end: { x: 150, y: 200 },
    })
    const under = convert({
      shapes: [
        shape('1', {
          order: 1,
          kind: 'text',
          text: 'shown',
          box: { x: 100, y: 80, width: 100, height: 30 },
        }),
        shape('2', { order: 2, fill: gone, box: { x: 0, y: 0, width: 300, height: 200 } }),
      ],
      connectors: [line],
    }).board
    expect(types(under.shapes)).toEqual(['rectangle', 'pen', 'text'])
    expect(under.shapes[2].halo).toBe('#ffffff')
    const inside = convert({
      shapes: [
        shape('2', {
          order: 2,
          text: 'Zone',
          fill: gone,
          box: { x: 0, y: 0, width: 300, height: 200 },
        }),
      ],
      connectors: [{ ...line, order: 1 }],
    }).board
    expect(inside.shapes.at(-1)).toMatchObject({ text: 'Zone', halo: '#ffffff' })
    const drawn = convert({
      shapes: [
        shape('2', {
          order: 2,
          kind: 'unknown',
          text: 'Zone',
          fill: gone,
          paths: [
            {
              filled: true,
              stroked: true,
              segments: [['M', 0, 0], ['L', 300, 0], ['L', 300, 200], ['L', 0, 200], ['Z']],
            },
            {
              filled: true,
              stroked: true,
              segments: [['M', 0, 0], ['L', 20, 0], ['L', 20, 20], ['Z']],
            },
          ],
          box: { x: 0, y: 0, width: 300, height: 200 },
        }),
      ],
      connectors: [{ ...line, order: 1 }],
    }).board
    expect(drawn.shapes.at(-1)).toMatchObject({ text: 'Zone', halo: '#ffffff' })
  })

  it('lifts words that show beside the round shape drawn over them', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          order: 1,
          kind: 'text',
          text: 'corner',
          box: { x: 0, y: 0, width: 60, height: 20 },
        }),
        shape('2', {
          order: 2,
          kind: 'ellipse',
          fill: { color: '#d9d9d9', themed: false },
          box: { x: 0, y: 0, width: 300, height: 200 },
        }),
      ],
      connectors: [
        connector('3', {
          order: 3,
          endArrow: false,
          begin: { x: 30, y: 0 },
          end: { x: 30, y: 200 },
        }),
      ],
    })
    expect(types(board.shapes)).toEqual(['ellipse', 'pen', 'text'])
    expect(board.shapes[2].halo).toBe('#ffffff')
  })

  it('sets words that run past their shape off from the line drawn before it', () => {
    const { board } = convert({
      shapes: [
        shape('2', {
          order: 2,
          text: 'A long name that runs past the box',
          fill: { color: '#d9d9d9', themed: false },
          box: { x: 100, y: 0, width: 40, height: 40 },
        }),
      ],
      connectors: [
        connector('1', {
          order: 1,
          endArrow: false,
          begin: { x: 0, y: -30 },
          end: { x: 300, y: -30 },
        }),
      ],
    })
    expect(board.shapes).toMatchObject([
      { type: 'pen' },
      { type: 'rectangle', text: 'A long name that runs past the box', halo: '#d9d9d9' },
    ])
  })

  it('lifts the name under a library glyph over a line across it', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          order: 1,
          masterName: 'Server',
          kind: 'group',
          text: 'db-01',
          box: { x: 0, y: 0, width: 80, height: 100 },
        }),
      ],
      connectors: [
        connector('2', {
          order: 2,
          endArrow: false,
          begin: { x: -50, y: 88 },
          end: { x: 150, y: 88 },
        }),
      ],
    })
    expect(board.shapes).toMatchObject([
      { type: 'rectangle', shape: 'server', text: '' },
      { type: 'pen' },
      { type: 'text', text: 'db-01', fontSize: 14, halo: '#ffffff' },
    ])
  })

  it('lifts a glyph name that hangs below the glyph over its own arrow', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          order: 1,
          masterName: 'Server',
          kind: 'group',
          text: 'a long server name that wraps under the glyph',
          box: { x: 0, y: 0, width: 80, height: 100 },
        }),
        shape('2', { order: 2, box: { x: 0, y: 300, width: 80, height: 40 } }),
      ],
      connectors: [
        connector('3', {
          order: 3,
          beginShapeId: '1',
          endShapeId: '2',
          begin: { x: 40, y: 100 },
          end: { x: 40, y: 300 },
        }),
      ],
    })
    expect(types(board.shapes)).toEqual(['server', 'rectangle', 'arrow', 'text'])
  })

  it('takes the halo from the pool title the words lie on', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          order: 1,
          kind: 'container',
          masterName: 'CFF Container',
          container: { header: 'Orders' },
          box: { x: 0, y: 0, width: 800, height: 240 },
        }),
        shape('2', {
          order: 2,
          kind: 'swimlane',
          masterName: 'Swimlane',
          container: { header: 'Sales' },
          box: { x: 0, y: 40, width: 800, height: 200 },
        }),
        shape('3', {
          order: 3,
          kind: 'text',
          text: 'draft',
          box: { x: 600, y: 10, width: 100, height: 20 },
        }),
      ],
      connectors: [
        connector('4', {
          order: 4,
          endArrow: false,
          begin: { x: 650, y: 0 },
          end: { x: 650, y: 200 },
        }),
      ],
    })
    const pool = board.shapes.find((item) => item.type === 'pool')!
    expect(board.shapes.at(-1)).toMatchObject({ type: 'text', text: 'draft', halo: pool.color })
  })
})

describe('visioToBoard groups', () => {
  it('gives the members of a drawn group one board group', () => {
    const { board } = convert({
      shapes: [
        shape('1', { kind: 'group' }),
        shape('2', { parentId: '1' }),
        shape('3', { parentId: '1', kind: 'group' }),
        shape('4', { parentId: '3', kind: 'ellipse' }),
        shape('5'),
      ],
      connectors: [connector('6', { parentId: '1' })],
    })
    const groups = board.shapes.map((item) => item.group)
    expect(types(board.shapes)).toEqual(['rectangle', 'ellipse', 'rectangle', 'arrow'])
    expect(groups[0]).toBeTruthy()
    expect(groups).toEqual([groups[0], groups[0], undefined, groups[0]])
  })

  it('turns a stencil group into one object with the text and fill of its parts', () => {
    const { board, notes } = convert({
      shapes: [
        shape('1', {
          kind: 'cylinder',
          masterName: 'Database',
          fill: { color: null, themed: false },
        }),
        shape('2', { parentId: '1', kind: 'ellipse', fill: { color: '#c6e0b4', themed: false } }),
        shape('3', { parentId: '1', kind: 'text', text: 'Orders' }),
      ],
      connectors: [connector('4', { beginShapeId: '3', endShapeId: null })],
    })
    expect(board.shapes).toHaveLength(2)
    expect(board.shapes[0]).toMatchObject({
      type: 'rectangle',
      shape: 'database',
      text: 'Orders',
      color: '#c6e0b4',
    })
    expect(arrows(board.shapes)[0].from).toBe(board.shapes[0].id)
    expect(notes).toEqual([])
  })

  it('draws the lines that are parts of a stencil group, with the object the group became', () => {
    const { board } = convert({
      shapes: [
        shape('1', { kind: 'group', masterName: 'Dimension' }),
        shape('2', { parentId: '1', fill: { color: '#c6e0b4', themed: false } }),
      ],
      connectors: [
        connector('3', {
          parentId: '1',
          begin: { x: 0, y: 90 },
          end: { x: 120, y: 90 },
          beginShapeId: '2',
        }),
      ],
    })
    expect(board.shapes.map((item) => item.type)).toEqual(['rectangle', 'arrow'])
    const [line] = arrows(board.shapes)
    // glued to a part of its own stencil: it stays where it was drawn and moves with the object
    expect(line).toMatchObject({ x: 0, y: 90 })
    expect(line.from).toBeUndefined()
    expect(line.group).toBeDefined()
    expect(line.group).toBe(board.shapes[0].group)
  })

  it('keeps the words of several parts of a stencil group where each part puts them', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'group',
          masterName: 'Access Device',
          box: { x: 0, y: 0, width: 80, height: 60 },
        }),
        shape('2', { parentId: '1', box: { x: 0, y: 0, width: 80, height: 60 } }),
        shape('3', {
          parentId: '1',
          kind: 'text',
          text: 'Core switch',
          box: { x: 30, y: 4, width: 46, height: 20 },
          textStyle: { ...style, size: 9, align: 'right', vertical: 'top' },
        }),
        shape('4', {
          parentId: '1',
          text: 'TS: N/A',
          box: { x: 4, y: 48, width: 72, height: 8 },
          textStyle: { ...style, size: 5, align: 'left' },
        }),
      ],
      connectors: [connector('5', { beginShapeId: '4', endShapeId: null })],
    })
    const [box, name, field] = board.shapes
    expect(box).toMatchObject({ type: 'rectangle', text: '', width: 80, height: 60 })
    expect(name).toMatchObject({ type: 'text', text: 'Core switch', fontSize: 9, align: 'right' })
    expect(field).toMatchObject({ type: 'text', text: 'TS: N/A', fontSize: 5, x: 4, y: 48 })
    expect(box.group).toBeDefined()
    expect([name.group, field.group]).toEqual([box.group, box.group])
    expect(arrows(board.shapes)[0].from).toBe(box.id)
  })

  it('colors the words of a stencil part against the fill that lies under them', () => {
    const white = { ...style, color: '#ffffff' }
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'group',
          masterName: 'Device',
          box: { x: 0, y: 0, width: 80, height: 60 },
          fill: { color: null, themed: false },
        }),
        shape('2', {
          parentId: '1',
          box: { x: 0, y: 0, width: 80, height: 30 },
          fill: { color: '#203864', themed: false },
        }),
        shape('3', {
          parentId: '1',
          kind: 'text',
          text: 'on the dark part',
          box: { x: 4, y: 4, width: 70, height: 10 },
          textStyle: white,
          fill: { color: null, themed: false },
        }),
        shape('4', {
          parentId: '1',
          kind: 'text',
          text: 'on the page',
          box: { x: 4, y: 70, width: 70, height: 10 },
          textStyle: white,
          fill: { color: '#203864', themed: false },
        }),
      ],
    })
    const [, dark, page] = board.shapes
    expect(dark).toMatchObject({ text: 'on the dark part', textColor: '#ffffff' })
    expect(page).toMatchObject({ text: 'on the page' })
    expect(page).not.toHaveProperty('textColor')
  })

  it('leaves a line loose when the stencil group it is glued to left only its words', () => {
    const none = { color: null, themed: false }
    const bare = { fill: none, line: { ...line, color: null } }
    const { board } = convert({
      shapes: [
        shape('1', { kind: 'group', masterName: 'Callout', ...bare }),
        shape('2', { parentId: '1', kind: 'text', text: 'one', ...bare }),
        shape('3', { parentId: '1', kind: 'text', text: 'two', ...bare }),
        shape('4', { box: { x: 300, y: 0, width: 120, height: 80 } }),
      ],
      connectors: [connector('5', { beginShapeId: '1', endShapeId: '4' })],
    })
    expect(types(board.shapes)).toEqual(['text', 'text', 'rectangle', 'arrow'])
    const [arrow] = arrows(board.shapes)
    expect(arrow.from).toBeUndefined()
    expect(arrow.to).toBe(board.shapes[2].id)
  })

  it('letters a picture it cannot show at the size of its own text', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'image',
          text: 'wan',
          textStyle: { ...style, size: 10.667 },
          image: { mime: 'image/emf', bytes: new Uint8Array([1]) },
        }),
      ],
    })
    expect(board.shapes[0]).toMatchObject({ type: 'rectangle', text: 'wan', fontSize: 10.5 })
  })

  it('draws an unnamed stencil group as the one outline its parts share', () => {
    const { board, notes } = convert({
      shapes: [
        shape('1', { kind: 'group', masterName: 'Manager' }),
        shape('2', { parentId: '1', kind: 'ellipse' }),
        shape('3', { parentId: '1', kind: 'text', text: 'Ada' }),
      ],
    })
    expect(board.shapes).toMatchObject([{ type: 'ellipse', text: 'Ada' }])
    expect(notes).toEqual([])
  })

  it('draws a stencil group of mixed parts as one box and says so', () => {
    const { board, notes } = convert({
      shapes: [
        shape('1', { kind: 'group', masterName: 'Badge' }),
        shape('2', { parentId: '1', kind: 'ellipse' }),
        shape('3', { parentId: '1', kind: 'triangle' }),
      ],
    })
    expect(types(board.shapes)).toEqual(['rectangle'])
    expect(notes).toEqual([{ kind: 'boxes', count: 1 }])
  })
})

describe('visioToBoard swimlanes and containers', () => {
  const lane = (id: string, y: number, header: string, over: Partial<VisioShape> = {}) =>
    shape(id, {
      kind: 'swimlane',
      masterName: 'Swimlane',
      container: { header },
      box: { x: 100, y, width: 800, height: 200 },
      ...over,
    })

  it('builds a pool from stacked lanes and the container around them', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'container',
          masterName: 'CFF Container',
          container: { header: 'Order handling' },
          box: { x: 100, y: 60, width: 800, height: 440 },
        }),
        lane('2', 100, 'Customer'),
        shape('3', { parentId: '2', kind: 'text', text: 'Customer' }),
        lane('4', 300, 'Sales'),
        shape('5', { text: 'Take order', box: { x: 200, y: 150, width: 120, height: 80 } }),
      ],
    })
    expect(types(board.shapes)).toEqual(['pool', 'lane', 'lane', 'rectangle'])
    const [title, first, second] = board.shapes
    expect(title).toMatchObject({ text: 'Order handling', x: 100, y: 60, width: 800, height: 40 })
    expect(first).toMatchObject({ text: 'Customer', x: 100, y: 100, width: 800, height: 200 })
    expect(second).toMatchObject({ text: 'Sales', x: 100, y: 300, width: 800, height: 200 })
    expect(new Set([title.group, first.group, second.group]).size).toBe(1)
    expect(first.type === 'lane' && first.vertical).toBeFalsy()
  })

  it('paints the title bar and lane headers as the drawing does, the title where it lies', () => {
    const white = { ...style, color: '#ffffff' }
    const edge = { ...line, color: '#2d5171' }
    const header = (id: string, parentId: string, text: string, color: string) =>
      shape(id, { parentId, text, textStyle: white, fill: { color, themed: false }, line: edge })
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'container',
          masterName: 'CFF Container',
          box: { x: 100, y: 40, width: 800, height: 460 },
        }),
        shape('2', {
          parentId: '1',
          text: 'Order handling',
          textStyle: white,
          fill: { color: '#3d64ac', themed: false },
          box: { x: 100, y: 40, width: 800, height: 36 },
        }),
        lane('3', 100, ''),
        header('4', '3', 'Customer', '#ff0000'),
        lane('5', 300, ''),
        header('6', '5', 'Sales', '#00b050'),
      ],
    })
    expect(board.shapes).toMatchObject([
      { type: 'pool', text: 'Order handling', y: 40, height: 36 },
      { type: 'lane', text: 'Customer', color: '#ff0000', stroke: '#2d5171' },
      { type: 'lane', text: 'Sales', color: '#00b050', textColor: '#ffffff' },
    ])
    expect(board.shapes[0]).toMatchObject({ color: '#3d64ac', textColor: '#ffffff' })
  })

  it('letters a title bar with no words of its own as the container that names it', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'container',
          masterName: 'CFF Container',
          container: { header: 'Order handling' },
          textStyle: { ...style, color: '#ffffff' },
          box: { x: 100, y: 60, width: 800, height: 440 },
        }),
        shape('2', {
          parentId: '1',
          fill: { color: '#3d64ac', themed: false },
          box: { x: 100, y: 60, width: 800, height: 40 },
        }),
        lane('3', 100, 'Customer'),
        lane('4', 300, 'Sales'),
      ],
    })
    expect(board.shapes[0]).toMatchObject({
      type: 'pool',
      text: 'Order handling',
      color: '#3d64ac',
      textColor: '#ffffff',
    })
  })

  it('leaves out the list Visio keeps the lanes in, and paints a title set down the side', () => {
    const white = { ...style, color: '#ffffff' }
    const blue = { color: '#4672c4', themed: false }
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'container',
          masterName: 'CFF Container',
          box: { x: 52, y: 100, width: 848, height: 400 },
        }),
        shape('2', {
          parentId: '1',
          text: 'Restaurant',
          textStyle: white,
          fill: blue,
          rotation: 90,
          box: { x: -124, y: 276, width: 400, height: 48 },
        }),
        lane('3', 100, '', {
          masterName: 'Swimlane List',
          box: { x: 100, y: 100, width: 800, height: 400 },
        }),
        lane('4', 100, '', { masterName: 'Pool / Lane' }),
        shape('5', { parentId: '4', text: 'Cashier', textStyle: white, fill: blue }),
        lane('6', 300, '', { masterName: 'Pool / Lane' }),
        shape('7', { parentId: '6', text: 'Cook', textStyle: white, fill: blue }),
      ],
    })
    expect(board.shapes).toMatchObject([
      { type: 'pool', text: 'Restaurant', color: '#4672c4', textColor: '#ffffff' },
      { type: 'lane', text: 'Cashier', color: '#4672c4', textColor: '#ffffff', y: 100 },
      { type: 'lane', text: 'Cook', color: '#4672c4', y: 300 },
    ])
  })

  it('builds a vertical pool from lanes side by side', () => {
    const column = (id: string, x: number, header: string) =>
      lane(id, 0, header, { box: { x, y: 0, width: 250, height: 600 } })
    const { board } = convert({ shapes: [column('1', 0, 'Plan'), column('2', 250, 'Build')] })
    expect(board.shapes).toMatchObject([
      { type: 'lane', vertical: true, text: 'Plan', x: 0, width: 250, height: 600 },
      { type: 'lane', vertical: true, text: 'Build', x: 250, width: 250, height: 600 },
    ])
  })

  it('keeps lanes that do not line up as separate pools', () => {
    const { board } = convert({
      shapes: [
        lane('1', 0, 'A'),
        lane('2', 500, 'B', { box: { x: 300, y: 500, width: 500, height: 150 } }),
      ],
    })
    expect(types(board.shapes)).toEqual(['lane', 'lane'])
    expect(board.shapes[0].group).not.toBe(board.shapes[1].group)
  })

  it('turns any other container into a frame named after its heading', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'container',
          container: { header: 'Backend' },
          box: { x: 0, y: 0, width: 400, height: 300 },
        }),
        shape('2', { parentId: '1', kind: 'text', text: 'Backend' }),
        shape('3', { text: 'API' }),
      ],
    })
    expect(board.shapes).toMatchObject([
      { type: 'frame', text: 'Backend', width: 400, height: 300 },
      { type: 'rectangle', text: 'API' },
    ])
    expect(board.shapes[0]).not.toHaveProperty('page')
  })
})

describe('visioToBoard painted containers', () => {
  const none = { color: null, themed: false }
  const around = { x: 0, y: 0, width: 400, height: 300 }
  const container = shape('1', {
    kind: 'container',
    masterName: 'Classic',
    container: { header: 'Views' },
    box: around,
    fill: none,
    line: { ...line, color: null },
  })

  it('paints the frame of a container and gives it the title bar the container has', () => {
    const { board } = convert({
      shapes: [
        container,
        shape('2', {
          parentId: '1',
          box: around,
          fill: { color: '#cadbea', themed: false },
          line: { ...line, color: '#41719c' },
        }),
        shape('3', {
          parentId: '1',
          box: { x: 0, y: 0, width: 400, height: 40 },
          fill: { color: '#315575', themed: false },
          text: 'Views',
          textStyle: { ...style, size: 24, color: '#feffff' },
        }),
        shape('4', { text: 'API' }),
      ],
    })
    expect(board.shapes).toHaveLength(2)
    expect(board.shapes[0]).toMatchObject({
      type: 'frame',
      text: 'Views',
      stroke: '#41719c',
      container: { fill: '#cadbea', heading: { height: 40, color: '#315575' } },
      textColor: '#feffff',
      fontSize: 24,
    })
  })

  it('letters the title bar as its own part is, whatever else in the container has words', () => {
    const { board } = convert({
      shapes: [
        container,
        shape('2', {
          parentId: '1',
          box: around,
          fill: { color: '#cadbea', themed: false, opacity: 0.5 },
        }),
        shape('3', {
          parentId: '1',
          box: { x: 0, y: 0, width: 400, height: 40 },
          fill: { color: '#315575', themed: false },
          text: 'Views',
          textStyle: { ...style, size: 24, color: '#feffff' },
        }),
        shape('4', { parentId: '1', kind: 'text', text: 'note', fill: none }),
      ],
    })
    expect(board.shapes[0]).toMatchObject({
      type: 'frame',
      fontSize: 24,
      textColor: '#feffff',
      fillOpacity: 0.5,
      container: { fill: '#cadbea', heading: { height: 40, color: '#315575' } },
    })
    expect(board.shapes[0]).not.toHaveProperty('container.heading.style')
  })

  it('finds a title bar with no words on it, and none on a container that is turned', () => {
    const bar = shape('3', {
      parentId: '1',
      box: { x: 0, y: 0, width: 400, height: 40 },
      fill: { color: '#315575', themed: false },
    })
    const [plain] = convert({ shapes: [container, bar] }).board.shapes
    expect(plain).toMatchObject({ container: { heading: { height: 40, color: '#315575' } } })
    const [turned] = convert({ shapes: [{ ...container, rotation: 90 }, bar] }).board.shapes
    expect(turned).not.toHaveProperty('container.heading')
  })

  it('does not paint a container in the colour of a small part of it', () => {
    const { board } = convert({
      shapes: [
        container,
        shape('2', { parentId: '1', box: around, fill: none, line: { ...line, color: '#cc2264' } }),
        shape('3', {
          parentId: '1',
          box: { x: 0, y: 0, width: 60, height: 60 },
          fill: { color: '#cc2264', themed: false },
        }),
      ],
    })
    expect(board.shapes[0]).toMatchObject({ type: 'frame', stroke: '#cc2264', container: {} })
    expect(board.shapes[0]).not.toHaveProperty('container.fill')
    const icon = shape('3', {
      parentId: '1',
      box: { x: 0, y: 0, width: 60, height: 60 },
      line: { ...line, color: '#cc2264' },
    })
    const [bare] = convert({ shapes: [container, icon] }).board.shapes
    expect(bare).not.toHaveProperty('stroke')
  })

  it('leaves a container without paint the see-through frame it was', () => {
    const { board } = convert({
      shapes: [container, shape('2', { parentId: '1', kind: 'text', text: 'Views', fill: none })],
    })
    expect(board.shapes[0]).toMatchObject({ type: 'frame', text: 'Views' })
    for (const key of ['container', 'stroke']) expect(board.shapes[0]).not.toHaveProperty(key)
  })
})

describe('visioToBoard pictures', () => {
  const image = { bytes: PNG, mime: 'image/png' }

  it('embeds a picture the board can hold', () => {
    const { board, notes } = convert({ shapes: [shape('1', { kind: 'image', image })] })
    expect(board.shapes[0]).toMatchObject({
      type: 'image',
      src: `data:image/png;base64,${Buffer.from(PNG).toString('base64')}`,
    })
    expect(notes).toEqual([])
  })

  it('keeps a bitmap as a picture the board can hold, in the format it is asked for', () => {
    // one red pixel, 24-bit
    const bitmap = new Uint8Array(58)
    const view = new DataView(bitmap.buffer)
    bitmap.set([0x42, 0x4d])
    view.setUint32(10, 54, true)
    view.setUint32(14, 40, true)
    view.setInt32(18, 1, true)
    view.setInt32(22, 1, true)
    view.setUint16(28, 24, true)
    bitmap.set([0, 0, 255], 54)
    const source = {
      shapes: [shape('1', { kind: 'image', image: { bytes: bitmap, mime: 'image/bmp' } })],
    }
    const plain = convert(source)
    expect(plain.board.shapes[0]).toMatchObject({ type: 'image' })
    expect((plain.board.shapes[0] as { src: string }).src).toMatch(/^data:image\/png;base64,iVBOR/)
    expect(plain.notes).toEqual([])
    const asked = convert(source, {
      encodePicture: ({
        width,
        height,
        opaque,
      }: {
        width: number
        height: number
        opaque: boolean
      }) =>
        width === 1 && height === 1 && opaque ? { mime: 'image/jpeg', bytes: PNG } : undefined,
    })
    expect((asked.board.shapes[0] as { src: string }).src).toMatch(/^data:image\/jpeg;base64,/)
  })

  it('has a heavy picture cut down to twice the size it is shown at', () => {
    const heavy = new Uint8Array(600 * 1024)
    heavy.set(PNG)
    const asked: number[][] = []
    const source = {
      shapes: [
        shape('1', { kind: 'image', image: { bytes: heavy, mime: 'image/png' } }),
        shape('2', { kind: 'image', image: { bytes: PNG, mime: 'image/png' } }),
      ],
    }
    const { board, notes } = convert(source, {
      maxImageBytes: 1024,
      fitPicture: (_picture: unknown, width: number, height: number) => {
        asked.push([width, height])
        return { mime: 'image/jpeg', bytes: PNG }
      },
    })
    expect(asked).toEqual([[240, 160]])
    expect((board.shapes[0] as { src: string }).src).toMatch(/^data:image\/jpeg;base64,/)
    expect((board.shapes[1] as { src: string }).src).toMatch(/^data:image\/png;base64,/)
    expect(notes).toEqual([])
    expect(convert(source, { maxImageBytes: 1024 }).notes).toEqual([{ kind: 'pictures', count: 1 }])
  })

  it('has a cropped picture cut to the part the drawing shows, however light it is', () => {
    const crop = { left: 0.25, top: 0.25, width: 0.5, height: 0.25 }
    const asked: unknown[] = []
    const { board } = convert(
      { shapes: [shape('1', { kind: 'image', image: { bytes: PNG, mime: 'image/png', crop } })] },
      {
        fitPicture: (_picture: unknown, _width: number, _height: number, part: unknown) => {
          asked.push(part)
          return { mime: 'image/jpeg', bytes: PNG }
        },
      },
    )
    expect(asked).toEqual([crop])
    expect((board.shapes[0] as { src: string }).src).toMatch(/^data:image\/jpeg;base64,/)
  })

  it('draws the picture a container carries in its corner as an object over it', () => {
    const square = (side: number, filled: boolean) => ({
      filled,
      stroked: true,
      segments: [
        ['M', 0, 0],
        ['L', side, 0],
        ['L', side, side],
        ['L', 0, side],
        ['Z'],
      ] as VisioShape['paths'][number]['segments'],
    })
    const parts = [
      shape('1', {
        kind: 'container',
        masterName: 'Workflow',
        box: { x: 0, y: 0, width: 400, height: 300 },
      }),
      shape('2', {
        parentId: '1',
        line: { ...line, color: '#bc3764' },
        fill: { color: null, themed: false },
        box: { x: 0, y: 0, width: 400, height: 300 },
        paths: [square(300, false)],
      }),
      shape('3', { parentId: '1', kind: 'group', box: { x: 0, y: 0, width: 60, height: 60 } }),
      shape('4', {
        parentId: '3',
        fill: { color: '#cd2264', themed: false },
        box: { x: 0, y: 0, width: 60, height: 60 },
        paths: [square(60, true)],
      }),
    ]
    const { board } = convert({ shapes: parts })
    expect(board.shapes).toHaveLength(2)
    expect(board.shapes[0]).toMatchObject({ type: 'frame', width: 400, height: 300 })
    expect(board.shapes[1]).toMatchObject({ x: 0, y: 0, width: 60, height: 60 })
    expect(JSON.stringify(board.shapes[1])).toContain('#cd2264')
    expect(board.shapes[0].group).toBeUndefined()
    const rule = connector('5', { parentId: '1', begin: { x: 0, y: 90 }, end: { x: 120, y: 90 } })
    const [frame, mark] = convert({ shapes: parts, connectors: [rule] }).board.shapes
    expect(frame.group).toBeDefined()
    expect(mark.group).toBe(frame.group)
  })

  it('leaves a placeholder for a picture that is too large, missing or in another format', () => {
    const { board, notes } = convert(
      {
        shapes: [
          shape('1', { kind: 'image', image }),
          shape('2', { kind: 'image', image: null, text: 'Logo' }),
          shape('3', { kind: 'image', image: { bytes: PNG, mime: 'image/emf' } }),
        ],
      },
      { maxImageBytes: 10 },
    )
    expect(types(board.shapes)).toEqual(['rectangle', 'rectangle', 'rectangle'])
    expect(board.shapes[1]).toMatchObject({ text: 'Logo' })
    expect(notes).toEqual([{ kind: 'pictures', count: 3 }])
  })

  it('draws a metafile as the outlines it holds, with its words kept where Visio wrote them', () => {
    const bytes = emf([brush(1, 0xd59600), select(1), rectangle(0, 0, 100, 50), select(NO_PEN)])
    const metafile = { bytes, mime: 'image/emf' }
    const { board, notes } = convert({
      shapes: [
        shape('1', {
          kind: 'image',
          image: metafile,
          box: { x: 0, y: 0, width: 200, height: 100 },
        }),
        shape('2', {
          kind: 'image',
          image: metafile,
          text: 'wan',
          textStyle: { ...style, vertical: 'top' },
          box: { x: 0, y: 200, width: 200, height: 100 },
          textBox: { x: 0, y: 210, width: 200, height: 0 },
        }),
      ],
    })
    expect(notes).toEqual([])
    expect(board.shapes[0]).toMatchObject({
      type: 'rectangle',
      width: 200,
      height: 100,
      color: '#0096d5',
      stroke: '#000000',
      strokeWidth: 2,
      outline: [{ d: 'M0 0L1 0L1 0.5L0 0.5Z', fill: '#0096d5', stroke: '#000000' }],
    })
    expect(board.shapes.slice(1)).toMatchObject([
      { type: 'rectangle', text: '', y: 200 },
      { type: 'text', text: 'wan', y: 210 },
    ])
    expect(board.shapes[1].group).toBe(board.shapes[2].group)
  })

  it('leaves a placeholder for a metafile with more outlines than an object holds', () => {
    const many = Array.from({ length: 201 }, (_, index) => rectangle(index, 0, index + 1, 10))
    const { board, notes } = convert({
      shapes: [shape('1', { kind: 'image', image: { bytes: emf(many, 400), mime: 'image/emf' } })],
    })
    expect(board.shapes[0]).not.toHaveProperty('outline')
    expect(notes).toEqual([{ kind: 'pictures', count: 1 }])
  })

  it('lists the metafiles it can only leave a box for, and shows them once they are drawn', () => {
    const many = Array.from({ length: 201 }, (_, index) => rectangle(index, 0, index + 1, 10))
    const simple = emf([brush(1, 0xd59600), select(1), rectangle(0, 0, 100, 50), select(NO_PEN)])
    const document: VisioDocument = {
      backgrounds: [],
      warnings: [],
      pages: [
        page({
          shapes: [
            shape('1', { kind: 'image', image: { bytes: emf(many, 400), mime: 'image/emf' } }),
            shape('2', { kind: 'image', image: { bytes: simple, mime: 'image/emf' } }),
            shape('3', { kind: 'image', image: { bytes: PNG, mime: 'image/png' } }),
            shape('4', {
              kind: 'image',
              visible: false,
              image: { bytes: emf(many, 400), mime: 'image/emf' },
            }),
            // a part of a stencil shape is drawn with the shape, not as a picture
            shape('5', { masterName: 'Server', kind: 'group' }),
            shape('6', {
              parentId: '5',
              kind: 'image',
              image: { bytes: emf(many, 400), mime: 'image/emf' },
            }),
          ],
        }),
      ],
    }
    document.backgrounds = [
      page({
        id: 'bg',
        shapes: [
          shape('9', { kind: 'image', image: { bytes: emf(many, 400), mime: 'image/emf' } }),
        ],
      }),
    ]
    const undrawn = undrawnPictures(document)
    expect(undrawn).toMatchObject([
      { page: 0, background: false, id: '1', mime: 'image/emf', width: 120, height: 80 },
      { page: 0, background: true, id: '9' },
    ])
    const before = visioToBoard(document, { title: 'Drawing' }).board.pages[0].shapes[0]
    expect(before.type).toBe('rectangle')
    document.pages[0].shapes[0].image = { bytes: PNG, mime: 'image/png' }
    const { board } = visioToBoard(document, { title: 'Drawing' })
    expect(board.pages[0].shapes[0]).toMatchObject({ type: 'image', width: 120, height: 80 })
  })

  it('stops embedding once the pictures would outgrow a board file', () => {
    const { board, notes } = convert(
      { shapes: [shape('1', { kind: 'image', image }), shape('2', { kind: 'image', image })] },
      { maxTotalImageBytes: 150 },
    )
    expect(types(board.shapes)).toEqual(['image', 'rectangle'])
    expect(notes).toEqual([{ kind: 'pictures', count: 1 }])
  })
})

describe('visioToBoard looks', () => {
  const gradient = {
    kind: 'radial' as const,
    cx: 0,
    cy: 0,
    stops: [
      { offset: 0, color: '#ffffff' },
      { offset: 1, color: '#c0c0c0' },
    ],
  }
  const part = (x: number): VisioShape['paths'] => [
    {
      filled: true,
      stroked: true,
      segments: [['M', x, 0], ['L', x + 10, 0], ['L', x + 10, 10], ['Z']],
    },
  ]

  it('keeps bold and italic letters, dashed lines and a fill that shows through', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          text: 'Zone',
          textStyle: { ...style, bold: true, italic: true },
          fill: { color: '#d9d9d9', themed: false, opacity: 0.6 },
          line: { ...line, dash: 'dash' },
        }),
        shape('2', { text: 'Plain', box: { x: 0, y: 200, width: 120, height: 80 } }),
      ],
    })
    expect(board.shapes[0]).toMatchObject({
      bold: true,
      italic: true,
      dash: 'dash',
      fillOpacity: 0.6,
      color: '#d9d9d9',
    })
    for (const key of ['bold', 'italic', 'dash', 'fillOpacity', 'gradient'])
      expect(board.shapes[1]).not.toHaveProperty(key)
  })

  it('keeps the colour of a fill nothing shows of, and reads words on it as on no fill', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          text: 'Zone',
          textStyle: { ...style, color: '#ffffff' },
          fill: { color: '#1f3864', themed: false, opacity: 0, gradient },
        }),
      ],
    })
    expect(board.shapes[0]).toMatchObject({ color: '#1f3864', fillOpacity: 0, gradient })
    expect(board.shapes[0]).not.toHaveProperty('noFill')
    // white words on the page, not on the dark fill that does not show
    expect(board.shapes[0]).not.toMatchObject({ textColor: '#ffffff' })
  })

  it('keeps a clear fill on the stroked parts of a drawing', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'unknown',
          paths: [...part(0), ...part(20)],
          fill: { color: '#1f3864', themed: false, opacity: 0 },
        }),
      ],
    })
    expect(board.shapes[0]).toMatchObject({ color: '#1f3864', fillOpacity: 0 })
    expect(board.shapes[0]).toHaveProperty('outline')
  })

  it('writes lines of one size apart when they differ in weight, and leaves one line whole', () => {
    const run = (text: string, bold: boolean) => ({
      text,
      size: 10,
      bold,
      italic: false,
      color: '#000000',
    })
    const { board } = convert({
      shapes: [
        shape('1', {
          text: 'Name\nmodel',
          textStyle: { ...style, size: 10, bold: true },
          textRuns: [run('Name\n', true), run('model', false)],
        }),
        shape('2', {
          text: 'Name model',
          textStyle: { ...style, size: 10, bold: true },
          textRuns: [run('Name ', true), run('model', false)],
          box: { x: 0, y: 200, width: 120, height: 80 },
        }),
      ],
    })
    const words = board.shapes.filter((item) => item.type === 'text')
    expect(words).toMatchObject([{ text: 'Name', bold: true }, { text: 'model' }])
    expect(words[1]).not.toHaveProperty('bold')
    expect(board.shapes.at(-1)).toMatchObject({ type: 'rectangle', text: 'Name model', bold: true })
  })

  it('keeps a gradient on the object when every part runs through the same one', () => {
    const fill = { color: '#ffffff', themed: false, gradient }
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'group',
          masterName: 'Rack',
          fill: { color: null, themed: false },
          line: { ...line, color: null },
        }),
        shape('2', { parentId: '1', kind: 'unknown', paths: part(0), fill }),
        shape('3', { parentId: '1', kind: 'unknown', paths: part(10), fill }),
      ],
    })
    expect(board.shapes).toHaveLength(1)
    expect(board.shapes[0]).toMatchObject({ gradient })
    const [drawn] = board.shapes
    expect(drawn.type === 'rectangle' && drawn.outline?.some((piece) => piece.gradient)).toBe(false)
  })

  it('keeps a gradient or a see-through fill on the one part that has it', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'group',
          masterName: 'Rack',
          fill: { color: null, themed: false },
          line: { ...line, color: null },
        }),
        shape('2', {
          parentId: '1',
          kind: 'unknown',
          paths: part(0),
          fill: { color: '#ffffff', themed: false, gradient },
        }),
        shape('3', {
          parentId: '1',
          kind: 'unknown',
          paths: part(10),
          fill: { color: '#ff0000', themed: false, opacity: 0.5 },
        }),
      ],
    })
    expect(board.shapes).toHaveLength(1)
    expect(board.shapes[0]).not.toHaveProperty('gradient')
    expect(board.shapes[0]).toMatchObject({
      outline: [
        { fill: '#ffffff', gradient },
        { fill: '#ff0000', opacity: 0.5 },
      ],
    })
  })

  it('draws a metafile inside a stencil along with the stencil', () => {
    const bytes = emf([brush(1, 0xd59600), select(1), rectangle(0, 0, 100, 50), select(NO_PEN)])
    const { board, notes } = convert({
      shapes: [
        shape('1', {
          kind: 'group',
          masterName: 'Card',
          fill: { color: null, themed: false },
          line: { ...line, color: null },
          box: { x: 0, y: 0, width: 40, height: 10 },
        }),
        shape('2', {
          parentId: '1',
          kind: 'unknown',
          paths: part(0),
          fill: { color: '#ffffcc', themed: false },
        }),
        shape('3', {
          parentId: '1',
          kind: 'image',
          image: { bytes, mime: 'image/emf' },
          box: { x: 20, y: 0, width: 20, height: 10 },
        }),
      ],
    })
    expect(notes).toEqual([])
    expect(board.shapes).toHaveLength(1)
    expect(board.shapes[0]).toMatchObject({
      x: 0,
      width: 40,
      outline: [{ fill: '#ffffcc' }, { d: 'M0.5 0L1 0L1 0.5L0.5 0.5Z', fill: '#0096d5' }],
    })
  })

  it('draws an arrow with the head and dash its line has', () => {
    const { board } = convert({
      connectors: [
        connector('1', { endHead: 'triangle', line: { ...line, dash: 'dot' } }),
        connector('2', {
          begin: { x: 0, y: 100 },
          end: { x: 100, y: 100 },
          beginArrow: true,
          endArrow: false,
          beginHead: 'diamond',
        }),
        connector('3', { begin: { x: 0, y: 200 }, end: { x: 100, y: 200 }, endHead: 'open' }),
      ],
    })
    const arrows = board.shapes.filter((item): item is ArrowShape => item.type === 'arrow')
    expect(arrows[0]).toMatchObject({ head: 'triangle', dash: 'dot' })
    expect(arrows[1]).toMatchObject({ head: 'diamond' })
    expect(arrows[2]).not.toHaveProperty('head')
    expect(arrows[2]).not.toHaveProperty('dash')
  })

  it('gives each end of an arrow the head it has', () => {
    const both = { beginArrow: true, endArrow: true }
    const { board } = convert({
      connectors: [
        connector('1', { ...both, beginHead: 'triangle', endHead: 'open' }),
        connector('2', { ...both, beginHead: 'open', endHead: 'oval' }),
        connector('3', { endHead: 'open', beginHead: 'triangle' }),
      ],
    })
    const arrows = board.shapes.filter((item): item is ArrowShape => item.type === 'arrow')
    expect(lineEnds(arrows[0])).toEqual({ start: 'triangle', end: 'open' })
    expect(lineEnds(arrows[1])).toEqual({ start: 'open', end: 'oval' })
    expect(lineEnds(arrows[2])).toEqual({ start: 'none', end: 'open' })
  })

  it('draws a turned metafile inside a stencil where the turn puts it', () => {
    const bytes = emf([brush(1, 0xd59600), select(1), rectangle(0, 0, 100, 50), select(NO_PEN)])
    const { board } = convert({
      shapes: [
        shape('1', {
          kind: 'group',
          masterName: 'Card',
          fill: { color: null, themed: false },
          line: { ...line, color: null },
          box: { x: 0, y: 0, width: 40, height: 40 },
        }),
        shape('3', {
          parentId: '1',
          kind: 'unknown',
          paths: part(0),
          fill: { color: '#ffffcc', themed: false },
        }),
        shape('2', {
          parentId: '1',
          kind: 'image',
          image: { bytes, mime: 'image/emf' },
          rotation: 90,
          box: { x: 0, y: 10, width: 40, height: 20 },
        }),
      ],
    })
    expect(board.shapes).toHaveLength(1)
    expect(board.shapes[0]).toMatchObject({ x: 0, y: 0, width: 30, height: 40 })
    const [drawn] = board.shapes
    const icon = drawn.type === 'rectangle' ? drawn.outline?.[1] : undefined
    expect(icon?.fill).toBe('#0096d5')
    const xs = (icon?.d.match(/-?[\d.]+/g) ?? []).map(Number).filter((_, i) => i % 2 === 0)
    expect(Math.min(...xs)).toBeCloseTo(2 / 3, 2)
    expect(Math.max(...xs)).toBe(1)
  })

  it('keeps bold and italic on words lifted off a shape a line crosses', () => {
    const { board } = convert({
      shapes: [
        shape('1', {
          text: 'Crossed label',
          textStyle: { ...style, bold: true, italic: true },
          box: { x: 0, y: 0, width: 200, height: 80 },
        }),
      ],
      connectors: [connector('2', { begin: { x: -50, y: 40 }, end: { x: 250, y: 40 } })],
    })
    const words = board.shapes.find((item) => 'text' in item && item.text === 'Crossed label')
    expect(words).toMatchObject({ bold: true, italic: true })
  })
})

describe('visioToBoard pages and limits', () => {
  it('gives every page its own line jumps, and leaves a line the jump it has', () => {
    const { pages } = convert({
      pages: [
        page({
          lineJumps: { style: 'arc' },
          connectors: [connector('1'), connector('2', { jump: 'gap' })],
        }),
        page({ id: '1', name: 'Page-2', connectors: [connector('3')] }),
        page({
          id: '2',
          name: 'Page-3',
          lineJumps: { style: 'square' },
          connectors: [connector('4')],
        }),
      ],
    })
    expect(pages.map((item) => item.lineJumps)).toEqual([
      { style: 'arc' },
      undefined,
      { style: 'square' },
    ])
    expect(pages.map((item) => arrows(item.shapes).map((arrow) => arrow.jump))).toEqual([
      [undefined, 'gap'],
      [undefined],
      [undefined],
    ])
  })

  it("marks the lines of a background whose line jumps are not the page's", () => {
    const { pages } = convert({
      pages: [
        page({ lineJumps: { style: 'arc' }, backgroundPageId: '8', connectors: [connector('1')] }),
        page({ id: '1', backgroundPageId: '9', connectors: [connector('1')] }),
        page({ id: '2', lineJumps: { style: 'square' }, backgroundPageId: '9' }),
      ],
      backgrounds: [
        page({ id: '8', connectors: [connector('1')] }),
        page({ id: '9', lineJumps: { style: 'square' }, connectors: [connector('1')] }),
      ],
    })
    // one on a background without line jumps never hops; one in another style hops in that
    expect(pages.map((item) => arrows(item.shapes).map((arrow) => arrow.jump))).toEqual([
      ['never', undefined],
      ['square', undefined],
      [undefined],
    ])
  })

  it('makes every page a page of the board, backgrounds under their page', () => {
    const { pages } = convert({
      pages: [
        page({
          id: '0',
          name: 'Overview',
          width: 1000,
          height: 700,
          backgroundPageId: '9',
          shapes: [shape('1', { text: 'One' })],
        }),
        page({
          id: '1',
          name: 'Detail',
          width: 500,
          height: 400,
          shapes: [shape('1', { text: 'Two' })],
        }),
      ],
      backgrounds: [page({ id: '9', name: 'Border', shapes: [shape('1', { text: 'Logo' })] })],
    })
    expect(pages).toMatchObject([
      {
        name: 'Overview',
        size: { width: 1000, height: 700 },
        shapes: [
          { text: 'Logo', x: 0, y: 0 },
          { text: 'One', x: 0, y: 0 },
        ],
      },
      // from its own corner, not beside the page before it
      { name: 'Detail', size: { width: 500, height: 400 }, shapes: [{ text: 'Two', x: 0, y: 0 }] },
    ])
    expect(pages.map((item) => item.shapes.length)).toEqual([2, 1])
    expect(types(pages.flatMap((item) => item.shapes))).toEqual([
      'rectangle',
      'rectangle',
      'rectangle',
    ])
    const ids = [...pages, ...pages.flatMap((item) => item.shapes)].map((item) => item.id)
    expect(new Set(ids).size).toBe(5)
  })

  it('gives an empty drawing one empty page', () => {
    const { pages, notes } = convert({ pages: [] })
    expect(pages).toHaveLength(1)
    expect(pages[0].shapes).toEqual([])
    expect(pages[0]).not.toHaveProperty('size')
    expect(notes).toEqual([])
  })

  it('draws a single page as one page, without a frame', () => {
    const { board, pages } = convert({ shapes: [shape('1')] })
    expect(pages).toHaveLength(1)
    expect(board).toMatchObject({ name: 'Page-1', size: { width: 816, height: 1056 } })
    expect(types(board.shapes)).toEqual(['rectangle'])
  })

  it('cuts off at the object cap and says so', () => {
    const many = Array.from({ length: 30 }, (_, index) => shape(String(index)))
    const { board, notes } = convert(
      { shapes: many, connectors: [connector('c', { beginShapeId: '0', endShapeId: '29' })] },
      { maxShapes: 20 },
    )
    expect(board.shapes).toHaveLength(20)
    expect(notes).toEqual([{ kind: 'truncated', count: 11 }])
  })

  it('never goes past 5000 objects', () => {
    const many = Array.from({ length: 5200 }, (_, index) => shape(String(index)))
    const { board, notes } = convert({ shapes: many }, { maxShapes: 9000 })
    expect(board.shapes).toHaveLength(5000)
    expect(notes).toEqual([{ kind: 'truncated', count: 200 }])
  })

  it('holds that many objects on every page', () => {
    const many = (count: number) => Array.from({ length: count }, (_, index) => shape(`${index}`))
    const { pages, notes } = convert(
      { pages: [page({ shapes: many(30) }), page({ id: '1', shapes: many(25) })] },
      { maxShapes: 20 },
    )
    expect(pages.map((item) => item.shapes.length)).toEqual([20, 20])
    expect(notes).toEqual([{ kind: 'truncated', count: 15 }])
  })

  it('never goes past 200 pages', () => {
    const { pages, notes } = convert({
      pages: Array.from({ length: 203 }, (_, index) =>
        page({ id: String(index), name: `Page-${index + 1}`, shapes: [shape('1')] }),
      ),
    })
    expect(pages).toHaveLength(200)
    expect(pages.at(-1)).toMatchObject({ name: 'Page-200' })
    expect(notes).toEqual([{ kind: 'truncated', count: 3 }])
  })

  it('leaves out what lies past the board coordinates', () => {
    const { board, pages, notes } = convert({
      pages: [
        page({
          shapes: [shape('1'), shape('2', { box: { x: 2e7, y: 0, width: 10, height: 10 } })],
        }),
        page({ id: '1', width: 2e7, shapes: [shape('1'), shape('2')] }),
      ],
    })
    // a page too wide for a board is left out whole
    expect(pages).toHaveLength(1)
    expect(types(board.shapes)).toEqual(['rectangle'])
    expect(notes).toEqual([{ kind: 'truncated', count: 3 }])
  })

  it('reports what the reader could not read', () => {
    const { notes } = convert({
      pages: [page()],
      warnings: [
        { code: 'page-unreadable', message: '' },
        { code: 'shapes-truncated', message: '' },
        { code: 'image-skipped', message: '' },
        { code: 'duplicate-shape-id', message: '' },
      ],
    })
    expect(notes).toEqual([
      { kind: 'truncated', count: 1 },
      { kind: 'pages', count: 1 },
    ])
  })
})

describe('visioToBoard under the object cap', () => {
  const row = (count: number, text: string) =>
    Array.from({ length: count }, (_, index) =>
      shape(String(index + 1), {
        text: `${text} ${index + 1}`,
        box: { x: index * 150, y: 0, width: 120, height: 80 },
      }),
    )
  const texts = (shapes: Shape[]) => shapes.map((item) => ('text' in item ? item.text : item.type))

  it('cuts the background before the page content, and keeps it underneath', () => {
    const { board, notes } = convert(
      {
        pages: [
          page({
            backgroundPageId: '9',
            shapes: row(6, 'own'),
            connectors: [connector('c', { beginShapeId: '1', endShapeId: '2' })],
          }),
        ],
        backgrounds: [page({ id: '9', shapes: row(30, 'back') })],
      },
      { maxShapes: 10 },
    )
    expect(texts(board.shapes)).toEqual([
      'back 1',
      'back 2',
      'back 3',
      'own 1',
      'own 2',
      'own 3',
      'own 4',
      'own 5',
      'own 6',
      'arrow',
    ])
    expect(arrows(board.shapes)[0]).toMatchObject({
      from: board.shapes[3].id,
      to: board.shapes[4].id,
    })
    expect(notes).toEqual([{ kind: 'truncated', count: 27 }])
  })

  it('gives every page its own content before any background', () => {
    const { pages } = convert(
      {
        pages: [
          page({ id: '0', backgroundPageId: '9', shapes: row(3, 'first') }),
          page({ id: '1', backgroundPageId: '9', shapes: row(3, 'second') }),
        ],
        backgrounds: [page({ id: '9', shapes: row(30, 'back') })],
      },
      { maxShapes: 4 },
    )
    expect(pages.map((item) => texts(item.shapes))).toEqual([
      ['back 1', 'first 1', 'first 2', 'first 3'],
      ['back 1', 'second 1', 'second 2', 'second 3'],
    ])
  })

  it('cuts the farther background before the nearer one', () => {
    const { board } = convert(
      {
        pages: [page({ backgroundPageId: '8', shapes: row(2, 'own') })],
        backgrounds: [
          page({ id: '8', backgroundPageId: '9', shapes: row(3, 'near') }),
          page({ id: '9', shapes: row(3, 'far') }),
        ],
      },
      { maxShapes: 6 },
    )
    expect(texts(board.shapes)).toEqual(['far 1', 'near 1', 'near 2', 'near 3', 'own 1', 'own 2'])
  })

  it('keeps connectors between surviving shapes ahead of ones left with a loose end', () => {
    const { board, notes } = convert(
      {
        shapes: row(6, 'node'),
        connectors: [
          connector('a', { beginShapeId: '5', endShapeId: '6', text: 'cut' }),
          connector('b', { beginShapeId: '1', endShapeId: '2', text: 'kept' }),
          connector('c', { beginShapeId: '2', endShapeId: '6', text: 'loose' }),
          connector('d', { beginShapeId: '2', endShapeId: '3', text: 'also kept' }),
        ],
      },
      { maxShapes: 6 },
    )
    expect(texts(board.shapes).slice(0, 4)).toEqual(['node 1', 'node 2', 'node 3', 'node 4'])
    expect(arrows(board.shapes).map((arrow) => arrow.label)).toEqual(['kept', 'also kept'])
    expect(arrows(board.shapes).every((arrow) => arrow.from && arrow.to)).toBe(true)
    expect(notes).toEqual([{ kind: 'truncated', count: 4 }])
  })
})

describe('visioToBoard on values a board cannot hold', () => {
  it('leaves out a connector whose attached end is routed past the board coordinates', () => {
    const edge = { x: 1e7 - 5, y: 0, width: 120, height: 80 }
    const { board, notes } = convert({
      shapes: [shape('1', { box: { ...edge, y: 400 } }), shape('2', { box: edge })],
      connectors: [connector('3', { beginShapeId: '1', endShapeId: '2' })],
    })
    expect(types(board.shapes)).toEqual(['rectangle', 'rectangle'])
    expect(notes).toEqual([{ kind: 'truncated', count: 1 }])
  })

  it('leaves a placeholder for an empty picture', () => {
    const { board, notes } = convert({
      shapes: [
        shape('1', { kind: 'image', image: { bytes: new Uint8Array(0), mime: 'image/png' } }),
      ],
    })
    expect(types(board.shapes)).toEqual(['rectangle'])
    expect(notes).toEqual([{ kind: 'pictures', count: 1 }])
  })

  it('never embeds a picture longer than a board image may be', () => {
    const { board, notes } = convert(
      {
        shapes: [
          shape('1', {
            kind: 'image',
            image: { bytes: new Uint8Array(9_500_000), mime: 'image/png' },
          }),
        ],
      },
      { maxImageBytes: 64 * 1024 * 1024, maxTotalImageBytes: 64 * 1024 * 1024 },
    )
    expect(types(board.shapes)).toEqual(['rectangle'])
    expect(notes).toEqual([{ kind: 'pictures', count: 1 }])
  })

  it('stays a valid board whatever the drawing holds', () => {
    const bad = [NaN, Infinity, -Infinity, 0, -5, 1e9, -1e9, 1e-9, 3e7]
    const numbers = [
      ...bad,
      40,
      75,
      90,
      120,
      210,
      300,
      500,
      640,
      40,
      75,
      90,
      120,
      210,
      300,
      500,
      640,
    ]
    const strings = [
      '',
      ' ',
      'x'.repeat(30000),
      '\u0000\ud800',
      '#12',
      'red',
      '#GGGGGG',
      '#abcdef12',
    ]
    const mimes = [
      'image/bmp',
      'image/tiff',
      'image/emf',
      'image/svg+xml',
      'image/png',
      '',
      'text/html',
    ]
    const kinds: VisioShapeKind[] = [
      'rectangle',
      'roundedRectangle',
      'ellipse',
      'diamond',
      'terminator',
      'parallelogram',
      'document',
      'cylinder',
      'hexagon',
      'triangle',
      'cloud',
      'swimlane',
      'container',
      'text',
      'image',
      'group',
      'unknown',
    ]
    let seed = 7
    const pick = <T>(values: T[]): T => {
      seed = (seed * 1103515245 + 12345) % 2147483648
      return values[Math.floor(seed / 65536) % values.length]
    }
    const point = () => ({ x: pick(numbers), y: pick(numbers) })
    const odd = (index: number): VisioShape =>
      shape(pick(['', 'dup', String(index), 'x'.repeat(300)]), {
        kind: pick(kinds),
        name: pick(strings),
        masterName: pick([null, ...strings, 'Server', 'Database']),
        parentId: pick([null, null, null, null, null, null, 'dup', String(index - 1), 'missing']),
        box: { x: pick(numbers), y: pick(numbers), width: pick(numbers), height: pick(numbers) },
        rotation: pick(numbers),
        flipX: pick([true, false]),
        flipY: pick([true, false]),
        text: pick(strings),
        textStyle: {
          ...style,
          size: pick(numbers),
          align: pick(['left', 'center', 'right', 'justify']),
        },
        fill: { color: pick([null, ...strings, '#336699']), themed: false },
        line: { ...line, color: pick([null, ...strings]) },
        container: pick([null, { header: pick(strings) }]),
        visible: pick([true, true, true, true, true, true, false]),
        ...(index % 9 === 0 ? { kind: 'swimlane' as const, parentId: null, visible: true } : {}),
        image: pick([
          null,
          { bytes: new Uint8Array(0), mime: 'image/png' },
          { bytes: PNG, mime: pick(mimes) },
          { bytes: new Uint8Array(40), mime: 'image/png' },
        ]),
      })
    const wire = (index: number): VisioConnector => {
      const points = Array.from({ length: pick([0, 1, 2, 70, 13000]) }, point)
      return connector(pick(['', 'dup', `c${index}`]), {
        begin: point(),
        end: point(),
        points,
        beginShapeId: pick([null, 'dup', String(index), 'missing', '']),
        endShapeId: pick([null, 'dup', String(index + 1), 'missing', '']),
        routing: pick(['straight', 'rightAngle', 'curved']),
        beginArrow: pick([true, false]),
        endArrow: pick([true, false]),
        text: pick(strings),
        line: { ...line, color: pick([null, ...strings]) },
        parentId: pick([null, 'dup', 'missing']),
      })
    }
    const odds = (id: string, over: Partial<VisioPage> = {}) =>
      page({
        id,
        name: pick(strings),
        width: pick(numbers),
        height: pick(numbers),
        shapes: Array.from({ length: 120 }, (_, index) => odd(index)),
        connectors: Array.from({ length: 40 }, (_, index) => wire(index)),
        ...over,
      })
    const seen = new Set<string>()
    for (let round = 0; round < 12; round++) {
      const document: VisioDocument = {
        pages: [
          odds('0', { backgroundPageId: 'b', width: 800, height: 600 }),
          odds('1', { backgroundPageId: 'gone' }),
          odds('1'),
          odds(''),
        ],
        backgrounds: [odds('b', { backgroundPageId: 'b' })],
        warnings: [],
      }
      const result = visioToBoard(document, {
        title: 'T'.repeat(500),
        maxShapes: pick([5, 300, 9000]),
      })
      expect(boardSchema.safeParse(result.board).success, `round ${round}`).toBe(true)
      expect(result.board.title).toHaveLength(200)
      for (const item of result.board.pages.flatMap((held) => held.shapes)) seen.add(item.type)
      expect(result.notes.every((note) => note.count > 0)).toBe(true)
    }
    expect([...seen].sort()).toEqual(
      expect.arrayContaining([
        'arrow',
        'ellipse',
        'frame',
        'image',
        'lane',
        'pen',
        'rectangle',
        'text',
      ]),
    )
  })
})

describe('a .vsdx read and converted', () => {
  const path = (rows: [number, number][]) =>
    geometry(rows.map(([X, Y], index) => [index === 0 ? 'MoveTo' : 'LineTo', { X, Y }]))
  const dynamic = (id: number, from: [number, number], to: [number, number], text?: string) => {
    const width = to[0] - from[0]
    const height = to[1] - from[1]
    return xmlShape({
      id,
      attrs: { Master: 3 },
      cells: {
        PinX: from[0] + width / 2,
        PinY: from[1] + height / 2,
        Width: width,
        Height: height,
        LocPinX: width / 2,
        LocPinY: height / 2,
        BeginX: from[0],
        BeginY: from[1],
        EndX: to[0],
        EndY: to[1],
        EndArrow: 4,
      },
      body: path([
        [0, 0],
        [width, 0],
        [width, height],
      ]),
      text,
    })
  }

  it('becomes a valid board with attached arrows', async () => {
    const bytes = await buildVsdx({
      masters: [
        { id: 1, nameU: 'Decision', shapes: [box(5, 1, 0.5, 2, 1)] },
        { id: 2, nameU: 'Start/End', shapes: [box(5, 1, 0.5, 2, 1)] },
        { id: 3, nameU: 'Dynamic connector', shapes: [xmlShape({ id: 5, cells: { ObjType: 2 } })] },
      ],
      media: { 'image1.png': PNG },
      pages: [
        {
          name: 'Flow',
          rels: [imageRel('rIdImg', '../media/image1.png')],
          shapes: [
            box(1, 2, 9, 2, 1, { attrs: { Master: 2 }, text: 'Start' }),
            box(2, 6, 7, 2, 1, {
              attrs: { Master: 1 },
              text: 'OK?',
              cells: { FillForegnd: '#FFE699' },
            }),
            dynamic(3, [3, 9], [6, 7.5], 'go'),
            xmlShape({
              id: 4,
              type: 'Foreign',
              cells: { PinX: 2, PinY: 5, Width: 1, Height: 1 },
              body: '<ForeignData ForeignType="Bitmap"><Rel r:id="rIdImg"/></ForeignData>',
            }),
          ],
          connects: [connect(3, 'BeginX', 1), connect(3, 'EndX', 2)],
        },
        { name: 'Notes', shapes: [box(1, 2, 9, 2, 1, { text: 'Later' })] },
      ],
    })
    const { board, notes } = visioToBoard(await readVsdx(bytes), { title: 'flow' })
    expect(boardSchema.parse(board)).toEqual(board)
    expect(notes).toEqual([])
    expect(board.pages.map((held) => held.name)).toEqual(['Flow', 'Notes'])
    expect(board.pages.map((held) => types(held.shapes))).toEqual([
      ['terminator', 'diamond', 'arrow', 'image'],
      ['rectangle'],
    ])
    const [start, decision, arrow] = board.pages[0].shapes
    expect(start).toMatchObject({ text: 'Start' })
    expect(decision).toMatchObject({ text: 'OK?', color: '#ffe699' })
    expect(arrow).toMatchObject({
      from: start.id,
      to: decision.id,
      route: 'elbow',
      axis: 'horizontal',
      label: 'go',
    })
  })
  describe('pictures that state more pixels than an import decodes', () => {
    // a PNG header alone states the size, as a small file can
    const stated = (width: number, height: number) => {
      const bytes = new Uint8Array(64)
      const view = new DataView(bytes.buffer)
      view.setUint32(0, 0x89504e47)
      view.setUint32(16, width)
      view.setUint32(20, height)
      return bytes
    }
    const shown = (bytes: Uint8Array, count: number, same = false) => ({
      shapes: Array.from({ length: count }, (_, at) =>
        shape(String(at + 1), {
          kind: 'image',
          image: {
            bytes,
            mime: 'image/png',
            crop: { left: 0, top: 0, width: same ? 0.5 : (at + 1) / (count + 1), height: 0.5 },
          },
        }),
      ),
    })
    const fitting = () => {
      const count = { fitted: 0 }
      return { count, fitPicture: () => (count.fitted++, undefined) }
    }

    it('leaves out a picture too large to decode', () => {
      const { count, fitPicture } = fitting()
      const { notes } = convert(shown(stated(20000, 16000), 3), { fitPicture })
      expect(count.fitted).toBe(0)
      expect(notes).toEqual([{ kind: 'pictures', count: 3 }])
    })

    it('stops decoding once the drawing has stated more than its share', () => {
      const { count, fitPicture } = fitting()
      // 81 million pixels each: 53 of them come to just under four times 2^30
      const { notes } = convert(shown(stated(9000, 9000), 60), { fitPicture })
      expect(count.fitted).toBe(53)
      expect(notes).toEqual([{ kind: 'pictures', count: 7 }])
    })

    it('decodes a picture shown the same way many times once', () => {
      const { count, fitPicture } = fitting()
      const { notes } = convert(shown(stated(9000, 9000), 60, true), { fitPicture })
      expect(count.fitted).toBe(1)
      expect(notes).toEqual([])
    })

    it('fits a hundred photographs of twelve million pixels', () => {
      const { count, fitPicture } = fitting()
      convert(shown(stated(4000, 3000), 100), { fitPicture })
      expect(count.fitted).toBe(100)
    })
  })
})
