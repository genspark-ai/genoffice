import { describe, expect, it } from 'vitest'
import { readVsdx, type VisioShape } from '../src/index'
import {
  box,
  buildVsdx,
  cells,
  buildParts,
  DEFAULT_STYLES,
  geometry,
  imageRel,
  PNG,
  rectangle,
  shape,
  THEME,
  zipParts,
  type DrawingSpec,
} from './fixture'

async function shapesOf(spec: DrawingSpec): Promise<VisioShape[]> {
  return (await readVsdx(await buildVsdx(spec))).pages[0].shapes
}

const byId = (shapes: VisioShape[], id: string): VisioShape => {
  const found = shapes.find((s) => s.id === id)
  if (!found) throw new Error(`no shape ${id}`)
  return found
}

describe('page and box geometry', () => {
  it('converts inches to px and flips Y to a top-left origin', async () => {
    const doc = await readVsdx(await buildVsdx({ pages: [{ shapes: [box(1, 2, 9)] }] }))
    const page = doc.pages[0]
    expect(page).toMatchObject({ name: 'Page-1', width: 816, height: 1056 })
    expect(page.shapes[0].box).toEqual({ x: 96, y: 144, width: 192, height: 96 })
    expect(page.shapes[0]).toMatchObject({ rotation: 0, flipX: false, flipY: false })
    expect(doc.warnings).toEqual([])
  })

  it('applies the drawing scale to positions and sizes', async () => {
    const doc = await readVsdx(
      await buildVsdx({
        pages: [
          {
            cells: { PageWidth: 85, PageHeight: 110, PageScale: 1, DrawingScale: 10 },
            shapes: [box(1, 20, 90, 20, 10)],
          },
        ],
      }),
    )
    expect(doc.pages[0]).toMatchObject({ width: 816, height: 1056 })
    expect(doc.pages[0].shapes[0].box).toEqual({ x: 96, y: 144, width: 192, height: 96 })
  })

  it('reports rotation clockwise and rotates about the pin', async () => {
    const shapes = await shapesOf({
      pages: [
        {
          shapes: [
            box(1, 2, 9, 2, 1, { cells: { Angle: -Math.PI / 6 } }),
            box(2, 3, 3, 2, 1, { cells: { Angle: Math.PI / 2, LocPinX: 0, LocPinY: 0 } }),
          ],
        },
      ],
    })
    expect(shapes[0].rotation).toBeCloseTo(30, 3)
    expect(shapes[0].box).toEqual({ x: 96, y: 144, width: 192, height: 96 })
    expect(shapes[1].rotation).toBeCloseTo(270, 3)
    expect(shapes[1].box).toEqual({ x: 144, y: 624, width: 192, height: 96 })
  })

  it('pins the lower-left corner when the shape carries no LocPin', async () => {
    const shapes = await shapesOf({
      pages: [{ shapes: [shape({ id: 1, cells: { PinX: 2, PinY: 9, Width: '2', Height: '1' } })] }],
    })
    expect(shapes[0].box).toEqual({ x: 192, y: 96, width: 192, height: 96 })
  })

  it('resolves children through nested groups', async () => {
    const inner = shape({
      id: 3,
      type: 'Group',
      cells: { PinX: 3, PinY: 1, Width: 2, Height: 2 },
      children: [box(4, 0.5, 1.5, 1, 1)],
    })
    const shapes = await shapesOf({
      pages: [
        {
          shapes: [
            shape({
              id: 1,
              type: 'Group',
              cells: { PinX: 4, PinY: 6, Width: 4, Height: 2 },
              children: [box(2, 1, 0.5, 1, 1), inner],
            }),
          ],
        },
      ],
    })
    expect(shapes.map((s) => [s.id, s.kind, s.parentId])).toEqual([
      ['1', 'group', null],
      ['2', 'rectangle', '1'],
      ['3', 'group', '1'],
      ['4', 'rectangle', '3'],
    ])
    expect(byId(shapes, '1').box).toEqual({ x: 192, y: 384, width: 384, height: 192 })
    expect(byId(shapes, '2').box).toEqual({ x: 240, y: 480, width: 96, height: 96 })
    expect(byId(shapes, '3').box).toEqual({ x: 384, y: 384, width: 192, height: 192 })
    expect(byId(shapes, '4').box).toEqual({ x: 384, y: 384, width: 96, height: 96 })
  })

  it('carries a group rotation and flip down to its children', async () => {
    const group = (id: number, extra: Record<string, number>, child: string): string =>
      shape({
        id,
        type: 'Group',
        cells: { PinX: 4, PinY: 6, Width: 4, Height: 2, ...extra },
        children: [child],
      })
    const shapes = await shapesOf({
      pages: [
        {
          shapes: [
            group(1, { Angle: Math.PI / 2 }, box(2, 1, 0.5, 1, 1)),
            group(3, { FlipX: 1 }, box(4, 1, 0.5, 1, 1, { cells: { Angle: Math.PI / 6 } })),
          ],
        },
      ],
    })
    expect(byId(shapes, '2').rotation).toBeCloseTo(270, 3)
    expect(byId(shapes, '2').box).toEqual({ x: 384, y: 528, width: 96, height: 96 })
    expect(byId(shapes, '4')).toMatchObject({ flipX: true, flipY: false })
    expect(byId(shapes, '4').rotation).toBeCloseTo(30, 3)
    expect(byId(shapes, '4').box).toEqual({ x: 432, y: 480, width: 96, height: 96 })
  })

  it('never yields NaN or Infinity from malformed cells', async () => {
    const shapes = await shapesOf({
      pages: [
        {
          cells: { PageWidth: 'NaN', PageHeight: '-3', PageScale: 0, DrawingScale: 'x' },
          shapes: [
            shape({
              id: 1,
              cells: {
                PinX: '1e999',
                PinY: 'abc',
                Width: 'NaN',
                Height: '',
                Angle: 'Infinity',
                LocPinX: '-1e999',
                LineWeight: 'NaN',
                Rounding: 'oops',
              },
              body:
                geometry([
                  ['MoveTo', { X: 'NaN', Y: 0 }],
                  ['LineTo', { X: '1e999', Y: 'q' }],
                ]) +
                `<Section N="Character"><Row IX="0">${cells({ Size: 'NaN', Style: 'x' })}</Row></Section>`,
            }),
          ],
        },
      ],
    })
    const numbers = [
      ...Object.values(shapes[0].box),
      shapes[0].rotation,
      shapes[0].line.weight,
      shapes[0].rounding,
      shapes[0].textStyle.size,
    ]
    expect(numbers.every((n) => Number.isFinite(n))).toBe(true)
    const doc = await readVsdx(
      await buildVsdx({ pages: [{ cells: { PageWidth: 'NaN', PageHeight: -3 } }] }),
    )
    expect(doc.pages[0]).toMatchObject({ width: 816, height: 1056 })
  })
})

describe('inheritance', () => {
  const styleSheets =
    DEFAULT_STYLES +
    `<StyleSheet ID="3" NameU="Accent" LineStyle="0" FillStyle="0" TextStyle="0">${cells({
      LineColor: '#ff0000',
      LineWeight: 0.02,
      LinePattern: 2,
    })}</StyleSheet>` +
    `<StyleSheet ID="4" NameU="Fancy" LineStyle="3" FillStyle="0" TextStyle="0">${cells({
      FillForegnd: '#0000ff',
    })}<Section N="Character"><Row IX="0">${cells({ Style: 1, Color: '#00ff00' })}</Row></Section>` +
    `<Section N="Paragraph"><Row IX="0">${cells({ HorzAlign: 0 })}</Row></Section></StyleSheet>`

  const process = {
    id: 2,
    nameU: 'Process',
    shapes: [
      shape({
        id: 5,
        attrs: { LineStyle: 3, FillStyle: 4, TextStyle: 4 },
        cells: { Width: 1.5, Height: 1, LineWeight: 0.03 },
        body: rectangle(1.5, 1),
        text: 'Master text',
      }),
    ],
  }

  it('falls back from instance to master to stylesheet', async () => {
    const shapes = await shapesOf({
      styleSheets,
      masters: [process],
      pages: [
        {
          shapes: [
            shape({ id: 1, attrs: { Master: 2 }, cells: { PinX: 2, PinY: 9 } }),
            shape({
              id: 2,
              attrs: { Master: 2 },
              cells: {
                PinX: 5,
                PinY: 9,
                Width: 3,
                LocPinX: 1.5,
                FillForegnd: '#abcdef',
                LineWeight: 0.05,
              },
              text: 'Own text',
            }),
          ],
        },
      ],
    })
    const [inherited, overridden] = shapes
    expect(inherited).toMatchObject({
      masterName: 'Process',
      kind: 'rectangle',
      text: 'Master text',
      box: { x: 120, y: 144, width: 144, height: 96 },
      fill: { color: '#0000ff', themed: false },
      line: { color: '#ff0000', weight: 2.88, dash: 'dash', pattern: 2 },
      textStyle: { bold: true, italic: false, color: '#00ff00', align: 'left', size: 16 },
    })
    expect(overridden).toMatchObject({
      text: 'Own text',
      box: { x: 336, y: 144, width: 288, height: 96 },
      fill: { color: '#abcdef' },
      line: { color: '#ff0000', weight: 4.8 },
    })
  })

  it('uses the document default style when a shape names none', async () => {
    const [plain] = await shapesOf({ pages: [{ shapes: [box(1, 2, 9)] }] })
    expect(plain).toMatchObject({
      masterName: null,
      fill: { color: '#ffffff' },
      line: { color: '#000000', weight: 1, dash: 'solid' },
      textStyle: { size: 16, bold: false, color: '#000000', align: 'center' },
    })
  })

  it('matches sub-shapes by MasterShape and lets instance rows replace master rows', async () => {
    const master = {
      id: 7,
      nameU: 'Badge',
      shapes: [
        shape({
          id: 5,
          type: 'Group',
          cells: { Width: 2, Height: 2 },
          children: [
            shape({
              id: 6,
              cells: { PinX: 1, PinY: 1, Width: 2, Height: 2, FillForegnd: '#111111' },
              body: rectangle(2, 2),
              text: 'inner',
            }),
            shape({
              id: 7,
              cells: { PinX: 1, PinY: 1.5, Width: 1, Height: 1 },
              body: geometry([['Ellipse', { X: 0.5, Y: 0.5, A: 1, B: 0.5, C: 0.5, D: 1 }]]),
            }),
          ],
        }),
      ],
    }
    const shapes = await shapesOf({
      masters: [master],
      pages: [
        {
          shapes: [
            shape({
              id: 1,
              type: 'Group',
              attrs: { Master: 7 },
              cells: { PinX: 4, PinY: 6 },
              children: [
                shape({
                  id: 2,
                  attrs: { MasterShape: 6 },
                  body:
                    '<Section N="Geometry" IX="0"><Row T="LineTo" IX="3" Del="1"/>' +
                    `<Row T="LineTo" IX="2">${cells({ X: 2, Y: 2 })}</Row></Section>`,
                }),
                shape({ id: 3, attrs: { MasterShape: 7 }, cells: { FillForegnd: '#222222' } }),
              ],
            }),
            shape({ id: 9, type: 'Group', attrs: { Master: 7 }, cells: { PinX: 1, PinY: 1 } }),
          ],
        },
      ],
    })
    expect(byId(shapes, '1')).toMatchObject({ masterName: 'Badge', kind: 'group' })
    expect(byId(shapes, '2')).toMatchObject({
      masterName: null,
      kind: 'triangle',
      text: 'inner',
      fill: { color: '#111111' },
      box: { x: 288, y: 384, width: 192, height: 192 },
    })
    expect(byId(shapes, '3')).toMatchObject({
      kind: 'ellipse',
      fill: { color: '#222222' },
      box: { x: 336, y: 384, width: 96, height: 96 },
    })
    expect(shapes.filter((s) => s.parentId === '9').map((s) => [s.id, s.kind])).toEqual([
      ['9.6', 'rectangle'],
      ['9.7', 'ellipse'],
    ])
  })

  it('survives a stylesheet that inherits from itself in a loop', async () => {
    const looping =
      '<StyleSheet ID="0" LineStyle="1" FillStyle="1" TextStyle="1"/>' +
      '<StyleSheet ID="1" LineStyle="0" FillStyle="0" TextStyle="0"/>'
    const [only] = await shapesOf({ styleSheets: looping, pages: [{ shapes: [box(1, 2, 9)] }] })
    expect(only.line).toMatchObject({ color: '#000000', weight: 0.96 })
  })
})

describe('kind detection', () => {
  it('reads the kind from the master name', async () => {
    const names: [string, string][] = [
      ['Process', 'rectangle'],
      ['Decision.12', 'diamond'],
      ['Start/End', 'terminator'],
      ['Terminator', 'terminator'],
      ['Data', 'parallelogram'],
      ['Document', 'document'],
      ['Database', 'cylinder'],
      ['Hexagon', 'hexagon'],
      ['Triangle', 'triangle'],
      ['Cloud', 'cloud'],
      ['Rounded Rectangle', 'roundedRectangle'],
      ['Ellipse', 'ellipse'],
      ['Swimlane', 'swimlane'],
      ['Pool / Lane', 'swimlane'],
      ['Container 1', 'container'],
      ['Gadget', 'unknown'],
    ]
    const shapes = await shapesOf({
      masters: names.map(([nameU], i) => ({
        id: i + 1,
        nameU,
        shapes: [
          shape({
            id: 5,
            cells: { Width: 1, Height: 1 },
            body: geometry([
              ['MoveTo', { X: 0, Y: 0 }],
              ['ArcTo', { X: 1, Y: 1, A: 0.2 }],
              ['LineTo', { X: 0, Y: 0 }],
            ]),
          }),
        ],
      })),
      pages: [
        {
          shapes: names.map((_, i) =>
            shape({ id: i + 1, attrs: { Master: i + 1 }, cells: { PinX: 1 + i * 0.4, PinY: 5 } }),
          ),
        },
      ],
    })
    expect(shapes.map((s) => [s.masterName, s.kind])).toEqual(names)
    expect(byId(shapes, '13').container).toEqual({ header: '' })
    expect(byId(shapes, '1').container).toBeNull()
  })

  it('falls back to the geometry when there is no master', async () => {
    const poly = (id: number, points: [number, number][], extra: Record<string, number> = {}) =>
      shape({
        id,
        cells: { PinX: 2, PinY: 2, Width: 2, Height: 1, ...extra },
        body: geometry(points.map(([X, Y], i) => [i === 0 ? 'MoveTo' : 'LineTo', { X, Y }])),
      })
    const relative = shape({
      id: 6,
      cells: { PinX: 2, PinY: 2, Width: 2, Height: 1 },
      body: geometry([
        ['RelMoveTo', { X: 0, Y: 0.5 }],
        ['RelLineTo', { X: 0.5, Y: 1 }],
        ['RelLineTo', { X: 1, Y: 0.5 }],
        ['RelLineTo', { X: 0.5, Y: 0 }],
        ['RelLineTo', { X: 0, Y: 0.5 }],
      ]),
    })
    const arcs = shape({
      id: 7,
      cells: { PinX: 2, PinY: 2, Width: 2, Height: 1 },
      body: geometry([
        ['MoveTo', { X: 0, Y: 0.5 }],
        ['EllipticalArcTo', { X: 2, Y: 0.5, A: 1, B: 1, C: 0, D: 2 }],
        ['EllipticalArcTo', { X: 0, Y: 0.5, A: 1, B: 0, C: 0, D: 2 }],
      ]),
    })
    const label = shape({ id: 8, cells: { PinX: 2, PinY: 2, Width: 2, Height: 1 }, text: 'Note' })
    const hollow = shape({
      id: 9,
      cells: { PinX: 2, PinY: 2, Width: 2, Height: 1, FillPattern: 0, LinePattern: 0 },
      body: rectangle(2, 1),
      text: 'Caption',
    })
    const shapes = await shapesOf({
      pages: [
        {
          shapes: [
            poly(1, [
              [0, 0],
              [2, 0],
              [2, 1],
              [0, 1],
              [0, 0],
            ]),
            poly(
              2,
              [
                [0, 0],
                [2, 0],
                [2, 1],
                [0, 1],
                [0, 0],
              ],
              { Rounding: 0.1 },
            ),
            poly(3, [
              [0, 0],
              [2, 0],
              [1, 1],
              [0, 0],
            ]),
            poly(4, [
              [0.3, 0],
              [2, 0],
              [1.7, 1],
              [0, 1],
              [0.3, 0],
            ]),
            poly(5, [
              [0.5, 0],
              [1.5, 0],
              [2, 0.5],
              [1.5, 1],
              [0.5, 1],
              [0, 0.5],
              [0.5, 0],
            ]),
            relative,
            arcs,
            label,
            hollow,
            shape({ id: 10, cells: { PinX: 2, PinY: 2, Width: 2, Height: 1 } }),
          ],
        },
      ],
    })
    expect(shapes.map((s) => s.kind)).toEqual([
      'rectangle',
      'roundedRectangle',
      'triangle',
      'parallelogram',
      'hexagon',
      'diamond',
      'ellipse',
      'text',
      'text',
      'unknown',
    ])
    expect(shapes[1].rounding).toBeCloseTo(9.6, 3)
    expect(shapes[7]).toMatchObject({ fill: { color: null }, line: { color: null, dash: 'none' } })
  })

  it('marks containers and lifts the header from a sub-shape', async () => {
    const structure = (value: string): string =>
      `<Section N="User"><Row N="msvStructureType">${cells({ Value: value })}</Row></Section>`
    const shapes = await shapesOf({
      masters: [
        {
          id: 1,
          nameU: 'Swimlane',
          shapes: [shape({ id: 5, type: 'Group', body: structure('Container') })],
        },
      ],
      pages: [
        {
          shapes: [
            shape({
              id: 1,
              type: 'Group',
              cells: { PinX: 4, PinY: 6, Width: 4, Height: 2 },
              body: structure('Container'),
              children: [box(2, 2, 1.8, 4, 0.4, { text: 'Billing' })],
            }),
            shape({
              id: 3,
              type: 'Group',
              attrs: { Master: 1 },
              cells: { PinX: 4, PinY: 3, Width: 4, Height: 2 },
              text: 'Sales',
            }),
            shape({ id: 4, type: 'Guide', cells: { PinX: 1, PinY: 1 } }),
          ],
        },
      ],
    })
    expect(shapes.map((s) => [s.id, s.kind, s.container])).toEqual([
      ['1', 'container', { header: 'Billing' }],
      ['2', 'rectangle', null],
      ['3', 'swimlane', { header: 'Sales' }],
    ])
  })
})

describe('text', () => {
  it('joins runs, fields and line breaks', async () => {
    const [first, second] = await shapesOf({
      pages: [
        {
          shapes: [
            box(1, 2, 9, 2, 1, {
              text:
                "<cp IX='0'/>Line one\n<pp IX='1'/><cp IX='1'/>Page <fld IX='0'>3</fld> of 5 &amp; " +
                '&lt;more&gt;&#x2028;soft&#10;hard <tp IX="0"/>end\n',
            }),
            box(2, 2, 7, 2, 1, { text: '\u6d41\u7a0b\u56fe' }),
          ],
        },
      ],
    })
    expect(first.text).toBe('Line one\nPage 3 of 5 & <more>\nsoft\nhard end')
    expect(second.text).toBe('\u6d41\u7a0b\u56fe')
  })

  it('reads size, weight, color and alignment from the shape', async () => {
    const [styled] = await shapesOf({
      pages: [
        {
          shapes: [
            box(1, 2, 9, 2, 1, {
              body:
                rectangle(2, 1) +
                `<Section N="Character"><Row IX="0">${cells({
                  Size: 0.25,
                  Style: 3,
                  Color: 'RGB(10, 20, 30)',
                })}</Row></Section>` +
                `<Section N="Paragraph"><Row IX="0">${cells({ HorzAlign: 2 })}</Row></Section>`,
              text: 'x',
            }),
          ],
        },
      ],
    })
    expect(styled.textStyle).toEqual({
      size: 24,
      bold: true,
      italic: true,
      color: '#0a141e',
      colorThemed: false,
      align: 'right',
      vertical: 'middle',
    })
  })
})

describe('colors', () => {
  const filled = (id: number, value: string, formula?: string): string =>
    shape({
      id,
      cells: { PinX: 2, PinY: 2, Width: 1, Height: 1 },
      body:
        `<Cell N="FillForegnd" V="${value}"${formula ? ` F="${formula}"` : ''}/>` + rectangle(1, 1),
    })
  const forms = [
    filled(1, '#FF8800'),
    filled(2, '2'),
    filled(3, 'RGB(1,2,3)'),
    filled(4, 'Themed', 'Inh'),
    filled(5, '#5b9bd5', 'THEMEVAL()'),
    filled(6, 'banana'),
    filled(7, '30'),
    shape({
      id: 8,
      cells: { PinX: 2, PinY: 2, Width: 1, Height: 1, FillPattern: 0, LineColor: 'Themed' },
      body: rectangle(1, 1),
    }),
  ]

  it('reads hex, palette index, RGB() and theme values', async () => {
    const shapes = await shapesOf({ theme: THEME, pages: [{ shapes: forms }] })
    expect(shapes.map((s) => s.fill)).toEqual([
      { color: '#ff8800', themed: false },
      { color: '#ff0000', themed: false },
      { color: '#010203', themed: false },
      { color: '#5b9bd5', themed: true },
      { color: '#5b9bd5', themed: true },
      { color: '#ffffff', themed: false },
      { color: '#ffffff', themed: false },
      { color: null, themed: false },
    ])
    expect(shapes[7].line).toMatchObject({ color: '#5b9bd5', themed: true })
  })

  it('prefers the document color table and defaults theme values without a theme', async () => {
    const shapes = await shapesOf({
      colors: '<ColorEntry IX="2" RGB="#123456"/><ColorEntry IX="30" RGB="#654321"/>',
      pages: [{ shapes: forms }],
    })
    expect(shapes[1].fill.color).toBe('#123456')
    expect(shapes[6].fill.color).toBe('#654321')
    expect(shapes[3].fill).toEqual({ color: '#ffffff', themed: true })
    expect(shapes[7].line).toMatchObject({ color: '#000000', themed: true })
  })

  it('treats hidden geometry as no fill and no line', async () => {
    const [noFill, noLine] = await shapesOf({
      pages: [
        {
          shapes: [
            shape({
              id: 1,
              cells: { PinX: 2, PinY: 2, Width: 1, Height: 1, LinePattern: 3 },
              body: geometry([['Ellipse', { X: 0.5, Y: 0.5 }]], { cells: { NoFill: 1 } }),
            }),
            shape({
              id: 2,
              cells: { PinX: 2, PinY: 2, Width: 1, Height: 1 },
              body: geometry([['Ellipse', { X: 0.5, Y: 0.5 }]], { cells: { NoLine: 1 } }),
            }),
          ],
        },
      ],
    })
    expect(noFill).toMatchObject({ fill: { color: null }, line: { color: '#000000', dash: 'dot' } })
    expect(noLine).toMatchObject({
      fill: { color: '#ffffff' },
      line: { color: null, dash: 'none' },
    })
  })
})

describe('images and layers', () => {
  const picture = (id: number, relId: string): string =>
    shape({
      id,
      type: 'Foreign',
      cells: { PinX: 2, PinY: 2, Width: 1, Height: 1 },
      body: `<ForeignData ForeignType="Bitmap" CompressionType="PNG"><Rel r:id="${relId}"/></ForeignData>`,
    })

  it('reads picture bytes through the page relationships', async () => {
    const doc = await readVsdx(
      await buildVsdx({
        media: { 'image1.png': PNG },
        pages: [{ shapes: [picture(1, 'rId9')], rels: [imageRel('rId9', '../media/image1.png')] }],
      }),
    )
    const [image] = doc.pages[0].shapes
    expect(image.kind).toBe('image')
    expect(image.image?.mime).toBe('image/png')
    expect(Array.from(image.image?.bytes ?? [])).toEqual(Array.from(PNG))
    expect(doc.warnings).toEqual([])
  })

  it('reads the part of a picture a cropped shape shows', async () => {
    const cropped = shape({
      id: 2,
      type: 'Foreign',
      cells: {
        PinX: 2,
        PinY: 2,
        Width: 2,
        Height: 1,
        ImgOffsetX: -1,
        ImgOffsetY: -2,
        ImgWidth: 4,
        ImgHeight: 4,
      },
      body: '<ForeignData ForeignType="Bitmap" CompressionType="PNG"><Rel r:id="rId9"/></ForeignData>',
    })
    const doc = await readVsdx(
      await buildVsdx({
        media: { 'image1.png': PNG },
        pages: [
          {
            shapes: [picture(1, 'rId9'), cropped],
            rels: [imageRel('rId9', '../media/image1.png')],
          },
        ],
      }),
    )
    const [whole, part] = doc.pages[0].shapes
    expect(whole.image?.crop).toBeUndefined()
    expect(part.image?.crop).toEqual({ left: 0.25, top: 0.25, width: 0.5, height: 0.25 })
  })

  it('reads an embedded object as the picture the object keeps of itself', async () => {
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const rels = (type: string, target: string): string =>
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${REL}/${type}" Target="${target}"/></Relationships>`
    const object = shape({
      id: 1,
      type: 'Foreign',
      cells: { PinX: 2, PinY: 2, Width: 1, Height: 1 },
      body: '<ForeignData ForeignType="Object" ObjectType="33280"><Rel r:id="rId9"/></ForeignData>',
    })
    const parts = buildParts({ media: { 'image1.png': PNG }, pages: [{ shapes: [object] }] })
    const pageRels = 'visio/pages/_rels/page1.xml.rels'
    parts[pageRels] = String(parts[pageRels]).replace(
      '</Relationships>',
      `<Relationship Id="rId9" Type="${REL}/oleObject" Target="../embeddings/oleObject1.bin"/></Relationships>`,
    )
    parts['visio/embeddings/oleObject1.bin'] = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0])
    parts['visio/embeddings/_rels/oleObject1.bin.rels'] = rels('image', '../media/image1.png')
    const doc = await readVsdx(await zipParts(parts))
    const [image] = doc.pages[0].shapes
    expect(image.kind).toBe('image')
    expect(image.image?.mime).toBe('image/png')
    expect(doc.warnings).toEqual([])
  })

  it('reads a picture that only the master carries through the master relationships', async () => {
    const doc = await readVsdx(
      await buildVsdx({
        media: { 'logo.png': PNG },
        masters: [
          {
            id: 1,
            nameU: 'Logo',
            shapes: [picture(5, 'rId1')],
            rels: [imageRel('rId1', '../media/logo.png')],
          },
        ],
        pages: [{ shapes: [shape({ id: 1, type: 'Foreign', attrs: { Master: 1 } })] }],
      }),
    )
    expect(doc.pages[0].shapes[0].image?.mime).toBe('image/png')
  })

  it('ignores external, escaping and oversized pictures with a warning', async () => {
    const spec: DrawingSpec = {
      media: { 'image1.png': PNG },
      pages: [
        {
          shapes: [picture(1, 'rId7'), picture(2, 'rId8'), picture(3, 'rId9')],
          rels: [
            imageRel('rId7', 'https://example.com/a.png', true),
            imageRel('rId8', '../../../../../etc/passwd'),
            imageRel('rId9', '../media/image1.png'),
          ],
        },
      ],
    }
    const doc = await readVsdx(await buildVsdx(spec), { limits: { maxImageBytes: 10 } })
    expect(doc.pages[0].shapes.map((s) => [s.kind, s.image])).toEqual([
      ['image', null],
      ['image', null],
      ['image', null],
    ])
    expect(doc.warnings.map((w) => w.code)).toEqual(['image-skipped'])
    const capped = await readVsdx(await buildVsdx(spec), {
      limits: { maxTotalImageBytes: PNG.length - 1 },
    })
    expect(capped.pages[0].shapes[2].image).toBeNull()
  })

  it('reports layer membership and visibility', async () => {
    const layers =
      '<Section N="Layer">' +
      `<Row IX="0">${cells({ Name: 'Flow', Visible: 1 })}</Row>` +
      `<Row IX="1">${cells({ Name: 'Notes', Visible: 0 })}</Row></Section>`
    const shapes = await shapesOf({
      pages: [
        {
          sheetBody: layers,
          shapes: [
            box(1, 2, 2, 1, 1, { cells: { LayerMember: '1' } }),
            box(2, 2, 2, 1, 1, { cells: { LayerMember: '0;1' } }),
            box(3, 2, 2),
          ],
        },
      ],
    })
    expect(shapes.map((s) => [s.layers, s.visible])).toEqual([
      [['Notes'], false],
      [['Flow', 'Notes'], true],
      [[], true],
    ])
  })

  it('reads each stretch of text in the lettering its cp mark names', async () => {
    const characters =
      '<Section N="Character">' +
      `<Row IX="0">${cells({ Size: 0.25, Style: 1 })}</Row>` +
      `<Row IX="1">${cells({ Size: 0.125, Color: '#FF0000' })}</Row></Section>`
    const [mixed, plain] = await shapesOf({
      pages: [
        {
          shapes: [
            box(1, 2, 2, 2, 1, { body: characters, text: '<cp IX="0"/>Name\n<cp IX="1"/>model\n' }),
            box(2, 5, 2, 2, 1, { body: characters, text: '<cp IX="1"/>one <cp IX="1"/>two' }),
          ],
        },
      ],
    })
    expect(mixed.text).toBe('Name\nmodel')
    expect(mixed.textStyle).toMatchObject({ size: 24, bold: true })
    expect(mixed.textRuns).toEqual([
      { text: 'Name\n', size: 24, bold: true, italic: false, color: '#000000' },
      { text: 'model', size: 12, bold: false, italic: false, color: '#ff0000' },
    ])
    expect(plain.text).toBe('one two')
    expect(plain.textStyle).toMatchObject({ size: 12, color: '#ff0000' })
    expect(plain.textRuns).toBeUndefined()
  })

  it('reads raised and lowered digits as the characters drawn that way', async () => {
    const characters =
      '<Section N="Character">' +
      `<Row IX="0">${cells({ Size: 0.125 })}</Row>` +
      `<Row IX="1">${cells({ Size: 0.125, Pos: 1 })}</Row>` +
      `<Row IX="2">${cells({ Size: 0.125, Pos: 2 })}</Row></Section>`
    const [unit, formula, word] = await shapesOf({
      pages: [
        {
          shapes: [
            box(1, 2, 2, 2, 1, { body: characters, text: '<cp IX="0"/>MNm<cp IX="1"/>2' }),
            box(2, 5, 2, 2, 1, {
              body: characters,
              text: '<cp IX="0"/>H<cp IX="2"/>2<cp IX="0"/>O',
            }),
            box(3, 8, 2, 2, 1, { body: characters, text: '<cp IX="0"/>x<cp IX="1"/>max' }),
          ],
        },
      ],
    })
    expect(unit.text).toBe('MNm\u00b2')
    expect(formula.text).toBe('H\u2082O')
    expect(word.text).toBe('xmax')
  })

  it('reads stretches of one size apart when their weight, slant or colour differs', async () => {
    const characters =
      '<Section N="Character">' +
      `<Row IX="0">${cells({ Size: 0.125, Style: 1 })}</Row>` +
      `<Row IX="1">${cells({ Size: 0.125 })}</Row>` +
      `<Row IX="2">${cells({ Size: 0.125, Style: 2 })}</Row>` +
      `<Row IX="3">${cells({ Size: 0.125, Color: '#FF0000' })}</Row></Section>`
    const text = (...rows: number[]) =>
      rows.map((row, i) => `<cp IX="${row}"/>${'abcd'[i]}`).join('\n')
    const [bold, italic, red, same] = await shapesOf({
      pages: [
        {
          shapes: [
            box(1, 2, 2, 2, 1, { body: characters, text: text(0, 1) }),
            box(2, 5, 2, 2, 1, { body: characters, text: text(1, 2) }),
            box(3, 8, 2, 2, 1, { body: characters, text: text(1, 3) }),
            box(4, 2, 5, 2, 1, { body: characters, text: text(2, 2) }),
          ],
        },
      ],
    })
    expect(bold.textRuns).toMatchObject([
      { text: 'a\n', size: 12, bold: true },
      { text: 'b', size: 12, bold: false },
    ])
    expect(italic.textRuns?.map((run) => run.italic)).toEqual([false, true])
    expect(red.textRuns?.map((run) => run.color)).toEqual(['#000000', '#ff0000'])
    expect(same.textRuns).toBeUndefined()
  })

  it('reads a stretch the shape has no row for from the stylesheet row of that number', async () => {
    const styleSheets =
      DEFAULT_STYLES +
      '<StyleSheet ID="3" NameU="Two" LineStyle="0" FillStyle="0" TextStyle="0">' +
      '<Section N="Character">' +
      `<Row IX="0">${cells({ Size: 0.25 })}</Row>` +
      `<Row IX="1">${cells({ Size: 0.125 })}</Row></Section></StyleSheet>`
    const [styled] = await shapesOf({
      styleSheets,
      pages: [
        {
          shapes: [
            box(1, 2, 2, 2, 1, {
              attrs: { TextStyle: 3 },
              text: '<cp IX="0"/>Name\n<cp IX="1"/>model',
            }),
          ],
        },
      ],
    })
    expect(styled.textRuns?.map((run) => run.size)).toEqual([24, 12])
  })

  it('leaves out a sub-shape the instance deleted and numbers the rest in drawing order', async () => {
    const master = {
      id: 7,
      nameU: 'Card',
      shapes: [
        shape({
          id: 5,
          type: 'Group',
          cells: { Width: 2, Height: 2 },
          children: [
            box(6, 1, 1.5, 2, 1, { text: 'kept' }),
            box(7, 1, 0.5, 2, 1, { text: 'dropped' }),
          ],
        }),
      ],
    }
    const doc = await readVsdx(
      await buildVsdx({
        masters: [master],
        pages: [
          {
            shapes: [
              shape({
                id: 1,
                type: 'Group',
                attrs: { Master: 7 },
                cells: { PinX: 4, PinY: 6 },
                children: [
                  shape({ id: 2, attrs: { MasterShape: 6 } }),
                  shape({ id: 3, attrs: { MasterShape: 7, Del: 1 } }),
                ],
              }),
              shape({
                id: 8,
                cells: { BeginX: 1, BeginY: 1, EndX: 3, EndY: 1 },
                body: geometry([
                  ['MoveTo', { X: 0, Y: 0 }],
                  ['LineTo', { X: 2, Y: 0 }],
                ]),
              }),
              box(9, 2, 1),
            ],
          },
        ],
      }),
    )
    const [page] = doc.pages
    expect(page.shapes.map((s) => [s.id, s.text, s.order])).toEqual([
      ['1', '', 1],
      ['2', 'kept', 2],
      ['9', '', 4],
    ])
    expect(page.connectors.map((c) => [c.id, c.order])).toEqual([['8', 3]])
  })

  it('drops a master sub-shape an instance deleted from above the group that holds it', async () => {
    const master = {
      id: 7,
      nameU: 'Bus',
      shapes: [
        shape({
          id: 5,
          type: 'Group',
          cells: { Width: 2, Height: 2 },
          children: [
            shape({
              id: 8,
              type: 'Group',
              cells: { PinX: 1, PinY: 1, Width: 2, Height: 2 },
              children: [
                box(6, 1, 1.5, 2, 1, { text: 'gone' }),
                box(9, 1, 0.5, 2, 1, { text: 'kept' }),
              ],
            }),
          ],
        }),
      ],
    }
    const shapes = await shapesOf({
      masters: [master],
      pages: [
        {
          shapes: [
            shape({
              id: 1,
              type: 'Group',
              attrs: { Master: 7 },
              cells: { PinX: 4, PinY: 6 },
              children: [
                shape({ id: 2, type: 'Group', attrs: { MasterShape: 8 } }),
                shape({ id: 4294967295, attrs: { MasterShape: 6, Del: 1 } }),
              ],
            }),
          ],
        },
      ],
    })
    expect(shapes.map((s) => [s.id, s.text])).toEqual([
      ['1', ''],
      ['2', ''],
      ['2.9', 'kept'],
    ])
  })
})

describe('fills that are not one flat colour', () => {
  const stops = (...rows: [string, number][]) =>
    '<Section N="FillGradient">' +
    rows
      .map(
        ([color, at], i) =>
          `<Row IX="${i}">${cells({ GradientStopColor: color, GradientStopPosition: at })}</Row>`,
      )
      .join('') +
    '<Row IX="9" Del="1"/></Section>'

  it('reports how much of a fill shows what is under it', async () => {
    const [clear, solid, gone] = await shapesOf({
      pages: [
        {
          shapes: [
            box(1, 2, 9, 2, 1, { cells: { FillForegnd: '#d9d9d9', FillForegndTrans: 0.4 } }),
            box(2, 2, 7, 2, 1, { cells: { FillForegnd: '#d9d9d9' } }),
            box(3, 2, 5, 2, 1, { cells: { FillForegnd: '#d9d9d9', FillForegndTrans: 1 } }),
          ],
        },
      ],
    })
    expect(clear.fill).toEqual({ color: '#d9d9d9', themed: false, opacity: 0.6 })
    expect(solid.fill).toEqual({ color: '#d9d9d9', themed: false })
    expect(gone.fill).toEqual({ color: '#d9d9d9', themed: false, opacity: 0 })
  })

  it('reads words under a fill nothing shows of as text alone', async () => {
    const [words] = await shapesOf({
      pages: [
        {
          shapes: [
            box(1, 2, 9, 2, 1, {
              cells: { FillForegnd: '#d9d9d9', FillForegndTrans: 1, LinePattern: 0 },
              text: 'Note',
            }),
          ],
        },
      ],
    })
    expect(words.kind).toBe('text')
  })

  it('reads gradient stops and where they run from', async () => {
    const [corner, turned, legacy, axial, flat, straight, odd] = await shapesOf({
      pages: [
        {
          shapes: [
            box(1, 2, 9, 2, 1, {
              cells: { FillPattern: 36, FillGradientEnabled: 1, FillGradientDir: 7 },
              body: rectangle(2, 1) + stops(['#ffffff', 0], ['#c0c0c0', 1]),
            }),
            box(2, 2, 7, 2, 1, {
              cells: { FillGradientEnabled: 1, FillGradientDir: 0, FillGradientAngle: Math.PI },
              body: rectangle(2, 1) + stops(['#c0c0c0', 1], ['#000000', 0.25], ['#ffffff', 0]),
            }),
            box(3, 2, 5, 2, 1, {
              cells: { FillPattern: 30, FillForegnd: '#ff0000', FillBkgnd: '#0000ff' },
            }),
            box(4, 2, 3, 2, 1, {
              cells: { FillPattern: 26, FillForegnd: '#ff0000', FillBkgnd: '#0000ff' },
            }),
            box(5, 2, 1, 2, 1, {
              cells: { FillGradientEnabled: 1 },
              body: rectangle(2, 1) + stops(['#c0c0c0', 0], ['#c0c0c0', 1]),
            }),
            box(6, 5, 9, 2, 1, {
              cells: { FillPattern: 36, FillGradientEnabled: 1, FillGradientDir: 0 },
              body: rectangle(2, 1) + stops(['#ffffff', 0], ['#c0c0c0', 1]),
            }),
            box(7, 5, 7, 2, 1, {
              cells: { FillGradientEnabled: 1, FillGradientDir: 2 },
              body: rectangle(2, 1) + stops(['#ffffff', 0], ['#c0c0c0', 1]),
            }),
          ],
        },
      ],
    })
    expect(corner.fill).toMatchObject({
      color: '#ffffff',
      gradient: {
        kind: 'radial',
        cx: 0,
        cy: 0,
        stops: [
          { offset: 0, color: '#ffffff' },
          { offset: 1, color: '#c0c0c0' },
        ],
      },
    })
    expect(turned.fill.gradient).toEqual({
      kind: 'linear',
      angle: 180,
      stops: [
        { offset: 0, color: '#ffffff' },
        { offset: 0.25, color: '#000000' },
        { offset: 1, color: '#c0c0c0' },
      ],
    })
    expect(legacy.fill.gradient).toMatchObject({
      kind: 'linear',
      angle: 270,
      stops: [
        { offset: 0, color: '#ff0000' },
        { offset: 1, color: '#0000ff' },
      ],
    })
    expect(axial.fill.gradient).toMatchObject({ kind: 'linear', stops: { length: 3 } })
    expect(flat.fill.gradient).toBeUndefined()
    expect(straight.fill.gradient).toMatchObject({ kind: 'linear', angle: 90 })
    expect(odd.fill.gradient).toMatchObject({ kind: 'radial', cx: 0.5, cy: 0.5 })
  })
})
