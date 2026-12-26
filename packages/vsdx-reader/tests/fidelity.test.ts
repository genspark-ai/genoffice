import { describe, expect, it } from 'vitest'
import { readVsdx, type VisioPage } from '../src/index'
import { box, buildVsdx, geometry, shape, type DrawingSpec } from './fixture'

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const VT = 'http://schemas.microsoft.com/office/visio/2012/theme'
const srgb = (name: string, val: string): string =>
  `<a:${name}><a:srgbClr val="${val}"/></a:${name}>`
const ph = (mod = ''): string =>
  `<a:solidFill><a:schemeClr val="phClr">${mod}</a:schemeClr></a:solidFill>`

const STYLED_THEME =
  `${XML}<a:theme xmlns:a="${A}" xmlns:vt="${VT}" name="T"><a:themeElements>` +
  `<a:clrScheme name="T">${srgb('dk1', '000000')}${srgb('lt1', 'FFFFFF')}${srgb('accent1', '42829E')}` +
  '<a:extLst><a:ext uri="x"><vt:variationClrSchemeLst><vt:variationClrScheme>' +
  `${srgb('vt:varColor1', '5B9BD5').replaceAll('a:vt:', 'vt:')}` +
  `${srgb('vt:varColor2', 'A5A5A5').replaceAll('a:vt:', 'vt:')}` +
  `${srgb('vt:varColor3', '73AE42').replaceAll('a:vt:', 'vt:')}` +
  '</vt:variationClrScheme></vt:variationClrSchemeLst></a:ext></a:extLst></a:clrScheme>' +
  '<a:fmtScheme name="T">' +
  `<a:fillStyleLst><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>${ph('<a:tint val="50000"/>')}${ph()}</a:fillStyleLst>` +
  `<a:lnStyleLst><a:ln w="12700">${ph()}</a:ln><a:ln w="25400">${ph('<a:shade val="50000"/>')}</a:ln></a:lnStyleLst>` +
  '</a:fmtScheme>' +
  '<a:extLst>' +
  `<a:ext uri="c"><vt:fmtConnectorScheme name="T"><a:lnStyleLst><a:ln w="9525">${ph()}</a:ln></a:lnStyleLst></vt:fmtConnectorScheme></a:ext>` +
  '<a:ext uri="l"><vt:lineStyles><vt:fmtConnectorSchemeLineStyles>' +
  '<vt:lineStyle><vt:lineEx start="0" end="0" pattern="1"/></vt:lineStyle>' +
  '<vt:lineStyle><vt:lineEx start="0" end="4" pattern="1"/></vt:lineStyle>' +
  '</vt:fmtConnectorSchemeLineStyles></vt:lineStyles></a:ext>' +
  '<a:ext uri="v"><vt:variationStyleSchemeLst><vt:variationStyleScheme>' +
  '<vt:varStyle fillIdx="3" lineIdx="2" fontIdx="1"/>' +
  '</vt:variationStyleScheme></vt:variationStyleSchemeLst></a:ext>' +
  '</a:extLst></a:themeElements></a:theme>'

async function pageOf(spec: DrawingSpec): Promise<VisioPage> {
  return (await readVsdx(await buildVsdx(spec))).pages[0]
}

const themed = (id: number, quick: Record<string, number>): string =>
  box(id, 2, 2, 2, 1, {
    cells: { FillForegnd: 'Themed', LineColor: 'Themed', LineWeight: 'Themed', ...quick },
  })

describe('theme quick styles', () => {
  it('takes a themed fill and line from the style the quick-style cells pick', async () => {
    const { shapes } = await pageOf({
      theme: STYLED_THEME,
      pages: [
        {
          shapes: [
            themed(1, {
              QuickStyleFillMatrix: 1,
              QuickStyleLineMatrix: 1,
              QuickStyleFillColor: 102,
              QuickStyleLineColor: 102,
            }),
            themed(2, {
              QuickStyleFillMatrix: 2,
              QuickStyleLineMatrix: 2,
              QuickStyleFillColor: 2,
              QuickStyleLineColor: 0,
            }),
            themed(3, {
              QuickStyleFillMatrix: 100,
              QuickStyleLineMatrix: 100,
              QuickStyleFillColor: 100,
              QuickStyleLineColor: 100,
            }),
          ],
        },
      ],
    })
    expect(shapes[0].fill).toEqual({ color: '#ffffff', themed: true })
    expect(shapes[0].line).toMatchObject({ color: '#73ae42', weight: 1.333 })
    expect(shapes[1].fill.color).toBe('#a1c1cf')
    expect(shapes[1].line).toMatchObject({ color: '#000000', weight: 2.667 })
    expect(shapes[2].fill.color).toBe('#5b9bd5')
    expect(shapes[2].line.color).toBe('#41719c')
  })

  it('reads a quick-style color of 200 and up as the same variation color as 100 and up', async () => {
    const quick = (color: number): Record<string, number> => ({
      QuickStyleFillMatrix: 3,
      QuickStyleLineMatrix: 1,
      QuickStyleFillColor: color,
      QuickStyleLineColor: color,
    })
    const { shapes } = await pageOf({
      theme: STYLED_THEME,
      pages: [{ shapes: [themed(1, quick(202)), themed(2, quick(102))] }],
    })
    expect(shapes[0].fill.color).toBe('#73ae42')
    expect(shapes[0].line.color).toBe('#73ae42')
    expect(shapes[1].fill.color).toBe(shapes[0].fill.color)
  })

  it('takes a themed arrowhead of a connector from the connector styles', async () => {
    const { connectors } = await pageOf({
      theme: STYLED_THEME,
      pages: [
        {
          shapes: [
            shape({
              id: 1,
              cells: {
                PinX: 2,
                PinY: 2,
                Width: 2,
                Height: 0,
                BeginX: 1,
                BeginY: 2,
                EndX: 3,
                EndY: 2,
                EndArrow: 'Themed',
                BeginArrow: 'Themed',
                LineColor: 'Themed',
                QuickStyleLineMatrix: 1,
                QuickStyleLineColor: 100,
              },
            }),
          ],
        },
      ],
    })
    expect(connectors[0]).toMatchObject({ beginArrow: false, endArrow: true })
    expect(connectors[0].line.color).toBe('#5b9bd5')
  })
})

describe('transparency', () => {
  it('leaves a shape unfilled when its themed fill pattern picks a style with no fill', async () => {
    const hollow = (id: number, matrix: number): string =>
      box(id, 2, 2, 2, 1, {
        cells: { FillForegnd: 'Themed', FillPattern: 'Themed', QuickStyleFillMatrix: matrix },
      })
    const { shapes } = await pageOf({
      theme: STYLED_THEME.replace(ph('<a:tint val="50000"/>'), '<a:noFill/>'),
      pages: [{ shapes: [hollow(1, 2), hollow(2, 1)] }],
    })
    expect(shapes[0].fill.color).toBeNull()
    expect(shapes[1].fill.color).toBe('#ffffff')
  })
  it('reads a fully transparent line as none and keeps the colour of such a fill', async () => {
    const { shapes } = await pageOf({
      pages: [
        {
          shapes: [
            box(1, 2, 2, 2, 1, {
              cells: { FillForegnd: '#ffffff', FillForegndTrans: 1, LineColorTrans: 1 },
            }),
            box(2, 2, 5, 2, 1, {
              cells: { FillForegnd: '#ffffff', FillForegndTrans: 0.5, LineColorTrans: 0.5 },
            }),
          ],
        },
      ],
    })
    expect(shapes[0].fill).toMatchObject({ color: '#ffffff', opacity: 0 })
    expect(shapes[0].line).toMatchObject({ color: null, dash: 'none' })
    expect(shapes[1].fill.color).toBe('#ffffff')
    expect(shapes[1].line.dash).toBe('solid')
  })
})

describe('text', () => {
  it('leaves out text the shape hides', async () => {
    const { shapes } = await pageOf({
      pages: [{ shapes: [box(1, 2, 2, 2, 1, { text: 'M1', cells: { HideText: 1 } })] }],
    })
    expect(shapes[0].text).toBe('')
  })

  it('gives text turned a quarter a block as tall as the text was wide', async () => {
    const { shapes } = await pageOf({
      pages: [
        {
          shapes: [
            box(1, 2, 5, 3, 1, { text: 'Up', cells: { TxtAngle: Math.PI / 2 } }),
            box(2, 6, 5, 3, 1, { text: 'Turned', cells: { Angle: Math.PI / 2 } }),
          ],
        },
      ],
    })
    for (const { textBox } of shapes) expect(textBox).toMatchObject({ width: 96, height: 288 })
  })

  it('turns the text block about its pin', async () => {
    const { shapes } = await pageOf({
      pages: [
        {
          shapes: [
            box(1, 2, 5, 2, 1, {
              text: 'Side',
              cells: {
                TxtPinX: 2,
                TxtPinY: 0.5,
                TxtWidth: 1,
                TxtHeight: 0.25,
                TxtLocPinX: 0,
                TxtLocPinY: 0.125,
                TxtAngle: Math.PI / 2,
              },
            }),
          ],
        },
      ],
    })
    const { box: shown, textBox } = shapes[0]
    // pinned by its left edge to the shape's right edge, the turned block rises from that edge
    expect(textBox).toMatchObject({ width: 24, height: 96 })
    expect(textBox.x + textBox.width / 2).toBeCloseTo(shown.x + shown.width, 1)
    expect(textBox.y + textBox.height).toBeCloseTo(shown.y + shown.height / 2, 1)
  })

  it('reports where the text block sits and how it is aligned in it', async () => {
    const { shapes } = await pageOf({
      pages: [
        {
          shapes: [
            box(1, 2, 9, 1, 1, {
              text: 'Below',
              cells: {
                TxtPinX: 0.5,
                TxtPinY: -0.25,
                TxtWidth: 2,
                TxtHeight: 0.5,
                VerticalAlign: 0,
              },
            }),
            box(2, 5, 9, 2, 1, { text: 'Inside' }),
          ],
        },
      ],
    })
    expect(shapes[0].box).toEqual({ x: 144, y: 144, width: 96, height: 96 })
    expect(shapes[0].textBox).toEqual({ x: 96, y: 240, width: 192, height: 48 })
    expect(shapes[0].textStyle.vertical).toBe('top')
    expect(shapes[1].textBox).toEqual(shapes[1].box)
    expect(shapes[1].textStyle.vertical).toBe('middle')
  })
})

describe('outlines', () => {
  it('gives every drawn section as a path on the page, turned with the shape', async () => {
    const triangle = geometry([
      ['MoveTo', { X: 0, Y: 0 }],
      ['LineTo', { X: 2, Y: 0 }],
      ['LineTo', { X: 1, Y: 1 }],
      ['LineTo', { X: 0, Y: 0 }],
    ])
    const { shapes } = await pageOf({
      pages: [
        {
          shapes: [
            box(1, 2, 9, 2, 1, { body: triangle }),
            box(2, 6, 9, 2, 1, { body: triangle, cells: { Angle: Math.PI / 2 } }),
          ],
        },
      ],
    })
    expect(shapes[0].paths).toEqual([
      {
        filled: true,
        stroked: true,
        segments: [['M', 96, 240], ['L', 288, 240], ['L', 192, 144], ['L', 96, 240], ['Z']],
      },
    ])
    expect(shapes[1].paths[0].segments.slice(0, 3)).toEqual([
      ['M', 624, 288],
      ['L', 624, 96],
      ['L', 528, 192],
    ])
  })

  it('sizes master rows written as a share of the width or height for the shape that uses them', async () => {
    const row = (ix: number, type: string, x: string, y: string): string =>
      `<Row T="${type}" IX="${ix}"><Cell N="X" ${x}/><Cell N="Y" ${y}/></Row>`
    const plate =
      '<Section N="Geometry" IX="0">' +
      row(1, 'MoveTo', 'V="0"', 'V="0"') +
      row(2, 'LineTo', 'V="2" F="Width*1"', 'V="0"') +
      row(3, 'LineTo', 'V="2" F="Width"', 'V="1" F="Height*1"') +
      row(4, 'LineTo', 'V="1" F="GUARD(Width/2)"', 'V="1" F="Height"') +
      row(5, 'LineTo', 'V="0.5" F="0.25*Width"', 'V="1"') +
      '</Section>'
    const { shapes } = await pageOf({
      masters: [
        {
          id: 1,
          nameU: 'Plate',
          shapes: [
            shape({ id: 5, cells: { PinX: 1, PinY: 0.5, Width: 2, Height: 1 }, body: plate }),
          ],
        },
      ],
      pages: [
        {
          shapes: [
            shape({
              id: 1,
              attrs: { Master: 1 },
              cells: { PinX: 4, PinY: 4, Width: 4, Height: 3 },
            }),
          ],
        },
      ],
    })
    const points = shapes[0].paths[0].segments
    const left = Math.min(...points.map((segment) => segment[1] as number))
    expect(points.map((segment) => (segment[1] as number) - left)).toEqual([0, 384, 384, 192, 96])
    const ys = points.map((segment) => segment[2] as number)
    expect(Math.max(...ys) - Math.min(...ys)).toBeCloseTo(288, 3)
  })

  it('draws arcs and ellipses as curves that end where the rows say', async () => {
    const { shapes } = await pageOf({
      pages: [
        {
          shapes: [
            box(1, 2, 9, 2, 2, {
              body: geometry([
                ['MoveTo', { X: 0, Y: 1 }],
                ['EllipticalArcTo', { X: 2, Y: 1, A: 1, B: 2, C: 0, D: 1 }],
                ['ArcTo', { X: 0, Y: 1, A: -1 }],
              ]),
            }),
            box(2, 6, 9, 2, 1, {
              body: geometry([['Ellipse', { X: 1, Y: 0.5, A: 2, B: 0.5, C: 1, D: 1 }]]),
            }),
          ],
        },
      ],
    })
    const [circle] = shapes[0].paths
    expect(circle.segments.map((segment) => segment[0]).join('')).toBe('MCCCCZ')
    const ends = circle.segments.filter((s) => s[0] === 'C').map((s) => s.slice(-2))
    expect(ends[1]).toEqual([288, 192])
    expect(ends[3]).toEqual([96, 192])
    // the upper arc passes over the top of the box, the lower one under it
    expect(ends[0]).toEqual([192, 96])
    expect(ends[2]).toEqual([192, 288])
    expect(shapes[0].kind).toBe('ellipse')
    expect(shapes[1].paths[0].segments).toHaveLength(6)
  })

  it('does not call a shape drawn by several outlines one of the plain kinds', async () => {
    const square = (x: number): [string, Record<string, number>][] => [
      ['MoveTo', { X: x, Y: 0 }],
      ['LineTo', { X: x + 1, Y: 0 }],
      ['LineTo', { X: x + 1, Y: 1 }],
      ['LineTo', { X: x, Y: 1 }],
      ['LineTo', { X: x, Y: 0 }],
    ]
    const { shapes } = await pageOf({
      pages: [
        {
          shapes: [
            box(1, 2, 9, 2, 1, { body: geometry(square(0)) + geometry(square(1), { ix: 1 }) }),
          ],
        },
      ],
    })
    expect(shapes[0].kind).toBe('unknown')
    expect(shapes[0].paths).toHaveLength(2)
  })
})

describe('connector paths', () => {
  it('follows a path of the connector’s own when Begin and End sit on the box corners', async () => {
    const { connectors } = await pageOf({
      pages: [
        {
          shapes: [
            shape({
              id: 1,
              cells: {
                PinX: 2,
                PinY: 9,
                Width: 1,
                Height: 1,
                LocPinX: 0.5,
                LocPinY: 0.5,
                BeginX: 1.5,
                BeginY: 8.5,
                EndX: 2.5,
                EndY: 9.5,
              },
              body: geometry([
                ['MoveTo', { X: 0.25, Y: 1 }],
                ['LineTo', { X: 0.25, Y: 0 }],
              ]),
            }),
          ],
        },
      ],
    })
    expect(connectors[0].points).toEqual([
      { x: 168, y: 144 },
      { x: 168, y: 240 },
    ])
    expect(connectors[0].begin).toEqual({ x: 168, y: 144 })
    expect(connectors[0].end).toEqual({ x: 168, y: 240 })
  })
})
