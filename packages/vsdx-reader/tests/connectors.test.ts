import { describe, expect, it } from 'vitest'
import { readVsdx, type VisioPage } from '../src/index'
import { box, buildVsdx, connect, geometry, shape, type PageSpec } from './fixture'

async function pageOf(
  page: PageSpec,
  masters = undefined as never[] | undefined,
): Promise<VisioPage> {
  return (await readVsdx(await buildVsdx({ pages: [page], masters }))).pages[0]
}

function line(
  id: number,
  from: [number, number],
  to: [number, number],
  extra: Record<string, string | number> = {},
  rows?: [number, number][],
  text?: string,
): string {
  const width = to[0] - from[0]
  const height = to[1] - from[1]
  const path = rows ?? [
    [0, 0],
    [width, height],
  ]
  return shape({
    id,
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
      ...extra,
    },
    body: geometry(path.map(([X, Y], i) => [i === 0 ? 'MoveTo' : 'LineTo', { X, Y }])),
    text,
  })
}

describe('connectors', () => {
  it('separates 1-D shapes and resolves glued ends', async () => {
    const page = await pageOf({
      shapes: [
        box(1, 2, 9),
        box(2, 6, 9),
        line(
          3,
          [3, 9],
          [5, 9],
          { EndArrow: 4, LineColor: '#00aa00', LineWeight: 0.02, LinePattern: 2 },
          undefined,
          'yes',
        ),
        line(4, [1, 5], [2, 4]),
        line(5, [1, 3], [2, 3], { BeginArrow: 1 }),
      ],
      connects: [connect(3, 'BeginX', 1), connect(3, 'EndX', 2), connect(5, 'EndX', 99)],
    })
    expect(page.shapes.map((s) => s.id)).toEqual(['1', '2'])
    const [glued, loose, dangling] = page.connectors
    expect(glued).toMatchObject({
      id: '3',
      begin: { x: 288, y: 192 },
      end: { x: 480, y: 192 },
      points: [
        { x: 288, y: 192 },
        { x: 480, y: 192 },
      ],
      beginShapeId: '1',
      endShapeId: '2',
      beginArrow: false,
      endArrow: true,
      routing: 'straight',
      text: 'yes',
      line: { color: '#00aa00', weight: 1.92, dash: 'dash', pattern: 2 },
    })
    expect(loose).toMatchObject({
      begin: { x: 96, y: 576 },
      end: { x: 192, y: 672 },
      beginShapeId: null,
      endShapeId: null,
      beginArrow: false,
      endArrow: false,
    })
    expect(glued.endHead).toBe('triangle')
    expect(glued.beginHead).toBeUndefined()
    expect(loose).not.toHaveProperty('endHead')
    expect(dangling).toMatchObject({ beginArrow: true, beginShapeId: null, endShapeId: null })
  })

  it('accepts glue written with FromPart only', async () => {
    const page = await pageOf({
      shapes: [box(1, 2, 9), line(3, [3, 9], [5, 9])],
      connects: ['<Connect FromSheet="3" FromPart="12" ToSheet="1"/>'],
    })
    expect(page.connectors[0]).toMatchObject({ beginShapeId: null, endShapeId: '1' })
  })

  it('tells right-angle, straight and curved routing apart', async () => {
    const elbow: [number, number][] = [
      [0, 0],
      [2, 0],
      [2, -2],
    ]
    const page = await pageOf({
      cells: { RouteStyle: 0 },
      shapes: [
        line(1, [1, 8], [3, 6], {}, elbow),
        line(2, [1, 8], [3, 6], {}, [
          [0, 0],
          [0.5, -1.5],
          [2, -2],
        ]),
        line(3, [1, 8], [3, 6], { ObjType: 2 }),
        line(4, [1, 8], [3, 6], { ObjType: 2, ShapeRouteStyle: 2 }),
        line(5, [1, 8], [3, 6], { ObjType: 2, ShapeRouteStyle: 16 }),
        line(6, [1, 8], [3, 6], { ObjType: 2, ConLineRouteExt: 1 }),
        line(7, [1, 8], [3, 6], { ConLineRouteExt: 2 }, elbow),
        line(8, [1, 8], [3, 6], { ShapeRouteStyle: 1 }),
        shape({
          id: 9,
          cells: { PinX: 2, PinY: 7, Width: 2, Height: -2, BeginX: 1, BeginY: 8, EndX: 3, EndY: 6 },
          body: geometry([
            ['MoveTo', { X: 0, Y: 0 }],
            ['NURBSTo', { X: 2, Y: -2, A: 1, B: 1, C: 0, D: 1 }],
          ]),
        }),
      ],
    })
    expect(page.connectors.map((c) => c.routing)).toEqual([
      'rightAngle',
      'straight',
      'rightAngle',
      'straight',
      'straight',
      'straight',
      'curved',
      'rightAngle',
      'curved',
    ])
    expect(page.connectors[0].points).toEqual([
      { x: 96, y: 288 },
      { x: 288, y: 288 },
      { x: 288, y: 480 },
    ])
    expect(page.connectors[8].points).toHaveLength(2)
  })

  it('draws the parts of a group whose master is laid out as a line, and no line for the group', async () => {
    const part = (id: number, attrs: Record<string, number> = {}) =>
      shape({
        id,
        attrs,
        cells: {
          PinX: 1,
          PinY: 1,
          BeginX: 0,
          BeginY: 1,
          EndX: 2,
          EndY: 1,
          Width: 2,
          Height: 0,
          EndArrow: 13,
        },
        body: geometry([
          ['MoveTo', { X: 0, Y: 0 }],
          ['LineTo', { X: 2, Y: 0 }],
        ]),
      })
    const axis = {
      id: 4,
      nameU: 'x axis',
      shapes: [
        shape({
          id: 5,
          type: 'Group',
          cells: {
            PinX: 7,
            PinY: 0.5,
            Width: 2,
            Height: 1,
            BeginX: 6,
            BeginY: 0.5,
            EndX: 8,
            EndY: 0.5,
          },
          children: [part(6)],
        }),
      ],
    }
    const instance = shape({
      id: 1,
      type: 'Group',
      attrs: { Master: 4 },
      cells: { PinX: 3, PinY: 5, Width: 2, Height: 1 },
      children: [part(2, { MasterShape: 6 })],
    })
    const doc = await readVsdx(
      await buildVsdx({ masters: [axis], pages: [{ shapes: [instance] }] }),
    )
    const [page] = doc.pages
    expect(page.connectors).toHaveLength(1)
    expect(page.connectors[0]).toMatchObject({
      parentId: '1',
      endArrow: true,
      begin: { x: 192, y: 528 },
      end: { x: 384, y: 528 },
    })
    expect(page.shapes).toMatchObject([{ id: '1', kind: 'group' }])
  })

  it('follows the page route style and the dynamic connector master', async () => {
    const connector = {
      id: 4,
      nameU: 'Dynamic connector',
      shapes: [
        shape({
          id: 5,
          cells: { BeginX: 0, BeginY: 0, EndX: 1, EndY: 1, Width: 1, Height: 1, EndArrow: 13 },
          body: geometry([
            ['MoveTo', { X: 0, Y: 0 }],
            ['LineTo', { X: 1, Y: 1 }],
          ]),
        }),
      ],
    }
    const instance = shape({
      id: 1,
      attrs: { Master: 4 },
      cells: { PinX: 3, PinY: 5, Width: 4, Height: 2, BeginX: 1, BeginY: 4, EndX: 5, EndY: 6 },
    })
    const doc = await readVsdx(
      await buildVsdx({
        masters: [connector],
        pages: [{ shapes: [instance] }, { cells: { RouteStyle: 2 }, shapes: [instance] }],
      }),
    )
    expect(doc.pages[0].connectors[0]).toMatchObject({
      masterName: 'Dynamic connector',
      routing: 'rightAngle',
      endArrow: true,
      begin: { x: 96, y: 672 },
      end: { x: 480, y: 480 },
      points: [
        { x: 96, y: 672 },
        { x: 480, y: 480 },
      ],
    })
    expect(doc.pages[1].connectors[0].routing).toBe('straight')
  })

  it("reads the page's line jumps, and a connector's own over them", async () => {
    const read = async (page: Record<string, number>, own: Record<string, number>) => {
      const doc = await readVsdx(
        await buildVsdx({
          pages: [{ cells: page, shapes: [line(1, [0, 0], [4, 0], { ObjType: 2, ...own })] }],
        }),
      )
      return { page: doc.pages[0].lineJumps, own: doc.pages[0].connectors[0].jump }
    }
    // the page's horizontal lines in its gap style; last displayed hops the one on top
    expect(await read({ LineJumpCode: 1, LineJumpStyle: 2 }, {})).toEqual({
      page: { style: 'gap', on: 'horizontal' },
      own: undefined,
    })
    expect((await read({ LineJumpCode: 4 }, {})).page).toEqual({ style: 'arc' })
    // a connector as the page says, in a style of its own; always; never
    expect((await read({ LineJumpCode: 4 }, { ConLineJumpStyle: 3 })).own).toBe('square')
    expect(await read({ LineJumpCode: 0 }, { ConLineJumpCode: 2, ConLineJumpStyle: 4 })).toEqual({
      page: undefined,
      own: 'sharp',
    })
    for (const ConLineJumpCode of [1, 3, 4])
      expect((await read({ LineJumpCode: 1 }, { ConLineJumpCode })).own).toBe('never')
    // a page that names no line jumps has none, and its connectors need no "never"
    expect(await read({}, { ConLineJumpCode: 1 })).toEqual({ page: undefined, own: undefined })
  })

  it('places a connector inside a group on the page', async () => {
    const page = await pageOf({
      shapes: [
        shape({
          id: 1,
          type: 'Group',
          cells: { PinX: 4, PinY: 6, Width: 4, Height: 2 },
          children: [line(2, [0, 1], [4, 1])],
        }),
      ],
    })
    expect(page.connectors[0]).toMatchObject({
      parentId: '1',
      begin: { x: 192, y: 480 },
      end: { x: 576, y: 480 },
    })
  })

  it('names the head each arrow end is drawn with', async () => {
    const page = await pageOf({
      shapes: [1, 5, 10, 11, 22, 45, 14, 24, 25, 27, 28, 29, 30].map((type, i) =>
        line(i + 1, [1, i + 1], [3, i + 1], { BeginArrow: type }),
      ),
    })
    expect(page.connectors.map((c) => c.beginHead)).toEqual([
      'open',
      'triangle',
      'oval',
      'diamond',
      'hollowDiamond',
      'open',
      'hollowTriangle',
      'one',
      'onlyOne',
      'many',
      'oneOrMany',
      'zeroOrMany',
      'zeroOrOne',
    ])
  })
})
