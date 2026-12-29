import JSZip from 'jszip'
import { describe, expect, it, vi } from 'vitest'
import {
  readVsdx,
  writeVsdx,
  type VisioPath,
  type VsdxDrawPage,
  type VsdxDrawShape,
} from '../src/index'
import { PNG } from './fixture'

const square = (x: number, y: number, width: number, height: number): VisioPath => ({
  filled: true,
  stroked: true,
  segments: [
    ['M', x, y],
    ['L', x + width, y],
    ['L', x + width, y + height],
    ['L', x, y + height],
    ['Z'],
  ],
})

const page = (items: VsdxDrawPage['items']): VsdxDrawPage[] => [
  { name: 'Flow', width: 800, height: 600, items },
]

describe('writeVsdx', () => {
  it('writes shapes the reader places, paints and letters the same way', async () => {
    const box = { x: 100, y: 50, width: 200, height: 100 }
    const bytes = await writeVsdx(
      page([
        {
          key: 'a',
          box,
          paths: [square(100, 50, 200, 100)],
          fill: '#DBEAFE',
          line: { color: '#334155', weight: 2, dash: 'dash' },
          text: {
            value: 'Review & <sign>\nline two',
            size: 16,
            color: '#112233',
            bold: true,
            align: 'left',
            vertical: 'top',
            box: { x: 110, y: 60, width: 180, height: 40 },
          },
        },
      ]),
    )
    const doc = await readVsdx(bytes)
    expect(doc.warnings).toEqual([])
    expect(doc.pages[0]).toMatchObject({ name: 'Flow', width: 800, height: 600 })
    const [shape] = doc.pages[0].shapes
    expect(shape).toMatchObject({
      box,
      kind: 'rectangle',
      text: 'Review & <sign>\nline two',
      textBox: { x: 110, y: 60, width: 180, height: 40 },
      fill: { color: '#dbeafe' },
      line: { color: '#334155', weight: 2, dash: 'dash' },
      textStyle: { size: 16, bold: true, color: '#112233', align: 'left', vertical: 'top' },
    })
    expect(shape.paths[0].segments.slice(0, 3)).toEqual([
      ['M', 100, 50],
      ['L', 300, 50],
      ['L', 300, 150],
    ])
  })

  it('keeps curves, unfilled outlines and shapes with no fill or line', async () => {
    const curve: VisioPath = {
      filled: false,
      stroked: true,
      segments: [
        ['M', 10, 10],
        ['C', 20, 0, 40, 0, 50, 10],
      ],
    }
    const doc = await readVsdx(
      await writeVsdx(
        page([
          {
            box: { x: 10, y: 0, width: 40, height: 10 },
            paths: [curve],
            line: { color: '#ff0000', weight: 1 },
          },
          {
            box: { x: 0, y: 100, width: 50, height: 20 },
            text: {
              value: 'bare',
              size: 12,
              color: '#000000',
              align: 'center',
              vertical: 'middle',
            },
          },
        ]),
      ),
    )
    const [curved, bare] = doc.pages[0].shapes
    expect(curved.paths[0]).toMatchObject({ filled: false, stroked: true })
    expect(curved.paths[0].segments[1]).toEqual(['C', 20, 0, 40, 0, 50, 10])
    expect(curved.fill.color).toBeNull()
    expect(bare).toMatchObject({ kind: 'text', fill: { color: null }, line: { color: null } })
  })

  it('glues connectors to the shapes they name, whichever is drawn first', async () => {
    const doc = await readVsdx(
      await writeVsdx(
        page([
          {
            from: 'a',
            to: 'b',
            points: [
              { x: 150, y: 100 },
              { x: 150, y: 160 },
              { x: 400, y: 160 },
              { x: 400, y: 200 },
            ],
            routing: 'rightAngle',
            beginArrow: false,
            endArrow: true,
            line: { color: '#253247', weight: 3 },
            text: {
              value: 'yes',
              size: 14,
              color: '#253247',
              align: 'center',
              vertical: 'middle',
              box: { x: 250, y: 150, width: 40, height: 20 },
            },
          },
          {
            key: 'a',
            box: { x: 100, y: 50, width: 100, height: 50 },
            paths: [square(100, 50, 100, 50)],
            fill: '#ffffff',
          },
          {
            key: 'b',
            box: { x: 350, y: 200, width: 100, height: 50 },
            paths: [square(350, 200, 100, 50)],
            fill: '#ffffff',
          },
        ]),
      ),
    )
    const [connector] = doc.pages[0].connectors
    const [a, b] = doc.pages[0].shapes
    expect(connector).toMatchObject({
      beginShapeId: a.id,
      endShapeId: b.id,
      routing: 'rightAngle',
      beginArrow: false,
      endArrow: true,
      text: 'yes',
      line: { color: '#253247', weight: 3 },
    })
    expect(connector.points).toEqual([
      { x: 150, y: 100 },
      { x: 150, y: 160 },
      { x: 400, y: 160 },
      { x: 400, y: 200 },
    ])
  })

  it('stores pictures as parts and places group children on the page', async () => {
    const bytes = await writeVsdx(
      page([
        { box: { x: 20, y: 20, width: 64, height: 48 }, image: { mime: 'image/png', bytes: PNG } },
        {
          box: { x: 200, y: 200, width: 100, height: 100 },
          children: [
            {
              box: { x: 210, y: 220, width: 30, height: 40 },
              paths: [square(210, 220, 30, 40)],
              fill: '#00ff00',
            },
          ],
        },
      ]),
    )
    const doc = await readVsdx(bytes)
    const [picture, group, part] = doc.pages[0].shapes
    expect(picture).toMatchObject({ kind: 'image', box: { x: 20, y: 20, width: 64, height: 48 } })
    expect(picture.image).toMatchObject({ mime: 'image/png' })
    expect(Array.from(picture.image!.bytes)).toEqual(Array.from(PNG))
    expect(part).toMatchObject({
      parentId: group.id,
      box: { x: 210, y: 220, width: 30, height: 40 },
    })
    const zip = await JSZip.loadAsync(bytes)
    expect(Object.keys(zip.files)).toContain('visio/media/image1.png')
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('Extension="png"')
  })

  it('writes an empty page for a drawing with none, and the same bytes each time', async () => {
    const empty = await writeVsdx([])
    expect((await readVsdx(empty)).pages).toHaveLength(1)
    vi.useFakeTimers({ toFake: ['Date'] })
    try {
      vi.setSystemTime(Date.now() + 90_000)
      expect(Array.from(await writeVsdx([]))).toEqual(Array.from(empty))
    } finally {
      vi.useRealTimers()
    }
  })

  it('gives a reader without gradient stops a two-colour pattern and underlined words', async () => {
    const stops = [
      { offset: 0, color: '#ffffff' },
      { offset: 1, color: '#c0c0c0' },
    ]
    const shape = (y: number, gradient: VsdxDrawShape['gradient']): VsdxDrawShape => ({
      box: { x: 0, y, width: 100, height: 50 },
      paths: [square(0, y, 100, 50)],
      fill: '#ffffff',
      gradient,
      text: {
        value: 'a',
        size: 12,
        color: '#000000',
        underline: true,
        align: 'center',
        vertical: 'middle',
      },
    })
    const bytes = await writeVsdx(
      page([
        shape(0, { kind: 'radial', cx: 1, cy: 1, stops }),
        shape(100, { kind: 'linear', angle: 90, stops }),
      ]),
    )
    const xml = await (await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string')
    expect(xml.match(/N="FillPattern" V="(\d+)"/g)).toEqual([
      'N="FillPattern" V="39"',
      'N="FillPattern" V="28"',
    ])
    expect(xml.match(/N="FillBkgnd" V="#c0c0c0"/g)).toHaveLength(2)
    const doc = await readVsdx(bytes)
    expect(doc.pages[0].shapes.map((item) => item.textStyle.underline)).toEqual([true, true])
  })

  it('writes a fill that shows through or runs through stops, and the heads of a line', async () => {
    const gradient = {
      kind: 'radial' as const,
      cx: 0,
      cy: 0,
      stops: [
        { offset: 0, color: '#ffffff' },
        { offset: 1, color: '#c0c0c0' },
      ],
    }
    const sweep = { kind: 'linear' as const, angle: 135, stops: gradient.stops }
    const doc = await readVsdx(
      await writeVsdx(
        page([
          {
            box: { x: 0, y: 0, width: 100, height: 50 },
            paths: [square(0, 0, 100, 50)],
            fill: '#d9d9d9',
            fillOpacity: 0.6,
          },
          {
            box: { x: 0, y: 100, width: 100, height: 50 },
            paths: [square(0, 100, 100, 50)],
            fill: '#ffffff',
            gradient,
          },
          {
            box: { x: 0, y: 200, width: 100, height: 50 },
            paths: [square(0, 200, 100, 50)],
            fill: '#ffffff',
            gradient: sweep,
          },
          {
            box: { x: 0, y: 300, width: 100, height: 50 },
            paths: [square(0, 300, 100, 50)],
            fill: '#1f3864',
            fillOpacity: 0,
            gradient,
          },
          {
            points: [
              { x: 200, y: 0 },
              { x: 300, y: 0 },
            ],
            routing: 'straight',
            beginArrow: true,
            endArrow: true,
            beginHead: 'diamond',
            endHead: 'triangle',
            line: { color: '#253247', weight: 2, dash: 'dot' },
          },
        ]),
      ),
    )
    const [clear, radial, linear, gone] = doc.pages[0].shapes
    expect(gone.fill).toMatchObject({ color: '#1f3864', opacity: 0, gradient })
    expect(clear.fill).toMatchObject({ color: '#d9d9d9', opacity: 0.6 })
    expect(radial.fill.gradient).toEqual(gradient)
    expect(linear.fill.gradient).toEqual(sweep)
    expect(doc.pages[0].connectors[0]).toMatchObject({
      beginHead: 'diamond',
      endHead: 'triangle',
      line: { dash: 'dot' },
    })
  })
})
