import { describe, expect, it } from 'vitest'
import { shapeSchema, textOf, type ArrowShape, type Shape } from '../src/shared/board'
import { pixelCount } from '../src/main/bitmap'
import { drawioShapes } from '../src/renderer/import/drawio'
import { mermaidShapes } from '../src/renderer/import/mermaid'
import { htmlText } from '../src/renderer/import/xml'
import { detectMapping } from '../src/renderer/table-data/columns'
import { tableShapes, tableSpec, updatedFromTable } from '../src/renderer/table-data/diagram'
import { diagramTable } from '../src/renderer/table-data/export'

const ids = (prefix = 'n') => {
  let next = 0
  return () => `${prefix}${++next}`
}
const refused = (shapes: Shape[]) =>
  shapes.flatMap((shape) => {
    const parsed = shapeSchema.safeParse(shape)
    return parsed.success ? [] : [JSON.stringify(parsed.error.issues[0])]
  })
const arrows = (shapes: Shape[]) => shapes.filter((s): s is ArrowShape => s.type === 'arrow')
const took = (work: () => unknown) => {
  const start = performance.now()
  work()
  return performance.now() - start
}

describe('what an import or a table brings is what a board holds', () => {
  it('keeps a draw.io line end on its box where the box has a size in fractions', async () => {
    let cells = ''
    for (let i = 0; i < 60; i++) {
      const x = 13.978 + i * 7.123
      const y = 40.337 + i * 3.071
      const size = `width="${94.121 + i * 0.317}" height="${61.409 + i * 0.211}"`
      cells +=
        `<mxCell id="a${i}" value="a" vertex="1" parent="1"><mxGeometry x="${x}" y="${y}" ${size} as="geometry"/></mxCell>` +
        `<mxCell id="b${i}" value="b" vertex="1" parent="1"><mxGeometry x="${x + 400.5}" y="${y + 250.25}" ${size} as="geometry"/></mxCell>` +
        `<mxCell id="e${i}" style="edgeStyle=orthogonalEdgeStyle" edge="1" parent="1" source="a${i}" target="b${i}"><mxGeometry relative="1" as="geometry"><Array as="points"><mxPoint x="${x + 250.111}" y="${y + 20.5}"/></Array></mxGeometry></mxCell>`
    }
    const shapes = (await drawioShapes(
      `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>${cells}</root></mxGraphModel>`,
      ids(),
    ))!
    expect(arrows(shapes).filter((arrow) => arrow.fromAt || arrow.toAt).length).toBeGreaterThan(0)
    expect(refused(shapes)).toEqual([])
  })

  it('cuts a line label that a later row of the table gives', () => {
    const long = 'x'.repeat(300)
    const rows = [
      ['ID', 'Name', 'Next', 'Line label'],
      ['A', 'a', 'B', ''],
      ['A', 'a', 'B', long],
      ['B', 'b', '', ''],
    ]
    const { spec } = tableSpec(rows, detectMapping(rows))
    const drawn = tableShapes(spec, { x: 0, y: 0 }, ids())
    expect(arrows(drawn).map((arrow) => arrow.label?.length)).toEqual([200])
    expect(refused(drawn)).toEqual([])
    const first = [rows[0], rows[1], rows[3]]
    const before = tableShapes(tableSpec(first, detectMapping(first)).spec, { x: 0, y: 0 }, ids())
    expect(refused(updatedFromTable(before, spec, ids('u'))!.shapes)).toEqual([])
  })

  it('leaves a line without a key where the keys of its two objects are too long for one', () => {
    const rows = [
      ['ID', 'Name', 'Next'],
      ['A', 'a', 'B'],
      ['B', 'b', ''],
    ]
    const drawn = tableShapes(tableSpec(rows, detectMapping(rows)).spec, { x: 0, y: 0 }, ids())
    const keyed = drawn.map((shape) =>
      shape.type !== 'arrow' && shape.key ? { ...shape, key: shape.key.repeat(150) } : shape,
    )
    const table = diagramTable(keyed, ids('t'))!
    expect(table.rows).toHaveLength(3)
    expect(refused(table.shapes)).toEqual([])
  })
})

describe('a long line of text does not hold the importer up', () => {
  const blank = ' '.repeat(80_000)

  it('reads a class diagram past a line with a long run of blanks', () => {
    const source = `classDiagram\n  A <|-- B\n  A${blank}x\n  C --> A`
    let shapes: Shape[] | undefined
    expect(took(() => (shapes = mermaidShapes(source, ids())))).toBeLessThan(1000)
    expect(arrows(shapes!)).toHaveLength(2)
  })

  it('reads a line with a long run of blanks that are not spaces', () => {
    const source = `classDiagram\n  A${'\u00a0'.repeat(80_000)}x\n  C --> A`
    expect(took(() => mermaidShapes(source, ids()))).toBeLessThan(1000)
  })

  it('keeps the blanks a name is written with', () => {
    const shapes = mermaidShapes(
      'classDiagram\n  class `Order  Item` {\n    +id\n  }\n  `Order  Item` --> B',
      ids(),
    )!
    expect(shapes.filter((shape) => shape.type !== 'arrow')).toHaveLength(2)
    expect(arrows(shapes)).toHaveLength(1)
  })

  it('keeps a relation whose label is long, cut to what a line holds', () => {
    const source = `classDiagram\n  A --> B : ${'word '.repeat(600)}\n  C --> D : short`
    const lines = arrows(mermaidShapes(source, ids())!)
    expect(lines.map((line) => line.label?.length)).toEqual([200, 5])
  })

  it('reads an entity diagram past a name with a long run of blanks after it', () => {
    const source = `erDiagram\n  ORDER ||--o{ LINE : has\n  A${blank}x\n`
    let shapes: Shape[] | undefined
    expect(took(() => (shapes = mermaidShapes(source, ids())))).toBeLessThan(1000)
    expect(arrows(shapes!)).toHaveLength(1)
  })

  it('parts a draw.io label at its rules, however many are left open', async () => {
    const value = `Name&lt;hr&gt;+id${'&lt;hr'.repeat(40_000)}`
    const model = `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/><mxCell id="a" value="${value}" vertex="1" parent="1"><mxGeometry x="0" y="0" width="120" height="80" as="geometry"/></mxCell></root></mxGraphModel>`
    const start = performance.now()
    const shapes = (await drawioShapes(model, ids()))!
    expect(performance.now() - start).toBeLessThan(1000)
    expect(textOf(shapes[0])).toMatch(/^Name\n---\n\+id<hr<hr/)
  })

  it('reads a label with a long run of blanks in no time', () => {
    expect(took(() => htmlText(`<b>a</b>${blank}x`))).toBeLessThan(1000)
  })

  it('reads the text of a label as before', () => {
    expect(htmlText('<span title="a<b">t</span>')).toBe('t')
    expect(htmlText('a < b > c')).toBe('a  c')
    expect(htmlText('<div>one  \t</div><div>two</div>  ')).toBe('one\ntwo')
    expect(htmlText('<b>x</b> 1 < 2')).toBe('x 1 < 2')
    expect(htmlText('a<br>b<br/>   <i>c</i> &amp; d')).toBe('a\nb\n   c & d')
  })
})

describe('pixelCount', () => {
  it('reads the size a PNG, a JPEG and a Windows bitmap state', () => {
    const png = new Uint8Array(24)
    const view = new DataView(png.buffer)
    view.setUint32(0, 0x89504e47)
    view.setUint32(16, 12000)
    view.setUint32(20, 9000)
    expect(pixelCount(png)).toBe(108_000_000)

    // an APP0 segment, then a progressive start of frame
    const jpeg = new Uint8Array([
      0xff, 0xd8, 0xff, 0xe0, 0x00, 0x04, 0x00, 0x00, 0xff, 0xc2, 0x00, 0x0b, 0x08, 0x03, 0xe8,
      0x07, 0xd0, 0x03, 0x00, 0x00,
    ])
    expect(pixelCount(jpeg)).toBe(2_000_000)

    const bmp = new Uint8Array(54)
    const header = new DataView(bmp.buffer)
    header.setUint16(0, 0x424d)
    header.setInt32(18, 8000, true)
    header.setInt32(22, -6000, true)
    expect(pixelCount(bmp)).toBe(48_000_000)

    // a marker without a length before the frame does not hide it
    const restart = new Uint8Array([0xff, 0xd8, 0xff, 0xd0, ...jpeg.subarray(2)])
    expect(pixelCount(restart)).toBe(2_000_000)
    // nor does a byte that belongs to no segment
    expect(pixelCount(new Uint8Array([0xff, 0xd8, 0x00, ...jpeg.subarray(2)]))).toBe(2_000_000)
    // a fill byte before the marker, as a JPEG may have
    expect(pixelCount(new Uint8Array([0xff, 0xd8, 0xff, ...jpeg.subarray(8)]))).toBe(2_000_000)
    expect(pixelCount(new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]))).toBeUndefined()
    // one of these formats without a size to read
    expect(pixelCount(jpeg.subarray(0, 8))).toBe(Infinity)
  })
})
