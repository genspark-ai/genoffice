// @vitest-environment jsdom
import { deflateRaw } from 'pako'
import { describe, expect, it } from 'vitest'
import {
  drawioToExcalidraw,
  excalidrawToDrawio,
  parseExcalidrawFile,
  serializeExcalidrawFile,
  type ExcalidrawElement,
} from '../src/shared/convert'
import { drawioPages } from '../src/shared/drawio-pages'
import { mergeGeneratedModel } from '../src/shared/drawio-edit'

const DRAWIO = `<mxfile host="test"><diagram id="p1" name="Page-1"><mxGraphModel dx="1000" dy="800"><root>
<mxCell id="0"/><mxCell id="1" parent="0"/>
<mxCell id="2" value="Start" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#dae8fc;strokeColor=#6c8ebf;" vertex="1" parent="1"><mxGeometry x="40" y="40" width="120" height="60" as="geometry"/></mxCell>
<mxCell id="3" value="End &amp; done" style="ellipse;whiteSpace=wrap;html=1;fillColor=#d5e8d4;" vertex="1" parent="1"><mxGeometry x="260" y="40" width="120" height="60" as="geometry"/></mxCell>
<mxCell id="4" value="" style="endArrow=classic;html=1;" edge="1" parent="1" source="2" target="3"><mxGeometry relative="1" as="geometry"/></mxCell>
</root></mxGraphModel></diagram></mxfile>`

const MODEL = `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
<mxCell id="a" value="A" style="rounded=0;whiteSpace=wrap;html=1;" vertex="1" parent="1"><mxGeometry x="10" y="10" width="80" height="40" as="geometry"/></mxCell>
<mxCell id="b" value="B" style="whiteSpace=wrap;html=1;" vertex="1" parent="1"><mxGeometry x="160" y="10" width="80" height="40" as="geometry"/></mxCell>
<mxCell id="c" style="endArrow=classic;" edge="1" parent="1" source="a" target="b"><mxGeometry relative="1" as="geometry"/></mxCell>
</root></mxGraphModel>`

const FLOW_DRAWIO = `<mxfile><diagram id="p" name="P"><mxGraphModel><root>
<mxCell id="0"/><mxCell id="1" parent="0"/>
<mxCell id="a" value="开始" vertex="1" parent="1"><mxGeometry x="40" y="100" width="120" height="60" as="geometry"/></mxCell>
<mxCell id="b" value="处理" vertex="1" parent="1"><mxGeometry x="240" y="100" width="120" height="60" as="geometry"/></mxCell>
<mxCell id="c" value="结束" vertex="1" parent="1"><mxGeometry x="440" y="100" width="120" height="60" as="geometry"/></mxCell>
<mxCell id="e1" style="endArrow=classic;html=1;" edge="1" parent="1" source="a" target="b"><mxGeometry relative="1" as="geometry"><Array as="points"><mxPoint x="200" y="130"/></Array></mxGeometry></mxCell>
<mxCell id="e2" style="endArrow=classic;html=1;" edge="1" parent="1" source="b" target="c"><mxGeometry relative="1" as="geometry"><Array as="points"><mxPoint x="400" y="130"/></Array></mxGeometry></mxCell>
</root></mxGraphModel></diagram></mxfile>`

function rectangle(
  id: string,
  x: number,
  y: number,
  width: number,
  height: number,
): ExcalidrawElement {
  return {
    id,
    type: 'rectangle',
    x,
    y,
    width,
    height,
    angle: 0,
    strokeColor: '#1e1e1e',
    backgroundColor: '#ffffff',
    strokeStyle: 'solid',
    opacity: 100,
    roundness: null,
    boundElements: [],
    isDeleted: false,
    groupIds: [],
  }
}

function linear(
  id: string,
  type: 'arrow' | 'line',
  x: number,
  y: number,
  points: [number, number][],
  bindings?: { start?: string | null; end?: string | null },
): ExcalidrawElement {
  return {
    id,
    type,
    x,
    y,
    width: Math.max(...points.map(([px]) => Math.abs(px))),
    height: Math.max(...points.map(([, py]) => Math.abs(py))),
    angle: 0,
    points,
    startBinding: bindings?.start ? { elementId: bindings.start, focus: 0, gap: 4 } : null,
    endBinding: bindings?.end ? { elementId: bindings.end, focus: 0, gap: 4 } : null,
    startArrowhead: null,
    endArrowhead: type === 'arrow' ? 'arrow' : null,
    strokeColor: '#1e1e1e',
    strokeStyle: 'solid',
    opacity: 100,
    isDeleted: false,
    groupIds: [],
  }
}

function flowScene(): ExcalidrawElement[] {
  return [
    rectangle('a', 40, 100, 120, 60),
    rectangle('b', 240, 100, 120, 60),
    rectangle('c', 440, 100, 120, 60),
    linear(
      'e1',
      'arrow',
      160,
      130,
      [
        [0, 0],
        [40, 0],
        [80, 0],
      ],
      { start: 'a', end: 'b' },
    ),
    linear(
      'e2',
      'arrow',
      360,
      130,
      [
        [0, 0],
        [40, 0],
        [80, 0],
      ],
      { start: 'b', end: 'c' },
    ),
  ]
}

function cell(xml: string, id: string): Element {
  const doc = new DOMParser().parseFromString(xml, 'text/xml')
  const found = Array.from(doc.getElementsByTagName('mxCell')).find(
    (item) => item.getAttribute('id') === id,
  )
  if (!found) throw new Error(`missing cell ${id}`)
  return found
}

function cellGeometry(xml: string, id: string): Element | undefined {
  return cell(xml, id).getElementsByTagName('mxGeometry')[0]
}

function waypoints(geometry: Element | undefined): { x: number; y: number }[] {
  const array = geometry
    ? Array.from(geometry.children).find(
        (child) => child.tagName === 'Array' && child.getAttribute('as') === 'points',
      )
    : undefined
  const points = array ? Array.from(array.getElementsByTagName('mxPoint')) : []
  return points.map((point) => ({
    x: Number(point.getAttribute('x')),
    y: Number(point.getAttribute('y')),
  }))
}

function terminal(edge: Element, as: string): { x: number; y: number } | undefined {
  const point = Array.from(edge.getElementsByTagName('mxPoint')).find(
    (item) => item.getAttribute('as') === as,
  )
  return point
    ? { x: Number(point.getAttribute('x')), y: Number(point.getAttribute('y')) }
    : undefined
}

describe('draw.io -> Excalidraw', () => {
  it('maps shapes, labels, colors, and bound arrows', () => {
    const { data, warnings } = drawioToExcalidraw(DRAWIO)
    expect(warnings).toEqual([])
    const shapes = data.elements.filter((element) => element.type !== 'text')
    expect(shapes.map((element) => element.type)).toEqual(['rectangle', 'ellipse', 'arrow'])
    const rectangle = shapes[0]
    expect(rectangle.x).toBe(40)
    expect(rectangle.backgroundColor).toBe('#dae8fc')
    expect(Array.isArray(rectangle.boundElements)).toBe(true)
    const arrow = shapes[2]
    expect(arrow.startBinding).toEqual({ elementId: '2', focus: 0, gap: 4 })
    expect(arrow.endBinding).toEqual({ elementId: '3', focus: 0, gap: 4 })
    expect((arrow.points as unknown[]).length).toBe(2)
    expect(data.elements.some((element) => element.text === 'End & done')).toBe(true)
  })

  it('keeps edge labels as bound text', () => {
    const xml = DRAWIO.replace('value="" style="endArrow', 'value="go" style="endArrow')
    const { data } = drawioToExcalidraw(xml)
    const arrow = data.elements.find((element) => element.id === '4')!
    expect(arrow.boundElements).toContainEqual({ type: 'text', id: '4-text' })
    const label = data.elements.find((element) => element.containerId === '4')
    expect(label?.type).toBe('text')
    expect(label?.text).toBe('go')
  })

  it('decompresses draw.io compressed pages', () => {
    const inner = MODEL
    const bytes = deflateRaw(new TextEncoder().encode(encodeURIComponent(inner)))
    const compressed = Buffer.from(bytes).toString('base64')
    const xml = `<mxfile><diagram id="p1" name="Page-1">${compressed}</diagram></mxfile>`
    const { pages } = drawioPages(xml)
    expect(pages[0].model).toContain('<mxGraphModel>')
    expect(drawioToExcalidraw(xml).data.elements.length).toBeGreaterThan(0)
  })

  it('reads edge waypoints as page coordinates, not source-relative offsets', () => {
    // Regression: adding the source center here moved both bends to (100, 0)
    // and made horizontal flow arrows shoot across the canvas.
    const { data } = drawioToExcalidraw(FLOW_DRAWIO)
    const first = data.elements.find((element) => element.id === 'e1')!
    const second = data.elements.find((element) => element.id === 'e2')!
    // The ends are clipped to each rectangle's outline: 160 -> 240 and
    // 360 -> 440, with the absolute bend in between.
    expect({ x: first.x, y: first.y }).toEqual({ x: 160, y: 130 })
    expect(first.points).toEqual([
      [0, 0],
      [40, 0],
      [80, 0],
    ])
    expect({ x: second.x, y: second.y }).toEqual({ x: 360, y: 130 })
    expect(second.points).toEqual([
      [0, 0],
      [40, 0],
      [80, 0],
    ])
  })

  it('honours draw.io exit/entry connection constraints', () => {
    const xml = `<mxfile><diagram id="p" name="P"><mxGraphModel><root>
<mxCell id="0"/><mxCell id="1" parent="0"/>
<mxCell id="a" vertex="1" parent="1"><mxGeometry x="40" y="100" width="120" height="60" as="geometry"/></mxCell>
<mxCell id="b" style="ellipse;" vertex="1" parent="1"><mxGeometry x="240" y="100" width="120" height="60" as="geometry"/></mxCell>
<mxCell id="e" style="endArrow=classic;exitX=0.5;exitY=1;entryX=0.5;entryY=0;" edge="1" parent="1" source="a" target="b"><mxGeometry relative="1" as="geometry"/></mxCell>
</root></mxGraphModel></diagram></mxfile>`
    const { data } = drawioToExcalidraw(xml)
    const arrow = data.elements.find((element) => element.id === 'e')!
    expect({ x: arrow.x, y: arrow.y }).toEqual({ x: 100, y: 160 })
    expect(arrow.points).toEqual([
      [0, 0],
      [200, -60],
    ])
  })

  it('keeps start arrowheads and single-end bindings', () => {
    const xml = `<mxfile><diagram id="p" name="P"><mxGraphModel><root>
<mxCell id="0"/><mxCell id="1" parent="0"/>
<mxCell id="a" vertex="1" parent="1"><mxGeometry x="40" y="100" width="120" height="60" as="geometry"/></mxCell>
<mxCell id="r" style="startArrow=classic;endArrow=none;" edge="1" parent="1" target="a"><mxGeometry relative="1" as="geometry"><mxPoint x="300" y="130" as="sourcePoint"/></mxGeometry></mxCell>
<mxCell id="d" edge="1" parent="1"><mxGeometry relative="1" as="geometry"><mxPoint x="10" y="10" as="sourcePoint"/><mxPoint x="110" y="10" as="targetPoint"/></mxGeometry></mxCell>
</root></mxGraphModel></diagram></mxfile>`
    const { data } = drawioToExcalidraw(xml)
    const reverse = data.elements.find((element) => element.id === 'r')!
    expect(reverse.type).toBe('arrow')
    expect(reverse.startArrowhead).toBe('arrow')
    expect(reverse.endArrowhead).toBeNull()
    expect(reverse.startBinding).toBeNull()
    expect(reverse.endBinding).toEqual({ elementId: 'a', focus: 0, gap: 4 })
    expect({ x: reverse.x, y: reverse.y }).toEqual({ x: 300, y: 130 })
    // mxGraph's default edge style ends with a classic arrow even when the
    // style attribute is missing.
    const plain = data.elements.find((element) => element.id === 'd')!
    expect(plain.type).toBe('arrow')
    expect(plain.endArrowhead).toBe('arrow')
    expect(plain.points).toEqual([
      [0, 0],
      [100, 0],
    ])
  })
})

function labelText(
  id: string,
  containerId: string,
  text: string,
  x: number,
  y: number,
): ExcalidrawElement {
  return {
    id,
    type: 'text',
    x,
    y,
    width: 120,
    height: 20,
    angle: 0,
    text,
    originalText: text,
    fontSize: 14,
    fontFamily: 2,
    textAlign: 'center',
    verticalAlign: 'middle',
    containerId,
    lineHeight: 1.25,
    baseline: 14,
    autoResize: false,
    strokeColor: '#1e1e1e',
    backgroundColor: 'transparent',
    strokeStyle: 'solid',
    opacity: 100,
    isDeleted: false,
    groupIds: [],
    boundElements: [],
  }
}

describe('Excalidraw -> draw.io', () => {
  it('writes arrow labels onto the edge and round-trips them', () => {
    const scene = [
      ...flowScene(),
      labelText('e1-text', 'e1', '未登录', 200, 130),
      labelText('e2-text', 'e2', 'A & B', 400, 130),
    ]
    const { data } = excalidrawToDrawio(scene)
    expect(cell(data.xml, 'e1').getAttribute('value')).toBe('未登录')
    expect(cell(data.xml, 'e2').getAttribute('value')).toBe('A & B')
    // The label is part of the edge, not a second text vertex.
    const textVertices = Array.from(
      new DOMParser().parseFromString(data.xml, 'text/xml').getElementsByTagName('mxCell'),
    ).filter(
      (item) =>
        item.getAttribute('vertex') === '1' &&
        (item.getAttribute('value') === '未登录' || item.getAttribute('value') === 'A & B'),
    )
    expect(textVertices).toHaveLength(0)

    const back = drawioToExcalidraw(data.xml).data.elements
    expect(back.find((element) => element.containerId === 'e1')?.text).toBe('未登录')
    expect(back.find((element) => element.containerId === 'e2')?.text).toBe('A & B')
  })

  it('round-trips through a second conversion', () => {
    const first = drawioToExcalidraw(DRAWIO)
    const converted = excalidrawToDrawio(first.data.elements)
    expect(converted.data.xml).toContain('<mxCell')
    expect(converted.data.xml).toContain('value="Start"')
    const second = drawioToExcalidraw(converted.data.xml)
    expect(second.data.elements.filter((element) => element.type === 'rectangle')).toHaveLength(1)
    expect(second.data.elements.filter((element) => element.type === 'arrow')).toHaveLength(1)
  })

  it('writes bent bound arrows in page coordinates', () => {
    // Regression: waypoints were written relative to the source center, so both
    // arrows in a horizontal flow collapsed onto the same point near (0, 0).
    const { data } = excalidrawToDrawio(flowScene())
    expect(waypoints(cellGeometry(data.xml, 'e1'))).toEqual([{ x: 200, y: 130 }])
    expect(waypoints(cellGeometry(data.xml, 'e2'))).toEqual([{ x: 400, y: 130 }])
    const third = drawioToExcalidraw(data.xml)
    for (const id of ['e1', 'e2']) {
      const arrow = third.data.elements.find((element) => element.id === id)!
      expect(arrow.points).toEqual([
        [0, 0],
        [40, 0],
        [80, 0],
      ])
    }
  })

  it('preserves single-end bindings and floating endpoints', () => {
    const elements: ExcalidrawElement[] = [
      rectangle('a', 40, 100, 120, 60),
      linear(
        'e',
        'arrow',
        160,
        130,
        [
          [0, 0],
          [150, 0],
        ],
        { start: 'a', end: null },
      ),
    ]
    const { data } = excalidrawToDrawio(elements)
    const edge = cell(data.xml, 'e')
    expect(edge.getAttribute('source')).toBe('a')
    expect(edge.getAttribute('target')).toBeNull()
    expect(terminal(edge, 'targetPoint')).toEqual({ x: 310, y: 130 })
    expect(terminal(edge, 'sourcePoint')).toBeUndefined()

    const back = drawioToExcalidraw(data.xml)
    const arrow = back.data.elements.find((element) => element.id === 'e')!
    expect(arrow.startBinding).toEqual({ elementId: 'a', focus: 0, gap: 4 })
    expect(arrow.endBinding).toBeNull()
    // The source end is clipped to the rectangle's right edge; the floating
    // end stays at its absolute target point.
    expect({ x: arrow.x, y: arrow.y }).toEqual({ x: 160, y: 130 })
    expect(arrow.points).toEqual([
      [0, 0],
      [150, 0],
    ])
  })

  it('preserves floating polylines and reverse arrows', () => {
    const elements: ExcalidrawElement[] = [
      linear('l', 'line', 10, 20, [
        [0, 0],
        [50, 40],
        [100, 0],
      ]),
      {
        ...linear('r', 'arrow', 10, 100, [
          [0, 0],
          [100, 0],
        ]),
        startArrowhead: 'arrow',
        endArrowhead: null,
      },
    ]
    const { data } = excalidrawToDrawio(elements)
    const line = cell(data.xml, 'l')
    expect(line.getAttribute('style')).toContain('endArrow=none')
    expect(terminal(line, 'sourcePoint')).toEqual({ x: 10, y: 20 })
    expect(terminal(line, 'targetPoint')).toEqual({ x: 110, y: 20 })
    expect(waypoints(cellGeometry(data.xml, 'l'))).toEqual([{ x: 60, y: 60 }])
    expect(cell(data.xml, 'r').getAttribute('style')).toContain('startArrow=classic')

    const back = drawioToExcalidraw(data.xml)
    const polyline = back.data.elements.find((element) => element.id === 'l')!
    expect(polyline.type).toBe('line')
    expect(polyline.points).toEqual([
      [0, 0],
      [50, 40],
      [100, 0],
    ])
    const reverse = back.data.elements.find((element) => element.id === 'r')!
    expect(reverse.startArrowhead).toBe('arrow')
    expect(reverse.endArrowhead).toBeNull()
  })

  it('reads and writes .excalidraw JSON', () => {
    const scene = parseExcalidrawFile(
      JSON.stringify({
        type: 'excalidraw',
        elements: [{ id: 'x', type: 'text', x: 1, y: 2, width: 10, height: 10, text: 'hi' }],
      }),
    )
    expect(scene?.elements[0].id).toBe('x')
    const json = JSON.parse(serializeExcalidrawFile(scene!))
    expect(json.elements[0].text).toBe('hi')
  })
})

describe('generated diagram merge', () => {
  it('adds generated cells beside existing content with unique ids', () => {
    const { xml } = mergeGeneratedModel(DRAWIO, 0, MODEL)
    expect(xml).toContain('id="ai-a"')
    expect(xml).toContain('id="ai-b"')
    const cells = xml.match(/<mxCell\b/g) ?? []
    expect(cells.length).toBeGreaterThanOrEqual(8)
  })

  it('shifts edge waypoints with the generated vertices', () => {
    // Regression: bound edges kept their page-coordinate bends in place while
    // the shapes moved right, so merged AI diagrams drew arrows off-canvas.
    const generated = `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
<mxCell id="ga" vertex="1" parent="1"><mxGeometry x="10" y="10" width="80" height="40" as="geometry"/></mxCell>
<mxCell id="gb" vertex="1" parent="1"><mxGeometry x="160" y="10" width="80" height="40" as="geometry"/></mxCell>
<mxCell id="ge" style="endArrow=classic;" edge="1" parent="1" source="ga" target="gb"><mxGeometry relative="1" as="geometry"><Array as="points"><mxPoint x="120" y="30"/></Array></mxGeometry></mxCell>
</root></mxGraphModel>`
    // DRAWIO's rightmost edge is 380, so generated content moves by 460.
    const { xml } = mergeGeneratedModel(DRAWIO, 0, generated)
    expect(waypoints(cellGeometry(xml, 'ai-ge'))).toEqual([{ x: 580, y: 30 }])
    expect(cell(xml, 'ai-ge').getAttribute('source')).toBe('ai-ga')
  })
})
