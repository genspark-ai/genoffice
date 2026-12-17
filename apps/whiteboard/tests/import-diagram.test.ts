import { deflateRawSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { blankBoard, boardSchema, type ArrowShape, type Shape } from '../src/shared/board'
import { followConnectors } from '../src/renderer/connectors'
import { extent } from '../src/renderer/geometry'
import { drawioShapes } from '../src/renderer/import/drawio'
import { excalidrawShapes } from '../src/renderer/import/excalidraw'
import {
  DIAGRAM_FILE_RE,
  importDiagram,
  pastedDiagram,
} from '../src/renderer/import/import-diagram'
import { hexColor } from '../src/renderer/import/look'
import { mermaidShapes } from '../src/renderer/import/mermaid'
import { htmlText, parseXml } from '../src/renderer/import/xml'

const ids = () => {
  let next = 0
  return () => `n${++next}`
}
const arrows = (shapes: Shape[]) => shapes.filter((s): s is ArrowShape => s.type === 'arrow')
const named = (shapes: Shape[], text: string) =>
  shapes.find((shape) => 'text' in shape && shape.text === text)!
const valid = (shapes: Shape[]) => {
  const parsed = boardSchema.safeParse({ ...blankBoard('t'), shapes: followConnectors(shapes) })
  expect(parsed.success ? '' : JSON.stringify(parsed.error.issues.slice(0, 3))).toBe('')
}
const joined = (shapes: Shape[]) =>
  arrows(shapes).map((arrow) => {
    const end = (id?: string) => {
      const shape = shapes.find((item) => item.id === id)
      return shape && 'text' in shape ? shape.text : undefined
    }
    return `${end(arrow.from)}>${end(arrow.to)}${arrow.label ? `:${arrow.label}` : ''}`
  })

describe('xml', () => {
  it('reads elements, attributes, text, CDATA and entities', () => {
    const top = parseXml(
      `<?xml version="1.0"?><!-- c --><a x="1 &lt; 2" y='q'><b/>t &amp; u<![CDATA[<raw>]]><c>&#65;&#x42;</c></a>`,
    )!
    expect(top.name).toBe('a')
    expect(top.attrs).toEqual({ x: '1 < 2', y: 'q' })
    expect(top.text).toBe('t & u<raw>')
    expect(top.children.map((child) => child.name)).toEqual(['b', 'c'])
    expect(top.children[1].text).toBe('AB')
  })

  it('gives nothing for tags that do not match up', () => {
    expect(parseXml('<a><b></a>')).toBeUndefined()
    expect(parseXml('<a>')).toBeUndefined()
    expect(parseXml('</a>')).toBeUndefined()
    expect(parseXml('plain')).toBeUndefined()
  })

  it('takes the words of an HTML label, a line per block', () => {
    expect(htmlText('<div><b>Order</b> &amp; pay</div><div>now<br>or later</div>')).toBe(
      'Order & pay\nnow\nor later',
    )
    expect(htmlText('a &lt; b')).toBe('a < b')
  })
})

describe('mermaid', () => {
  it('draws a flowchart with the shapes, labels and links of its source', () => {
    const shapes = mermaidShapes(
      `\`\`\`mermaid
---
title: Orders
---
%% a comment
flowchart LR
  A([Start]) --> B{"In stock?"}
  B -- Yes --> C[Ship order]; B -->|No| D[(Backlog)]
  C & D --> E((Done))
  D -.-> F
  E --- G[/Report/]
  G <--> A
  classDef x fill:#f00
  style A fill:#f00
\`\`\``,
      ids(),
    )!
    valid(shapes)
    expect(joined(shapes)).toEqual([
      'Start>In stock?',
      'In stock?>Ship order:Yes',
      'In stock?>Backlog:No',
      'Ship order>Done',
      'Backlog>Done',
      'Backlog>F',
      'Done>Report',
      'Report>Start',
    ])
    const kind = (text: string) => {
      const shape = named(shapes, text)
      return ('shape' in shape && shape.shape) || shape.type
    }
    expect(['Start', 'In stock?', 'Ship order', 'Backlog', 'Done', 'Report'].map(kind)).toEqual([
      'terminator',
      'diamond',
      'rectangle',
      'database',
      'ellipse',
      'data',
    ])
    const look = arrows(shapes).map((arrow) => [arrow.ends, arrow.dash])
    expect(look[5]).toEqual([undefined, 'dash'])
    expect(look[6]).toEqual(['none', undefined])
    expect(look[7]).toEqual(['both', undefined])
    expect(look[0]).toEqual([undefined, undefined])
    // LR runs to the right
    expect(named(shapes, 'In stock?').x).toBeGreaterThan(named(shapes, 'Start').x)
  })

  it('runs a graph down unless it says otherwise, and reads the first line after the header', () => {
    const shapes = mermaidShapes('graph TD; a-->b; b-->c', ids())!
    expect(joined(shapes)).toEqual(['a>b', 'b>c'])
    expect(named(shapes, 'b').y).toBeGreaterThan(named(shapes, 'a').y)
  })

  it('keeps a bracket or semicolon inside a quoted label', () => {
    const shapes = mermaidShapes('flowchart TD\n  a["f(x); g[y]"] --> b', ids())!
    expect(named(shapes, 'f(x); g[y]')).toBeDefined()
    expect(joined(shapes)).toEqual(['f(x); g[y]>b'])
  })

  it('draws a sequence diagram', () => {
    const shapes = mermaidShapes(
      `sequenceDiagram
  title Checkout
  actor U as Customer
  participant W as Web app
  U->>W: Place order
  activate W
  W->>+API: POST /orders
  Note over W,API: validated
  API-->>-W: 201
  W-)U: Email
  loop retry
    API->>API: Check
  end`,
      ids(),
    )!
    valid(shapes)
    expect(named(shapes, 'Checkout').type).toBe('text')
    expect(['Customer', 'Web app', 'API'].map((text) => named(shapes, text).x)).toEqual(
      [...['Customer', 'Web app', 'API'].map((text) => named(shapes, text).x)].sort(
        (a, b) => a - b,
      ),
    )
    const messages = arrows(shapes).filter((arrow) => arrow.ends !== 'none')
    expect(messages.map((arrow) => [arrow.label, arrow.dash, arrow.head])).toEqual([
      ['Place order', undefined, 'triangle'],
      ['POST /orders', undefined, 'triangle'],
      ['201', 'dash', undefined],
      ['Email', undefined, undefined],
      ['Check', undefined, 'triangle'],
    ])
  })

  it('draws a mind map from its indentation', () => {
    const shapes = mermaidShapes(
      `mindmap
  root((Launch))
    Market
      Ads
      ::icon(fa fa-book)
      Event
    Build
    id[Sell]`,
      ids(),
    )!
    valid(shapes)
    expect(named(shapes, 'Launch').type).toBe('ellipse')
    expect(joined(shapes).sort()).toEqual(
      ['Launch>Market', 'Market>Ads', 'Market>Event', 'Launch>Build', 'Launch>Sell'].sort(),
    )
  })

  it('gives nothing for a diagram it cannot draw, yet knows it for Mermaid', () => {
    expect(mermaidShapes('gantt\n  title Plan', ids())).toBeUndefined()
    expect(mermaidShapes('flowchart TD', ids())).toBeUndefined()
    expect(mermaidShapes('just some words --> here', ids())).toBeUndefined()
  })

  it('takes pasted text for a diagram only when it is one the board draws', () => {
    expect(pastedDiagram('  %% c\nflowchart TD\n a-->b')).toBe(true)
    expect(pastedDiagram('graph LR; a-->b')).toBe(true)
    expect(pastedDiagram('\uFEFFflowchart-elk TD\n a-->b')).toBe(true)
    expect(pastedDiagram('sequenceDiagram\n  A->>B: hi')).toBe(true)
    expect(pastedDiagram('mindmap\n  root\n    leaf')).toBe(true)
    // notes that open with the same words stay words, and so does what cannot be drawn
    for (const prose of [
      'Graph theory notes',
      'Graph theory notes\nedges --> vertices',
      'Flowchart of the release: a --> b',
      'Pie chart ideas',
      'Journey so far',
      'Timeline\n- May: ship',
      'Mindmap for Monday',
      'gantt\n  title Plan',
      'flowchart TD',
      'graphs are nice',
      'a --> b',
    ])
      expect(pastedDiagram(prose), prose).toBe(false)
  })

  it('gives every one of several links between two nodes its own look', () => {
    const shapes = mermaidShapes('flowchart LR\n  a --> b\n  a -.- b\n  a <--> b', ids())!
    valid(shapes)
    expect(arrows(shapes).map((arrow) => [arrow.dash, arrow.ends])).toEqual([
      [undefined, undefined],
      ['dash', 'none'],
      [undefined, 'both'],
    ])
  })

  it('cuts text and labels to what the board holds', () => {
    const long = 'x'.repeat(21000)
    const chart = mermaidShapes(`flowchart TD\n  a["${long}"] -->|${long}| b`, ids())!
    valid(chart)
    expect(chart.find((shape) => 'text' in shape && shape.text.length === 20000)).toBeTruthy()
    expect(arrows(chart)[0].label).toHaveLength(200)
    const talk = mermaidShapes(
      `sequenceDiagram\n  title ${long}\n  participant A as ${long}\n  A->>A: ${long}`,
      ids(),
    )!
    valid(talk)
    valid(mermaidShapes(`mindmap\n  ${long}\n    leaf`, ids())!)
  })

  it('draws a deep diagram, and gives nothing for more than the board holds', () => {
    const chain = (count: number) =>
      `flowchart TD\n${Array.from({ length: count - 1 }, (_, i) => `  n${i} --> n${i + 1}`).join('\n')}`
    const deep = mermaidShapes(chain(2500), ids())!
    expect(deep).toHaveLength(4999)
    expect(mermaidShapes(chain(2502), ids())).toBeUndefined()
    const nested = (count: number) =>
      `mindmap\n${Array.from({ length: count }, (_, i) => `${' '.repeat(i + 1)}t${i}`).join('\n')}`
    expect(mermaidShapes(nested(200), ids())).toHaveLength(399)
    expect(mermaidShapes(nested(201), ids())).toBeUndefined()
    const talk = (title: string) =>
      `sequenceDiagram\n${title}  participant A\n  participant B\n${'  A->>B: hi\n'.repeat(4996)}`
    expect(mermaidShapes(talk(''), ids())).toHaveLength(5000)
    expect(mermaidShapes(talk('  title T\n'), ids())).toBeUndefined()
    const flat = `mindmap\n root\n${Array.from({ length: 2600 }, (_, i) => `  t${i}`).join('\n')}`
    expect(mermaidShapes(flat, ids())).toBeUndefined()
  })

  it('keeps brackets that are part of a mind map topic', () => {
    const shapes = mermaidShapes(
      `mindmap
  root((Launch))
    Plan (draft)
    Sell [draft]
    id(Round)
    b[Square (v2)]
    Ship it (soon) or (later)`,
      ids(),
    )!
    for (const text of [
      'Launch',
      'Plan (draft)',
      'Sell [draft]',
      'Round',
      'Square (v2)',
      'Ship it (soon) or (later)',
    ])
      expect(named(shapes, text), text).toBeTruthy()
  })
})

const cells = `<root><mxCell id="0"/><mxCell id="1" parent="0"/>
<mxCell id="lane" value="Team" style="swimlane;html=1;" vertex="1" parent="1"><mxGeometry x="100" y="50" width="400" height="300" as="geometry"/></mxCell>
<mxCell id="a" value="&lt;b&gt;Start&lt;/b&gt;" style="ellipse;whiteSpace=wrap;fillColor=#d5e8d4;strokeColor=#82b366;fontStyle=1;" vertex="1" parent="lane"><mxGeometry x="20" y="40" width="120" height="60" as="geometry"/></mxCell>
<mxCell id="b" value="Check" style="rhombus;fillColor=none;rotation=90;" vertex="1" parent="lane"><mxGeometry x="220" y="40" width="100" height="80" as="geometry"/></mxCell>
<object id="c" label="Orders" note="x"><mxCell style="shape=cylinder3;dashed=1;fontSize=18;fontColor=#FF0000" vertex="1" parent="1"><mxGeometry x="600" y="90" width="80" height="100" as="geometry"/></mxCell></object>
<mxCell id="t" value="Free text" style="text;align=left;" vertex="1" parent="1"><mxGeometry x="600" y="300" width="90" height="30" as="geometry"/></mxCell>
<mxCell id="e1" value="go" style="edgeStyle=orthogonalEdgeStyle;strokeColor=#0000FF;" edge="1" parent="lane" source="a" target="b"><mxGeometry relative="1" as="geometry"/></mxCell>
<mxCell id="e2" style="endArrow=none;dashed=1;" edge="1" parent="1" source="b" target="c"><mxGeometry relative="1" as="geometry"><Array as="points"><mxPoint x="500" y="20"/></Array></mxGeometry></mxCell>
<mxCell id="e2l" value="store" style="edgeLabel;" vertex="1" connectable="0" parent="e2"><mxGeometry x="-0.1" relative="1" as="geometry"/></mxCell>
<mxCell id="e3" style="startArrow=classic;" edge="1" parent="1" target="t"><mxGeometry relative="1" as="geometry"><mxPoint x="700" y="400" as="sourcePoint"/></mxGeometry></mxCell>
<mxCell id="e4" edge="1" parent="1"><mxGeometry relative="1" as="geometry"/></mxCell>
</root>`

describe('draw.io', () => {
  const check = (shapes: Shape[]) => {
    valid(shapes)
    const lane = named(shapes, 'Team')
    expect(lane.type).toBe('frame')
    expect([lane.x, lane.y, lane.width, lane.height]).toEqual([100, 50, 400, 300])
    const start = named(shapes, 'Start')
    // a child is placed from its parent's corner
    expect([start.type, start.x, start.y, start.color, start.stroke, start.bold]).toEqual([
      'ellipse',
      120,
      90,
      '#d5e8d4',
      '#82b366',
      true,
    ])
    const diamond = named(shapes, 'Check')
    expect([diamond.type, diamond.noFill, 'rotation' in diamond && diamond.rotation]).toEqual([
      'diamond',
      true,
      90,
    ])
    const store = named(shapes, 'Orders')
    expect('shape' in store && store.shape).toBe('database')
    expect([store.dash, store.fontSize, store.textColor]).toEqual(['dash', 18, '#ff0000'])
    expect([named(shapes, 'Free text').type, named(shapes, 'Free text').align]).toEqual([
      'text',
      'left',
    ])
    // a line bent through a waypoint keeps the bend and still holds its objects
    expect(joined(shapes)).toEqual(['Start>Check:go', 'Check>Orders:store', 'undefined>Free text'])
    const [go, kept, loose] = arrows(shapes)
    expect([go.route, go.color, go.ends]).toEqual(['elbow', '#0000ff', undefined])
    expect([kept.ends, kept.dash, kept.points.length]).toEqual(['none', 'dash', 3])
    const after = arrows(followConnectors(shapes))[1]
    expect(after.points.map((point) => [after.x + point.x, after.y + point.y])[1]).toEqual([
      500, 20,
    ])
    expect(loose.ends).toBe('both')
    expect([loose.x + loose.points[0].x, loose.y + loose.points[0].y]).toEqual([700, 400])
  }

  it('reads the cells of a plain file', async () => {
    const file = `<mxfile host="app.diagrams.net"><diagram id="p" name="Page-1"><mxGraphModel dx="1">${cells}</mxGraphModel></diagram><diagram name="Page-2"><mxGraphModel><root><mxCell id="0"/><mxCell id="zz" value="Other page" vertex="1" parent="0"><mxGeometry width="10" height="10" as="geometry"/></mxCell></root></mxGraphModel></diagram></mxfile>`
    const shapes = (await drawioShapes(file, ids()))!
    check(shapes)
    expect(named(shapes, 'Other page')).toBeUndefined()
  })

  it('reads a page kept compressed, and a bare graph model', async () => {
    const model = `<mxGraphModel>${cells}</mxGraphModel>`
    const packed = deflateRawSync(Buffer.from(encodeURIComponent(model))).toString('base64')
    check((await drawioShapes(`<mxfile><diagram name="P">${packed}</diagram></mxfile>`, ids()))!)
    check((await drawioShapes(model, ids()))!)
  })

  const model = (inner: string) =>
    `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>${inner}</root></mxGraphModel>`
  const box = (id: string, x: number, y: number, style = '') =>
    `<mxCell id="${id}" value="${id}" style="${style}" vertex="1" parent="1"><mxGeometry x="${x}" y="${y}" width="100" height="60" as="geometry"/></mxCell>`

  it('turns a line round when its only head is at the start', async () => {
    const shapes = (await drawioShapes(
      model(
        `${box('a', 0, 0)}${box('b', 300, 0)}<mxCell id="e" style="startArrow=classic;endArrow=none;" edge="1" parent="1" source="a" target="b"><mxGeometry relative="1" as="geometry"/></mxCell>`,
      ),
      ids(),
    ))!
    valid(shapes)
    expect(joined(shapes)).toEqual(['b>a'])
    expect(arrows(shapes)[0].ends).toBeUndefined()
  })

  it('curves a held edge that bends through waypoints, and leaves one drawn straight as it is', async () => {
    const edge = (id: string, ends: string, inner = '') =>
      `<mxCell id="${id}" style="curved=1;" edge="1" parent="1" ${ends}><mxGeometry relative="1" as="geometry">${inner}</mxGeometry></mxCell>`
    const shapes = (await drawioShapes(
      model(
        box('a', 0, 0) +
          box('b', 300, 200) +
          edge(
            'e',
            'source="a" target="b"',
            '<Array as="points"><mxPoint x="200" y="30"/></Array>',
          ) +
          edge('f', 'source="a" target="b"') +
          edge(
            'g',
            '',
            '<mxPoint x="0" y="400" as="sourcePoint"/><mxPoint x="200" y="500" as="targetPoint"/>',
          ),
      ),
      ids(),
    ))!
    valid(shapes)
    const [bent, direct, free] = arrows(followConnectors(shapes))
    expect(bent.route).toBe('curved')
    expect(bent.points.length).toBeGreaterThan(8)
    expect([direct.route, direct.points.length]).toEqual([undefined, 2])
    expect([free.route, free.points.length]).toEqual([undefined, 2])
  })

  it("sets words at draw.io's default sizes, and a label in its edge's lettering", async () => {
    const shapes = (await drawioShapes(
      model(
        box('a', 0, 0) +
          box('b', 0, 200, 'fontSize=20;') +
          `<mxCell id="e" value="plain" edge="1" parent="1" source="a" target="b"><mxGeometry relative="1" as="geometry"/></mxCell>` +
          `<mxCell id="f" value="styled" style="fontSize=9;fontColor=#AA0000;fontStyle=3;" edge="1" parent="1" source="b" target="a"><mxGeometry relative="1" as="geometry"/></mxCell>` +
          `<mxCell id="g" edge="1" parent="1" source="a" target="b"><mxGeometry relative="1" as="geometry"/></mxCell>` +
          `<mxCell id="gl" value="own cell" style="edgeLabel;fontSize=13;" vertex="1" connectable="0" parent="g"><mxGeometry relative="1" as="geometry"/></mxCell>`,
      ),
      ids(),
    ))!
    valid(shapes)
    // the default stylesheet sets a vertex at 12 and an edge label at 11
    expect([named(shapes, 'a').fontSize, named(shapes, 'b').fontSize]).toEqual([12, 20])
    const [plain, styled, own] = arrows(shapes)
    expect([plain.label, plain.fontSize, plain.bold]).toEqual(['plain', 11, undefined])
    // and draws a line a pixel wide unless its style says otherwise
    expect([plain.strokeWidth, styled.strokeWidth]).toEqual([1, 1])
    expect([styled.fontSize, styled.textColor, styled.bold, styled.italic]).toEqual([
      9,
      '#aa0000',
      true,
      true,
    ])
    expect([own.label, own.fontSize]).toEqual(['own cell', 13])
  })

  it('cuts a bent line held by boxes at their edges, not in their middle', async () => {
    // a line back from the lower box round the right side into the upper one, as in a feedback loop
    const shapes = (await drawioShapes(
      model(
        box('top', 0, 0) +
          box('low', 0, 200) +
          `<mxCell id="e" style="dashed=1;" edge="1" parent="1" source="low" target="top"><mxGeometry relative="1" as="geometry"><Array as="points"><mxPoint x="200" y="230"/><mxPoint x="200" y="30"/></Array></mxGeometry></mxCell>`,
      ),
      ids(),
    ))!
    valid(shapes)
    const [line] = arrows(followConnectors(shapes))
    const at = line.points.map((point) => [line.x + point.x, line.y + point.y])
    // it leaves the lower box at its right edge and comes into the upper one at its right
    // edge, the board's small gap clear of each, and stays held by both
    expect(at).toEqual([
      [104, 230],
      [200, 230],
      [200, 30],
      [104, 30],
    ])
    expect([line.from, line.to]).toEqual([named(shapes, 'low').id, named(shapes, 'top').id])
  })

  it("keeps an edge's ports, its square route through waypoints, and its label's place", async () => {
    const edge = (id: string, style: string, ends: string, inner = '', value = '') =>
      `<mxCell id="${id}" value="${value}" style="${style}" edge="1" parent="1" ${ends}><mxGeometry relative="1" as="geometry">${inner}</mxGeometry></mxCell>`
    const shapes = (await drawioShapes(
      model(
        box('a', 0, 0) +
          box('b', 300, 0) +
          edge('p', 'exitX=1;exitY=0.25;entryX=0;entryY=0.75;', 'source="a" target="b"') +
          edge(
            'w',
            'edgeStyle=orthogonalEdgeStyle;',
            'source="a" target="b"',
            '<Array as="points"><mxPoint x="150" y="150"/></Array>',
          ) +
          `<mxCell id="l" value="near the start, kept on one line" edge="1" parent="1" source="a" target="b"><mxGeometry x="-0.6" relative="1" as="geometry"/></mxCell>` +
          edge('v', 'whiteSpace=wrap;', 'source="a" target="b"', '', 'wraps'),
      ),
      ids(),
    ))!
    valid(shapes)
    const [ported, square, placed, wrapping] = arrows(followConnectors(shapes))
    expect([ported.fromAt, ported.toAt]).toEqual([
      { x: 1, y: 0.25 },
      { x: 0, y: 0.75 },
    ])
    // down out of the first box to the waypoint's height, along to it, up level with the
    // second and into its side, as draw.io routes it (checked against draw.io's own export);
    // still held by both
    const path = square.points.map((p) => [square.x + p.x, square.y + p.y])
    expect(path).toEqual([
      [50, 64],
      [50, 150],
      [150, 150],
      [150, 30],
      [296, 30],
    ])
    expect([square.route, square.from, square.to]).toEqual([
      undefined,
      named(shapes, 'a').id,
      named(shapes, 'b').id,
    ])
    expect([placed.labelAt, placed.nowrap]).toEqual([0.2, true])
    expect(wrapping.nowrap).toBeUndefined()
  })

  it('cuts a bent line at the edge of a turned box as it stands', async () => {
    const shapes = (await drawioShapes(
      model(
        box('top', 0, 0, 'rotation=90;') +
          box('low', 0, 200) +
          `<mxCell id="e" edge="1" parent="1" source="top" target="low"><mxGeometry relative="1" as="geometry"><Array as="points"><mxPoint x="200" y="30"/><mxPoint x="200" y="230"/></Array></mxGeometry></mxCell>`,
      ),
      ids(),
    ))!
    valid(shapes)
    const [line] = arrows(followConnectors(shapes))
    const at = line.points.map((point) => [
      Math.round(line.x + point.x),
      Math.round(line.y + point.y),
    ])
    // the 100 by 60 box stands 60 wide: its right edge is at 80, not 100, and the line
    // leaves it the board's small gap clear, as it comes into the lower box
    expect(at).toEqual([
      [84, 30],
      [200, 30],
      [200, 230],
      [104, 230],
    ])
  })

  it("reads an edge's line jumps", async () => {
    const edge = (id: string, style: string) =>
      `<mxCell id="${id}" style="${style}" edge="1" parent="1"><mxGeometry relative="1" as="geometry"><mxPoint x="0" y="${id.length * 40}" as="sourcePoint"/><mxPoint x="300" y="${id.length * 40}" as="targetPoint"/></mxGeometry></mxCell>`
    const shapes = (await drawioShapes(
      model(
        edge('a', 'jumpStyle=arc;') +
          edge('bb', 'jumpStyle=gap;') +
          edge('ccc', 'jumpStyle=sharp;') +
          edge('dddd', 'jumpStyle=line;') +
          edge('eeeee', 'jumpStyle=none;'),
      ),
      ids(),
    ))!
    valid(shapes)
    expect(arrows(shapes).map((arrow) => arrow.jump)).toEqual([
      'arc',
      'gap',
      'sharp',
      'gap',
      undefined,
    ])
  })

  it('ends a line on a swimlane at the edge of its frame', async () => {
    const shapes = (await drawioShapes(
      model(
        `<mxCell id="lane" value="Lane" style="swimlane;" vertex="1" parent="1"><mxGeometry x="0" y="0" width="200" height="100" as="geometry"/></mxCell>${box('b', 400, 20)}<mxCell id="e" edge="1" parent="1" source="lane" target="b"><mxGeometry relative="1" as="geometry"/></mxCell>`,
      ),
      ids(),
    ))!
    valid(shapes)
    const [line] = arrows(shapes)
    expect([line.from, line.x + line.points[0].x, line.y + line.points[0].y]).toEqual([
      undefined,
      200,
      50,
    ])
    expect(line.to).toBe(named(shapes, 'b').id)
  })

  it('keeps far points of a line within the board', async () => {
    const shapes = (await drawioShapes(
      model(
        `${box('a', 0, 0)}<mxCell id="e" edge="1" parent="1" source="a"><mxGeometry relative="1" as="geometry"><mxPoint x="9e9" y="-9e9" as="targetPoint"/><Array as="points"><mxPoint x="-8000000" y="8000000"/></Array></mxGeometry></mxCell>`,
      ),
      ids(),
    ))!
    valid(shapes)
    const [line] = arrows(shapes)
    expect(line.width).toBeLessThanOrEqual(1e7)
    expect(line.height).toBeLessThanOrEqual(1e7)
  })

  it('gives up on a compressed page that unpacks too large', async () => {
    // a page that would read well, were it not padded out to 49 MB
    const padded = model(box('a', 0, 0)).replace('<root>', `<root>${' '.repeat(49 * 1024 * 1024)}`)
    const packed = deflateRawSync(Buffer.from(padded)).toString('base64')
    expect(packed.length).toBeLessThan(200_000)
    expect(
      await drawioShapes(`<mxfile><diagram name="P">${packed}</diagram></mxfile>`, ids()),
    ).toBeUndefined()
  })

  it('gives nothing for other XML, a broken page or an empty one', async () => {
    expect(await drawioShapes('<svg><rect/></svg>', ids())).toBeUndefined()
    expect(await drawioShapes('<mxfile><diagram>!!notbase64</diagram></mxfile>', ids())).toBe(
      undefined,
    )
    expect(
      await drawioShapes('<mxGraphModel><root><mxCell id="0"/></root></mxGraphModel>', ids()),
    ).toBeUndefined()
  })
})

describe('excalidraw', () => {
  const scene = {
    type: 'excalidraw',
    version: 2,
    elements: [
      {
        id: 'r',
        type: 'rectangle',
        x: 10,
        y: 20,
        width: 200,
        height: 80,
        angle: Math.PI / 2,
        strokeColor: '#1e1e1e',
        backgroundColor: '#a5d8ff',
        strokeWidth: 2,
        strokeStyle: 'dashed',
        roundness: { type: 3 },
        groupIds: ['inner', 'g1'],
        boundElements: [{ id: 'rt', type: 'text' }],
      },
      {
        id: 'rt',
        type: 'text',
        x: 0,
        y: 0,
        width: 5,
        height: 5,
        text: 'Box',
        containerId: 'r',
        fontSize: 20,
        strokeColor: '#e03131',
      },
      {
        id: 'e',
        type: 'ellipse',
        x: 400,
        y: 20,
        width: 100,
        height: 100,
        strokeColor: '#1e1e1e',
        backgroundColor: 'transparent',
        groupIds: ['g1'],
        locked: true,
      },
      {
        id: 'd',
        type: 'diamond',
        x: 400,
        y: 300,
        width: 100,
        height: 100,
        strokeColor: '#000',
        backgroundColor: '#fff',
      },
      {
        id: 't',
        type: 'text',
        x: 0,
        y: 300,
        width: 120,
        height: 25,
        text: 'Loose words',
        fontSize: 16,
        textAlign: 'center',
        strokeColor: '#1971c2',
      },
      {
        id: 'a',
        type: 'arrow',
        x: 210,
        y: 60,
        width: 190,
        height: 10,
        points: [
          [0, 0],
          [100, -30],
          [190, 10],
        ],
        strokeColor: '#e03131',
        startBinding: { elementId: 'r' },
        endBinding: { elementId: 'e' },
        endArrowhead: 'arrow',
        boundElements: [{ id: 'at', type: 'text' }],
      },
      { id: 'at', type: 'text', x: 0, y: 0, width: 5, height: 5, text: 'calls', containerId: 'a' },
      {
        id: 'l',
        type: 'line',
        x: 0,
        y: 500,
        width: 100,
        height: 0,
        points: [
          [0, 0],
          [100, 0],
        ],
        strokeColor: '#000000',
        endArrowhead: null,
      },
      {
        id: 'b',
        type: 'arrow',
        x: 0,
        y: 600,
        width: 50,
        height: 50,
        points: [
          [0, 0],
          [50, 50],
        ],
        startArrowhead: 'dot',
        endArrowhead: 'arrow',
        endBinding: { elementId: 'gone' },
      },
      {
        id: 'p',
        type: 'freedraw',
        x: 600,
        y: 600,
        width: 30,
        height: 20,
        points: [
          [0, 0],
          [10, 20],
          [30, 5],
        ],
        strokeColor: '#2f9e44',
      },
      { id: 'f', type: 'frame', x: -50, y: -50, width: 700, height: 250, name: 'Stage' },
      { id: 'i', type: 'image', x: 700, y: 0, width: 40, height: 30, fileId: 'pic' },
      { id: 'i2', type: 'image', x: 700, y: 100, width: 40, height: 30, fileId: 'missing' },
      { id: 'x', type: 'rectangle', x: 0, y: 0, width: 10, height: 10, isDeleted: true },
      { id: 'u', type: 'embeddable', x: 0, y: 0, width: 10, height: 10 },
    ],
    files: { pic: { dataURL: 'data:image/png;base64,AAAA' } },
  }

  it('draws the elements of a scene', () => {
    const shapes = excalidrawShapes(JSON.stringify(scene), ids())!
    valid(shapes)
    expect(shapes.map((shape) => shape.type)).toEqual([
      'rectangle',
      'ellipse',
      'diamond',
      'text',
      'arrow',
      'arrow',
      'arrow',
      'pen',
      'frame',
      'image',
    ])
    const box = named(shapes, 'Box')
    expect(box).toMatchObject({
      x: 10,
      y: 20,
      width: 200,
      height: 80,
      rotation: 90,
      color: '#a5d8ff',
      stroke: '#1e1e1e',
      strokeWidth: 2,
      dash: 'dash',
      shape: 'rounded',
      fontSize: 20,
      textColor: '#e03131',
    })
    const [, oval, diamond, words, call, line, loose, pen, frame] = shapes
    expect([oval.noFill, oval.locked, oval.group]).toEqual([true, true, box.group])
    expect(box.group).toBeTruthy()
    expect([diamond.color, diamond.stroke, diamond.group]).toEqual([
      '#ffffff',
      '#000000',
      undefined,
    ])
    expect(words).toMatchObject({ text: 'Loose words', align: 'center', textColor: '#1971c2' })
    // a bent arrow keeps its bends and still holds its objects
    expect(call).toMatchObject({ label: 'calls', color: '#e03131' })
    expect([(call as ArrowShape).from, (call as ArrowShape).to]).toEqual([box.id, oval.id])
    expect((call as ArrowShape).ends).toBeUndefined()
    expect(arrows(followConnectors(shapes))[0].points).toHaveLength(3)
    expect((line as ArrowShape).ends).toBe('none')
    expect([(loose as ArrowShape).ends, (loose as ArrowShape).to]).toEqual(['both', undefined])
    expect(pen).toMatchObject({ x: 600, y: 600, width: 30, height: 20, color: '#2f9e44' })
    expect(frame).toMatchObject({ text: 'Stage', x: -50 })
  })

  const stroke = (extra: object) =>
    excalidrawShapes(
      JSON.stringify({
        type: 'excalidraw',
        elements: [
          { id: 'a', type: 'rectangle', x: 0, y: 0, width: 100, height: 60 },
          { id: 'b', type: 'rectangle', x: 300, y: 0, width: 100, height: 60 },
          {
            id: 's',
            type: 'arrow',
            x: 100,
            y: 30,
            points: [
              [0, 0],
              [200, 0],
            ],
            ...extra,
          },
        ],
      }),
      ids(),
    )!

  it('keeps a straight arrow on its objects, turned round when its head is at the start', () => {
    const bound = { startBinding: { elementId: 'a' }, endBinding: { elementId: 'b' } }
    const forward = stroke({ ...bound, endArrowhead: 'arrow' })
    valid(forward)
    const [to] = arrows(forward)
    expect([to.from, to.to, to.ends]).toEqual(['n1', 'n2', undefined])
    const [back] = arrows(stroke({ ...bound, startArrowhead: 'arrow', endArrowhead: null }))
    expect([back.from, back.to, back.ends]).toEqual(['n2', 'n1', undefined])
    expect([back.x + back.points[0].x, back.x + back.points[1].x]).toEqual([300, 100])
    expect(arrows(stroke({ startArrowhead: 'dot', endArrowhead: 'arrow' }))[0].ends).toBe('both')
    expect(arrows(stroke({}))[0].ends).toBe('none')
  })

  it('turns a line, an arrow and a freehand stroke by their angle', () => {
    const [line] = arrows(stroke({ type: 'line', angle: Math.PI / 2 }))
    // a level line of 200 from 100,30 stands upright about its middle, 200,30
    const ends = line.points.map((point) => [
      Math.round(line.x + point.x),
      Math.round(line.y + point.y),
    ])
    expect(ends).toEqual([
      [200, -70],
      [200, 130],
    ])
    const drawn = excalidrawShapes(
      JSON.stringify({
        type: 'excalidraw',
        elements: [
          {
            id: 'p',
            type: 'freedraw',
            x: 0,
            y: 0,
            angle: Math.PI,
            points: [
              [0, 0],
              [40, 0],
              [40, 20],
            ],
          },
        ],
      }),
      ids(),
    )!
    valid(drawn)
    const [pen] = drawn
    if (pen.type !== 'pen') throw new Error('not a stroke')
    expect(pen.points.map((point) => [Math.round(point.x), Math.round(point.y)])).toEqual([
      [40, 20],
      [0, 20],
      [0, 0],
    ])
  })

  it('gives nothing for other JSON', () => {
    expect(excalidrawShapes('{"type":"other","elements":[]}', ids())).toBeUndefined()
    expect(excalidrawShapes('{"type":"excalidraw","elements":[]}', ids())).toBeUndefined()
    expect(excalidrawShapes('{"type":"excalidraw"', ids())).toBeUndefined()
    expect(excalidrawShapes('[]', ids())).toBeUndefined()
  })

  it('survives values of the wrong kind', () => {
    const shapes = excalidrawShapes(
      JSON.stringify({
        type: 'excalidraw',
        elements: [
          null,
          7,
          { id: 5, type: 'rectangle' },
          {
            id: 'r',
            type: 'rectangle',
            x: 'left',
            y: null,
            width: -4,
            height: 1e99,
            angle: 'a',
            strokeColor: 12,
            strokeWidth: 900,
            groupIds: 'g',
          },
          { id: 'a', type: 'arrow', x: 0, y: 0, points: [[0, 0], 'p', [1]] },
          { id: 'a2', type: 'arrow', x: 0, y: 0, points: 'none' },
        ],
      }),
      ids(),
    )!
    valid(shapes)
    expect(shapes).toHaveLength(1)
    expect(shapes[0]).toMatchObject({ x: 0, y: 0, width: 1, height: 1e7, strokeWidth: 64 })
    expect('rotation' in shapes[0] && shapes[0].rotation).toBeFalsy()
  })
})

describe('importing a diagram', () => {
  it('tells the formats apart by what the text holds, and puts the corner at the point', async () => {
    const at = { x: 1000, y: -500 }
    const corner = (shapes: Shape[]) => [
      Math.min(...shapes.map((shape) => shape.x)),
      Math.min(...shapes.map((shape) => shape.y)),
    ]
    const mermaid = (await importDiagram('\uFEFF\n flowchart TD\n a-->b', at, ids()))!
    expect(corner(mermaid)).toEqual([1000, -500])
    const drawio = (await importDiagram(`<mxGraphModel>${cells}</mxGraphModel>`, at, ids()))!
    expect(corner(drawio)).toEqual([1000, -500])
    expect(named(drawio, 'Team')).toBeDefined()
    const scene = `{"type":"excalidraw","elements":[{"id":"r","type":"rectangle","x":5,"y":5,"width":9,"height":9}]}`
    expect(corner((await importDiagram(scene, at, ids()))!)).toEqual([1000, -500])
    expect(await importDiagram('nothing to see', at, ids())).toBeUndefined()
    expect(await importDiagram('', at, ids())).toBeUndefined()
  })

  it('keeps all of a diagram on the board when it lands near the edge', async () => {
    const shapes = (await importDiagram('flowchart LR\n a-->b-->c', { x: 1e7, y: -2e7 }, ids()))!
    valid(shapes)
    expect(Math.max(...shapes.map((shape) => shape.x + shape.width))).toBe(1e7)
    expect(Math.min(...shapes.map((shape) => shape.y))).toBe(-1e7)
  })

  const scene = (element: object) =>
    JSON.stringify({ type: 'excalidraw', elements: [{ id: 'r', type: 'rectangle', ...element }] })
  const corners = [
    { x: -2e7, y: -2e7 },
    { x: 2e7, y: 2e7 },
  ]

  it('keeps the stored corner of a turned shape on the board', async () => {
    // turned a quarter, the stored corner lies left of what shows
    const turned = scene({ x: 0, y: 0, width: 4000, height: 10, angle: Math.PI / 2 })
    for (const at of corners) valid((await importDiagram(turned, at, ids()))!)
    // with room to spare, what shows lands on the point
    const placed = (await importDiagram(turned, { x: 100, y: 200 }, ids()))!
    expect(extent(placed[0])).toMatchObject({ x: 100, y: 200 })
  })

  it('never rounds a diagram off the board', async () => {
    const part = scene({ x: 0.6, y: 0.6, width: 9.7, height: 9.7 })
    for (const at of corners) valid((await importDiagram(part, at, ids()))!)
  })

  it('measures a diagram with its connectors routed, a loop reaching past its node', async () => {
    const loop = `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
      <mxCell id="a" value="a" vertex="1" parent="1"><mxGeometry width="100" height="40" as="geometry"/></mxCell>
      <mxCell id="e" style="edgeStyle=orthogonalEdgeStyle" edge="1" parent="1" source="a" target="a"><mxGeometry relative="1" as="geometry"/></mxCell>
    </root></mxGraphModel>`
    for (const at of corners) valid((await importDiagram(loop, at, ids()))!)
  })

  it('knows the files it reads by their names', () => {
    for (const name of ['a.mmd', 'a.MERMAID', 'b.drawio', 'b.dio', 'c.excalidraw'])
      expect(DIAGRAM_FILE_RE.test(name)).toBe(true)
    for (const name of ['a.png', 'drawio', 'a.drawio.png', 'a.xml'])
      expect(DIAGRAM_FILE_RE.test(name)).toBe(false)
  })

  it('reads colours in the forms the formats write them', () => {
    expect(hexColor('#ABC')).toBe('#aabbcc')
    expect(hexColor('#A1B2C3D4')).toBe('#a1b2c3')
    expect(hexColor(' White ')).toBe('#ffffff')
    expect(hexColor('transparent')).toBeUndefined()
    expect(hexColor('light-dark(#fff,#000)')).toBeUndefined()
    expect(hexColor(undefined)).toBeUndefined()
  })
})
