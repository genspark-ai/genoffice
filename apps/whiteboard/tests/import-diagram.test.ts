import { deflateRawSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { boardSchema, lineEnds, textOf, type ArrowShape, type Shape } from '../src/shared/board'
import { onePage } from './one-page'
import { followConnectors } from '../src/renderer/connectors'
import { extent } from '../src/renderer/geometry'
import { sectionsOf } from '../src/renderer/shape-layout'
import { withPools } from '../src/renderer/swimlanes'
import { drawioPages, drawioShapes, type PictureCell } from '../src/renderer/import/drawio'
import { excalidrawShapes } from '../src/renderer/import/excalidraw'
import {
  DIAGRAM_FILE_RE,
  importDiagram,
  importDiagramPages,
  pastedDiagram,
  withDiagramPages,
} from '../src/renderer/import/import-diagram'
import { hexColor } from '../src/renderer/import/look'
import { mermaidShapes, typed } from '../src/renderer/import/mermaid'
import { htmlText, parseXml } from '../src/renderer/import/xml'

const ids = () => {
  let next = 0
  return () => `n${++next}`
}
const arrows = (shapes: Shape[]) => shapes.filter((s): s is ArrowShape => s.type === 'arrow')
const named = (shapes: Shape[], text: string) =>
  shapes.find((shape) => 'text' in shape && shape.text === text)!
const valid = (shapes: Shape[]) => {
  const parsed = boardSchema.safeParse(onePage(followConnectors(shapes)))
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

  it('gives nothing for a comment, a section or a tag that never ends', () => {
    for (const doc of [
      '<a><!-- x</a>',
      '<a><![CDATA[x</a>',
      '<a><?x</a>',
      '<a>1 < 2</a>',
      '<a><b c/></a>',
    ])
      expect(parseXml(doc)).toBeUndefined()
  })

  it('gives up at once on a file of openers that never close', () => {
    for (const opener of ['<!--', '<![CDATA[>', '<?', '<a', '</x', '<a b="']) {
      const started = performance.now()
      expect(parseXml(`<map><node TEXT="a">${opener.repeat(200_000)}`)).toBeUndefined()
      expect(performance.now() - started).toBeLessThan(2000)
    }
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

  it('draws the circle and the cross a flowchart link ends in', () => {
    const shapes = mermaidShapes(
      'flowchart LR\n  a --o b\n  b x--x c\n  c o--> d\n  d -- no --x e\n  e --> order',
      ids(),
    )!
    valid(shapes)
    expect(arrows(shapes).map((arrow) => lineEnds(arrow))).toEqual([
      { start: 'none', end: 'oval' },
      { start: 'cross', end: 'cross' },
      { start: 'oval', end: 'open' },
      { start: 'none', end: 'cross' },
      { start: 'none', end: 'open' },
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

  it('reads every page of a file, plain or compressed, under its name', async () => {
    const page = (name: string, text: string, pack = false) => {
      const cells = model(box(text, 0, 0))
      const body = pack
        ? deflateRawSync(Buffer.from(encodeURIComponent(cells))).toString('base64')
        : cells
      return `<diagram id="${text}" name="${name}">${body}</diagram>`
    }
    const empty = `<diagram name="Empty">${model('')}</diagram>`
    const file = `<mxfile>${page('Overview', 'a')}${empty}${page(' Detail ', 'b', true)}<diagram>!!</diagram>${page('', 'c')}</mxfile>`
    const read = (await drawioPages(file, ids()))!
    expect(read.more).toBe(false)
    // a page with nothing on it, or one that cannot be read, is left out
    expect(read.pages.map((item) => [item.name, textOf(item.shapes[0])])).toEqual([
      ['Overview', 'a'],
      ['Detail', 'b'],
      [undefined, 'c'],
    ])
    // an object's id is its own across the pages
    expect(new Set(read.pages.map((item) => item.shapes[0].id)).size).toBe(3)
    const two = (await drawioPages(file, ids(), undefined, 2))!
    expect([two.pages.length, two.more]).toEqual([2, true])
    // only a page that holds something is one more
    const three = (await drawioPages(`${file.slice(0, -9)}${empty}</mxfile>`, ids(), undefined, 3))!
    expect([three.pages.length, three.more]).toEqual([3, false])
    expect((await drawioPages(model(box('a', 0, 0)), ids()))!.pages).toHaveLength(1)
    expect(await drawioPages(`<mxfile>${empty}</mxfile>`, ids())).toBeUndefined()
  })

  it('counts what the compressed pages of a file unpack to together', async () => {
    const padded = (text: string) =>
      deflateRawSync(
        Buffer.from(
          model(box(text, 0, 0)).replace('<root>', `<root>${' '.repeat(30 * 1024 * 1024)}`),
        ),
      ).toString('base64')
    const file = `<mxfile><diagram>${padded('a')}</diagram><diagram>${padded('b')}</diagram></mxfile>`
    const read = (await drawioPages(file, ids()))!
    expect(read.pages.map((item) => textOf(item.shapes[0]))).toEqual(['a'])
    // a page that unpacks to something unreadable has used its share all the same
    const junk = deflateRawSync(Buffer.alloc(30 * 1024 * 1024, 0x25)).toString('base64')
    const spent = `<mxfile><diagram>${junk}</diagram><diagram>${padded('a')}</diagram><diagram>${model(box('c', 0, 0))}</diagram></mxfile>`
    const rest = (await drawioPages(spent, ids()))!
    expect(rest.pages.map((item) => textOf(item.shapes[0]))).toEqual(['c'])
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

  it('keeps the family a cell names, the first of a list, and none it cannot write', async () => {
    const shapes = (await drawioShapes(
      model(
        box('a', 0, 0, 'fontFamily=Georgia;') +
          box('b', 200, 0, 'fontFamily=Helvetica Neue,Arial;') +
          box('c', 400, 0, 'fontFamily=&lt;b&gt;;') +
          box('d', 600, 0) +
          box('e', 800, 0, 'fontFamily=&quot;Segoe UI&quot;,sans-serif;') +
          box('f', 1000, 0, "fontFamily='Fira Sans';"),
      ),
      ids(),
    ))!
    expect(['a', 'b', 'c', 'd', 'e', 'f'].map((text) => named(shapes, text).font)).toEqual([
      'Georgia',
      'Helvetica Neue',
      undefined,
      undefined,
      'Segoe UI',
      'Fira Sans',
    ])
  })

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

  it('ends an attached edge on its boxes, whatever loose ends the file still holds', async () => {
    const shapes = (await drawioShapes(
      model(`
      <mxCell id="a" value="A" vertex="1" parent="1"><mxGeometry x="0" y="0" width="100" height="40" as="geometry"/></mxCell>
      <mxCell id="b" value="B" vertex="1" parent="1"><mxGeometry x="300" y="0" width="100" height="40" as="geometry"/></mxCell>
      <mxCell id="e" edge="1" parent="1" source="a" target="b"><mxGeometry x="6" y="830" width="130" height="100" as="geometry"><mxPoint x="6" y="930" as="sourcePoint"/><mxPoint x="138" y="830" as="targetPoint"/></mxGeometry></mxCell>`),
      ids(),
    ))!
    valid(shapes)
    const [line] = arrows(followConnectors(shapes))
    expect(joined(shapes)).toEqual(['A>B'])
    expect(line.points.map((p) => line.y + p.y)).toEqual([20, 20])
    // the board stops a line a little short of what it joins
    expect(line.points.map((p) => line.x + p.x)).toEqual([104, 296])
  })

  it('draws a flowchart stencil as the library shape it is', async () => {
    const cell = (id: string, style: string) =>
      `<mxCell id="${id}" value="${id}" style="${style}" vertex="1" parent="1"><mxGeometry width="80" height="60" as="geometry"/></mxCell>`
    const shapes = (await drawioShapes(
      model(
        cell('plain', 'shape=mxgraph.flowchart.process') +
          cell('bars', 'shape=process') +
          cell('choice', 'shape=mxgraph.flowchart.decision') +
          cell('ref', 'shape=mxgraph.flowchart.on-page_reference') +
          cell('paper', 'shape=mxgraph.basic.document') +
          cell('other', 'shape=mxgraph.cisco.misc.route_switch_processor'),
      ),
      ids(),
    ))!
    valid(shapes)
    const drawnAs = (text: string) => {
      const shape = named(shapes, text)
      return shape.type === 'rectangle' ? (shape.shape ?? 'rectangle') : shape.type
    }
    expect(['plain', 'bars', 'choice', 'ref', 'paper', 'other'].map(drawnAs)).toEqual([
      'rectangle',
      'predefined',
      'diamond',
      'ellipse',
      'document',
      'rectangle',
    ])
  })

  it("draws a vendor symbol as its icon in the cell's own box, its words where the style sets them", async () => {
    const shapes = (await drawioShapes(
      model(`
      <mxCell id="pc" value="Desk" style="shape=mxgraph.networks.pc;verticalLabelPosition=bottom;verticalAlign=top" vertex="1" parent="1"><mxGeometry x="0" y="0" width="80" height="60" as="geometry"/></mxCell>
      <mxCell id="sky" value="Sky" style="shape=mxgraph.cisco.storage.cloud" vertex="1" parent="1"><mxGeometry x="0" y="200" width="80" height="60" as="geometry"/></mxCell>
      <mxCell id="bare" style="shape=mxgraph.networks.router;rotation=90" vertex="1" parent="1"><mxGeometry x="300" y="0" width="40" height="40" as="geometry"/></mxCell>
      <mxCell id="e" style="exitX=0.5;exitY=1;entryX=0.5;entryY=0" edge="1" parent="1" source="pc" target="sky"><mxGeometry relative="1" as="geometry"/></mxCell>`),
      ids(),
    ))!
    valid(shapes)
    const label = named(shapes, 'Desk')
    const icon = shapes.find((shape) => shape.group === label.group && shape !== label)!
    // the icon fills the cell as a stencil does: the screen, then its stand
    expect(icon).toMatchObject({ type: 'rectangle', x: 0, y: 0, width: 80, height: 60, text: '' })
    expect('outline' in icon && icon.outline).toEqual([
      { d: 'M 0 0 L 1 0 L 1 0.75 L 0 0.75 Z' },
      { d: 'M 0.5 0.75 L 0.5 1 M 0.25 1 L 0.75 1', fill: 'none' },
    ])
    expect(label).toMatchObject({ type: 'text', y: 62, align: 'center' })
    expect(label.x + label.width / 2).toBe(40)
    // words the style leaves on the symbol stay on it
    expect(named(shapes, 'Sky')).toMatchObject({ type: 'rectangle', y: 200, height: 60 })
    expect(shapes.filter((shape) => shape.type === 'text')).toHaveLength(1)
    const bare = shapes.find((shape) => shape.x === 300)!
    expect(bare).toMatchObject({ width: 40, height: 40, rotation: 90 })
    expect(bare.group).toBeUndefined()
    // a line leaves the bottom of the cell, not the bottom of a box with room for words
    const [line] = arrows(followConnectors(shapes))
    expect(line.points.map((point) => [line.x + point.x, line.y + point.y])).toEqual([
      [40, 64],
      [40, 196],
    ])
  })

  it("draws draw.io's own basic and UML shapes as the library's", async () => {
    const kinds = {
      hexagon: 'hexagon',
      trapezoid: 'trapezoid',
      cube: 'cube',
      callout: 'callout',
      note: 'annotation',
      folder: 'folder',
      step: 'step',
      cross: 'cross',
      singleArrow: 'arrowRight',
      doubleArrow: 'arrowDouble',
      umlLifeline: 'lifeline',
      component: 'component',
      startState: 'startState',
    }
    // a figure is a symbol: its icon in the cell's box
    const figures = ['umlActor', 'actor']
    const shapes = (await drawioShapes(
      model(
        [...Object.keys(kinds), ...figures]
          .map(
            (kind) =>
              `<mxCell id="${kind}" value="${kind}" style="shape=${kind}" vertex="1" parent="1"><mxGeometry width="80" height="60" as="geometry"/></mxCell>`,
          )
          .join(''),
      ),
      ids(),
    ))!
    valid(shapes)
    expect(
      Object.fromEntries(shapes.map((s) => [textOf(s), s.type === 'rectangle' ? s.shape : s.type])),
    ).toEqual({ ...kinds, umlActor: undefined, actor: undefined })
    for (const figure of figures) {
      const icon = named(shapes, figure)
      expect(icon).toMatchObject({ type: 'rectangle', width: 80, height: 60 })
      expect('outline' in icon && icon.outline?.length).toBeGreaterThan(0)
    }
    expect(named(shapes, 'startState').color).toBe('#000000')
    expect(named(shapes, 'cube').color).toBe('#ffffff')
    // a block arrow points the way its style turns it, and an actor's name goes under its cell
    const turned = (await drawioShapes(
      model(
        ['west', 'north', 'south']
          .map(
            (way) =>
              `<mxCell id="${way}" value="${way}" style="shape=singleArrow;direction=${way}" vertex="1" parent="1"><mxGeometry width="80" height="60" as="geometry"/></mxCell>`,
          )
          .join('') +
          `<mxCell id="who" value="who" style="shape=umlActor;verticalLabelPosition=bottom" vertex="1" parent="1"><mxGeometry width="30" height="60" as="geometry"/></mxCell>`,
      ),
      ids(),
    ))!
    valid(turned)
    // a double arrow that runs up and down is the level one on its side, its words still level
    const tall = (await drawioShapes(
      model(
        `<mxCell id="ud" value="Both" style="shape=doubleArrow;direction=south" vertex="1" parent="1"><mxGeometry width="40" height="100" as="geometry"/></mxCell>`,
      ),
      ids(),
    ))!
    valid(tall)
    expect(tall[0]).toMatchObject({
      shape: 'arrowDouble',
      x: -30,
      y: 30,
      width: 100,
      height: 40,
      rotation: 270,
      text: '',
    })
    expect(named(tall, 'Both')).toMatchObject({ type: 'text', group: tall[0].group })
    expect(named(tall, 'Both')).not.toHaveProperty('rotation')
    expect(turned.map((s) => (s.type === 'rectangle' ? s.shape : s.type))).toEqual([
      'arrowLeft',
      'arrowUp',
      'arrowDown',
      undefined,
      'text',
    ])
    const who = named(turned, 'who')
    const actor = turned.find((s) => s.group === who.group && s !== who)!
    expect(actor).toMatchObject({ width: 30, height: 60, text: '' })
    expect(who).toMatchObject({ type: 'text', y: 62 })
  })

  it('draws a line cell as a rule across its box, or down it, and ends an edge on it', async () => {
    const shapes = (await drawioShapes(
      model(`
      <mxCell id="h" style="line;strokeWidth=2;strokeColor=#ff0000" vertex="1" parent="1"><mxGeometry x="0" y="0" width="200" height="10" as="geometry"/></mxCell>
      <mxCell id="v" value="Rule" style="line;direction=south" vertex="1" parent="1"><mxGeometry x="300" y="0" width="10" height="100" as="geometry"/></mxCell>
      <mxCell id="said" value="Only words" style="line;strokeColor=none" vertex="1" parent="1"><mxGeometry x="0" y="400" width="100" height="10" as="geometry"/></mxCell>
      <mxCell id="gone" style="line;strokeColor=none" vertex="1" parent="1"><mxGeometry x="0" y="300" width="100" height="10" as="geometry"/></mxCell>
      <mxCell id="r" style="line;rotation=90" vertex="1" parent="1"><mxGeometry x="400" y="0" width="100" height="10" as="geometry"/></mxCell>
      <mxCell id="a" value="A" vertex="1" parent="1"><mxGeometry x="50" y="100" width="100" height="40" as="geometry"/></mxCell>
      <mxCell id="e" edge="1" parent="1" source="a" target="h"><mxGeometry relative="1" as="geometry"/></mxCell>`),
      ids(),
    ))!
    valid(shapes)
    const [across, down, turned, edge] = arrows(shapes)
    const ends = (line: ArrowShape) => line.points.map((p) => [line.x + p.x, line.y + p.y])
    expect(ends(across)).toEqual([
      [0, 5],
      [200, 5],
    ])
    expect(across).toMatchObject({ ends: 'none', strokeWidth: 2, color: '#ff0000' })
    expect(ends(down)).toEqual([
      [305, 0],
      [305, 100],
    ])
    expect(down.label).toBe('Rule')
    // a rule without a stroke keeps its words alone
    expect(named(shapes, 'Only words')).toMatchObject({ type: 'text', x: -10, width: 120 })
    expect(ends(turned).map(([x, y]) => [Math.round(x), Math.round(y)])).toEqual([
      [450, -45],
      [450, 55],
    ])
    expect(ends(edge).at(-1)).toEqual([100, 5])
  })

  it('keeps a box whose words run upward as the box on its side, its ports with it', async () => {
    const shapes = (await drawioShapes(
      model(`
      <mxCell id="a" value="Lane" style="horizontal=0" vertex="1" parent="1"><mxGeometry x="0" y="0" width="40" height="200" as="geometry"/></mxCell>
      <mxCell id="b" value="B" vertex="1" parent="1"><mxGeometry x="300" y="20" width="100" height="40" as="geometry"/></mxCell>
      <mxCell id="t" value="Words" style="text;horizontal=0" vertex="1" parent="1"><mxGeometry x="500" y="0" width="20" height="100" as="geometry"/></mxCell>
      <mxCell id="d" value="Choice" style="shape=mxgraph.flowchart.decision;horizontal=0" vertex="1" parent="1"><mxGeometry x="600" y="0" width="60" height="100" as="geometry"/></mxCell>
      <mxCell id="doc" value="Paper" style="shape=document;horizontal=0" vertex="1" parent="1"><mxGeometry x="700" y="0" width="60" height="100" as="geometry"/></mxCell>
      <mxCell id="tri" value="Up" style="triangle;horizontal=0" vertex="1" parent="1"><mxGeometry x="800" y="0" width="60" height="100" as="geometry"/></mxCell>
      <mxCell id="e" style="exitX=1;exitY=0.25" edge="1" parent="1" source="a" target="b"><mxGeometry relative="1" as="geometry"/></mxCell>`),
      ids(),
    ))!
    valid(shapes)
    expect(named(shapes, 'Lane')).toMatchObject({
      x: -80,
      y: 80,
      width: 200,
      height: 40,
      rotation: 270,
    })
    expect(named(shapes, 'Words')).toMatchObject({ type: 'text', x: 460, y: 40, rotation: 270 })
    expect(named(shapes, 'Choice')).toMatchObject({ type: 'diamond', width: 100, rotation: 270 })
    // a shape that would look different on its side stays as it stands
    expect(named(shapes, 'Paper')).toMatchObject({ width: 60, height: 100 })
    expect(named(shapes, 'Paper')).not.toHaveProperty('rotation')
    expect(named(shapes, 'Up')).toMatchObject({ width: 60, height: 100 })
    expect(named(shapes, 'Up')).not.toHaveProperty('rotation')
    // the right edge, a quarter of the way down, of the box as it stands
    expect(arrows(shapes)[0].fromAt).toEqual({ x: 0.75, y: 1 })
    const [line] = arrows(followConnectors(shapes))
    expect([line.x + line.points[0].x, line.y + line.points[0].y]).toEqual([44, 50])
  })

  it('keeps a picture the file holds in the box of its cell, its words under it', async () => {
    const dot =
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='
    const cells = model(`
      <mxCell id="p" value="Icon" style="image;image=data:image/png,${dot}" vertex="1" parent="1"><mxGeometry x="0" y="0" width="100" height="50" as="geometry"/></mxCell>
      <mxCell id="s" style="image;image=data:image/svg+xml,PHN2Zy8+" vertex="1" parent="1"><mxGeometry x="200" y="0" width="40" height="40" as="geometry"/></mxCell>
      <mxCell id="side" value="A caption long enough to wrap onto a second line" style="image;imageAlign=left;imageVerticalAlign=bottom;image=data:image/svg+xml,PHN2Zy8+" vertex="1" parent="1"><mxGeometry x="600" y="0" width="100" height="50" as="geometry"/></mxCell>
      <mxCell id="enc" value="Turned" style="image;rotation=90;image=data:image/svg+xml,%3Csvg%20xmlns%3D%22http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%22%2F%3E" vertex="1" parent="1"><mxGeometry x="250" y="0" width="40" height="40" as="geometry"/></mxCell>
      <mxCell id="round" style="image;imageAspect=0;rotation=180;image=data:image/svg+xml,PHN2Zy8+" vertex="1" parent="1"><mxGeometry x="800" y="0" width="100" height="50" as="geometry"/></mxCell>
      <mxCell id="on" value="On it" style="shape=image;image=data:image/png,${dot}" vertex="1" parent="1"><mxGeometry x="0" y="300" width="100" height="50" as="geometry"/></mxCell>
      <mxCell id="over" value="Over it" style="image;verticalLabelPosition=top;image=data:image/png,${dot}" vertex="1" parent="1"><mxGeometry x="200" y="300" width="100" height="50" as="geometry"/></mxCell>
      <mxCell id="far" value="Far" style="image;image=https://example.com/a.png" vertex="1" parent="1"><mxGeometry x="300" y="0" width="40" height="40" as="geometry"/></mxCell>
      <mxCell id="e" edge="1" parent="1" source="p" target="far"><mxGeometry relative="1" as="geometry"/></mxCell>`)
    const plain = (await drawioShapes(cells, ids()))!
    valid(plain)
    // a bitmap as it is; a drawing needs a reader; an address elsewhere is never fetched
    expect(plain.filter((shape) => shape.type === 'image')).toHaveLength(3)
    // words go where the style sets them: on the picture, or over it
    const on = named(plain, 'On it')
    expect(on.y + on.height / 2).toBe(325)
    const over = named(plain, 'Over it')
    expect(over.y + over.height).toBe(298)
    expect(plain.find((shape) => shape.type === 'image')).toMatchObject({
      x: 0,
      y: 0,
      width: 100,
      height: 50,
      src: `data:image/png;base64,${dot}`,
    })
    expect(named(plain, 'Icon')).toMatchObject({ type: 'text', y: 52, align: 'center' })
    // a picture and its words move as one
    expect(named(plain, 'Icon').group).toBeDefined()
    expect(plain.find((shape) => shape.type === 'image')!.group).toBe(named(plain, 'Icon').group)
    expect(named(plain, 'Far').type).toBe('rectangle')
    expect(arrows(plain)[0].from).toBeDefined()

    const asked: [string, PictureCell][] = []
    const read = (await drawioShapes(cells, ids(), async (src, cell) => {
      asked.push([src.slice(0, 26), cell])
      return `data:image/png;base64,${dot}`
    }))!
    valid(read)
    // the reader is told the cell to fill and where the picture sits in it
    const middle = { stretch: false, alignX: 0.5, alignY: 0.5 }
    expect(asked).toEqual([
      ['data:image/png;base64,iVBO', { width: 100, height: 50, ...middle }],
      ['data:image/svg+xml;base64,', { width: 40, height: 40, ...middle }],
      ['data:image/svg+xml;base64,', { width: 100, height: 50, ...middle, alignX: 0, alignY: 1 }],
      ['data:image/svg+xml,%3Csvg%', { width: 40, height: 40, ...middle }],
      ['data:image/svg+xml;base64,', { width: 100, height: 50, ...middle, stretch: true }],
      ['data:image/png;base64,iVBO', { width: 100, height: 50, ...middle }],
      ['data:image/png;base64,iVBO', { width: 100, height: 50, ...middle }],
    ])
    // so every picture has its cell's box, turn and ports
    expect(read.filter((shape) => shape.type === 'image')).toMatchObject([
      { x: 0, y: 0, width: 100, height: 50 },
      { x: 200, y: 0, width: 40, height: 40 },
      { x: 600, y: 0, width: 100, height: 50 },
      { x: 250, y: 0, width: 40, height: 40, rotation: 90 },
      { x: 800, y: 0, width: 100, height: 50, rotation: 180 },
      { x: 0, y: 300 },
      { x: 200, y: 300 },
    ])
    // a label too long for one line has room for the lines it wraps to
    expect(named(read, 'A caption long enough to wrap onto a second line').height).toBeGreaterThan(
      30,
    )
    // a turned picture's words turn with it: under it as it stands is to its left
    const caption = named(read, 'Turned')
    expect(caption).toMatchObject({ type: 'text', rotation: 90 })
    expect(caption.x + caption.width / 2).toBeLessThan(250)
    expect(caption.y + caption.height / 2).toBeCloseTo(20)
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
    expect(lineEnds(loose as ArrowShape)).toEqual({ start: 'oval', end: 'open' })
    expect((loose as ArrowShape).to).toBeUndefined()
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
    expect(arrows(stroke({ startArrowhead: 'arrow', endArrowhead: 'arrow' }))[0].ends).toBe('both')
    expect(arrows(stroke({}))[0].ends).toBe('none')
  })

  it('keeps how the words are set, how much of the fill shows and what the element opens', () => {
    const box = (id: string, extra: object, words: object = {}) => [
      {
        id,
        type: 'rectangle',
        x: 0,
        y: 0,
        width: 200,
        height: 100,
        backgroundColor: '#a5d8ff',
        ...extra,
      },
      { id: `${id}t`, type: 'text', text: id, containerId: id, ...words },
    ]
    const shapes = excalidrawShapes(
      JSON.stringify({
        type: 'excalidraw',
        elements: [
          ...box(
            'hand',
            { opacity: 40, link: 'example.com/a' },
            { fontFamily: 5, textAlign: 'left', verticalAlign: 'top' },
          ),
          ...box('code', { opacity: 100 }, { fontFamily: 3, verticalAlign: 'middle' }),
          ...box('own', { backgroundColor: 'transparent', opacity: 30 }, { fontFamily: 'Georgia' }),
          ...box('none', { link: 'javascript:alert(1)' }, { fontFamily: 4 }),
          ...box('bad', {}, { fontFamily: 'a"b', verticalAlign: 'bottom' }),
          {
            id: 'w',
            type: 'text',
            x: 0,
            y: 300,
            width: 80,
            height: 20,
            text: 'words',
            fontFamily: 2,
            link: 'https://example.com',
          },
        ],
      }),
      ids(),
    )!
    valid(shapes)
    const look = (text: string) => {
      const { font, align, valign, fillOpacity, link } = named(shapes, text) as Shape & {
        valign?: string
      }
      return { font, align, valign, fillOpacity, link }
    }
    expect(look('hand')).toEqual({
      font: 'Excalifont',
      align: 'left',
      valign: 'top',
      fillOpacity: 0.4,
      link: 'https://example.com/a',
    })
    expect(look('code')).toEqual({ font: 'Cascadia Code' })
    // a hollow box has no fill to show less of
    expect(look('own')).toEqual({ font: 'Georgia' })
    expect(look('none')).toEqual({})
    // a box without a link takes that of the words it holds; its own comes first
    const linked = excalidrawShapes(
      JSON.stringify({
        type: 'excalidraw',
        elements: [
          ...box('inner', {}, { link: 'https://example.com/words' }),
          ...box(
            'both',
            { link: 'https://example.com/box' },
            { link: 'https://example.com/words' },
          ),
          ...box('unsafe', { link: 'javascript:alert(1)' }, { link: 'mailto:a@example.com' }),
        ],
      }),
      ids(),
    )!
    valid(linked)
    expect(['inner', 'both', 'unsafe'].map((text) => named(linked, text).link)).toEqual([
      'https://example.com/words',
      'https://example.com/box',
      'mailto:a@example.com',
    ])
    expect(look('bad')).toEqual({ valign: 'bottom' })
    expect(look('words')).toEqual({ font: 'Helvetica', link: 'https://example.com' })
  })

  it('keeps the head each end of an arrow has', () => {
    const ends = (startArrowhead: unknown, endArrowhead: unknown) =>
      lineEnds(arrows(stroke({ startArrowhead, endArrowhead }))[0])
    expect(ends('circle_outline', 'triangle_outline')).toEqual({
      start: 'hollowOval',
      end: 'hollowTriangle',
    })
    expect(ends('bar', 'diamond_outline')).toEqual({ start: 'bar', end: 'hollowDiamond' })
    expect(ends('cardinality_zero_or_one', 'cardinality_one_or_many')).toEqual({
      start: 'zeroOrOne',
      end: 'oneOrMany',
    })
    expect(ends('crowfoot_one', 'cardinality_exactly_one')).toEqual({
      start: 'one',
      end: 'onlyOne',
    })
    // a head the board has no like of, and a name that is no head's
    expect(ends('constructor', 'spear')).toEqual({ start: 'open', end: 'open' })
    expect(ends(7, '')).toEqual({ start: 'none', end: 'none' })
    for (const shape of stroke({ startArrowhead: 'bar', endArrowhead: 'circle' })) valid([shape])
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
  const sheet = (inner: string, name: string) =>
    `<diagram name="${name}"><mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>${inner}</root></mxGraphModel></diagram>`
  const cell = (id: string, x: number) =>
    `<mxCell id="${id}" value="${id}" vertex="1" parent="1"><mxGeometry x="${x}" y="40" width="80" height="40" as="geometry"/></mxCell>`

  it('gives a page for each page of a draw.io file, each with its corner at the point', async () => {
    const file = `<mxfile>${sheet(cell('a', 300), 'One')}${sheet(cell('b', 900) + cell('c', 1200), 'Two')}</mxfile>`
    const read = (await importDiagramPages(file, { x: 10, y: 20 }, ids()))!
    expect(read.pages.map((item) => item.name)).toEqual(['One', 'Two'])
    expect(read.pages.map((item) => [item.shapes[0].x, item.shapes[0].y])).toEqual([
      [10, 20],
      [10, 20],
    ])
    // as objects for one page, the file is its first page
    expect((await importDiagram(file, { x: 10, y: 20 }, ids()))!.map(textOf)).toEqual(['a'])
    const flow = (await importDiagramPages('flowchart TD\n a-->b', { x: 0, y: 0 }, ids()))!
    expect([flow.pages.length, flow.more]).toEqual([1, false])
  })

  it('adds the first page to the page shown and the rest after it', async () => {
    const file = `<mxfile>${sheet(cell('a', 0), 'One')}${sheet(cell('b', 0), 'Two')}${sheet(cell('c', 0), 'Three')}</mxfile>`
    const { pages } = (await importDiagramPages(file, { x: 0, y: 0 }, ids()))!
    const next = ids()
    const page = (id: string, shapes: Shape[] = [], name?: string) => ({
      id,
      ...(name ? { name } : {}),
      shapes,
    })
    const names = (board: { pages: { name?: string; shapes: Shape[] }[] }) =>
      board.pages.map((item) => `${item.name ?? '-'}:${item.shapes.map(textOf).join('')}`)

    const blank = { ...onePage(), pages: [page('p1'), page('p2', [], 'Last')] }
    const filled = withDiagramPages(blank, blank.pages[0], pages, next)!
    expect(names(filled.board)).toEqual(['One:a', 'Two:b', 'Three:c', 'Last:'])
    expect([filled.page, filled.left, filled.shapes.map(textOf)]).toEqual(['p1', 0, ['a']])
    expect(boardSchema.safeParse(filled.board).success).toBe(true)
    // a name the page has stays
    const named = { ...onePage(), pages: [page('p1', [], 'Mine')] }
    expect(names(withDiagramPages(named, named.pages[0], pages, next)!.board)[0]).toBe('Mine:a')

    // one page joins what the page shown holds; several stay apart from it, after it
    const own = { ...pages[0].shapes[0], id: 'own', text: 'z' } as Shape
    const used = { ...onePage(), pages: [page('p1', [own]), page('p2', [], 'Last')] }
    const joined = withDiagramPages(used, used.pages[0], pages.slice(0, 1), next)!
    expect(names(joined.board)).toEqual(['-:za', 'Last:'])
    const apart = withDiagramPages(used, used.pages[0], pages, next)!
    expect(names(apart.board)).toEqual(['-:z', 'One:a', 'Two:b', 'Three:c', 'Last:'])
    expect(apart.page).toBe(apart.board.pages[1].id)
    expect(apart.shapes.map(textOf)).toEqual(['a'])
    expect(apart.board.pages[0]).toBe(used.pages[0])

    // no more pages than a board holds
    const filler = (count: number, shapes: Shape[] = []) => ({
      ...onePage(),
      pages: Array.from({ length: count }, (_, index) => page(`p${index}`, index ? [] : shapes)),
    })
    const room = filler(199)
    const kept = withDiagramPages(room, room.pages[0], pages, next)!
    expect([kept.board.pages.length, kept.left]).toEqual([200, 1])
    // a full board takes none of several onto a page with objects, rather than joining the first to it
    const none = filler(200, [own])
    expect(withDiagramPages(none, none.pages[0], pages, next)).toBeUndefined()

    // nor more objects on the page shown; a page too full on its own is left out
    const many = Array.from({ length: 5000 }, (_, index) => ({ ...own, id: `m${index}` }))
    const packed = { ...onePage(), pages: [page('p1', many)] }
    expect(withDiagramPages(packed, packed.pages[0], pages.slice(0, 1), next)).toBeUndefined()
    const heavy = [pages[0], { shapes: [...many, own] }, pages[2]]
    const light = withDiagramPages(blank, blank.pages[0], heavy, next)!
    expect([names(light.board).slice(0, 2), light.left]).toEqual([['One:a', 'Three:c'], 1])
    // too full a first page is left out as any other is: the next one fills the empty page
    const led = withDiagramPages(blank, blank.pages[0], [heavy[1], pages[1], pages[2]], next)!
    expect([names(led.board).slice(0, 2), led.left, led.page]).toEqual([
      ['Two:b', 'Three:c'],
      1,
      'p1',
    ])
    expect(withDiagramPages(blank, blank.pages[0], [heavy[1], heavy[1]], next)).toBeUndefined()
  })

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

  it('reads a draw.io class as one object, its stacked rows the lines of its text', async () => {
    const row = 'text;html=1;align=left;spacingLeft=4'
    const stacked = `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
      <mxCell id="c" value="Order" style="swimlane;fontStyle=1;childLayout=stackLayout;horizontal=1;startSize=26;swimlaneFillColor=#ffffff;fillColor=none" vertex="1" parent="1"><mxGeometry x="40" y="40" width="160" height="60" as="geometry"/></mxCell>
      <mxCell id="m" value="+ pay(): void" style="${row}" vertex="1" parent="c"><mxGeometry y="86" width="160" height="26" as="geometry"/></mxCell>
      <mxCell id="f1" value="+ id: int" style="${row}" vertex="1" parent="c"><mxGeometry y="26" width="160" height="26" as="geometry"/></mxCell>
      <mxCell id="f2" value="+ total: number" style="${row}" vertex="1" parent="c"><mxGeometry y="52" width="160" height="26" as="geometry"/></mxCell>
      <mxCell id="r" style="line;html=1;strokeWidth=1" vertex="1" parent="c"><mxGeometry y="78" width="160" height="8" as="geometry"/></mxCell>
      <mxCell id="o" value="Other" vertex="1" parent="1"><mxGeometry x="300" y="40" width="80" height="40" as="geometry"/></mxCell>
      <mxCell id="e" edge="1" parent="1" source="o" target="f2"><mxGeometry relative="1" as="geometry"/></mxCell>
    </root></mxGraphModel>`
    const shapes = (await drawioShapes(stacked, ids()))!
    valid(shapes)
    // the rows and the rule are the class's text, in the order they stand
    expect(shapes.filter((item) => item.type !== 'arrow')).toHaveLength(2)
    const order = named(shapes, 'Order\n---\n+ id: int\n+ total: number\n---\n+ pay(): void')
    expect(order).toMatchObject({ type: 'rectangle', shape: 'umlClass', x: 40, y: 40, width: 160 })
    expect(order).toMatchObject({ color: '#ffffff' })
    expect(order).not.toHaveProperty('noFill')
    // bold is the title's, which a class sets bold anyway: the rows are not
    expect(order).not.toHaveProperty('bold')
    // taller than draw.io left it, so its last row is inside it
    expect(order!.height).toBeGreaterThan(60)
    // a line to a row is a line to the class
    expect(arrows(shapes)[0]).toMatchObject({ from: named(shapes, 'Other')!.id, to: order!.id })
  })

  it('reads a draw.io table with its keys before the names, and a ruled label as a class', async () => {
    const row = 'shape=partialRectangle;top=0;left=0;right=0;html=1;align=left;spacingLeft=60'
    const table = `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
      <mxCell id="t" value="users" style="swimlane;childLayout=stackLayout;startSize=26;fillColor=#e0e0e0" vertex="1" parent="1"><mxGeometry width="160" height="112" as="geometry"/></mxCell>
      <mxCell id="a" value="id" style="${row};bottom=1" vertex="1" parent="t"><mxGeometry y="26" width="160" height="26" as="geometry"/></mxCell>
      <mxCell id="ak" value="PK" style="shape=partialRectangle;part=1" vertex="1" connectable="0" parent="a"><mxGeometry width="56" height="26" as="geometry"/></mxCell>
      <mxCell id="b" value="name" style="${row};bottom=0" vertex="1" parent="t"><mxGeometry y="52" width="160" height="26" as="geometry"/></mxCell>
      <mxCell id="h" value="&lt;p&gt;&lt;b&gt;Role&lt;/b&gt;&lt;/p&gt;&lt;hr&gt;&lt;p&gt;Name&lt;/p&gt;&lt;p&gt;Enabled&lt;/p&gt;&lt;hr /&gt;" style="verticalAlign=top;align=left;overflow=fill;html=1" vertex="1" parent="1"><mxGeometry x="300" width="120" height="20" as="geometry"/></mxCell>
      <mxCell id="n" value="plain" style="swimlane;childLayout=stackLayout" vertex="1" parent="1"><mxGeometry x="500" width="120" height="90" as="geometry"/></mxCell>
      <mxCell id="nb" value="box" vertex="1" parent="n"><mxGeometry y="30" width="120" height="60" as="geometry"/></mxCell>
    </root></mxGraphModel>`
    const shapes = (await drawioShapes(table, ids()))!
    valid(shapes)
    expect(named(shapes, 'users\n---\nPK id\n---\nname')).toMatchObject({ shape: 'entity' })
    expect(named(shapes, 'Role\n---\nName\nEnabled\n---')).toMatchObject({ shape: 'umlClass' })
    // a stack that holds more than rows of text stays a frame around its cells
    expect(named(shapes, 'plain')).toMatchObject({ type: 'frame' })
    expect(named(shapes, 'box')).toMatchObject({ type: 'rectangle' })
  })

  it("reads a draw.io pool of lanes as the board's pool, and a box of boxes as one that holds them", async () => {
    const lane = 'swimlane;html=1;startSize=20;horizontal=0'
    const file = `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
      <mxCell id="p" value="Order" style="${lane};childLayout=stackLayout;fillColor=#dae8fc" vertex="1" parent="1"><mxGeometry x="40" y="100" width="520" height="240" as="geometry"/></mxCell>
      <mxCell id="l1" value="Sales" style="${lane}" vertex="1" parent="p"><mxGeometry x="20" width="500" height="120" as="geometry"/></mxCell>
      <mxCell id="s" value="Quote" style="rounded=1" vertex="1" parent="l1"><mxGeometry x="60" y="30" width="100" height="50" as="geometry"/></mxCell>
      <mxCell id="l2" value="Stock" style="${lane};fillColor=#fff2cc" vertex="1" parent="p"><mxGeometry x="20" y="120" width="500" height="120" as="geometry"/></mxCell>
      <mxCell id="k" value="Pick" vertex="1" parent="l2"><mxGeometry x="260" y="30" width="100" height="50" as="geometry"/></mxCell>
      <mxCell id="e" edge="1" parent="p" source="s" target="k"><mxGeometry relative="1" as="geometry"/></mxCell>
      <mxCell id="q" value="Teams" style="swimlane;startSize=30" vertex="1" parent="1"><mxGeometry x="700" y="100" width="300" height="230" as="geometry"/></mxCell>
      <mxCell id="q1" value="A" style="swimlane" vertex="1" parent="q"><mxGeometry y="30" width="100" height="200" as="geometry"/></mxCell>
      <mxCell id="q2" value="B" style="swimlane" vertex="1" parent="q"><mxGeometry x="100" y="30" width="200" height="200" as="geometry"/></mxCell>
      <mxCell id="c" value="Zone" style="rounded=1;verticalAlign=top;fillColor=#f5f5f5" vertex="1" parent="1"><mxGeometry x="40" y="500" width="300" height="200" as="geometry"/></mxCell>
      <mxCell id="c1" value="Node" vertex="1" parent="c"><mxGeometry x="20" y="60" width="100" height="50" as="geometry"/></mxCell>
      <mxCell id="d" value="Empty" style="container=1;verticalAlign=bottom" vertex="1" parent="1"><mxGeometry x="400" y="500" width="200" height="200" as="geometry"/></mxCell>
      <mxCell id="g" value="Loose" style="swimlane" vertex="1" parent="1"><mxGeometry x="700" y="500" width="300" height="200" as="geometry"/></mxCell>
      <mxCell id="g1" value="Off" style="swimlane" vertex="1" parent="g"><mxGeometry x="40" y="60" width="100" height="100" as="geometry"/></mxCell>
    </root></mxGraphModel>`
    const shapes = (await drawioShapes(file, ids()))!
    valid(shapes)
    const box = (text: string) => {
      const shape = named(shapes, text)!
      return [shape.type, shape.x, shape.y, shape.width, shape.height]
    }
    // rows where the titles run up the side: the lanes take the pool's box, its title above
    expect(box('Order')).toEqual(['pool', 40, 60, 520, 40])
    expect(box('Sales')).toEqual(['lane', 40, 100, 520, 120])
    expect(box('Stock')).toEqual(['lane', 40, 220, 520, 120])
    const parts = ['Order', 'Sales', 'Stock'].map((text) => named(shapes, text)!)
    expect(new Set(parts.map((part) => part.group)).size).toBe(1)
    expect(parts.map((part) => part.color)).toEqual(['#dae8fc', '#f1f5f9', '#fff2cc'])
    // what sits in a lane stays where it was drawn, and its lines stay on it
    expect(box('Quote').slice(1, 3)).toEqual([120, 130])
    expect(box('Pick').slice(1, 3)).toEqual([320, 250])
    expect(arrows(shapes)[0]).toMatchObject({
      from: named(shapes, 'Quote')!.id,
      to: named(shapes, 'Pick')!.id,
    })
    // columns where they lie on top: the lanes in their places under the title bar
    expect(box('Teams')).toEqual(['pool', 700, 90, 300, 40])
    expect(box('A')).toEqual(['lane', 700, 130, 100, 200])
    expect(box('B')).toEqual(['lane', 800, 130, 200, 200])
    expect(named(shapes, 'B')).toMatchObject({ vertical: true })
    // a box with cells of its own keeps its look and holds them, its title where it was set
    expect(named(shapes, 'Zone')).toMatchObject({
      type: 'rectangle',
      shape: 'rounded',
      holds: true,
      valign: 'top',
      color: '#f5f5f5',
    })
    expect(named(shapes, 'Empty')).toMatchObject({ holds: true, valign: 'bottom' })
    expect(named(shapes, 'Node')!.holds).toBeUndefined()
    // swimlanes that do not lie side by side across their parent stay frames
    expect(box('Loose')[0]).toBe('frame')
    expect(box('Off')[0]).toBe('frame')
  })

  it('reads draw.io pools whatever their order, span and lines, and a box on its side that holds', async () => {
    const lane = 'swimlane;startSize=20;horizontal=0'
    const file = `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
      <mxCell id="i1" value="In one" style="swimlane" vertex="1" parent="l1"><mxGeometry x="20" width="200" height="100" as="geometry"/></mxCell>
      <mxCell id="i2" value="In two" style="swimlane" vertex="1" parent="l1"><mxGeometry x="220" width="280" height="100" as="geometry"/></mxCell>
      <mxCell id="l1" value="Sales" style="${lane}" vertex="1" parent="p"><mxGeometry x="20" width="500" height="100" as="geometry"/></mxCell>
      <mxCell id="l2" value="Stock" style="${lane}" vertex="1" parent="p"><mxGeometry x="20" y="100" width="500" height="100" as="geometry"/></mxCell>
      <mxCell id="p" value="Order" style="${lane}" vertex="1" parent="1"><mxGeometry x="40" y="100" width="520" height="200" as="geometry"/></mxCell>
      <mxCell id="o" value="Out" vertex="1" parent="1"><mxGeometry x="800" y="170" width="100" height="60" as="geometry"/></mxCell>
      <mxCell id="e" edge="1" parent="1" source="p" target="o"><mxGeometry relative="1" as="geometry"/></mxCell>
      <mxCell id="s" value="Short" style="${lane}" vertex="1" parent="1"><mxGeometry x="40" y="500" width="520" height="200" as="geometry"/></mxCell>
      <mxCell id="s1" value="Half" style="${lane}" vertex="1" parent="s"><mxGeometry x="20" width="250" height="100" as="geometry"/></mxCell>
      <mxCell id="s2" value="Whole" style="${lane}" vertex="1" parent="s"><mxGeometry x="20" y="100" width="500" height="100" as="geometry"/></mxCell>
      <mxCell id="v" value="Side" style="horizontal=0;verticalAlign=top" vertex="1" parent="1"><mxGeometry x="700" y="500" width="300" height="200" as="geometry"/></mxCell>
      <mxCell id="v1" value="Kept" vertex="1" parent="v"><mxGeometry x="60" y="60" width="100" height="50" as="geometry"/></mxCell>
    </root></mxGraphModel>`
    const shapes = (await drawioShapes(file, ids()))!
    valid(shapes)
    const kind = (text: string) => named(shapes, text)!.type
    // the pool is found from the outside in: its lanes stay lanes, what lies in them frames
    expect(['Order', 'Sales', 'Stock', 'In one', 'In two'].map(kind)).toEqual([
      'pool',
      'lane',
      'lane',
      'frame',
      'frame',
    ])
    // a line to the pool ends on the side of the whole pool, on its way from the pool's middle
    const line = arrows(shapes)[0]
    expect(line.x).toBe(560)
    expect(line.y + line.points[0].y).toBeCloseTo(180 + (20 * 260) / 550)
    // a lane that does not reach across its parent leaves both as frames
    expect(['Short', 'Half', 'Whole'].map(kind)).toEqual(['frame', 'frame', 'frame'])
    // a box whose words run up its side holds what lies in it, as it stands
    const side = named(shapes, 'Side')!
    expect(side).toMatchObject({ holds: true, rotation: 270 })
    expect([...withPools(shapes, new Set([side.id]))].sort()).toEqual(
      [side.id, named(shapes, 'Kept')!.id].sort(),
    )
  })

  it('reads a Mermaid class diagram as classes with their sections and UML line ends', () => {
    const shapes = mermaidShapes(
      `classDiagram
        class Animal {
          <<abstract>>
          +String name
          +makeSound() void
        }
        class Dog { +fetch() }
        class Cat
        Cat : +purr()
        Animal <|-- Dog
        Animal <|-- Cat : is a
        Owner "1" o-- "*" Animal : owns
        Dog ..> Food
        class Box~T~["Generic box"]`,
      ids(),
    )!
    valid(shapes)
    const animal = named(
      shapes,
      '\u00ababstract\u00bb\nAnimal\n---\n+String name\n---\n+makeSound() void',
    )
    expect(animal).toMatchObject({ type: 'rectangle', shape: 'umlClass' })
    // tall enough for every row, as the board lays them out
    expect(sectionsOf(animal)!.bottom).toBeLessThanOrEqual(animal.height)
    const dog = named(shapes, 'Dog\n---\n---\n+fetch()')
    const cat = named(shapes, 'Cat\n---\n---\n+purr()')
    expect(named(shapes, 'Generic box')).toMatchObject({ shape: 'umlClass' })
    const line = (from: Shape, to: Shape) =>
      arrows(shapes).find((arrow) => arrow.from === from.id && arrow.to === to.id)!
    // the hollow triangle is at the parent, the line's start
    expect(lineEnds(line(animal, dog))).toEqual({ start: 'hollowTriangle', end: 'none' })
    expect(line(animal, cat)).toMatchObject({ label: 'is a' })
    const owns = line(named(shapes, 'Owner'), animal)
    expect(lineEnds(owns)).toEqual({ start: 'hollowDiamond', end: 'none' })
    expect(owns.label).toBe('1 owns *')
    const uses = line(dog, named(shapes, 'Food'))
    expect(uses).toMatchObject({ dash: 'dash' })
    expect(lineEnds(uses)).toEqual({ start: 'none', end: 'open' })
    expect(pastedDiagram('classDiagram\n  A <|-- B')).toBe(true)
  })

  it('reads a class diagram as Mermaid does where its marks and braces are close to its names', () => {
    const shapes = mermaidShapes(
      `classDiagram
        accTitle: Orders
        accDescr {
          Told to a screen reader only
        }
        class Box~T~ {
          +List~T~ items
          +take() T }
        class order
        Box~T~ -- order
        cart --o order
        order o-- "many" item`,
      ids(),
    )!
    valid(shapes)
    const texts = shapes.flatMap((shape) => ('text' in shape ? [shape.text] : []))
    // nothing of the accessibility lines, and the type parameter in the title and the rows
    expect(texts.sort()).toEqual(
      ['Box<T>\n---\n+List<T> items\n---\n+take() T', 'cart', 'item', 'order'].sort(),
    )
    const box = named(shapes, 'Box<T>\n---\n+List<T> items\n---\n+take() T')
    const order = named(shapes, 'order')
    const line = (from: Shape, to: Shape) =>
      arrows(shapes).find((arrow) => arrow.from === from.id && arrow.to === to.id)!
    // an `o` that begins a name is the name's
    expect(lineEnds(line(box, order))).toEqual({ start: 'none', end: 'none' })
    expect(lineEnds(line(named(shapes, 'cart'), order))).toEqual({
      start: 'none',
      end: 'hollowDiamond',
    })
    const holds = line(order, named(shapes, 'item'))
    expect(lineEnds(holds)).toEqual({ start: 'hollowDiamond', end: 'none' })
    expect(holds.label).toBe('many')
    // type parameters one inside another, a visibility tilde, a mark against a quoted name, and
    // a last row that closes its block after braces of its own
    const close = mermaidShapes(
      `classDiagram
        class Store {
          ~Map~K~ byName
          +Pair~K, V~ both
          +List~List~int~~ rows
          +Set~ T ~ loose
          +find(key) Set~T~ {query} }
        class Shelf
        \`Store\`o--Shelf`,
      ids(),
    )!
    valid(close)
    const store = named(
      close,
      'Store\n---\n~Map<K> byName\n+Pair<K, V> both\n+List<List<int>> rows\n+Set< T > loose\n---\n+find(key) Set<T> {query}',
    )
    expect(named(close, 'Shelf')).toMatchObject({ shape: 'umlClass' })
    expect(lineEnds(arrows(close)[0])).toEqual({ start: 'hollowDiamond', end: 'none' })
    expect(arrows(close)[0]).toMatchObject({ from: store.id })
  })

  it('writes the type parameters of a member with angle brackets', () => {
    const written: [string, string][] = [
      ['+List~int~ items', '+List<int> items'],
      ['+List~List~int~~ rows', '+List<List<int>> rows'],
      ['+Pair~K, V~ both', '+Pair<K, V> both'],
      ['+Triple~A, B, C~ three', '+Triple<A, B, C> three'],
      ['+Map~K, List~V~~ nested', '+Map<K, List<V>> nested'],
      // a tilde that opens the member is its visibility
      ['~Map~K~ byName', '~Map<K> byName'],
      ['~Map~String, int~ byName', '~Map<String, int> byName'],
      ['~count', '~count'],
      ['+Set~ T ~ loose', '+Set< T > loose'],
      ['+List~T~name', '+List<T>name'],
      ['+find(List~A~ a, Map~B~ b) Set~T~', '+find(List<A> a, Map<B> b) Set<T>'],
      ['Box~T~', 'Box<T>'],
      // types written against the names after them are still one after another
      ['+pair(List~A~a, Map~B~b)', '+pair(List<A>a, Map<B>b)'],
      ['+deep~Map~K, List~V~~~x', '+deep<Map<K, List<V>>>x'],
      // a type inside another that is not the last of its parameters
      ['+Map~List~K~, V~ byList', '+Map<List<K>, V> byList'],
      ['+Fn~Pair~A, B~, List~C~~ f', '+Fn<Pair<A, B>, List<C>> f'],
      ['+two(Map~List~K~, V~ a, Set~T~ b)', '+two(Map<List<K>, V> a, Set<T> b)'],
      // types one after another, written close and written loose in the same member
      ['+mix(List~A~a, Set~ B ~ b)', '+mix(List<A>a, Set< B > b)'],
      ['+mix(Set~ B ~ b, List~A~a, Q~C~c)', '+mix(Set< B > b, List<A>a, Q<C>c)'],
      // types inside one another more than once, loose, before another parameter
      ['+m(Map~ List~ K ~, V ~ a)', '+m(Map< List< K >, V > a)'],
      ['+deep~A~B~C~D~~~, E~ x', '+deep<A<B<C<D>>>, E> x'],
      ['+f(A~B~C~~ x, D~E~ y, F~ G~H~ ~ z)', '+f(A<B<C>> x, D<E> y, F< G<H> > z)'],
      // a tilde with nothing to pair with is left as it is
      ['+odd~T', '+odd~T'],
    ]
    for (const [from, to] of written) expect(typed(from)).toBe(to)
    // parameters by the tens of thousands are read without running out of stack
    const many = Array.from({ length: 50000 }, (_, index) => `T${index}`).join(', ')
    expect(typed(`+Wide~${many}~ all`)).toBe(`+Wide<${many}> all`)
  })

  it('reads a Mermaid entity-relationship diagram as tables joined by their counts', () => {
    const shapes = mermaidShapes(
      `erDiagram
        CUSTOMER ||--o{ ORDER : places
        CUSTOMER }|..|{ DELIVERY-ADDRESS : uses
        CUSTOMER {
          string name
          string custNumber PK
          string sector FK "its sector"
        }
        ORDER {
          int orderNumber PK, FK
        }`,
      ids(),
    )!
    valid(shapes)
    const customer = named(
      shapes,
      'CUSTOMER\n---\nname: string\nPK custNumber: string\nFK sector: string',
    )
    expect(customer).toMatchObject({ type: 'rectangle', shape: 'entity' })
    const order = named(shapes, 'ORDER\n---\nPK,FK orderNumber: int')
    const address = named(shapes, 'DELIVERY-ADDRESS')
    const [places, uses] = arrows(shapes)
    expect(places).toMatchObject({ from: customer.id, to: order.id, label: 'places' })
    expect(lineEnds(places)).toEqual({ start: 'onlyOne', end: 'zeroOrMany' })
    expect(uses).toMatchObject({ to: address.id, dash: 'dash' })
    expect(lineEnds(uses)).toEqual({ start: 'oneOrMany', end: 'oneOrMany' })
    // a block closed at the end of its last row, and the other ways a dashed line is written
    const more = mermaidShapes(
      `erDiagram
        A {
          int id PK }
        A ||.-o{ B : has
        A ||-.o{ C : has`,
      ids(),
    )!
    valid(more)
    expect(named(more, 'A\n---\nPK id: int')).toMatchObject({ shape: 'entity' })
    expect(arrows(more).map((arrow) => arrow.dash)).toEqual(['dash', 'dash'])
    expect(pastedDiagram('erDiagram\n  A ||--o{ B : has')).toBe(true)
    // a header with nothing joined under it stays words
    expect(pastedDiagram('erDiagram\n  A')).toBe(false)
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
