import { deflateRawSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { boardSchema, type ArrowShape, type Shape } from '../src/shared/board'
import { onePage } from './one-page'
import { followConnectors } from '../src/renderer/connectors'
import {
  DIAGRAM_FILE_RE,
  importDiagramPages,
  type DiagramPage,
} from '../src/renderer/import/import-diagram'
import { mindMapFilePages } from '../src/renderer/import/mind-map-file'
import { zipEntries } from '../src/renderer/import/zip'
import { importKind } from '../src/shared/mind-map'
import { marksWidth } from '../src/shared/mind-markers'
import { labelRoom, overhang } from '../src/renderer/shape-layout'
import { mindMapOf, subtopics, withFold, withTopic } from '../src/renderer/mind-map'

const ids = () => {
  let next = 0
  return () => `n${++next}`
}
const bytesOf = (text: string) => new TextEncoder().encode(text)

interface Entry {
  name: string
  data: Uint8Array
  stored?: boolean
  flags?: number
}
// a zip archive of the entries, each deflated unless it is `stored`
function zip(entries: Entry[]): Uint8Array {
  const parts: Uint8Array[] = []
  const central: Uint8Array[] = []
  let offset = 0
  for (const { name, data, stored, flags = 0 } of entries) {
    const packed = stored ? data : new Uint8Array(deflateRawSync(data))
    const title = bytesOf(name)
    const fields = (view: DataView, at: number) => {
      view.setUint16(at, flags, true)
      view.setUint16(at + 2, stored ? 0 : 8, true)
      view.setUint32(at + 12, packed.length, true)
      view.setUint32(at + 16, data.length, true)
      view.setUint16(at + 20, title.length, true)
    }
    const local = new Uint8Array(30 + title.length)
    const head = new DataView(local.buffer)
    head.setUint32(0, 0x04034b50, true)
    fields(head, 6)
    local.set(title, 30)
    const listed = new Uint8Array(46 + title.length)
    const row = new DataView(listed.buffer)
    row.setUint32(0, 0x02014b50, true)
    fields(row, 8)
    row.setUint32(42, offset, true)
    listed.set(title, 46)
    parts.push(local, packed)
    central.push(listed)
    offset += local.length + packed.length
  }
  const size = central.reduce((sum, part) => sum + part.length, 0)
  const end = new Uint8Array(22)
  const tail = new DataView(end.buffer)
  tail.setUint32(0, 0x06054b50, true)
  tail.setUint16(8, entries.length, true)
  tail.setUint16(10, entries.length, true)
  tail.setUint32(12, size, true)
  tail.setUint32(16, offset, true)
  const all = [...parts, ...central, end]
  const out = new Uint8Array(all.reduce((sum, part) => sum + part.length, 0))
  let at = 0
  for (const part of all) {
    out.set(part, at)
    at += part.length
  }
  return out
}

const read = async (name: string, source: string | Uint8Array, most?: number) =>
  importDiagramPages(
    { name, bytes: typeof source === 'string' ? bytesOf(source) : source },
    { x: 0, y: 0 },
    ids(),
    undefined,
    most,
  )
// every line of a page as `parent>child`, by the words of the topics it joins
const joined = (shapes: Shape[]) => {
  const words = new Map(shapes.map((shape) => [shape.id, 'text' in shape ? shape.text : '']))
  return shapes
    .filter((shape): shape is ArrowShape => shape.type === 'arrow')
    .map((line) => `${words.get(line.from!)}>${words.get(line.to!)}`)
}
const topic = (shapes: Shape[], text: string) =>
  shapes.find((shape) => 'text' in shape && shape.text === text)!
const valid = (page: DiagramPage) => {
  const parsed = boardSchema.safeParse(onePage(followConnectors(page.shapes)))
  expect(parsed.success ? '' : JSON.stringify(parsed.error.issues.slice(0, 3))).toBe('')
}

describe('zip entries', () => {
  it('unpacks the entries asked for, deflated or stored', async () => {
    const archive = zip([
      { name: 'a.txt', data: bytesOf('deflated '.repeat(50)) },
      { name: 'b.txt', data: bytesOf('stored'), stored: true },
      { name: 'c.txt', data: bytesOf('not asked for') },
    ])
    const found = await zipEntries(archive, ['a.txt', 'b.txt', 'missing'], { room: 10_000 })
    expect([...found.keys()]).toEqual(['a.txt', 'b.txt'])
    expect(new TextDecoder().decode(found.get('a.txt'))).toBe('deflated '.repeat(50))
    expect(new TextDecoder().decode(found.get('b.txt'))).toBe('stored')
  })

  it('leaves out what unpacks past the budget, and an encrypted entry', async () => {
    const big = zip([{ name: 'big', data: new Uint8Array(200_000) }])
    expect((await zipEntries(big, ['big'], { room: 1000 })).size).toBe(0)
    const locked = zip([{ name: 'x', data: bytesOf('secret'), flags: 1 }])
    expect((await zipEntries(locked, ['x'], { room: 1000 })).size).toBe(0)
  })

  it('reads nothing from a file that is cut short or is no archive', async () => {
    const archive = zip([{ name: 'a', data: bytesOf('words') }])
    for (const broken of [
      archive.subarray(0, archive.length - 5),
      archive.subarray(8),
      bytesOf('PK'),
    ])
      expect((await zipEntries(broken, ['a'], { room: 1000 })).size).toBe(0)
  })
})

describe('XMind file', () => {
  const sheets = [
    {
      title: 'Plan',
      rootTopic: {
        title: 'Launch',
        children: {
          attached: [
            { title: 'Research', children: { attached: [{ title: 'Interviews' }] } },
            { title: 'Site', href: 'https://example.com/site' },
            { title: 'Inside', href: 'xmind:#abc' },
          ],
          detached: [{ title: 'Parking lot', children: { attached: [{ title: 'Later' }] } }],
          summary: [{ title: 'A summary' }],
        },
      },
    },
    { title: 'Notes', rootTopic: { title: 'Second sheet' } },
  ]
  const current = zip([{ name: 'content.json', data: bytesOf(JSON.stringify(sheets)) }])

  it('gives a page for every sheet, a mind map of its topics', async () => {
    const result = (await read('plan.xmind', current))!
    expect(result.pages.map((page) => page.name)).toEqual(['Plan', 'Notes'])
    const [plan, notes] = result.pages
    expect(joined(plan.shapes)).toEqual(
      expect.arrayContaining([
        'Launch>Research',
        'Research>Interviews',
        'Launch>Site',
        'Launch>Inside',
        'Parking lot>Later',
      ]),
    )
    expect(joined(plan.shapes)).toHaveLength(5)
    expect(notes.shapes).toHaveLength(1)
    result.pages.forEach(valid)
  })

  it('keeps a web link of a topic, and no link into the file', async () => {
    const [plan] = (await read('plan.xmind', current))!.pages
    expect(topic(plan.shapes, 'Site').link).toBe('https://example.com/site')
    expect(topic(plan.shapes, 'Inside').link).toBeUndefined()
  })

  it('puts a floating topic under the map, a map of its own', async () => {
    const [plan] = (await read('plan.xmind', current))!.pages
    const shapes = followConnectors(plan.shapes)
    const main = shapes.filter(
      (shape) => shape.type !== 'arrow' && !['Parking lot', 'Later'].includes((shape as any).text),
    )
    const floor = Math.max(...main.map((shape) => shape.y + shape.height))
    expect(topic(shapes, 'Parking lot').y).toBeGreaterThan(floor)
    expect(mindMapOf(shapes, topic(shapes, 'Research').id)?.root).toBe(topic(shapes, 'Launch').id)
    expect(mindMapOf(shapes, topic(shapes, 'Later').id)?.root).toBe(topic(shapes, 'Parking lot').id)
  })

  it('reads the XML of an older file, and the current content first where both are kept', async () => {
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="no"?>
<xmap-content xmlns="urn:xmind:xmap:xmlns:content:2.0" version="2.0">
  <sheet id="s1"><topic id="t1"><title>Old root</title><children>
    <topics type="attached">
      <topic id="t2" xlink:href="http://example.com/"><title>Branch &amp; leaf</title></topic>
      <topic id="t3"><title>Two</title><children><topics type="attached">
        <topic id="t4"><title>Deep</title></topic></topics></children></topic>
    </topics>
    <topics type="detached"><topic id="t5"><title>Free</title></topic></topics>
    <topics type="summary"><topic id="t6"><title>Sum</title></topic></topics>
  </children></topic><title>Sheet A</title></sheet>
</xmap-content>`
    const old = (await read('old.xmind', zip([{ name: 'content.xml', data: bytesOf(xml) }])))!
    expect(old.pages[0].name).toBe('Sheet A')
    expect(joined(old.pages[0].shapes).sort()).toEqual([
      'Old root>Branch & leaf',
      'Old root>Two',
      'Two>Deep',
    ])
    expect(topic(old.pages[0].shapes, 'Branch & leaf').link).toBe('http://example.com/')
    expect(topic(old.pages[0].shapes, 'Free')).toBeDefined()
    expect(old.pages[0].shapes.some((shape) => 'text' in shape && shape.text === 'Sum')).toBe(false)
    const both = zip([
      { name: 'content.xml', data: bytesOf(xml) },
      { name: 'content.json', data: bytesOf(JSON.stringify(sheets)) },
    ])
    expect((await read('both.xmind', both))!.pages[0].name).toBe('Plan')
  })

  it('stops at the pages asked for and says there are more', async () => {
    const one = (await read('plan.xmind', current, 1))!
    expect(one.pages).toHaveLength(1)
    expect(one.more).toBe(true)
  })

  it('reads nothing from an archive that holds no mind map', async () => {
    expect(
      await read('x.xmind', zip([{ name: 'other.json', data: bytesOf('[]') }])),
    ).toBeUndefined()
    expect(
      await read('x.xmind', zip([{ name: 'content.json', data: bytesOf('{"not":"sheets"') }])),
    ).toBeUndefined()
  })
})

describe('FreeMind and OPML files', () => {
  it('reads a FreeMind map: plain words, formatted words and links', async () => {
    const map = `<map version="1.0.1">
<!-- a comment -->
<node TEXT="Central&#xa;idea">
  <node TEXT="Plain" POSITION="right" LINK="https://example.com/a?b=1&amp;c=2">
    <node><richcontent TYPE="NODE"><html><head></head><body><p>First line</p><p>Second line</p></body></html></richcontent></node>
    <node TEXT="x"><richcontent TYPE="NOTE"><html><body><p>a note</p></body></html></richcontent></node>
  </node>
  <node TEXT="&lt;html&gt;&lt;head&gt;&lt;style&gt;p{}&lt;/style&gt;&lt;/head&gt;&lt;body&gt;&lt;p&gt;Old &lt;b&gt;rich&lt;/b&gt; text&lt;/p&gt;&lt;/body&gt;&lt;/html&gt;" POSITION="left"/>
</node>
</map>`
    const [page] = (await read('ideas.mm', map))!.pages
    expect(joined(page.shapes).sort()).toEqual([
      'Central\nidea>Old rich text',
      'Central\nidea>Plain',
      'Plain>First line\nSecond line',
      'Plain>x \u{1F4DD}',
    ])
    expect(page.shapes.find((shape) => shape.type === 'comment')).toMatchObject({
      text: '\u{1F4DD} x\na note',
    })
    expect(topic(page.shapes, 'Plain').link).toBe('https://example.com/a?b=1&c=2')
    valid(page)
  })

  it('leaves the stylesheet of formatted words out of a topic', async () => {
    const map = `<map><node TEXT="Root"><node><richcontent TYPE="NODE"><html><head><style type="text/css">p { margin: 0 }</style><title>t</title></head><body><p>Styled words</p></body></html></richcontent></node></node></map>`
    expect(joined((await read('styled.mm', map))!.pages[0].shapes)).toEqual(['Root>Styled words'])
  })

  it('reads no outline from the markup of a mind map it cannot read', async () => {
    const deep = `<map>${'<node TEXT="t">'.repeat(400)}${'</node>'.repeat(400)}</map>`
    expect(await read('deep.txt', deep)).toBeUndefined()
    expect(await read('cut.txt', '<opml><body>\n<outline text="A">\n')).toBeUndefined()
    expect(await read('cut.md', '<map>\n- <node TEXT="a">\n')).toBeUndefined()
  })

  it('reads an OPML outline: one top line is the central topic', async () => {
    const opml = `<?xml version="1.0"?><opml version="2.0"><head><title>Ignored</title></head><body>
<outline text="Book"><outline text="Part 1"><outline title="Chapter" url="https://example.com"/></outline><outline text="Part 2"/></outline>
</body></opml>`
    const [page] = (await read('book.opml', opml))!.pages
    expect(joined(page.shapes).sort()).toEqual(['Book>Part 1', 'Book>Part 2', 'Part 1>Chapter'])
    expect(topic(page.shapes, 'Chapter').link).toBe('https://example.com')
  })

  it('hangs several top lines under the title of the outline, or the name of its file', async () => {
    const body = '<body><outline text="A"/><outline text="B"/></body>'
    const titled = `<opml><head><title> Reading list </title></head>${body}</opml>`
    expect(joined((await read('x.opml', titled))!.pages[0].shapes)).toEqual([
      'Reading list>A',
      'Reading list>B',
    ])
    const bare = `<opml>${body}</opml>`
    expect(joined((await read('dir/My feeds.opml', bare))!.pages[0].shapes)).toEqual([
      'My feeds>A',
      'My feeds>B',
    ])
  })

  it('reads a file in the encoding its declaration names', async () => {
    const text =
      '<?xml encoding="ISO-8859-1" version="1.0"?><opml><body><outline text="Caf\u00e9"><outline text="x"/></outline></body></opml>'
    const latin = Uint8Array.from(text, (char) => char.charCodeAt(0))
    expect(joined((await read('menu.opml', latin))!.pages[0].shapes)).toEqual(['Caf\u00e9>x'])
  })

  it('is told by what the file holds, whatever it is called', async () => {
    const map = '<map><node TEXT="Root"><node TEXT="Kid"/></node></map>'
    expect(joined((await read('ideas.txt', map))!.pages[0].shapes)).toEqual(['Root>Kid'])
  })
})

describe('outline file', () => {
  it('reads the headings and lists of a Markdown file', async () => {
    const md = `---
title: skipped
---
# Launch

Some words that are no topic.

## Research
- **User** interviews
  - [Script](https://example.com/script) draft
- [x] Competitor \`review\`

\`\`\`
- not a topic
\`\`\`
## Build ##
1. Design
2. *Engineering*
`
    const [page] = (await read('launch.md', md))!.pages
    expect(joined(page.shapes).sort()).toEqual([
      'Build>Design',
      'Build>Engineering',
      'Launch>Build',
      'Launch>Research',
      'Research>Competitor review',
      'Research>User interviews',
      'User interviews>Script draft',
    ])
    expect(topic(page.shapes, 'Script draft').link).toBe('https://example.com/script')
    expect(mindMapOf(page.shapes, topic(page.shapes, 'Design').id)).toBeDefined()
    valid(page)
  })

  it('reads the lines of a text file by their indentation', async () => {
    const text = 'Launch\n\tResearch\n\t\tInterviews\n\tBuild\n    - Design\n'
    expect(joined((await read('launch.txt', text))!.pages[0].shapes).sort()).toEqual([
      'Launch>Build',
      'Launch>Design',
      'Launch>Research',
      'Research>Interviews',
    ])
  })

  it('hangs several top lines under the name of the file', async () => {
    expect(joined((await read('Shopping.txt', 'Milk\nBread\n'))!.pages[0].shapes)).toEqual([
      'Shopping>Milk',
      'Shopping>Bread',
    ])
  })

  it('is still the diagram it holds, and never an outline without the name of one', async () => {
    const flow = 'flowchart LR\n  a --> b\n'
    const drawn = (await read('flow.txt', flow))!.pages[0].shapes
    expect(drawn.filter((shape) => shape.type !== 'arrow')).toHaveLength(2)
    expect(await read('notes.mmd', '- a\n  - b\n')).toBeUndefined()
    expect(await importDiagramPages('- a\n  - b\n', { x: 0, y: 0 }, ids())).toBeUndefined()
  })

  it('reads nothing from a Markdown file without a heading or a list', async () => {
    expect(await read('prose.md', 'Just a paragraph.\n\nAnd another.\n')).toBeUndefined()
  })

  it('keeps notes that open with the name of a diagram as the outline they are', async () => {
    const notes = (await read('notes.txt', 'Graph databases\n  Neo4j\n  JanusGraph\n'))!.pages[0]
    expect(joined(notes.shapes)).toEqual(['Graph databases>Neo4j', 'Graph databases>JanusGraph'])
    const ideas = (await read('ideas.md', 'Flowchart of ideas\n\n# Top\n- a\n- b\n'))!.pages[0]
    expect(joined(ideas.shapes)).toEqual(['Top>a', 'Top>b'])
    const keys = (await read('pk.txt', 'PK and FK constraints\n  primary\n  foreign\n'))!.pages[0]
    expect(joined(keys.shapes)).toEqual([
      'PK and FK constraints>primary',
      'PK and FK constraints>foreign',
    ])
  })

  it('reads rules, fences and front matter as Markdown does', async () => {
    const lines = async (md: string) => joined((await read('a.md', md))!.pages[0].shapes)
    // a rule is no topic, and one that opens the file with no other to close it no front matter
    expect(await lines('# T\n- a\n- - -\n* * *\n---\n- b\n')).toEqual(['T>a', 'T>b'])
    expect(await lines('---\n# T\n- a\n')).toEqual(['T>a'])
    expect(await lines('---\ntitle: x\n# no topic\n---\n# T\n- a\n')).toEqual(['T>a'])
    expect(await lines('---\ntitle: never closed\n# T\n- a\n')).toEqual(['T>a'])
    expect(await lines('\n---\n# T\n- a\n---\n- b\n')).toEqual(['T>a', 'T>b'])
    // a block of code ends with the fence it began with
    expect(await lines('# T\n~~~\n```\n- inside\n~~~\n- after\n')).toEqual(['T>after'])
  })

  it('reads the words of links and pictures, and brackets that are neither', async () => {
    const md =
      '# T\n- ![logo](l.png) [Docs](<https://example.com/a> "title") [x] and [y](z\n- a [b [c](https://example.com/c)\n'
    const [page] = (await read('a.md', md))!.pages
    expect(joined(page.shapes)).toEqual(['T>logo Docs [x] and [y](z', 'T>a [b c'])
    expect(topic(page.shapes, 'logo Docs [x] and [y](z').link).toBe('https://example.com/a')
    expect(topic(page.shapes, 'a [b c').link).toBe('https://example.com/c')
    const wiki = '# T\n- [Set (maths)](https://example.com/Set_(maths)) and (more)\n'
    const [bracketed] = (await read('b.md', wiki))!.pages
    expect(topic(bracketed.shapes, 'Set (maths) and (more)').link).toBe(
      'https://example.com/Set_(maths)',
    )
  })

  it('reads a line of marks without end in no time', async () => {
    const lines = [
      '# ' + '#'.repeat(200_000) + 'x',
      '- ' + '['.repeat(200_000),
      '- ' + '[a]('.repeat(60_000),
      '- [](' + 'a'.repeat(400_000),
      '- [](' + ' '.repeat(400_000),
      '- ' + '[a]'.repeat(100_000) + '(',
      '- ' + '[a](('.repeat(80_000),
    ]
    const started = Date.now()
    expect(await read('odd.md', lines.join('\n'))).toBeDefined()
    const html = `<map><node TEXT="&lt;html&gt;${'&lt;head '.repeat(100_000)}"/></map>`
    expect(await read('odd.mm', html)).toBeDefined()
    expect(Date.now() - started).toBeLessThan(3000)
  })
})

describe('mind map limits', () => {
  it('reads nothing from a map with more topics than a page holds', async () => {
    const many = `Root\n${Array.from({ length: 2600 }, (_, i) => `\tt${i}`).join('\n')}`
    expect(await read('many.txt', many)).toBeUndefined()
    const some = `Root\n${Array.from({ length: 2000 }, (_, i) => `\tt${i}`).join('\n')}`
    valid((await read('some.txt', some))!.pages[0])
  })

  it('reads nothing from a map deeper than the layout goes', async () => {
    const deep = (levels: number) =>
      Array.from({ length: levels }, (_, i) => `${' '.repeat(i)}t${i}`).join('\n')
    expect(await read('deep.txt', deep(400))).toBeUndefined()
    expect(await read('deep.txt', deep(150))).toBeDefined()
    const nested = (levels: number) =>
      `<map>${'<node TEXT="t">'.repeat(levels)}${'</node>'.repeat(levels)}</map>`
    expect(await read('deep.mm', nested(400))).toBeUndefined()
    let topicJson: unknown = { title: 'leaf' }
    for (let i = 0; i < 400; i++) topicJson = { title: 't', children: { attached: [topicJson] } }
    const sheet = JSON.stringify([{ title: 's', rootTopic: topicJson }])
    expect(
      await read('deep.xmind', zip([{ name: 'content.json', data: bytesOf(sheet) }])),
    ).toBeUndefined()
  })

  it('stops reading a map past what a page holds', async () => {
    const started = Date.now()
    expect(await read('lines.txt', 'a\n'.repeat(4_000_000))).toBeUndefined()
    const flat = `[{"rootTopic":{"title":"r","children":{"attached":[${'{},'.repeat(2_000_000)}{}]}}},{"title":"Small","rootTopic":{"title":"kept"}}]`
    const kept = (await read('big.xmind', zip([{ name: 'content.json', data: bytesOf(flat) }])))!
    expect(kept.pages.map((page) => page.name)).toEqual(['Small'])
    expect(Date.now() - started).toBeLessThan(5000)
  })

  it('reads a file as UTF-8 whatever two-byte encoding its declaration names', async () => {
    const drawio =
      '<?xml version="1.0" encoding="UTF-16"?><mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/><mxCell id="2" value="Box" vertex="1" parent="1"><mxGeometry width="120" height="60" as="geometry"/></mxCell></root></mxGraphModel>'
    expect((await read('a.drawio', drawio))!.pages[0].shapes).toHaveLength(1)
    const opml =
      '<?xml version="1.0" encoding="utf-16"?><opml><body><outline text="A"><outline text="B"/></outline></body></opml>'
    expect(joined((await read('a.opml', opml))!.pages[0].shapes)).toEqual(['A>B'])
  })

  it('takes the files of a mind map where a diagram is picked', () => {
    for (const name of ['a.xmind', 'a.mm', 'a.OPML', 'a.md', 'a.markdown', 'a.txt'])
      expect(DIAGRAM_FILE_RE.test(name)).toBe(true)
    expect(DIAGRAM_FILE_RE.test('a.png')).toBe(false)
  })
})

describe('a mind map opened on its own', () => {
  it('is the pages of a board, for the files the import reads by what they hold', async () => {
    const sheets = [
      { title: 'One', rootTopic: { title: 'A', children: { attached: [{ title: 'B' }] } } },
      { title: 'Two', rootTopic: { title: 'C' } },
    ]
    const xmind = zip([{ name: 'content.json', data: bytesOf(JSON.stringify(sheets)) }])
    const { pages } = (await mindMapFilePages(xmind, 'plan.xmind', ids()))!
    expect(pages.map((page) => page.name)).toEqual(['One', 'Two'])
    expect(joined(pages[0].shapes)).toEqual(['A>B'])
    const opml = bytesOf('<opml><body><outline text="A"/><outline text="B"/></body></opml>')
    expect(joined((await mindMapFilePages(opml, 'Feeds.opml', ids()))!.pages[0].shapes)).toEqual([
      'Feeds>A',
      'Feeds>B',
    ])
    const map = bytesOf('<map><node TEXT="R"><node TEXT="K"/></node></map>')
    expect(joined((await mindMapFilePages(map, 'r.mm', ids()))!.pages[0].shapes)).toEqual(['R>K'])
  })

  it('is nothing for a file that holds no mind map', async () => {
    expect(await mindMapFilePages(bytesOf('flowchart LR\n a --> b'), 'a.mm', ids())).toBeUndefined()
    expect(await mindMapFilePages(bytesOf('- a\n  - b'), 'a.opml', ids())).toBeUndefined()
    expect(await mindMapFilePages(new Uint8Array(0), 'a.xmind', ids())).toBeUndefined()
  })

  it('tells the files that open as an import from a board', () => {
    expect(['a.xmind', 'a.MM', 'a.opml', 'a.vsdx', 'a.whiteboard', 'a.md'].map(importKind)).toEqual(
      ['mindMap', 'mindMap', 'mindMap', 'visio', undefined, undefined],
    )
  })
})

describe('what a mind map carries besides its topics', () => {
  const sheet = {
    title: 'Plan',
    rootTopic: {
      id: 'r',
      title: 'Launch',
      children: {
        attached: [
          {
            id: 'a',
            title: 'Research',
            markers: [{ markerId: 'priority-1' }, { markerId: 'task-done' }, { markerId: 'odd' }],
            labels: ['urgent, soon', 'q3'],
            notes: { plain: { content: 'Ask five customers' } },
            children: { attached: [{ id: 'a1', title: 'Interviews' }] },
          },
          { id: 'b', title: 'Site', image: { src: 'xap:resources/a.png' } },
          { id: 'c', title: 'Pricing' },
          { id: 'd', title: 'Support', labels: ['tier one'] },
        ],
        summary: [{ id: 's', title: 'Before launch' }],
      },
      boundaries: [{ id: 'x', range: '(2,3)', title: 'Later' }],
      summaries: [{ id: 'y', range: '(0,1)', topicId: 's' }],
    },
    relationships: [{ id: 'z', end1Id: 'a1', end2Id: 'c', title: 'feeds' }],
  }
  const file = zip([{ name: 'content.json', data: bytesOf(JSON.stringify([sheet])) }])
  const page = async () => (await read('plan.xmind', file))!
  const wholly = (frame: Shape, shape: Shape) =>
    shape.x >= frame.x &&
    shape.y >= frame.y &&
    shape.x + shape.width <= frame.x + frame.width &&
    shape.y + shape.height <= frame.y + frame.height
  const frame = (shapes: Shape[], text: string) =>
    shapes.find((shape) => shape.type === 'frame' && shape.text === text)!
  const touches = (a: { x: number; y: number; width: number; height: number }, b: Shape) =>
    a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + b.height && b.y < a.y + a.height
  const starting = (shapes: Shape[], text: string) =>
    shapes.find(
      (shape) => 'text' in shape && shape.type !== 'comment' && shape.text.includes(text),
    )!

  it('keeps the markers and the labels of a topic on it and counts what has no place', async () => {
    const { pages, left } = await page()
    const [{ shapes }] = pages
    valid(pages[0])
    const research = starting(shapes, 'Research')
    expect(research).toMatchObject({
      text: 'Research \u{1F4DD}',
      marks: ['priority-1', 'task-done', 'odd'],
      labels: ['urgent, soon', 'q3'],
    })
    // as much wider as its markers are, and nothing stands on the labels under it
    const plain = starting(shapes, 'Site')
    expect(research.width - plain.width).toBe(marksWidth(3))
    const under = { ...research, y: research.y + research.height, height: labelRoom(research) }
    expect(
      shapes.filter(
        (shape) => shape.type === 'rectangle' && shape !== research && touches(under, shape),
      ),
    ).toEqual([])
    // the picture
    expect(left).toBe(1)
  })

  it('keeps a note on a card of its own under the map', async () => {
    const [{ shapes }] = (await page()).pages
    const card = shapes.find((shape) => shape.type === 'comment')!
    expect('text' in card && card.text).toBe('\u{1F4DD} Research\nAsk five customers')
    const topics = shapes.filter((shape) => shape.type !== 'comment' && shape.type !== 'arrow')
    expect(card.y).toBeGreaterThan(Math.max(...topics.map((shape) => shape.y + shape.height)))
  })

  it('puts the notes under the labels of the lowest topic, however many rows they take', async () => {
    const labels = Array.from({ length: 12 }, (_, index) => `a label of some length ${index}`)
    const one = {
      title: 'Plan',
      rootTopic: { id: 'r', title: 'Launch', labels, notes: { plain: { content: 'Ask' } } },
    }
    const [{ shapes }] = (await read(
      'one.xmind',
      zip([{ name: 'content.json', data: bytesOf(JSON.stringify([one])) }]),
    ))!.pages
    const launch = starting(shapes, 'Launch')
    const card = shapes.find((shape) => shape.type === 'comment')!
    expect(labelRoom(launch)).toBeGreaterThan(100)
    expect(card.y).toBeGreaterThan(launch.y + launch.height + labelRoom(launch))
  })

  it('puts the notes under the brace and the name of a summary that is under its topics', async () => {
    const org = {
      title: 'Team',
      rootTopic: {
        id: 'r',
        title: 'Lead',
        structureClass: 'org.xmind.ui.org-chart.down',
        notes: { plain: { content: 'Ask' } },
        children: {
          attached: [
            { id: 'a', title: 'Design' },
            { id: 'b', title: 'Build' },
          ],
          summary: [{ id: 's', title: 'Makers' }],
        },
        summaries: [{ id: 'y', range: '(0,1)', topicId: 's' }],
      },
    }
    const [{ shapes }] = (await read(
      'org.xmind',
      zip([{ name: 'content.json', data: bytesOf(JSON.stringify([org])) }]),
    ))!.pages
    const makers = frame(shapes, 'Makers')
    expect(makers).toMatchObject({ summary: 'down' })
    const [out] = overhang(makers)
    const card = shapes.find((shape) => shape.type === 'comment')!
    expect(card.y).toBe(out.y + out.height + 80)
  })

  it('draws a boundary as a named frame around its topics and a summary as a brace beside them', async () => {
    const [{ shapes }] = (await page()).pages
    const later = frame(shapes, 'Later')
    const before = frame(shapes, 'Before launch')
    expect(later).not.toHaveProperty('summary')
    // on the outer side of its topics: they are to the right of the central topic
    expect(before).toMatchObject({ summary: 'right' })
    expect(before.x).toBeGreaterThan(starting(shapes, 'Launch').x)
    const inside = (around: Shape) =>
      shapes
        .filter((shape) => shape.type === 'rectangle' && wholly(around, shape))
        .map((shape) => ('text' in shape ? shape.text.split(' ').slice(-1)[0].split('\n')[0] : ''))
        .sort()
    expect(inside(later)).toEqual(['Pricing', 'Support'])
    const support = starting(shapes, 'Support')
    expect(later.y + later.height).toBe(support.y + support.height + labelRoom(support) + 8)
    expect(starting(shapes, 'Interviews') && wholly(before, starting(shapes, 'Interviews'))).toBe(
      true,
    )
    expect(wholly(before, starting(shapes, 'Site'))).toBe(true)
    expect(wholly(before, starting(shapes, 'Pricing'))).toBe(false)
  })

  it('draws a relationship as a dashed arrow that leaves the map a mind map', async () => {
    const [{ shapes }] = (await page()).pages
    const tie = shapes.find((shape) => shape.type === 'arrow' && shape.ends !== 'none')!
    expect(tie).toMatchObject({
      from: starting(shapes, 'Interviews').id,
      to: starting(shapes, 'Pricing').id,
      label: 'feeds',
      dash: 'dash',
    })
    const map = mindMapOf(shapes, starting(shapes, 'Pricing').id)!
    expect(map.root).toBe(starting(shapes, 'Launch').id)
    expect(map.lines).toHaveLength(5)
    expect(map.pinned).toBe(false)
  })

  it('keeps the frames around their topics when a topic is added', async () => {
    const [{ shapes }] = (await page()).pages
    let next = 0
    const made = withTopic(shapes, starting(shapes, 'Support').id, false, () => `t${++next}`)!
    const later = frame(made.shapes, 'Later')
    const added = made.shapes.find((shape) => shape.id === made.topic)!
    expect(wholly(later, added)).toBe(true)
    expect(wholly(later, starting(made.shapes, 'Pricing'))).toBe(true)
    expect(wholly(later, starting(made.shapes, 'Support'))).toBe(true)
    expect(wholly(later, starting(made.shapes, 'Site'))).toBe(false)
    // the relationship still ends at its topics
    const tie = made.shapes.find((shape) => shape.type === 'arrow' && shape.ends !== 'none')!
    expect(tie).toMatchObject({ from: starting(shapes, 'Interviews').id })
    expect(mindMapOf(made.shapes, made.topic)).toBeDefined()
  })

  it('puts a frame away with the topics a collapsed topic keeps', async () => {
    const sheets = [
      {
        rootTopic: {
          title: 'R',
          children: {
            attached: [
              {
                title: 'A',
                boundaries: [{ range: '(0,1)', title: 'Both' }],
                children: { attached: [{ title: 'A1' }, { title: 'A2' }] },
              },
              { title: 'B' },
            ],
          },
        },
      },
    ]
    const bytes = zip([{ name: 'content.json', data: bytesOf(JSON.stringify(sheets)) }])
    const [{ shapes }] = (await read('a.xmind', bytes))!.pages
    const shut = withFold(shapes, topic(shapes, 'A').id, true)!
    expect(shut.some((shape) => shape.type === 'frame')).toBe(false)
    const open = withFold(shut, topic(shut, 'A').id, false)!
    const both = frame(open, 'Both')
    expect(wholly(both, topic(open, 'A1')) && wholly(both, topic(open, 'A2'))).toBe(true)
    expect(wholly(both, topic(open, 'A'))).toBe(false)
  })

  it('reads the same of the older XML', async () => {
    const xml =
      '<xmap-content><sheet><topic id="r"><title>Launch</title>' +
      '<children><topics type="attached">' +
      '<topic id="a"><title>Research</title><marker-refs><marker-ref marker-id="star-red"/></marker-refs>' +
      '<labels><label>urgent</label></labels><notes><plain>Ask</plain></notes></topic>' +
      '<topic id="b"><title>Site</title></topic></topics>' +
      '<topics type="summary"><topic id="s"><title>Both</title></topic></topics></children>' +
      '<boundaries><boundary range="(1,1)"><title>Web</title></boundary></boundaries>' +
      '<summaries><summary range="(0,1)" topic-id="s"/></summaries></topic>' +
      '<relationships><relationship end1="a" end2="b"><title>then</title></relationship></relationships>' +
      '</sheet></xmap-content>'
    const [{ shapes }] = (await read(
      'old.xmind',
      zip([{ name: 'content.xml', data: bytesOf(xml) }]),
    ))!.pages
    expect(starting(shapes, 'Research')).toMatchObject({
      text: 'Research \u{1F4DD}',
      marks: ['star-red'],
      labels: ['urgent'],
    })
    expect(
      shapes
        .filter((shape) => shape.type === 'frame')
        .map((shape) => 'text' in shape && shape.text)
        .sort(),
    ).toEqual(['Both', 'Web'])
    expect(shapes.find((shape) => shape.type === 'arrow' && shape.ends !== 'none')).toMatchObject({
      label: 'then',
    })
    expect(shapes.some((shape) => shape.type === 'comment')).toBe(true)
  })

  it('reads the icons, notes, clouds and arrows of a FreeMind map', async () => {
    const map =
      '<map><node ID="r" TEXT="R">' +
      '<node ID="a" TEXT="A"><icon BUILTIN="idea"/><icon BUILTIN="full-2"/><cloud/>' +
      '<richcontent TYPE="NOTE"><html><body><p>Why</p></body></html></richcontent>' +
      '<arrowlink DESTINATION="b"/><node TEXT="A1"/></node>' +
      '<node ID="b" TEXT="B"/></node></map>'
    const [{ shapes }] = (await read('a.mm', map))!.pages
    expect(starting(shapes, 'A \u{1F4DD}')).toMatchObject({
      text: 'A \u{1F4DD}',
      marks: ['idea', 'priority-2'],
    })
    const cloud = shapes.find((shape) => shape.type === 'frame')!
    expect(wholly(cloud, topic(shapes, 'A1')) && !wholly(cloud, topic(shapes, 'B'))).toBe(true)
    expect(shapes.find((shape) => shape.type === 'arrow' && shape.ends !== 'none')).toMatchObject({
      to: topic(shapes, 'B').id,
    })
    expect(shapes.find((shape) => shape.type === 'comment')).toMatchObject({
      text: '\u{1F4DD} A\nWhy',
    })
  })

  const drawn = async (sheets: unknown[]) =>
    (await read('a.xmind', zip([{ name: 'content.json', data: bytesOf(JSON.stringify(sheets)) }])))!
  const pair = (title: string, extra: object = {}) => ({
    title,
    children: { attached: [{ title: `${title}1` }, { title: `${title}2` }] },
    ...extra,
  })

  it('stays a mind map with a relationship to a floating topic', async () => {
    const root = {
      id: 'r',
      title: 'R',
      children: {
        attached: [{ id: 'a', title: 'A' }, { title: 'B' }],
        detached: [{ id: 'f', title: 'F', children: { attached: [{ title: 'F1' }] } }],
      },
    }
    const sheets = [{ rootTopic: root, relationships: [{ end1Id: 'a', end2Id: 'f' }] }]
    const [{ shapes }] = (await drawn(sheets)).pages
    expect(mindMapOf(shapes, topic(shapes, 'A').id)?.root).toBe(topic(shapes, 'R').id)
    let next = 0
    const made = withTopic(shapes, topic(shapes, 'A').id, false, () => `t${++next}`)!
    expect(mindMapOf(made.shapes, made.topic)?.root).toBe(topic(shapes, 'R').id)
    // the floating map is left where it stood
    expect(topic(made.shapes, 'F1')).toMatchObject({ x: topic(shapes, 'F1').x })
  })

  it('keeps a topic in its frame when it collapses, and counts no frame as a subtopic', async () => {
    const a = pair('A', { boundaries: [{ range: '(0,1)', title: 'In' }] })
    const root = {
      title: 'R',
      children: { attached: [a, pair('B'), { title: 'C' }] },
      boundaries: [{ range: '(0,1)', title: 'Out' }],
    }
    const [{ shapes }] = (await drawn([{ rootTopic: root }])).pages
    const shut = withFold(shapes, topic(shapes, 'A').id, true)!
    const out = frame(shut, 'Out')
    expect(wholly(out, topic(shut, 'A')) && wholly(out, topic(shut, 'B'))).toBe(true)
    expect(subtopics(shut, topic(shut, 'A').id)?.count).toBe(2)
  })

  it('draws a summary with no words, and counts a lost sheet and an attachment', async () => {
    const root = {
      title: 'R',
      children: {
        attached: [{ title: 'A', href: 'xap:attachments/a.pdf' }, { title: 'B' }],
        summary: [{ id: 's', title: '' }],
      },
      summaries: [{ range: '(0,0)', topicId: 's' }],
    }
    const deep = (levels: number): object =>
      levels ? { title: 't', children: { attached: [deep(levels - 1)] } } : { title: 't' }
    const read = await drawn([{ rootTopic: root }, { rootTopic: deep(300) }])
    expect(read.pages).toHaveLength(1)
    expect(read.pages[0].shapes.filter((shape) => shape.type === 'frame')).toHaveLength(1)
    expect(read.left).toBe(2)
  })

  it('gives a page to the sheet after one that cannot be drawn', async () => {
    const deep = (levels: number): object =>
      levels ? { title: 't', children: { attached: [deep(levels - 1)] } } : { title: 't' }
    const sheets = [{ rootTopic: deep(300) }, { title: 'Kept', rootTopic: { title: 'R' } }]
    const file = zip([{ name: 'content.json', data: bytesOf(JSON.stringify(sheets)) }])
    const one = (await read('plan.xmind', file, 1))!
    expect(one.pages.map((page) => page.name)).toEqual(['Kept'])
    expect(one.more).toBe(false)
    expect(one.left).toBe(1)
  })
})
