import { describe, expect, it } from 'vitest'
import type { Shape } from '../src/shared/board'
import { xmindFile } from '../src/renderer/export/xmind'
import { mindMapFilePages } from '../src/renderer/import/mind-map-file'
import { zipEntries, zipped } from '../src/renderer/import/zip'
import { withFold } from '../src/renderer/mind-map'

const ids = (prefix = 'n') => {
  let next = 0
  return () => `${prefix}${++next}`
}
const bytesOf = (text: string) => new TextEncoder().encode(text)

interface Topic {
  id: string
  title: string
  href?: string
  branch?: string
  notes?: { plain: { content: string } }
  position?: { x: number; y: number }
  children?: { attached?: Topic[]; detached?: Topic[]; summary?: Topic[] }
  boundaries?: { range: string }[]
  summaries?: { range: string; topicId: string }[]
  extensions?: unknown
}
interface Sheet {
  title: string
  rootTopic: Topic
  relationships?: { end1Id: string; end2Id: string; title?: string }[]
}

const source = {
  title: 'Plan',
  rootTopic: {
    id: 'r',
    title: 'Launch',
    children: {
      attached: [
        {
          id: 'a',
          title: 'Research',
          href: 'https://example.com/research',
          notes: { plain: { content: 'Ask five customers\nthen five more' } },
          children: { attached: [{ id: 'a1', title: 'Interviews' }] },
        },
        { id: 'b', title: 'Site' },
        { id: 'c', title: 'Pricing' },
        { id: 'd', title: 'Support' },
      ],
      detached: [
        { id: 'f', title: 'Ideas', children: { attached: [{ id: 'f1', title: 'Later' }] } },
      ],
      summary: [{ id: 's', title: 'Before launch' }],
    },
    boundaries: [{ id: 'x', range: '(2,3)' }],
    summaries: [{ id: 'y', range: '(0,1)', topicId: 's' }],
  },
  relationships: [{ id: 'z', end1Id: 'a1', end2Id: 'c', title: 'feeds' }],
}
const board = async (sheets: unknown[] = [source]) =>
  (await mindMapFilePages(
    zipped([['content.json', bytesOf(JSON.stringify(sheets))]]),
    'plan.xmind',
    ids(),
  ))!
async function sheetsOf(file: Uint8Array): Promise<Sheet[]> {
  const entries = await zipEntries(file, ['content.json', 'manifest.json'], { room: 1 << 20 })
  expect(JSON.parse(new TextDecoder().decode(entries.get('manifest.json')))).toEqual({
    'file-entries': { 'content.json': {}, 'metadata.json': {} },
  })
  return JSON.parse(new TextDecoder().decode(entries.get('content.json'))) as Sheet[]
}
const titles = (topic: Topic): unknown[] => [
  topic.title,
  ...(topic.children?.attached?.length ? [topic.children.attached.map(titles)] : []),
]
const named = (topic: Topic, title: string): Topic | undefined =>
  topic.title === title
    ? topic
    : [...(topic.children?.attached ?? []), ...(topic.children?.detached ?? [])]
        .map((kid) => named(kid, title))
        .find(Boolean)

describe('a board exported as an XMind file', () => {
  it('keeps the topics of every map in their order, a sheet for a page', async () => {
    const { pages } = await board([source, { title: 'Two', rootTopic: { id: 'q', title: 'Q' } }])
    const out = xmindFile(pages, ids('x'))!
    // a page with a lone topic holds no mind map
    expect(out.left).toBe(1)
    const [sheet, ...more] = await sheetsOf(out.file)
    expect(more).toHaveLength(0)
    expect(sheet.title).toBe('Plan')
    expect(titles(sheet.rootTopic)).toEqual([
      'Launch',
      [['Research', [['Interviews']]], ['Site'], ['Pricing'], ['Support']],
    ])
    expect(sheet.rootTopic.extensions).toEqual([
      {
        provider: 'org.xmind.ui.map.unbalanced',
        content: [{ name: 'right-number', content: '2' }],
      },
    ])
  })

  it('writes a link, a note, a boundary, a summary, a relationship and a floating topic', async () => {
    const { pages } = await board()
    const out = xmindFile(pages, ids('x'))!
    expect(out.left).toBe(0)
    const [{ rootTopic: root, relationships }] = await sheetsOf(out.file)
    const research = named(root, 'Research')!
    expect(research.href).toBe('https://example.com/research')
    expect(research.notes).toEqual({ plain: { content: 'Ask five customers\nthen five more' } })
    expect(root.boundaries?.map((boundary) => boundary.range)).toEqual(['(2,3)'])
    expect(root.summaries?.map((summary) => summary.range)).toEqual(['(0,1)'])
    expect(root.children?.summary).toMatchObject([
      { id: root.summaries![0].topicId, title: 'Before launch' },
    ])
    expect(relationships).toMatchObject([
      { end1Id: named(root, 'Interviews')!.id, end2Id: named(root, 'Pricing')!.id, title: 'feeds' },
    ])
    const [ideas] = root.children!.detached!
    expect(titles(ideas)).toEqual(['Ideas', [['Later']]])
    expect(ideas.position!.y).toBeGreaterThan(0)
  })

  it('comes back as the same board when it is opened again', async () => {
    const { pages } = await board()
    const back = (await mindMapFilePages(xmindFile(pages, ids('x'))!.file, 'out.xmind', ids()))!
    const told = (shapes: Shape[]) =>
      shapes.map((shape) => [
        shape.type,
        'text' in shape ? shape.text : shape.type === 'arrow' ? (shape.label ?? '') : '',
        Math.round(shape.x),
        Math.round(shape.y),
      ])
    expect(told(back.pages[0].shapes)).toEqual(told(pages[0].shapes))
    expect(back.left).toBe(0)
  })

  it('writes a collapsed topic as folded, with what it keeps', async () => {
    const { pages } = await board()
    const research = pages[0].shapes.find(
      (shape) => 'text' in shape && shape.type !== 'comment' && shape.text.startsWith('Research'),
    )!
    const folded = withFold(pages[0].shapes, research.id, true)!
    const [{ rootTopic }] = await sheetsOf(xmindFile([{ shapes: folded }], ids('x'))!.file)
    const topic = named(rootTopic, 'Research')!
    expect(topic.branch).toBe('folded')
    expect(titles(topic)).toEqual(['Research', [['Interviews']]])

    const root = pages[0].shapes.find((shape) => 'text' in shape && shape.text === 'Launch')!
    const all = withFold(pages[0].shapes, root.id, true)!
    const [{ rootTopic: closed }] = await sheetsOf(xmindFile([{ shapes: all }], ids('x'))!.file)
    expect(closed.branch).toBe('folded')
    expect(titles(closed)[1]).toHaveLength(4)
  })

  it('writes the frames and relationships a collapsed topic keeps with its subtopics', async () => {
    const { pages } = await board()
    const root = pages[0].shapes.find((shape) => 'text' in shape && shape.text === 'Launch')!
    const all = withFold(pages[0].shapes, root.id, true)!
    const out = xmindFile([{ shapes: all }], ids('x'))!
    const [{ rootTopic: closed, relationships }] = await sheetsOf(out.file)
    expect(closed.boundaries?.map((boundary) => boundary.range)).toEqual(['(2,3)'])
    expect(closed.summaries?.map((summary) => summary.range)).toEqual(['(0,1)'])
    expect(relationships).toMatchObject([
      { end1Id: named(closed, 'Interviews')!.id, end2Id: named(closed, 'Pricing')!.id },
    ])
  })

  it('gives topics of the same name each its own note', async () => {
    const twin = (id: string, note: string) => ({
      id,
      title: 'Same',
      notes: { plain: { content: note } },
    })
    const { pages } = await board([
      {
        title: 'Twins',
        rootTopic: {
          id: 'r',
          title: 'Root',
          children: {
            attached: [twin('a', 'first'), twin('b', 'second'), twin('c', 'third')],
            detached: [
              {
                id: 'f',
                title: 'Big',
                children: { attached: [1, 2, 3, 4, 5].map((n) => twin(`t${n}`, `far ${n}`)) },
              },
            ],
          },
        },
      },
    ])
    const back = (await mindMapFilePages(xmindFile(pages, ids('x'))!.file, 'out.xmind', ids()))!
    const cards = (shapes: Shape[]) =>
      shapes.flatMap((shape) => (shape.type === 'comment' ? [shape.text] : [])).sort()
    expect(cards(back.pages[0].shapes)).toEqual(cards(pages[0].shapes))
    const [{ rootTopic }] = await sheetsOf(xmindFile(pages, ids('x'))!.file)
    const notes = (topic: Topic) => topic.children!.attached!.map((kid) => kid.notes?.plain.content)
    // the floating map is the larger one, so it is the sheet's own
    expect(notes(rootTopic)).toEqual(['far 1', 'far 2', 'far 3', 'far 4', 'far 5'])
    expect(notes(rootTopic.children!.detached![0])).toEqual(['first', 'second', 'third'])
  })

  it('counts the objects that are part of no mind map, and is nothing without one', async () => {
    const { pages } = await board()
    const note: Shape = {
      id: 'loose',
      type: 'note',
      x: 2000,
      y: 2000,
      width: 120,
      height: 80,
      color: '#fef08a',
      text: 'Not a topic',
    }
    const out = xmindFile([{ shapes: [...pages[0].shapes, note] }, { shapes: [note] }], ids('x'))!
    expect(out.left).toBe(2)
    expect(await sheetsOf(out.file)).toHaveLength(1)
    expect(xmindFile([{ shapes: [note] }], ids('x'))).toBeUndefined()
  })

  it('writes a named boundary as a boundary and only a summary as one', async () => {
    const { pages } = await board()
    const named = pages[0].shapes.map((shape) =>
      shape.type === 'frame' && !shape.summary ? { ...shape, text: 'Later' } : shape,
    )
    expect(named.filter((shape) => shape.type === 'frame' && shape.summary)).toHaveLength(1)
    const [{ rootTopic: root }] = await sheetsOf(
      xmindFile([{ ...pages[0], shapes: named }], ids('x'))!.file,
    )
    expect(root.boundaries).toMatchObject([{ range: '(2,3)', title: 'Later' }])
    expect(root.summaries?.map((summary) => summary.range)).toEqual(['(0,1)'])
    expect(root.children?.summary).toMatchObject([{ title: 'Before launch' }])
  })

  it('carries the markers and the labels of a topic both ways', async () => {
    const kid = source.rootTopic.children.attached[1] as object
    const marked = {
      ...kid,
      markers: [{ markerId: 'priority-2' }, { markerId: 'flag-red' }],
      labels: ['urgent', 'q3'],
    }
    const { pages } = await board([
      {
        ...source,
        rootTopic: {
          ...source.rootTopic,
          children: {
            ...source.rootTopic.children,
            attached: source.rootTopic.children.attached.map((each, at) =>
              at === 1 ? marked : each,
            ),
          },
        },
      },
    ])
    const site = pages[0].shapes.find((shape) => 'text' in shape && shape.text === 'Site')!
    expect(site).toMatchObject({ marks: ['priority-2', 'flag-red'], labels: ['urgent', 'q3'] })
    const [sheet] = await sheetsOf(xmindFile(pages, ids('x'))!.file)
    expect(sheet.rootTopic.children!.attached![1]).toMatchObject({
      title: 'Site',
      markers: [{ markerId: 'priority-2' }, { markerId: 'flag-red' }],
      labels: ['urgent', 'q3'],
    })
  })

  it('carries the structure of a map both ways, the topics in their order', async () => {
    for (const [name, structure] of [
      ['org.xmind.ui.logic.right', 'right'],
      ['org.xmind.ui.logic.left', 'left'],
      ['org.xmind.ui.org-chart.down', 'org'],
      ['org.xmind.ui.tree.right', 'tree'],
      ['org.xmind.ui.timeline.horizontal', 'timeline'],
      ['org.xmind.ui.fishbone.leftHeaded', 'fishbone'],
    ] as const) {
      const { pages } = await board([
        { ...source, rootTopic: { ...source.rootTopic, structureClass: name } },
      ])
      const root = pages[0].shapes.find((shape) => shape.structure)!
      expect(root.structure).toBe(structure)
      expect(Math.min(...pages[0].shapes.map((shape) => shape.y))).toBeGreaterThan(-20)
      const [sheet] = await sheetsOf(xmindFile(pages, ids('x'))!.file)
      expect((sheet.rootTopic as Topic & { structureClass: string }).structureClass).toBe(name)
      expect(sheet.rootTopic.extensions).toBeUndefined()
      expect(titles(sheet.rootTopic)).toEqual([
        'Launch',
        [['Research', [['Interviews']]], ['Site'], ['Pricing'], ['Support']],
      ])
      expect(sheet.rootTopic.boundaries).toEqual([expect.objectContaining({ range: '(2,3)' })])
    }
  })
})
