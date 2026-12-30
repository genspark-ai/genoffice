import { linkedPage, textOf, type MindStructure, type Shape } from '../../shared/board'
import { placeAmong } from '../ai/diagram-layout'
import { connectable } from '../connectors'
import { zipped } from '../import/zip'
import { branchOf, mindMapOf } from '../mind-map'

const SIGN = '\u{1F4DD}'

interface Node {
  shape: Shape
  kids: Node[]
  // some of its subtopics are put away in it
  closed: boolean
  // the objects it stands among: the page's, or what a collapsed topic keeps
  home: readonly Shape[]
  spans: { from: number; to: number; title: string; id: string; summary: boolean }[]
  note?: string
}
interface Topic {
  id: string
  class: 'topic'
  title: string
  [key: string]: unknown
}

const middle = (shape: Shape) => ({
  x: shape.x + shape.width / 2,
  y: shape.y + shape.height / 2,
})
const firstLine = (text: string) => text.split('\n', 1)[0]

// the subtopics a list of objects gives a topic: where its branches in the list end
function branchKids(list: readonly Shape[], id: string): Shape[] {
  const byId = new Map(list.map((shape) => [shape.id, shape]))
  return list.flatMap((line) => {
    const to =
      line.type === 'arrow' && line.branch && line.from === id ? byId.get(line.to!) : undefined
    return to && connectable(to) ? [to] : []
  })
}

const size = (node: Node): number => node.kids.reduce((sum, kid) => sum + size(kid), 1)

const STRUCTURE: Record<MindStructure, string> = {
  map: 'org.xmind.ui.map.unbalanced',
  right: 'org.xmind.ui.logic.right',
  left: 'org.xmind.ui.logic.left',
  org: 'org.xmind.ui.org-chart.down',
  tree: 'org.xmind.ui.tree.right',
  timeline: 'org.xmind.ui.timeline.horizontal',
  fishbone: 'org.xmind.ui.fishbone.leftHeaded',
}

// the part of the file the picture of a topic is kept in: a name of its own for every id
const partOf = (shape: Shape) =>
  `resources/${shape.id.replace(/[^A-Za-z0-9-]/g, (char) => `_${char.codePointAt(0)!.toString(16)}_`)}.${/^data:image\/(\w+)/.exec(shape.picture!.src)![1]}`

function bytesOf(src: string): Uint8Array {
  const text = atob(src.slice(src.indexOf(',') + 1))
  return Uint8Array.from(text, (char) => char.charCodeAt(0))
}

/** The pictures the topics on the pages carry, collapsed ones too, each as a part of the file. */
function pictureParts(shapes: readonly Shape[]): [string, Uint8Array][] {
  return shapes.flatMap((shape): [string, Uint8Array][] => [
    ...(shape.picture ? [[partOf(shape), bytesOf(shape.picture.src)] as [string, Uint8Array]] : []),
    ...pictureParts(branchOf(shape)),
  ])
}

function topicOf(node: Node, id: () => string): Topic {
  const text = textOf(node.shape) ?? ''
  const [first, ...rest] = text.split('\n')
  const title =
    node.note === undefined ? text : [first.slice(0, -SIGN.length).trimEnd(), ...rest].join('\n')
  const link = 'link' in node.shape ? node.shape.link : undefined
  const outlines = node.spans.filter((span) => !span.summary)
  const summaries = node.spans
    .filter((span) => span.summary)
    .map((span) => ({ ...span, topic: id() }))
  return {
    id: node.shape.id,
    class: 'topic',
    title,
    ...(link && !linkedPage(link) ? { href: link } : {}),
    ...(node.shape.marks?.length
      ? { markers: node.shape.marks.map((markerId) => ({ markerId })) }
      : {}),
    ...(node.shape.labels?.length ? { labels: node.shape.labels } : {}),
    ...(node.shape.picture
      ? {
          image: {
            src: `xap:${partOf(node.shape)}`,
            width: Math.round(node.shape.picture.width),
            height: Math.round(node.shape.picture.height),
          },
        }
      : {}),
    ...(node.note === undefined ? {} : { notes: { plain: { content: node.note } } }),
    ...(node.closed ? { branch: 'folded' } : {}),
    ...(node.kids.length
      ? {
          children: {
            attached: node.kids.map((kid) => topicOf(kid, id)),
            ...(summaries.length
              ? {
                  summary: summaries.map((span) => ({
                    id: span.topic,
                    class: 'topic',
                    title: span.title,
                  })),
                }
              : {}),
          },
        }
      : {}),
    ...(outlines.length
      ? {
          boundaries: outlines.map((span) => ({
            id: span.id,
            range: `(${span.from},${span.to})`,
            ...(span.title ? { title: span.title } : {}),
          })),
        }
      : {}),
    ...(summaries.length
      ? {
          summaries: summaries.map((span) => ({
            id: span.id,
            range: `(${span.from},${span.to})`,
            topicId: span.topic,
          })),
        }
      : {}),
  }
}

// one page as a sheet, and how many of its objects the sheet has no place for
function sheetOf(shapes: readonly Shape[], id: () => string) {
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const open = new Map<string, Shape[]>()
  const roots: Shape[] = []
  for (const shape of shapes) {
    if (!connectable(shape) || open.has(shape.id)) continue
    const map = mindMapOf(shapes, shape.id)
    if (!map) {
      // a central topic collapsed is alone on the board, its whole map put away in it
      if (branchKids(branchOf(shape), shape.id).length) roots.push(shape)
      continue
    }
    for (const [topic, kids] of map.children)
      open.set(
        topic,
        kids.flatMap((kid) => byId.get(kid) ?? []),
      )
    roots.push(byId.get(map.root)!)
  }
  if (!roots.length) return

  const used = new Set<string>()
  const place = new Map<string, { parent?: Node; index: number; node: Node }>()
  const homes = new Set<readonly Shape[]>([shapes])
  // the topics are read as the structure of their map has them: across a row or down a column
  let central: Shape | undefined
  const nodeOf = (shape: Shape, home: readonly Shape[], under: ReadonlySet<string>): Node => {
    const kept = branchOf(shape)
    const below = new Set(under).add(shape.id)
    // what a collapsed central topic keeps lies from its corner
    const among = placeAmong(
      central?.structure ?? 'map',
      shape === central,
      shape === central && branchOf(shape).length
        ? { x: shape.width / 2, y: shape.height / 2 }
        : middle(central ?? shape),
    )
    const sorted = (kids: Shape[]) =>
      kids.filter((kid) => !below.has(kid.id)).sort((a, b) => among(middle(a)) - among(middle(b)))
    const put = sorted(branchKids(kept, shape.id))
    if (put.length) homes.add(kept)
    const here = home === shapes ? (open.get(shape.id) ?? []) : branchKids(home, shape.id)
    return {
      shape,
      kids: [
        ...sorted(here).map((kid) => nodeOf(kid, home, below)),
        ...put.map((kid) => nodeOf(kid, kept, below)),
      ],
      closed: put.length > 0,
      home,
      spans: [],
    }
  }
  const maps = roots
    .map((root) => {
      const structure: MindStructure = root.structure ?? 'map'
      central = root
      const node = nodeOf(root, shapes, new Set())
      if (structure !== 'map') return { node, right: node.kids.length, structure }
      // the topics on the right first, as the map is read: the ones put away lie from its corner
      const at = (kid: Node) =>
        middle(kid.shape).x - (kid.home === shapes ? middle(root).x : root.width / 2)
      const right = node.kids.filter((kid) => at(kid) >= 0)
      node.kids = [...right, ...node.kids.filter((kid) => at(kid) < 0)]
      return { node, right: right.length, structure }
    })
    .sort((a, b) => size(b.node) - size(a.node))
  const seat = (node: Node, parent?: Node, index = 0) => {
    place.set(node.shape.id, { parent, index, node })
    node.kids.forEach((kid, at) => seat(kid, node, at))
  }
  for (const map of maps) seat(map.node)
  // a topic and all under it that stand among the same objects
  const together = (node: Node): number =>
    node.kids.reduce((sum, kid) => sum + (kid.home === node.home ? together(kid) : 0), 1)

  let left = 0
  const relationships: { id: string; end1Id: string; end2Id: string; title?: string }[] = []
  for (const home of homes) {
    const seated = [...place.values()].filter(({ node }) => node.home === home)
    for (const shape of seated) if (home === shapes) used.add(shape.node.shape.id)
    // a frame that is around some subtopics of one topic, one after another, with all under them
    for (const frame of home) {
      if (frame.type !== 'frame') continue
      const inside = seated.filter(({ node }) => {
        const { x, y } = middle(node.shape)
        return (
          x >= frame.x && x <= frame.x + frame.width && y >= frame.y && y <= frame.y + frame.height
        )
      })
      const ids = new Set(inside.map(({ node }) => node.shape.id))
      const tops = inside
        .filter(({ parent }) => !parent || !ids.has(parent.shape.id))
        .sort((a, b) => a.index - b.index)
      const parent = tops[0]?.parent
      if (
        !parent ||
        tops.some((top) => top.parent !== parent) ||
        tops[tops.length - 1].index - tops[0].index !== tops.length - 1 ||
        tops.reduce((sum, top) => sum + together(top.node), 0) !== ids.size
      ) {
        if (home !== shapes) left++
        continue
      }
      parent.spans.push({
        from: tops[0].index,
        to: tops[tops.length - 1].index,
        title: (textOf(frame) ?? '').trim(),
        summary: frame.summary !== undefined,
        id: frame.id,
      })
      used.add(frame.id)
    }
    for (const line of home) {
      if (line.type !== 'arrow' || !line.from || !line.to) continue
      if (!place.has(line.from) || !place.has(line.to)) continue
      used.add(line.id)
      if (line.branch) continue
      relationships.push({
        id: line.id,
        end1Id: line.from,
        end2Id: line.to,
        ...(line.label ? { title: line.label } : {}),
      })
    }
  }

  // a note card goes back to the topic that carries its sign and its first line: where
  // several carry the same, in the order the topics and the cards were put on the page
  const order = new Map(shapes.map((shape, index) => [shape.id, index]))
  const cards = shapes.filter(
    (shape) => shape.type === 'comment' && !used.has(shape.id) && shape.text.startsWith(SIGN),
  )
  const noted = [...place.values()]
    .map(({ node }) => node)
    .sort(
      (a, b) => (order.get(a.shape.id) ?? shapes.length) - (order.get(b.shape.id) ?? shapes.length),
    )
  for (const node of noted) {
    const first = firstLine(textOf(node.shape) ?? '')
    if (!first.endsWith(SIGN)) continue
    const name = first.slice(0, -SIGN.length).trim()
    const card = cards.find(
      (shape) =>
        !used.has(shape.id) && firstLine(textOf(shape)!).slice(SIGN.length).trim() === name,
    )
    if (!card) continue
    used.add(card.id)
    node.note = textOf(card)!.split('\n').slice(1).join('\n')
  }

  const [main, ...floating] = maps
  const center = middle(main.node.shape)
  const root = topicOf(main.node, id)
  const detached = floating.map((map) => {
    const at = middle(map.node.shape)
    return {
      ...topicOf(map.node, id),
      ...(map.structure === 'map' ? {} : { structureClass: STRUCTURE[map.structure] }),
      position: { x: Math.round(at.x - center.x), y: Math.round(at.y - center.y) },
    }
  })
  return {
    left: left + shapes.length - shapes.filter((shape) => used.has(shape.id)).length,
    rootTopic: {
      ...root,
      structureClass: STRUCTURE[main.structure],
      ...(main.structure === 'map'
        ? {
            extensions: [
              {
                provider: STRUCTURE.map,
                content: [{ name: 'right-number', content: String(main.right) }],
              },
            ],
          }
        : {}),
      ...(detached.length
        ? { children: { ...(root.children as object | undefined), detached } }
        : {}),
    },
    relationships,
  }
}

/**
 * The mind maps of the board as an XMind file, a sheet for every page that has one: the
 * largest map of a page is the sheet's own, the others float beside it. `left` counts the
 * objects that are part of no mind map and so are not in the file. Nothing when no page has one.
 */
export function xmindFile(
  pages: readonly { name?: string; shapes: readonly Shape[] }[],
  id: () => string,
): { file: Uint8Array; left: number } | undefined {
  let left = 0
  const sheets = pages.flatMap((page, index) => {
    const sheet = sheetOf(page.shapes, id)
    left += sheet ? sheet.left : page.shapes.length
    if (!sheet) return []
    return [
      {
        id: id(),
        class: 'sheet',
        title: page.name || `Sheet ${index + 1}`,
        rootTopic: sheet.rootTopic,
        ...(sheet.relationships.length ? { relationships: sheet.relationships } : {}),
      },
    ]
  })
  if (!sheets.length) return
  // of the topics that are in the file; a part no topic names does no harm
  const pictures = [...new Map(pages.flatMap((page) => pictureParts(page.shapes))).entries()]
  const encoder = new TextEncoder()
  const json = (value: unknown) => encoder.encode(JSON.stringify(value))
  return {
    left,
    file: zipped([
      ['content.json', json(sheets)],
      ['metadata.json', json({ creator: { name: 'GenOffice' } })],
      [
        'manifest.json',
        json({
          'file-entries': Object.fromEntries(
            ['content.json', 'metadata.json', ...pictures.map(([name]) => name)].map((name) => [
              name,
              {},
            ]),
          ),
        }),
      ],
      ...pictures,
    ]),
  }
}
