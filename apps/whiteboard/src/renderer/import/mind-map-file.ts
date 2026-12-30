import {
  MAX_PAGES,
  MAX_TOPIC_PICTURE,
  linkFrom,
  topicPictureSize,
  type MindStructure,
  type Shape,
  type TopicPicture,
} from '../../shared/board'
import { pictureSize } from '../../shared/picture-size'
import {
  MARKER_NAME,
  MAX_LABEL,
  MAX_LABELS,
  MAX_MARKS,
  markerName,
  marksWidth,
} from '../../shared/mind-markers'
import { diagramShapes, summarySide, tidied, type DiagramSpec } from '../ai/diagram-layout'
import { followConnectors } from '../connectors'
import { bounds } from '../geometry'
import { relationship, withStructure } from '../mind-map'
import { labelRoom, overhang, pictureRoom } from '../shape-layout'
import { decoded } from './text'
import { htmlText, parseXml, type XmlNode } from './xml'
import { isZip, zipEntries } from './zip'

/** A mind map kept by another app, or an outline that reads as one. */
export const MIND_MAP_FILE_RE = /\.(?:xmind|mm|opml|md|markdown|txt)$/i
export const OUTLINE_FILE_RE = /\.(?:md|markdown|txt)$/i
const MARKDOWN_FILE_RE = /\.(?:md|markdown)$/i

// an outline around some of a topic's subtopics, from one to another: a boundary or a summary
interface Span {
  from: number
  to: number
  title: string
  // a summary: a brace beside its topics, not an outline around them
  summary?: boolean
}
interface Topic {
  text: string
  link?: string
  topics: Topic[]
  // the name the file knows it by, which a relationship ends at
  id?: string
  marks?: string[]
  labels?: string[]
  note?: string
  spans?: Span[]
  // an outline around the topic and all under it
  cloud?: boolean
  // on a central or floating topic: the structure its map is laid out in
  structure?: MindStructure
  // the picture in it: the part of the file that holds it, then the picture read from there
  image?: { part: string; width?: number; height?: number }
  picture?: TopicPicture
}
interface Tie {
  from: string
  to: string
  label: string
}
// the central topic first, then the topics that float beside the map, each with its own
export interface MindMapSheet {
  name?: string
  roots: Topic[]
  // the relationships drawn between topics, whatever branch they are on
  ties?: Tie[]
  // how many things of the map have no place on a board: pictures, attachments
  left?: number
}

// the structures of an XMind map a board lays out; any other is drawn to both sides
function structured(name = ''): { structure?: MindStructure } {
  const structure = (
    [
      [/\.logic\.right$/, 'right'],
      [/\.logic\.left$/, 'left'],
      [/\.org-chart\./, 'org'],
      [/\.tree\./, 'tree'],
      [/\.timeline\./, 'timeline'],
      [/\.fishbone\./, 'fishbone'],
    ] as const
  ).find(([like]) => like.test(name))?.[1]
  return structure ? { structure } : {}
}

// the tree layout goes one call deeper for every level
const MAX_LEVELS = 200
const MAX_PARTS = 5000
const MAX_UNPACKED = 16 * 1024 * 1024
const MAX_PICTURES = 200
const MAX_SHEETS = 1000
// the longest address a link is looked for in: more than a topic's link may hold
const MAX_ADDRESS = 2400
const APART = 80
const SPAN_PAD = 8
const NOTE = { width: 320, gap: 24, across: 3 }

// a map is read no further than a page could hold: `room` is the topics still allowed
let room = 0
let left = 0
const start = () => {
  room = MAX_PARTS
  left = 0
}
const level = (depth: number) => {
  if (depth > MAX_LEVELS || --room < 0) throw new RangeError('too large a map')
}
// a sheet with more than a page holds is left out, the others still come
const sheetOf = (read: () => MindMapSheet | undefined): MindMapSheet[] => {
  start()
  try {
    const sheet = read()
    return sheet ? [left ? { ...sheet, left } : sheet] : []
  } catch {
    // a sheet that cannot be drawn is one thing the board is said to leave out
    return [{ roots: [], left: 1 }]
  }
}
const record = (value: unknown): Record<string, unknown> | undefined =>
  value && typeof value === 'object' && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : undefined
const string = (value: unknown) => (typeof value === 'string' ? value : '')
const webLink = (href?: string) =>
  href && /^(?:https?:\/\/|mailto:)/i.test(href.trim()) ? linkFrom(href) : undefined
const linked = (text: string, href?: string, topics: Topic[] = []): Topic => {
  const link = webLink(href)
  // a file kept inside the map's own
  if (href?.startsWith('xap:')) left++
  return { text: text.replace(/\r\n?/g, '\n').trim(), ...(link ? { link } : {}), topics }
}

// the markers and labels a topic carries, as a board keeps them
function marked(marks: string[], labels: string[]) {
  const names = [...new Set(marks.map((mark) => markerName(mark.trim())))]
  left += names.filter((name) => name && !MARKER_NAME.test(name)).length
  const kept = names.filter((name) => MARKER_NAME.test(name)).slice(0, MAX_MARKS)
  const tags = [
    ...new Set(labels.map((label) => label.replace(/\s+/g, ' ').trim().slice(0, MAX_LABEL))),
  ]
    .filter(Boolean)
    .slice(0, MAX_LABELS)
  return {
    ...(kept.length ? { marks: kept } : {}),
    ...(tags.length ? { labels: tags } : {}),
  }
}

// the subtopics a boundary or a summary is around: `(first,last)`, or all of them
function spanOf(range: string | undefined, title: string, count: number): Span[] {
  const ends = /^\s*\((\d{1,6})\s*,\s*(\d{1,6})\)\s*$/.exec(range ?? '')
  const from = ends ? Number(ends[1]) : 0
  const to = Math.min(ends ? Number(ends[2]) : count - 1, count - 1)
  return from <= to ? [{ from, to, title: title.replace(/\s+/g, ' ').trim().slice(0, 200) }] : []
}

const asSummary = (span: Span): Span => ({ ...span, summary: true })
// what a topic carries besides its words and subtopics, kept only where there is any
const extras = (id: string | undefined, note: string, spans: Span[]) => ({
  ...(id ? { id } : {}),
  ...(note.trim() ? { note: note.trim().slice(0, 4000) } : {}),
  ...(spans.length ? { spans: spans.slice(0, 50) } : {}),
})
const kids = (node: XmlNode, name: string) => node.children.filter((kid) => kid.name === name)
const named = (name: string | undefined) => {
  const short = name?.trim().slice(0, 100)
  return short ? { name: short } : {}
}

const list = (value: unknown): unknown[] => (Array.isArray(value) ? value : [])

// the picture a topic names, by the part of the file it is kept in
function pictured(src: string, width: unknown, height: unknown): Pick<Topic, 'image'> {
  if (!src) return {}
  const part = /^xap:(.+)$/.exec(src)?.[1]
  if (!part) {
    left++
    return {}
  }
  const side = (value: unknown) => (typeof value === 'number' && value > 0 ? value : undefined)
  return { image: { part, width: side(width), height: side(height) } }
}

const everyTopic = (topics: readonly Topic[]): Topic[] =>
  topics.flatMap((topic) => [topic, ...everyTopic(topic.topics)])

/**
 * The sheets with the pictures of their topics read from the file: one that is no picture a
 * board holds, or is past what a topic takes, is counted as left out.
 */
async function withPictures(sheets: MindMapSheet[], bytes: Uint8Array): Promise<MindMapSheet[]> {
  const topics = sheets.flatMap((sheet) =>
    everyTopic(sheet.roots)
      .filter((topic) => topic.image)
      .map((topic) => ({ topic, sheet })),
  )
  if (!topics.length) return sheets
  const parts = await zipEntries(
    bytes,
    [...new Set(topics.map(({ topic }) => topic.image!.part))].slice(0, MAX_PICTURES),
    { room: MAX_UNPACKED },
  ).catch(() => new Map<string, Uint8Array>())
  for (const { topic, sheet } of topics) {
    const data = parts.get(topic.image!.part)
    const read = data && pictureSize(data)
    const src = read && `data:image/${read.kind};base64,${base64(data)}`
    if (src && src.length <= MAX_TOPIC_PICTURE) {
      const { width, height } = topic.image!
      // the size the map shows it at; a side it does not give follows the picture's own shape
      const across = width ?? (height ? (height * read.width) / read.height : read.width)
      const down = height ?? (across * read.height) / read.width
      topic.picture = { src, ...topicPictureSize(across, down) }
    } else sheet.left = (sheet.left ?? 0) + 1
  }
  return sheets
}

function base64(bytes: Uint8Array): string {
  let text = ''
  for (let at = 0; at < bytes.length; at += 0x8000)
    text += String.fromCharCode(...bytes.subarray(at, at + 0x8000))
  return btoa(text)
}

function xmindJsonTopic(value: unknown, depth: number): Topic | undefined {
  const topic = record(value)
  if (!topic) return
  level(depth)
  const children = record(topic.children)
  // a callout is a topic of its own that speaks for the one it is on
  const topics = [...list(children?.attached), ...list(children?.callout)].flatMap(
    (kid) => xmindJsonTopic(kid, depth + 1) ?? [],
  )
  const count = list(children?.attached).length
  const summed = new Map(
    list(children?.summary).flatMap((kid): [string, string][] => {
      const summary = record(kid)
      if (record(summary?.children)) left++
      return summary ? [[string(summary.id), string(summary.title)]] : []
    }),
  )
  const image = record(topic.image)
  return {
    ...structured(string(topic.structureClass)),
    ...linked(string(topic.title).trim(), string(topic.href), topics),
    ...pictured(string(image?.src), image?.width, image?.height),
    ...marked(
      list(topic.markers).map((marker) => string(record(marker)?.markerId)),
      list(topic.labels).map(string),
    ),
    ...extras(string(topic.id), string(record(record(topic.notes)?.plain)?.content), [
      ...list(topic.boundaries).flatMap((value) => {
        const boundary = record(value)
        return boundary ? spanOf(string(boundary.range), string(boundary.title), count) : []
      }),
      ...list(topic.summaries).flatMap((value) => {
        const summary = record(value)
        const title = summed.get(string(summary?.topicId))
        return summary && title !== undefined
          ? spanOf(string(summary.range), title, count).map(asSummary)
          : []
      }),
    ]),
  }
}

const tied = (from: string, to: string, label: string): Tie[] =>
  from && to && from !== to
    ? [{ from, to, label: label.replace(/\s+/g, ' ').trim().slice(0, 200) }]
    : []

function xmindJsonSheets(source: string): MindMapSheet[] {
  const sheets: unknown = JSON.parse(source)
  return (Array.isArray(sheets) ? sheets.slice(0, MAX_SHEETS) : []).flatMap((value) =>
    sheetOf(() => {
      const sheet = record(value)
      const root = xmindJsonTopic(sheet?.rootTopic, 1)
      if (!sheet || !root) return
      const floating = record(record(sheet.rootTopic)?.children)?.detached
      const beside = Array.isArray(floating)
        ? floating.flatMap((kid) => xmindJsonTopic(kid, 1) ?? [])
        : []
      const ties = list(sheet.relationships)
        .slice(0, MAX_PARTS)
        .flatMap((value) => {
          const tie = record(value)
          return tie ? tied(string(tie.end1Id), string(tie.end2Id), string(tie.title)) : []
        })
      return {
        ...named(string(sheet.title)),
        roots: [root, ...beside],
        ...(ties.length ? { ties } : {}),
      }
    }),
  )
}

const xmindXmlKids = (node: XmlNode, type: string, depth: number): Topic[] =>
  kids(node, 'children')
    .flatMap((group) => kids(group, 'topics'))
    .filter((group) => group.attrs.type === type)
    .flatMap((group) => kids(group, 'topic'))
    .map((kid) => xmindXmlTopic(kid, depth))

const titleOf = (node: XmlNode) => kids(node, 'title')[0]?.text ?? ''
const inside = (node: XmlNode, group: string, name: string) =>
  kids(node, group).flatMap((kid) => kids(kid, name))

function xmindXmlTopic(node: XmlNode, depth: number): Topic {
  level(depth)
  const attached = xmindXmlKids(node, 'attached', depth + 1)
  const summaries = kids(node, 'children')
    .flatMap((group) => kids(group, 'topics'))
    .filter((group) => group.attrs.type === 'summary')
    .flatMap((group) => kids(group, 'topic'))
  left += summaries.filter((summary) => kids(summary, 'children').length).length
  const [img, ...more] = kids(node, 'xhtml:img')
  left += more.length
  const summed = new Map(summaries.map((summary) => [summary.attrs.id, titleOf(summary)]))
  return {
    ...structured(node.attrs['structure-class']),
    ...linked(titleOf(node).trim(), node.attrs['xlink:href'], [
      ...attached,
      ...xmindXmlKids(node, 'callout', depth + 1),
    ]),
    ...pictured(
      img?.attrs['xhtml:src'] ?? '',
      Number(img?.attrs['svg:width']) || undefined,
      Number(img?.attrs['svg:height']) || undefined,
    ),
    ...marked(
      inside(node, 'marker-refs', 'marker-ref').map((marker) => marker.attrs['marker-id'] ?? ''),
      inside(node, 'labels', 'label').map((label) => label.text),
    ),
    ...extras(
      node.attrs.id,
      inside(node, 'notes', 'plain')
        .map((plain) => plain.text)
        .join('\n'),
      [
        ...inside(node, 'boundaries', 'boundary').flatMap((boundary) =>
          spanOf(boundary.attrs.range, titleOf(boundary), attached.length),
        ),
        ...inside(node, 'summaries', 'summary').flatMap((summary) => {
          const title = summed.get(summary.attrs['topic-id'])
          return title === undefined
            ? []
            : spanOf(summary.attrs.range, title, attached.length).map(asSummary)
        }),
      ],
    ),
  }
}

function xmindXmlSheets(source: string): MindMapSheet[] {
  const top = parseXml(source)
  return (top ? kids(top, 'sheet').slice(0, MAX_SHEETS) : []).flatMap((sheet) =>
    sheetOf(() => {
      const [root] = kids(sheet, 'topic')
      const ties = inside(sheet, 'relationships', 'relationship')
        .slice(0, MAX_PARTS)
        .flatMap((tie) => tied(tie.attrs.end1 ?? '', tie.attrs.end2 ?? '', titleOf(tie)))
      return (
        root && {
          ...named(titleOf(sheet)),
          roots: [xmindXmlTopic(root, 1), ...xmindXmlKids(root, 'detached', 1)],
          ...(ties.length ? { ties } : {}),
        }
      )
    }),
  )
}

/** The sheets of an XMind file: what the current app writes, or failing it the older XML. */
export async function xmindSheets(bytes: Uint8Array): Promise<MindMapSheet[] | undefined> {
  const parts = await zipEntries(bytes, ['content.json', 'content.xml'], { room: MAX_UNPACKED })
  const text = (name: string) => {
    const part = parts.get(name)
    return part && new TextDecoder().decode(part)
  }
  for (const [name, read] of [
    ['content.json', xmindJsonSheets],
    ['content.xml', xmindXmlSheets],
  ] as const) {
    const source = text(name)
    try {
      const sheets = source ? read(source) : []
      if (sheets.some((sheet) => sheet.roots.length)) return withPictures(sheets, bytes)
    } catch {
      continue
    }
  }
}

const BLOCK = /^(?:p|div|li|br|h[1-6]|tr)$/i
// the words of a body of HTML, without what its head says of how they look
const UNSEEN = /^(?:head|style|script|title)$/i
const wordsIn = (node: XmlNode): string =>
  node.text +
  node.children
    .map((kid) => (UNSEEN.test(kid.name) ? '' : wordsIn(kid) + (BLOCK.test(kid.name) ? '\n' : '')))
    .join('')
const tidyLines = (text: string) =>
  text
    .split('\n')
    .map((line) => line.replace(/\s+/g, ' ').trim())
    .filter(Boolean)
    .join('\n')

// a page of HTML without its head, whose styles are no words of the topic
function headless(html: string): string {
  const lower = html.toLowerCase()
  const from = lower.indexOf('<head')
  const close = from < 0 ? -1 : lower.indexOf('</head', from)
  const till = close < 0 ? -1 : lower.indexOf('>', close)
  return till < 0 ? html : html.slice(0, from) + html.slice(till + 1)
}

// a FreeMind or Freeplane topic: its words are an attribute, or formatted ones a body of HTML
// that older files keep in the attribute too
function freeMindTopic(node: XmlNode, depth: number, ties: Tie[]): Topic {
  level(depth)
  const body = (type: string) => kids(node, 'richcontent').find((kid) => kid.attrs.TYPE === type)
  const rich = body('NODE')
  const note = body('NOTE')
  const plain = node.attrs.TEXT
  const words =
    plain === undefined
      ? rich
        ? tidyLines(wordsIn(rich))
        : ''
      : /^\s*<html[\s>]/i.test(plain)
        ? tidyLines(htmlText(headless(plain)))
        : plain
  const id = node.attrs.ID
  for (const link of kids(node, 'arrowlink'))
    if (ties.length < MAX_PARTS) ties.push(...tied(id ?? '', link.attrs.DESTINATION ?? '', ''))
  left += kids(node, 'hook').filter((hook) => hook.attrs.NAME === 'ExternalObject').length
  return {
    ...linked(
      words.trim(),
      node.attrs.LINK,
      kids(node, 'node').map((kid) => freeMindTopic(kid, depth + 1, ties)),
    ),
    ...marked(
      kids(node, 'icon').map((icon) => icon.attrs.BUILTIN ?? ''),
      [],
    ),
    ...extras(id, note ? tidyLines(wordsIn(note)) : '', []),
    ...(kids(node, 'cloud').length ? { cloud: true } : {}),
  }
}

function opmlTopic(node: XmlNode, depth: number): Topic {
  level(depth)
  return {
    ...linked(
      node.attrs.text ?? node.attrs.title ?? '',
      node.attrs.url ?? node.attrs.htmlUrl,
      kids(node, 'outline').map((kid) => opmlTopic(kid, depth + 1)),
    ),
    ...extras(undefined, node.attrs._note ?? '', []),
  }
}

// one topic is the central one; several hang under one that carries the name of what they are
const centered = (tops: Topic[], name: string): Topic[] =>
  tops.length === 1 ? tops : tops.length ? [{ text: name, topics: tops }] : []

// the name of the first element of a document, past its declaration, comments and doctype
function firstElement(source: string): string | undefined {
  let at = 0
  for (;;) {
    while (at < source.length && source.charCodeAt(at) <= 32) at++
    const close = source.startsWith('<?', at)
      ? '?>'
      : source.startsWith('<!--', at)
        ? '-->'
        : source.startsWith('<!', at)
          ? '>'
          : undefined
    if (!close) break
    const end = source.indexOf(close, at + 2)
    if (end < 0) return
    at = end + close.length
  }
  return /^<([^\s/>]{1,40})/.exec(source.slice(at, at + 42))?.[1].toLowerCase()
}

function xmlSheets(source: string, name: string): MindMapSheet[] | undefined {
  const kind = firstElement(source)
  const top = kind === 'map' || kind === 'opml' ? parseXml(source) : undefined
  if (!top) return
  if (kind === 'map') {
    const [root] = kids(top, 'node')
    if (!root) return
    const ties: Tie[] = []
    const roots = [freeMindTopic(root, 1, ties)]
    return [{ roots, ...(ties.length ? { ties } : {}), ...(left ? { left } : {}) }]
  }
  const title = kids(top, 'head')
    .flatMap((head) => kids(head, 'title'))[0]
    ?.text.trim()
  const tops = kids(top, 'body')
    .flatMap((body) => kids(body, 'outline'))
    .map((kid) => opmlTopic(kid, 1))
  const roots = centered(tops, title || name)
  return roots.length ? [{ roots }] : undefined
}

// a line without its Markdown links and pictures: `[words](address)` is its words, and the
// first address a link goes to is kept
function unlinked(text: string): { text: string; href?: string } {
  let href: string | undefined
  let out = ''
  let at = 0
  for (;;) {
    const open = text.indexOf('[', at)
    const close = open < 0 ? -1 : text.indexOf(']', open + 1)
    if (close < 0) break
    const inner = text.lastIndexOf('[', close)
    if (inner > open) {
      out += text.slice(at, inner)
      at = inner
      continue
    }
    // an address may hold brackets of its own, as long as they close
    let end = close + 1
    let closed = false
    if (text[end] === '(') {
      const stop = Math.min(text.length, end + MAX_ADDRESS)
      for (let depth = 0; end < stop && !closed; end++) {
        if (text[end] === '(') depth++
        else if (text[end] === ')') closed = --depth === 0
      }
    }
    if (!closed) {
      out += text.slice(at, close + 1)
      at = close + 1
      continue
    }
    end--
    const picture = text[open - 1] === '!' && open > at
    const to = /^\s*<?([^\s>]*)/.exec(text.slice(close + 2, end))![1]
    if (!picture) href ??= to
    out += text.slice(at, picture ? open - 1 : open) + text.slice(open + 1, close)
    at = end + 1
  }
  return { text: out + text.slice(at), href }
}

// the words of a Markdown line without its marks, and the first address it links to
function unmarked(line: string): { text: string; href?: string } {
  const { text, href } = unlinked(line.replace(/^\[[ xX]\]\s+/, ''))
  const plain = text
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/\*\*|__|~~|`/g, '')
    .replace(/(^|[^\p{L}\p{N}*])\*([^\s*][^*]*)\*(?![\p{L}\p{N}*])/gu, '$1$2')
  return { text: plain, href }
}

// a heading without the hashes that may close it
function unclosed(heading: string): string {
  const words = heading.trimEnd()
  let end = words.length
  while (end > 0 && words[end - 1] === '#') end--
  return end < words.length && (end === 0 || /[ \t]/.test(words[end - 1]))
    ? words.slice(0, end)
    : words
}

// front matter opens the file with a rule and goes on with a key; a rule before words is a rule
const MATTER = /^---[ \t]*\r?\n(?:[ \t]*\r?\n)*[A-Za-z_][\w-]*[ \t]*:/
// a rule across the page: three or more of one mark and nothing else
const RULE = /^ {0,3}([-*_])(?:[ \t]*\1){2,}[ \t]*$/

const width = (indent: string) => indent.replace(/\t/g, '    ').length

/**
 * An outline as topics: every heading and list item of a Markdown file, a list under the
 * heading above it; or every line of plain text. A line is under the nearest one above it
 * that is indented less.
 */
function outlineTopics(source: string, markdown: boolean): Topic[] {
  const tops: Topic[] = []
  const open: { rank: number; topic: Topic }[] = []
  // the fence a block of code opened with, and the front matter the file starts with
  let fence: string | undefined
  let matter = false
  let from = 0
  for (let number = 0; from <= source.length; number++) {
    const next = source.indexOf('\n', from)
    const line = source.slice(from, next < 0 ? source.length : next).replace(/\r$/, '')
    from = next < 0 ? source.length + 1 : next + 1
    if (markdown) {
      if (number === 0 ? MATTER.test(source.slice(0, 2000)) : matter) {
        matter = number === 0 || line.trim() !== '---'
        continue
      }
      const mark = /^\s*(```|~~~)/.exec(line)?.[1]
      if (mark && (!fence || fence === mark)) {
        fence = fence ? undefined : mark
        continue
      }
      if (fence || RULE.test(line)) continue
    }
    if (!line.trim()) continue
    const heading = markdown ? /^ {0,3}(#{1,6})[ \t]+(.*)$/.exec(line) : null
    const item = /^([ \t]*)(?:[-*+]|\d{1,9}[.)])[ \t]+(.*)$/.exec(line)
    if (!heading && !item && markdown) continue
    // a heading is above every list item, a deeper heading under a shallower one
    const rank = heading ? heading[1].length - 7 : width(item ? item[1] : /^[ \t]*/.exec(line)![0])
    const { text, href } = markdown
      ? unmarked(heading ? unclosed(heading[2]) : item![2])
      : { text: item ? item[2] : line, href: undefined }
    const topic = linked(text, href)
    if (!topic.text) continue
    while (open.length && open[open.length - 1].rank >= rank) open.pop()
    const under = open[open.length - 1]?.topic.topics ?? tops
    under.push(topic)
    open.push({ rank, topic })
    level(open.length)
  }
  // front matter that never closes was no front matter: the file is read from its start
  return matter ? outlineTopics(`\n${source}`, markdown) : tops
}

const baseName = (file: string) =>
  file
    .replace(/^.*[\\/]/, '')
    .replace(/\.[^.]*$/, '')
    .slice(0, 100)

/** Whether the text is a FreeMind, Freeplane or OPML document, readable or not. */
export function holdsMindMap(source: string): boolean {
  const kind = firstElement(source)
  return kind === 'map' || kind === 'opml'
}

/** The mind map a FreeMind, Freeplane or OPML document holds; nothing for any other text. */
export function mindMapSheets(source: string, file = ''): MindMapSheet[] | undefined {
  start()
  try {
    return xmlSheets(source, baseName(file))
  } catch {
    return undefined
  }
}

/** The outline of a Markdown or text file as a mind map; nothing for a file of another name. */
export function outlineSheets(source: string, file: string): MindMapSheet[] | undefined {
  if (!OUTLINE_FILE_RE.test(file)) return
  start()
  try {
    const roots = centered(outlineTopics(source, MARKDOWN_FILE_RE.test(file)), baseName(file))
    return roots.length ? [{ roots }] : undefined
  } catch {
    return undefined
  }
}

// tall enough for the words at the board's own size, a wide character counting for two
function tall(text: string, width: number): number {
  const perLine = Math.max(4, Math.floor((width - 28) / 9.5))
  const lines = text.split('\n').reduce((sum, line) => {
    const units = Array.from(line).reduce((n, char) => n + (char.codePointAt(0)! > 255 ? 2 : 1), 0)
    return sum + Math.max(1, Math.ceil(units / perLine))
  }, 0)
  return lines * 22 + 26
}

function sheetShapes(sheet: MindMapSheet, id: () => string): Shape[] | undefined {
  const room = { parts: MAX_PARTS }
  const frames: Shape[] = []
  const drawn: Shape[] = []
  const notes: string[] = []
  const shapeOf = new Map<string, string>()
  let top = 0
  for (const root of sheet.roots) {
    const nodes: DiagramSpec['nodes'] = []
    const edges: DiagramSpec['edges'] = []
    const topics: Topic[] = []
    // a topic and all under it stand one after another, up to where `ends` says
    const ends: number[] = []
    const spans: Span[] = []
    const add = (topic: Topic, under?: string): number => {
      const at = nodes.length
      const node = `m${at}`
      const [first, ...rest] = topic.text.split('\n')
      const words = topic.note ? [`${first} \u{1F4DD}`.trimStart(), ...rest].join('\n') : topic.text
      nodes.push({ id: node, text: words.slice(0, 20000), shape: 'rounded' })
      topics.push(topic)
      if (under) edges.push({ from: under, to: node })
      const starts = topic.topics.map((kid) => add(kid, node))
      ends[at] = nodes.length
      for (const span of topic.spans ?? [])
        if (span.to < starts.length)
          spans.push({ ...span, from: starts[span.from], to: ends[starts[span.to]] })
      if (topic.cloud) spans.push({ from: at, to: ends[at], title: '' })
      if (topic.note) notes.push(`\u{1F4DD} ${first}\n${topic.note}`.trim())
      return at
    }
    add(root)
    room.parts -= nodes.length + edges.length + spans.length
    if (room.parts < 0) return
    // the layout makes one object per topic before anything else, in the order of the topics
    const made: string[] = []
    const drew = diagramShapes({ layout: 'mindmap', nodes, edges }, { x: 0, y: top }, () => {
      const next = id()
      made.push(next)
      return next
    })
    const at = new Map(made.slice(0, nodes.length).map((shape, index) => [shape, index]))
    // a topic is as much wider as its markers are, and the map makes room for them and for
    // the labels under its topics
    const carried = drew.map((shape): Shape => {
      const topic = topics[at.get(shape.id) ?? -1]
      if (!topic?.marks && !topic?.labels && !topic?.picture) return shape
      const room = pictureRoom(topic.picture)
      return {
        ...shape,
        width: Math.max(shape.width + marksWidth(topic.marks?.length ?? 0), room.width),
        height: shape.height + room.height,
        ...(topic.picture ? { picture: topic.picture } : {}),
        ...(topic.marks ? { marks: topic.marks } : {}),
        ...(topic.labels ? { labels: topic.labels } : {}),
      }
    })
    const roomy = topics.some((topic) => topic.marks || topic.labels || topic.picture)
      ? (tidied(carried, new Set([made[0]])) ?? carried)
      : drew
    // in the structure the file names, from the same corner
    const laid = (root.structure && withStructure(roomy, made[0], root.structure)) || roomy
    const from = bounds(laid)
    const shapes =
      laid === drew
        ? drew
        : laid.map((shape) => ({ ...shape, x: shape.x - from.x, y: shape.y - from.y + top }))
    const placed: Shape[] = []
    for (const shape of shapes) {
      const index = at.get(shape.id)
      const topic = index === undefined ? undefined : topics[index]
      if (index !== undefined) placed[index] = shape
      if (topic?.id) shapeOf.set(topic.id, shape.id)
      drawn.push(topic?.link ? { ...shape, link: topic.link } : shape)
    }
    const framed = frames.length
    for (const span of spans) {
      // an outline around another stands a little further out
      const inner = spans.filter(
        (other) => other !== span && other.from >= span.from && other.to <= span.to,
      ).length
      const pad = SPAN_PAD + Math.min(inner, 2) * 4
      const box = bounds(
        placed
          .slice(span.from, span.to)
          .map((shape) => ({ ...shape, height: shape.height + labelRoom(shape) })),
      )
      frames.push({
        id: id(),
        type: 'frame',
        x: box.x - pad,
        y: box.y - pad,
        width: box.width + pad * 2,
        height: box.height + pad * 2,
        color: '#ffffff',
        text: span.title,
        ...(span.summary
          ? {
              summary: summarySide(root.structure ?? 'map', box, placed[0]),
            }
          : {}),
      })
    }
    const all = [...shapes, ...frames.slice(framed)]
    const box = bounds([...all, ...all.flatMap(overhang)])
    top = box.y + box.height + APART
  }
  const ties = (sheet.ties ?? []).flatMap((tie): Shape[] => {
    const from = shapeOf.get(tie.from)
    const to = shapeOf.get(tie.to)
    if (!from || !to) return []
    return [relationship(id(), from, to, tie.label)]
  })
  // what the topics are noted with, each on a card of its own under the map
  const cards = notes.map((text, index): Shape => {
    const column = index % NOTE.across
    return {
      id: id(),
      type: 'comment',
      x: column * (NOTE.width + NOTE.gap),
      y: 0,
      width: NOTE.width,
      height: tall(text, NOTE.width),
      color: '#fef08a',
      text: text.slice(0, 20000),
    }
  })
  for (let from = 0; from < cards.length; from += NOTE.across) {
    const row = cards.slice(from, from + NOTE.across)
    for (const card of row) card.y = top
    top += Math.max(...row.map((card) => card.height)) + NOTE.gap
  }
  room.parts -= ties.length + cards.length
  if (room.parts < 0) return
  return followConnectors([...frames, ...drawn, ...ties, ...cards])
}

/**
 * The sheets as pages of board objects, each a mind map with the sheet's floating topics
 * under it: up to `most` pages, and `more` when another could be drawn. A sheet with more topics
 * than a page holds is left out; nothing when none could be drawn. `left` counts what the
 * drawn sheets hold that a board has no place for.
 */
export function mindMapPages(
  sheets: MindMapSheet[],
  id: () => string,
  most = MAX_PAGES,
): { pages: { name?: string; shapes: Shape[] }[]; more: boolean; left: number } | undefined {
  let left = 0
  let more = false
  const pages: { name?: string; shapes: Shape[] }[] = []
  // a sheet that cannot be drawn takes no page from one that can
  for (const sheet of sheets) {
    const shapes = sheetShapes(sheet, id)
    if (pages.length === most) {
      more = !!shapes?.length
      if (more) break
      continue
    }
    left += shapes ? (sheet.left ?? 0) : 1
    if (shapes?.length) pages.push({ ...(sheet.name ? { name: sheet.name } : {}), shapes })
  }
  return pages.length ? { pages, more, left } : undefined
}

/**
 * The mind map an XMind, FreeMind, Freeplane or OPML file holds as pages of board objects:
 * what a file opened on its own becomes. Nothing for a file that holds none.
 */
export async function mindMapFilePages(
  bytes: Uint8Array,
  file: string,
  id: () => string,
): Promise<{ pages: { name?: string; shapes: Shape[] }[]; left: number } | undefined> {
  const sheets = isZip(bytes)
    ? await xmindSheets(bytes)
    : mindMapSheets(
        decoded(bytes)
          .replace(/^\uFEFF/, '')
          .trimStart(),
        file,
      )
  return sheets && mindMapPages(sheets, id)
}
