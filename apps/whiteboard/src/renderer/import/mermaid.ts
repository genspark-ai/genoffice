import type { Shape } from '../../shared/board'
import { diagramShapes, type DiagramSpec } from '../ai/diagram-layout'
import { sequenceShapes, type SequenceSpec } from '../ai/sequence-layout'

interface Link {
  from: string
  to: string
  label?: string
  ends?: 'none' | 'both'
  dash?: boolean
}
type Node = DiagramSpec['nodes'][number]

const ID = /^[\p{L}\p{N}_]+(?:[-.][\p{L}\p{N}_]+)*/u
const HEAD = String.raw`(?:>|[ox](?![\p{L}\p{N}_]))`
// a link without words in it, then one with: `-->`, `---`, `-.->`, `==>`, and `-- words -->`
const PLAIN = new RegExp(
  String.raw`^(<|[ox](?=[-=]))?(-{2,}${HEAD}|-{3,}|={2,}${HEAD}|={3,}|-\.+-${HEAD}?)(?:\s*\|([^|]*)\|)?`,
  'u',
)
const WORDED = new RegExp(
  String.raw`^(<|[ox](?=[-=]))?(--|==|-\.)\s*((?![-=.>|])[^|]*?)\s*(-{2,}|={2,}|\.+-)(${HEAD})?`,
  'u',
)
const BRACKETS: [string, string[], string][] = [
  ['([', ['])'], 'terminator'],
  ['[[', [']]'], 'predefined'],
  ['[(', [')]'], 'database'],
  ['(((', [')))'], 'ellipse'],
  ['((', ['))'], 'ellipse'],
  ['{{', ['}}'], 'preparation'],
  ['[/', ['/]', '\\]'], 'data'],
  ['[\\', ['\\]', '/]'], 'data'],
  ['[', [']'], 'process'],
  ['(', [')'], 'rounded'],
  ['{', ['}'], 'decision'],
  ['>', [']'], 'process'],
]

const words = (text: string) =>
  text
    .trim()
    .replace(/^"([\s\S]*)"$/, '$1')
    .replace(/^`([\s\S]*)`$/, '$1')
    .replace(/<br\s*\/?>/gi, '\n')
    .trim()

/** The lines that say something: no code fence, front matter, comment or directive. */
function statements(source: string): string[] {
  let lines = source.replace(/\r\n?/g, '\n').split('\n')
  lines = lines.filter((line) => !/^\s*```/.test(line))
  const first = lines.findIndex((line) => line.trim())
  if (lines[first]?.trim() === '---') {
    const close = lines.findIndex((line, index) => index > first && line.trim() === '---')
    if (close > 0) lines = lines.slice(close + 1)
  }
  return lines.filter((line) => line.trim() && !/^\s*%%/.test(line))
}

// `a; b` is two statements, but not inside a label
function split(line: string): string[] {
  const parts: string[] = []
  let depth = 0
  let quoted = false
  let from = 0
  for (let at = 0; at < line.length; at++) {
    const char = line[at]
    if (char === '"') quoted = !quoted
    else if (quoted) continue
    else if ('[({'.includes(char)) depth++
    else if ('])}'.includes(char)) depth = Math.max(0, depth - 1)
    else if (char === ';' && !depth) {
      parts.push(line.slice(from, at))
      from = at + 1
    }
  }
  parts.push(line.slice(from))
  return parts.map((part) => part.trim()).filter(Boolean)
}

function flowchart(
  lines: string[],
  direction: string | undefined,
): DiagramSpec & { links: Link[] } {
  const nodes = new Map<string, Node>()
  const links: Link[] = []
  const node = (text: string, at: number) => {
    const id = ID.exec(text.slice(at))?.[0]
    if (!id) return
    let end = at + id.length
    let label: string | undefined
    let shape: string | undefined
    for (const [open, closes, kind] of BRACKETS) {
      if (!text.startsWith(open, end)) continue
      const start = end + open.length
      let stop = -1
      let close = ''
      const quote = /^\s*"/.exec(text.slice(start))
      const after = quote ? text.indexOf('"', start + quote[0].length) : -1
      for (const candidate of closes) {
        const found = text.indexOf(candidate, after < 0 ? start : after + 1)
        if (found >= 0 && (stop < 0 || found < stop)) {
          stop = found
          close = candidate
        }
      }
      if (stop < 0) continue
      label = words(text.slice(start, stop))
      shape = kind
      end = stop + close.length
      break
    }
    end += /^:::[\w-]+/.exec(text.slice(end))?.[0].length ?? 0
    const known = nodes.get(id)
    if (!known) nodes.set(id, { id, text: label ?? id, shape: shape ?? 'process' })
    else if (label !== undefined) nodes.set(id, { id, text: label, shape: shape! })
    return { id, end }
  }
  const skip = (text: string, at: number) => at + /^\s*/.exec(text.slice(at))![0].length
  const group = (text: string, at: number) => {
    const ids: string[] = []
    for (;;) {
      const found = node(text, skip(text, at))
      if (!found) return ids.length ? { ids, end: at } : undefined
      ids.push(found.id)
      at = found.end
      const and = skip(text, at)
      if (text[and] !== '&') return { ids, end: at }
      at = and + 1
    }
  }
  const link = (text: string, at: number) => {
    const rest = text.slice(at)
    const plain = PLAIN.exec(rest)
    const worded = plain ? undefined : WORDED.exec(rest)
    const found = plain ?? worded
    if (!found) return
    const head = plain ? /[>ox]$/.test(plain[2]) : Boolean(worded![5])
    const label = words(plain ? (plain[3] ?? '') : worded![3])
    return {
      end: at + found[0].length,
      look: {
        ...(label ? { label } : {}),
        ...(!head ? { ends: 'none' as const } : found[1] ? { ends: 'both' as const } : {}),
        ...(found[2].startsWith('-.') ? { dash: true } : {}),
      },
    }
  }
  for (const line of lines.flatMap(split)) {
    if (/^(?:classDef|class|style|linkStyle|click|direction|subgraph|end|acc\w+)\b/.test(line))
      continue
    let left = group(line, 0)
    while (left) {
      const joined = link(line, skip(line, left.end))
      const right = joined && group(line, joined.end)
      if (!right) break
      for (const from of left.ids)
        for (const to of right.ids) links.push({ from, to, ...joined.look })
      left = right
    }
  }
  return {
    direction: direction && /^(?:LR|RL)$/i.test(direction) ? 'right' : 'down',
    nodes: [...nodes.values()],
    edges: links.map(({ from, to, label }) => ({ from, to, ...(label ? { label } : {}) })),
    links,
  }
}

const BOXED =
  /^[\w-]*(?:\(\(([\s\S]*)\)\)|\(([\s\S]*)\)|\[([\s\S]*)\]|\{\{([\s\S]*)\}\}|\)\)([\s\S]*)\(\(|\)([\s\S]*)\()$/

// the tree layout goes one call deeper for every level
const MAX_LEVELS = 200

function mindmap(lines: string[]): DiagramSpec | undefined {
  const nodes: Node[] = []
  const edges: DiagramSpec['edges'] = []
  const open: { indent: number; id: string }[] = []
  for (const line of lines) {
    const body = line.trim()
    if (body.startsWith('::')) continue
    const indent = /^\s*/.exec(line)![0].replace(/\t/g, '  ').length
    // a shape follows its id at once and closes as it opened; `Plan (draft)` is plain words
    const boxed = BOXED.exec(body)
      ?.slice(1)
      .find((inner) => inner !== undefined)
    const id = `m${nodes.length}`
    nodes.push({ id, text: words(boxed ?? body).replace(/\*\*/g, ''), shape: 'rounded' })
    while (open.length > 1 && open[open.length - 1].indent >= indent) open.pop()
    if (open.length) edges.push({ from: open[open.length - 1].id, to: id })
    open.push({ indent, id })
    if (open.length > MAX_LEVELS) return
  }
  return { layout: 'mindmap', nodes, edges }
}

const MESSAGE = /^(.+?)\s*(<<--?>>|--?>>|--?\)|--?x|--?>)\s*[+-]?\s*(.+?)\s*(?::\s*(.*))?$/

function sequence(lines: string[]): SequenceSpec {
  const participants = new Map<string, SequenceSpec['participants'][number]>()
  const messages: SequenceSpec['messages'] = []
  let title: string | undefined
  const known = (id: string) => {
    if (!participants.has(id)) participants.set(id, { id, label: id })
    return id
  }
  for (const line of lines.map((text) => text.trim())) {
    const named = /^(?:create\s+)?(participant|actor)\s+(.+?)(?:\s+as\s+(.+))?$/i.exec(line)
    if (named) {
      participants.set(named[2], {
        id: named[2],
        label: words(named[3] ?? named[2]).replace(/\n/g, ' '),
        ...(named[1].toLowerCase() === 'actor' ? { shape: 'user' } : {}),
      })
      continue
    }
    const heading = /^title:?\s+(.+)$/i.exec(line)
    if (heading) {
      title = heading[1]
      continue
    }
    if (
      /^(?:note|loop|alt|else|opt|par|and|end|rect|activate|deactivate|autonumber|critical|option|break|box|destroy|link|links)\b/i.test(
        line,
      )
    )
      continue
    const sent = MESSAGE.exec(line)
    if (!sent) continue
    const [, from, arrow, to, text] = sent
    const kind = arrow.endsWith(')') ? 'async' : arrow.startsWith('--') ? 'reply' : undefined
    messages.push({
      from: known(from),
      to: known(to),
      ...(text ? { text: words(text).replace(/\n/g, ' ') } : {}),
      ...(kind ? { kind } : {}),
    })
  }
  return { ...(title ? { title } : {}), participants: [...participants.values()], messages }
}

const HEADER =
  /^(?:(?:graph|flowchart(?:-elk)?)(?:\s+(?:TB|TD|BT|LR|RL)(?:\s*;.*)?)?|sequenceDiagram|mindmap)\s*;?$/

/**
 * Whether pasted text is a Mermaid diagram the board draws: its first line is nothing but
 * the header, and what follows joins something. Notes that open with `Graph` stay words.
 */
export function pastesAsMermaid(source: string): boolean {
  if (!HEADER.test(statements(source)[0]?.trim() ?? '')) return false
  let next = 0
  const shapes = mermaidShapes(source, () => `p${++next}`)
  return Boolean(shapes?.some((shape) => shape.type === 'arrow'))
}

// what the board holds of a text and of the words on a line
const fitted = (shapes: Shape[]): Shape[] =>
  shapes.map((shape) =>
    shape.type === 'arrow'
      ? shape.label && shape.label.length > 200
        ? { ...shape, label: shape.label.slice(0, 200) }
        : shape
      : 'text' in shape && shape.text.length > 20000
        ? { ...shape, text: shape.text.slice(0, 20000) }
        : shape,
  )

/**
 * A Mermaid flowchart, sequence diagram or mind map laid out as board objects; nothing for
 * another kind of diagram, or one without a node.
 */
export function mermaidShapes(source: string, id: () => string): Shape[] | undefined {
  const shapes = drawn(source, id)
  return shapes && fitted(shapes)
}

// more than the board holds; the layout is not asked to place them
const MAX_PARTS = 5000
const fits = (spec: { nodes: unknown[]; edges: unknown[] }) =>
  spec.nodes.length > 0 && spec.nodes.length + spec.edges.length <= MAX_PARTS

function drawn(source: string, id: () => string): Shape[] | undefined {
  const [head, ...lines] = statements(source)
  if (!head) return
  const origin = { x: 0, y: 0 }
  const chart = /^\s*(?:graph|flowchart(?:-elk)?)\b\s*(TB|TD|BT|LR|RL)?\s*;?(.*)$/i.exec(head)
  if (chart) {
    const { links, ...spec } = flowchart(chart[2].trim() ? [chart[2], ...lines] : lines, chart[1])
    if (!fits(spec)) return
    // the layout makes one object per node before anything else, in the order of the nodes
    const made: string[] = []
    const shapes = diagramShapes(spec, origin, () => {
      const next = id()
      made.push(next)
      return next
    })
    const shapeOf = new Map(spec.nodes.map((node, index) => [node.id, made[index]]))
    // the lines between two nodes are drawn in the order of their links, each with its own look
    const waiting = new Map<string, Link[]>()
    for (const link of links) {
      const key = `${shapeOf.get(link.from)} ${shapeOf.get(link.to)}`
      waiting.set(key, [...(waiting.get(key) ?? []), link])
    }
    return shapes.map((shape) => {
      if (shape.type !== 'arrow') return shape
      const link = waiting.get(`${shape.from} ${shape.to}`)?.shift()
      if (!link) return shape
      const { ends, dash } = link
      return { ...shape, ...(ends ? { ends } : {}), ...(dash ? { dash: 'dash' as const } : {}) }
    })
  }
  if (/^\s*sequenceDiagram\b/i.test(head)) {
    const spec = sequence(lines)
    const parts = spec.participants.length * 2 + spec.messages.length + (spec.title ? 1 : 0)
    return spec.participants.length && parts <= MAX_PARTS
      ? sequenceShapes(spec, origin, id)
      : undefined
  }
  if (/^\s*mindmap\b/i.test(head)) {
    const spec = mindmap(lines)
    return spec && fits(spec) ? diagramShapes(spec, origin, id) : undefined
  }
}
