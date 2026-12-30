import { withLineEnds, type LineEnd, type Shape } from '../../shared/board'
import { diagramShapes, nodeShape, type DiagramSpec } from '../ai/diagram-layout'
import { sectionsHeight } from '../shape-layout'
import { sequenceShapes, type SequenceSpec } from '../ai/sequence-layout'

interface Link {
  from: string
  to: string
  label?: string
  ends?: 'none' | 'both'
  dash?: boolean
  // the mark at each end, where the diagram names one
  marks?: { start: LineEnd; end: LineEnd }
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
const FLOW_END: Record<string, LineEnd> = { o: 'oval', x: 'cross' }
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
    const tip = plain ? (/[>ox]$/.exec(plain[2])?.[0] ?? '') : (worded![5] ?? '')
    const head = Boolean(tip)
    const label = words(plain ? (plain[3] ?? '') : worded![3])
    // a circle or a cross at an end is drawn as one
    const mark = (end: string): LineEnd => FLOW_END[end] ?? (end ? 'open' : 'none')
    const marked = [found[1] ?? '', tip].some((end) => end in FLOW_END)
    return {
      end: at + found[0].length,
      look: {
        ...(label ? { label } : {}),
        ...(!head ? { ends: 'none' as const } : found[1] ? { ends: 'both' as const } : {}),
        ...(marked ? { marks: { start: mark(found[1] ?? ''), end: mark(tip) } } : {}),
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

const RULE = '---'
const NAME = '(?:"[^"]+"|`[^`]+`|[\\p{L}\\p{N}_][\\p{L}\\p{N}_.-]*)'
const name = (text: string) => text.replace(/^["`]|["`]$/g, '').replace(/~[^~]*~$/, '')

// A class or table as a node: its box holds its longest line and every row.
function parted(id: string, shape: 'umlClass' | 'entity', lines: string[]): Node {
  const text = lines.join('\n')
  const longest = Math.max(...lines.map((line) => line.length))
  const width = Math.min(520, Math.max(160, Math.ceil(longest * 9 + 24)))
  const box = { ...nodeShape(shape, 'n', text), width, height: 60 }
  return { id, text, shape, size: { width, height: sectionsHeight(box) ?? 84 } }
}

// The lines of a class or entity diagram as its statements: a block's closing brace on a line
// of its own, and nothing of what is only told to a screen reader.
function blockLines(lines: string[]): string[] {
  const out: string[] = []
  let told = false
  for (const raw of lines) {
    const line = raw.trim()
    if (told) {
      told = !line.includes('}')
      continue
    }
    if (/^acc(?:Title|Descr)\b/i.test(line)) {
      told = /^accDescr\s*\{/i.test(line) && !line.includes('}')
      continue
    }
    // a brace that closes more than the line opens ends the block the line is in
    const bare = line.replace(/"[^"]*"/g, '')
    const closes = bare.split('}').length - bare.split('{').length
    if (line.length > 1 && line.endsWith('}') && closes > 0) out.push(line.slice(0, -1), '}')
    else out.push(line)
  }
  return out
}
// A type parameter is written between tildes, one inside another closed by tildes in a row.
// The tildes are read by the grammar of a type: a name, then perhaps its parameters between
// two tildes, the parameters types themselves with commas between them. So a type that has
// closed is followed by a comma or by the tilde that closes the one around it, which is what
// tells `List~A~a, Map~B~b` (two types) from `Map~List~K~, V~` (one inside another). A tilde
// that fits no type stays as written; an odd one that opens the member is its visibility.
const MAX_TILDES = 16
interface Read {
  end: number
  // the tildes read as brackets: where each is, and whether it opens
  marks: [number, boolean][]
}
export function typed(text: string): string {
  const tildes = text.split('~').length - 1
  if (tildes < 2 || tildes > MAX_TILDES) return text
  const from = tildes % 2 !== 0 && text.startsWith('~') ? 1 : 0
  // one type from `at`: up to the comma or tilde that ends it, or on through its parameters
  const type = (at: number): Read[] => {
    let stop = at
    while (stop < text.length && text[stop] !== '~' && text[stop] !== ',') stop++
    if (!text.slice(at, stop).trim()) return []
    const plain: Read = { end: stop, marks: [] }
    if (text[stop] !== '~') return [plain]
    const made = list(stop + 1).map((inner): Read => ({
      end: inner.end,
      marks: [[stop, true], ...inner.marks],
    }))
    return [plain, ...made]
  }
  // the types after an opening tilde, through the tilde that closes them
  const list = (at: number): Read[] => {
    const found: Read[] = []
    // walked with its own stack, in reading order: a list is as deep as it has commas
    const open = [{ reads: type(at), at: 0, marks: [] as Read['marks'] }]
    while (open.length) {
      const top = open[open.length - 1]
      const one = top.reads[top.at++]
      if (!one) {
        open.pop()
        continue
      }
      let next = one.end
      while (text[next] === ' ') next++
      const all = [...top.marks, ...one.marks]
      if (text[next] === ',') open.push({ reads: type(next + 1), at: 0, marks: all })
      else if (text[next] === '~') found.push({ end: next + 1, marks: [...all, [next, false]] })
    }
    return found
  }
  // the member from `at`: each tilde opens the parameters of the name before it, or stays as
  // written; of the ways to read it, the one that leaves the fewest tildes
  const rest = (at: number): { marks: Read['marks']; left: number } => {
    const open = text.indexOf('~', at)
    if (open < 0) return { marks: [], left: 0 }
    let best: { marks: Read['marks']; left: number } | undefined
    for (const inner of list(open + 1)) {
      const after = rest(inner.end)
      if (!best || after.left < best.left)
        best = { marks: [[open, true], ...inner.marks, ...after.marks], left: after.left }
      if (!best.left) return best
    }
    const kept = rest(open + 1)
    return best && best.left <= kept.left + 1 ? best : { marks: kept.marks, left: kept.left + 1 }
  }
  const chars = [...text]
  // `text` is indexed by code unit and `chars` by character; they agree unless it has
  // characters outside the basic plane, which is then left as written
  if (chars.length !== text.length) return text
  for (const [index, opens] of rest(from).marks) chars[index] = opens ? '<' : '>'
  return chars.join('')
}

const CLASS_END: Record<string, LineEnd> = {
  '<|': 'hollowTriangle',
  '|>': 'hollowTriangle',
  '*': 'diamond',
  o: 'hollowDiamond',
  '<': 'open',
  '>': 'open',
}
// an `o` is a mark only where it stands apart from the name beside it: `a --o b`, not `a -- order`
// The patterns for a relation and a declaration try a run of blanks every way they can part
// it, which takes time by the square of its length. A run longer than anyone types is one blank.
const spaced = (line: string) => line.replace(/\s{50,}/g, ' ')
const RELATION = new RegExp(
  String.raw`^(${NAME}(?:~[^~]*~)?)\s*(?:"([^"]*)")?\s*(<\||\*|(?<=[\s"\x60~])o|<)?(--|\.\.)(\|>|\*|o(?=[\s"\x60])|>)?\s*(?:"([^"]*)")?\s*(${NAME}(?:~[^~]*~)?)\s*(?::\s*(.*))?$`,
  'u',
)

function classDiagram(lines: string[]): DiagramSpec & { links: Link[] } {
  const classes = new Map<string, { label?: string; notes: string[]; members: string[] }>()
  const links: Link[] = []
  let direction: string | undefined
  const known = (raw: string) => {
    const id = name(raw)
    if (!classes.has(id)) classes.set(id, { notes: [], members: [] })
    return id
  }
  const member = (id: string, text: string) => {
    const line = text.trim()
    if (!line) return
    const note = /^<<(.+)>>$/.exec(line)
    if (note) classes.get(id)!.notes.push(`\u00ab${note[1].trim()}\u00bb`)
    else classes.get(id)!.members.push(typed(line.replace(/[$*]$/, '')))
  }
  let open: string | undefined
  for (const raw of blockLines(lines)) {
    const line = raw.trim()
    if (open) {
      if (line === '}') open = undefined
      else member(open, line)
      continue
    }
    const way = /^direction\s+(TB|TD|BT|LR|RL)$/i.exec(line)
    if (way) {
      direction = way[1]
      continue
    }
    if (/^(?:note|click|link|callback|style|classDef|cssClass|namespace)\b|^\}$/.test(line))
      continue
    const declared = new RegExp(
      String.raw`^class\s+(${NAME})(~[^~]*~)?(?:\s*\["?([^"\]]*)"?\])?(?::::[\w-]+)?\s*(\{)?\s*(.*)$`,
      'u',
    ).exec(line)
    if (declared) {
      const id = known(declared[1])
      // the title names the type it is made for, unless it is given words of its own
      if (declared[3]) classes.get(id)!.label = declared[3]
      else if (declared[2]) classes.get(id)!.label ??= typed(id + declared[2])
      if (declared[4]) {
        // `class A { +x }` on one line, or a block that closes on a later one
        const rest = declared[5]
        if (rest.endsWith('}'))
          rest
            .slice(0, -1)
            .split(';')
            .forEach((part) => member(id, part))
        else {
          member(id, rest)
          open = id
        }
      }
      continue
    }
    const tagged = new RegExp(String.raw`^<<(.+)>>\s+(${NAME})$`, 'u').exec(line)
    if (tagged) {
      member(known(tagged[2]), `<<${tagged[1]}>>`)
      continue
    }
    const joined = RELATION.exec(spaced(line))
    if (joined) {
      const [, from, fromCount, left, run, right, toCount, to, label] = joined
      const said = [fromCount, label && words(label), toCount].filter(Boolean).join(' ')
      links.push({
        from: known(from),
        to: known(to),
        ...(said ? { label: said } : {}),
        ...(run === '..' ? { dash: true } : {}),
        marks: { start: CLASS_END[left ?? ''] ?? 'none', end: CLASS_END[right ?? ''] ?? 'none' },
      })
      continue
    }
    const own = new RegExp(String.raw`^(${NAME})\s*:\s*(.+)$`, 'u').exec(line)
    if (own) member(known(own[1]), own[2])
  }
  const nodes = [...classes].map(([id, { label, notes, members }]) => {
    const fields = members.filter((line) => !line.includes('('))
    const methods = members.filter((line) => line.includes('('))
    const rows = members.length ? [RULE, ...fields, RULE, ...methods] : []
    return parted(id, 'umlClass', [...notes, label ?? id, ...rows])
  })
  return {
    direction: direction && /^(?:LR|RL)$/i.test(direction) ? 'right' : 'down',
    nodes,
    edges: links.map(({ from, to, label }) => ({ from, to, ...(label ? { label } : {}) })),
    links,
  }
}

const COUNT: Record<string, LineEnd> = {
  '|o': 'zeroOrOne',
  'o|': 'zeroOrOne',
  '||': 'onlyOne',
  '}o': 'zeroOrMany',
  'o{': 'zeroOrMany',
  '}|': 'oneOrMany',
  '|{': 'oneOrMany',
}
const RELATED = new RegExp(
  String.raw`^(${NAME})\s*(\|o|\|\||\}o|\}\|)(--|\.\.|\.-|-\.)(o\||\|\||o\{|\|\{)\s*(${NAME})\s*(?::\s*(.*))?$`,
  'u',
)

function entityDiagram(lines: string[]): DiagramSpec & { links: Link[] } {
  const tables = new Map<string, { label?: string; rows: string[] }>()
  const links: Link[] = []
  const known = (raw: string) => {
    const id = name(raw)
    if (!tables.has(id)) tables.set(id, { rows: [] })
    return id
  }
  let open: string | undefined
  for (const raw of blockLines(lines)) {
    const line = raw.trim()
    if (open) {
      if (line === '}') {
        open = undefined
        continue
      }
      // a type, a name, then its keys and a comment in quotes
      const [, type, column, rest = ''] = /^(\S+)\s+(\S+)\s*(.*)$/.exec(line) ?? []
      if (!column) continue
      const keys = /^((?:PK|FK|UK)(?:\s*,\s*(?:PK|FK|UK))*)/.exec(rest)?.[1].replace(/\s+/g, '')
      tables.get(open)!.rows.push(`${keys ? `${keys} ` : ''}${column}: ${type}`)
      continue
    }
    const joined = RELATED.exec(line)
    if (joined) {
      const [, from, left, run, right, to, label] = joined
      links.push({
        from: known(from),
        to: known(to),
        ...(label && words(label) ? { label: words(label) } : {}),
        ...(run === '--' ? {} : { dash: true }),
        marks: { start: COUNT[left], end: COUNT[right] },
      })
      continue
    }
    const declared = new RegExp(
      String.raw`^(${NAME})(?:\s*\["?([^"\]]*)"?\])?\s*(\{)?\s*$`,
      'u',
    ).exec(spaced(line))
    if (!declared || /^direction\b/i.test(line)) continue
    const id = known(declared[1])
    if (declared[2]) tables.get(id)!.label = declared[2]
    if (declared[3]) open = id
  }
  return {
    direction: 'right',
    nodes: [...tables].map(([id, { label, rows }]) =>
      parted(id, 'entity', [label ?? id, ...(rows.length ? [RULE, ...rows] : [])]),
    ),
    edges: links.map(({ from, to, label }) => ({ from, to, ...(label ? { label } : {}) })),
    links,
  }
}

const HEADER =
  /^(?:(?:graph|flowchart(?:-elk)?)(?:\s+(?:TB|TD|BT|LR|RL)(?:\s*;.*)?)?|sequenceDiagram|mindmap|classDiagram(?:-v2)?|erDiagram)\s*;?$/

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
 * A Mermaid flowchart, sequence diagram, mind map, class diagram or entity-relationship diagram
 * laid out as board objects; nothing for another kind of diagram, or one without a node.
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
  // the layout makes one object per node before anything else, in the order of the nodes
  const linked = ({ links, ...spec }: DiagramSpec & { links: Link[] }) => {
    if (!fits(spec)) return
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
      const { ends, dash, marks } = link
      const looked = {
        ...shape,
        ...(ends ? { ends } : {}),
        ...(dash ? { dash: 'dash' as const } : {}),
      }
      return marks ? withLineEnds(looked, marks.start, marks.end) : looked
    })
  }
  if (chart) return linked(flowchart(chart[2].trim() ? [chart[2], ...lines] : lines, chart[1]))
  if (/^\s*classDiagram(?:-v2)?\b/i.test(head)) return linked(classDiagram(lines))
  if (/^\s*erDiagram\b/i.test(head)) return linked(entityDiagram(lines))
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
