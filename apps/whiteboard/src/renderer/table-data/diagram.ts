import {
  MAX_KEY,
  textOf,
  withText,
  type LaneShape,
  type Point,
  type Shape,
} from '../../shared/board'
import {
  LANE_PAD,
  LINE_ROOM,
  connector,
  diagramShapes,
  nodeShape,
  treeOf,
  type DiagramSpec,
} from '../ai/diagram-layout'
import { connectable, followConnectors } from '../connectors'
import { bounds, overlaps, type Box } from '../geometry'
import { libraryEntry } from '../shape-library'
import { LANE_HEADER, addLane, laneAt, poolLanes, removeLane, resizeLane } from '../swimlanes'
import { folded, named, type TableMapping } from './columns'
import { SHAPE_WORDS } from './strings-headers'

const MAX_TEXT = 20000
const KEY_LENGTH = Math.floor((MAX_KEY - 1) / 2)
const GAP = { along: 92, across: 56 }
const NODE = { width: 190, height: 84 }
const PART = /[,;\n\uFF0C\uFF1B\u3001|]/

export interface TableSpec {
  spec: DiagramSpec
  // what rows point at that no row is: each drawn as an item of its own
  mentioned: string[]
}

// as much of a cell as a key holds, never half of a character
function keyOf(text: string): string {
  let key = ''
  for (const char of text.trim()) {
    if (key.length + char.length > KEY_LENGTH) break
    key += char
  }
  return key
}

/** What two cells are the same row by: their words, whatever the case and the spaces between. */
export const same = (text: string): string =>
  text.normalize('NFKC').trim().replace(/\s+/g, ' ').toLowerCase()

function shapeFor(cell: string): string | undefined {
  const word = folded(cell)
  if (!word) return
  const listed = Object.entries(SHAPE_WORDS).find(([, words]) => words.includes(word))?.[0]
  if (listed) return listed
  const name = Object.keys(SHAPE_WORDS).find((shape) => shape.toLowerCase() === word)
  return name ?? (word === 'note' || libraryEntry(cell.trim()) ? cell.trim() : undefined)
}

interface Item {
  key: string
  text: string
  to: { names: string; label: string }[]
  lane: string
  shape?: string
}

/** The diagram a table describes: an item for each row, joined as its `to` column says. */
export function tableSpec(rows: readonly string[][], mapping: TableMapping): TableSpec {
  const cell = (row: readonly string[], column?: number) =>
    column === undefined ? '' : (row[column] ?? '')
  // a column given another part is not written under the name as well
  const used = [mapping.name, mapping.id, mapping.to, mapping.label, mapping.lane, mapping.shape]
  const details = mapping.details.filter((column) => !used.includes(column))
  const items = new Map<string, Item>()
  const byName = new Map<string, string>()
  for (const row of mapping.header ? rows.slice(1) : rows) {
    const name = cell(row, mapping.name)
    const key = keyOf(cell(row, mapping.id) || name)
    if (!key) continue
    const at = same(key)
    const to = { names: cell(row, mapping.to), label: cell(row, mapping.label) }
    const lane = cell(row, mapping.lane)
    const shape = shapeFor(cell(row, mapping.shape))
    const known = items.get(at)
    // a row for each line of an item: the first describes it, the rest add what it is joined to
    if (known) {
      known.to.push(to)
      known.lane ||= lane
      known.shape ??= shape
      continue
    }
    const lines = [name || key, ...details.map((column) => cell(row, column))]
    items.set(at, {
      key,
      text: lines.filter(Boolean).join('\n').slice(0, MAX_TEXT),
      to: [to],
      lane,
      shape,
    })
    if (name && !byName.has(same(name))) byName.set(same(name), at)
  }
  const find = (name: string) => {
    const at = same(keyOf(name))
    return items.has(at) ? at : byName.get(same(name))
  }
  const mentioned: string[] = []
  const edges = new Map<string, { from: string; to: string; label?: string }>()
  for (const [at, item] of [...items]) {
    for (const { names, label } of item.to) {
      const all = named(names, (whole) => find(whole) !== undefined)
      const labels = label.split(PART).map((part) => part.trim())
      all.forEach((name, index) => {
        let other = find(name)
        if (!other) {
          other = same(keyOf(name))
          if (!other) return
          items.set(other, { key: keyOf(name), text: name.slice(0, MAX_TEXT), to: [], lane: '' })
          mentioned.push(name)
        }
        if (other === at) return
        const [from, to] = mapping.links === 'next' ? [at, other] : [other, at]
        const said = all.length > 1 && labels.length === all.length ? labels[index] : label
        const edge = edges.get(`${from}\n${to}`)
        if (edge) edge.label ||= said.slice(0, 200) || undefined
        else
          edges.set(`${from}\n${to}`, { from, to, ...(said ? { label: said.slice(0, 200) } : {}) })
      })
    }
  }
  const joined = [...edges.values()]
  const outs = new Map<string, number>()
  const ins = new Map<string, number>()
  for (const edge of joined) {
    outs.set(edge.from, (outs.get(edge.from) ?? 0) + 1)
    ins.set(edge.to, (ins.get(edge.to) ?? 0) + 1)
  }
  // a flow without a shape column reads as one: where it starts and ends, and where it parts
  const flowShape = (at: string) => {
    const [arriving, leaving] = [ins.get(at) ?? 0, outs.get(at) ?? 0]
    if (leaving > 1) return 'decision'
    return arriving + leaving > 0 && (!arriving || !leaving) ? 'terminator' : 'process'
  }
  const laneIds = new Map<string, string>()
  for (const item of items.values())
    if (item.lane && !laneIds.has(same(item.lane)))
      laneIds.set(same(item.lane), item.lane.slice(0, 200))
  const flow = mapping.links === 'next' && mapping.to !== undefined
  const layout =
    mapping.layout === 'auto' ? (flow || !joined.length ? 'layered' : 'tree') : mapping.layout
  return {
    mentioned,
    spec: {
      direction: mapping.direction,
      layout,
      ...(laneIds.size > 1 ? { lanes: [...laneIds].map(([id, label]) => ({ id, label })) } : {}),
      nodes: [...items].map(([at, item]) => ({
        id: at,
        key: item.key,
        text: item.text,
        shape: item.shape ?? (flow ? flowShape(at) : 'rounded'),
        ...(laneIds.size > 1 && item.lane ? { lane: same(item.lane) } : {}),
      })),
      edges: joined,
    },
  }
}

/** What a line of the table is known by: the keys of the rows it joins. */
export const lineKey = (from: string, to: string) => `${from}\n${to}`

// the lines between two items of the table are the table's too
function keyedLines(shapes: Shape[]): Shape[] {
  const keys = new Map(shapes.flatMap((shape) => (shape.key ? [[shape.id, shape.key]] : [])))
  return shapes.map((shape) => {
    if (shape.type !== 'arrow') return shape
    const from = keys.get(shape.from ?? '')
    const to = keys.get(shape.to ?? '')
    return from && to ? { ...shape, key: lineKey(from, to) } : shape
  })
}

// the parts of a diagram no line joins to each other
function parts(spec: DiagramSpec): DiagramSpec[] {
  const group = new Map(spec.nodes.map((node) => [node.id, node.id]))
  const top = (id: string): string => (group.get(id) === id ? id : top(group.get(id)!))
  for (const edge of spec.edges) group.set(top(edge.from), top(edge.to))
  const sets = new Map<string, DiagramSpec>()
  for (const node of spec.nodes) {
    const part = sets.get(top(node.id)) ?? { ...spec, nodes: [], edges: [] }
    part.nodes.push(node)
    sets.set(top(node.id), part)
  }
  for (const edge of spec.edges) sets.get(top(edge.from))!.edges.push(edge)
  return [...sets.values()]
}

/**
 * The table's diagram as board objects with their top left corner at `origin`. Trees that
 * are not joined stand side by side, and the items no line touches in rows under them.
 */
export function tableShapes(
  spec: DiagramSpec,
  origin: Point,
  id: () => string,
  table = id(),
): Shape[] {
  return drawn(spec, origin, id).map((shape) => (shape.key ? { ...shape, table } : shape))
}

function drawn(spec: DiagramSpec, origin: Point, id: () => string): Shape[] {
  const whole = () => keyedLines(diagramShapes(spec, origin, id))
  if (spec.lanes?.length || spec.layout === 'layered') {
    if (spec.edges.length || spec.lanes?.length) return whole()
    return keyedLines(rowsOf(spec, origin, id))
  }
  const split = parts(spec)
  if (split.length === 1) return whole()
  const trees = split.filter((part) => part.nodes.length > 1)
  const alone = split.filter((part) => part.nodes.length === 1).flatMap((part) => part.nodes)
  if (trees.some((part) => !treeOf(part))) return whole()
  const shapes: Shape[] = []
  let left = origin.x
  let bottom = origin.y
  for (const part of trees) {
    const made = diagramShapes(part, { x: 0, y: 0 }, id)
    const box = bounds(made)
    shapes.push(...moved(made, left - box.x, origin.y - box.y))
    left += box.width + GAP.across * 2
    bottom = Math.max(bottom, origin.y + box.height + GAP.along)
  }
  if (alone.length)
    shapes.push(...rowsOf({ ...spec, nodes: alone, edges: [] }, { x: origin.x, y: bottom }, id))
  return keyedLines(followConnectors(shapes))
}

const moved = (shapes: Shape[], dx: number, dy: number): Shape[] =>
  shapes.map((shape) => ({
    ...shape,
    x: shape.x + dx,
    y: shape.y + dy,
    ...(shape.type === 'arrow' || shape.type === 'pen'
      ? { points: shape.points.map((point) => ({ x: point.x + dx, y: point.y + dy })) }
      : {}),
  })) as Shape[]

// items no line joins, in rows about as wide as they are tall on screen
function rowsOf(spec: DiagramSpec, origin: Point, id: () => string): Shape[] {
  const across = Math.max(1, Math.ceil(Math.sqrt(spec.nodes.length * 1.6)))
  let y = origin.y
  const shapes: Shape[] = []
  for (let start = 0; start < spec.nodes.length; start += across) {
    const row = spec.nodes.slice(start, start + across).map((node) => made(node, id))
    let x = origin.x
    for (const shape of row) {
      shapes.push({ ...shape, x, y })
      x += shape.width + GAP.across
    }
    y += Math.max(...row.map((shape) => shape.height)) + GAP.across
  }
  return shapes
}

const linesOf = (text: string) => text.split('\n').length

function made(node: DiagramSpec['nodes'][number], id: () => string): Shape {
  const shape = nodeShape(node.shape, id(), node.text)
  return {
    ...shape,
    // a row's lines under its name all show
    height: shape.height + Math.max(0, linesOf(node.text) - 2) * LINE_ROOM,
    ...(node.key ? { key: node.key } : {}),
  }
}

export interface TableUpdate {
  shapes: Shape[]
  added: number
  changed: number
  removed: number
  // false when the drawing is only guessed to be the table's, and the update should not be the default
  likely: boolean
}

const holds = (shape: Shape) =>
  shape.type === 'frame' || shape.type === 'lane' || shape.type === 'pool'

interface Drawing {
  table: string
  rows: Map<string, Shape>
  // rows that another drawing, of other rows of the table, has: where a line to them ends
  apart: Map<string, Shape>
  // the rows it has no object of and is given one for
  takes: Set<string>
}

/**
 * The page's objects brought up to the table they were drawn from: a row's object takes its
 * new words where it lies, a new row gets an object beside the one it is joined to, the
 * object of a row that is gone goes, and so with the lines between them. Every drawing of the
 * table on the page is brought up to it, each for itself. Objects and lines the table did not
 * draw, those of another table, and locked ones are left as they are. Nothing when the page
 * holds no drawing of this table.
 */
export function updatedFromTable(
  shapes: Shape[],
  spec: DiagramSpec,
  id: () => string,
  declared: 'parent' | 'next' = 'next',
): TableUpdate | undefined {
  const nodes = new Map(spec.nodes.map((node) => [node.id, node]))
  const tables = new Map<string, Map<string, Shape>>()
  for (const shape of shapes) {
    if (!shape.key || !shape.table || shape.type === 'arrow') continue
    const rows = tables.get(shape.table) ?? new Map<string, Shape>()
    if (!rows.has(same(shape.key))) rows.set(same(shape.key), shape)
    tables.set(shape.table, rows)
  }
  // A drawing is of this table when half of its rows are rows of the table and half of those
  // still go by the name the table gives them: a name two tables happen to share, or rows
  // numbered alike, do not make one the other. Where none is, those that hold half of the
  // table's rows may be it with most rows taken out or renamed, which is for the user to say.
  const hits = (rows: Map<string, Shape>) => [...rows.keys()].filter((at) => nodes.has(at)).length
  const title = (text = '') => same(text.split('\n')[0])
  const agree = (rows: Map<string, Shape>) =>
    [...rows].filter(([at, shape]) => {
      const node = nodes.get(at)
      return node && title(textOf(shape)) === title(node.text)
    }).length
  const whole = (rows: Map<string, Shape>) => hits(rows) > 0 && hits(rows) * 2 >= rows.size
  const part = (rows: Map<string, Shape>) => hits(rows) > 1 && hits(rows) * 2 >= nodes.size
  const sure = (rows: Map<string, Shape>) => whole(rows) && agree(rows) * 2 >= hits(rows)
  // two drawings with most rows in common, under the same names, are copies of the table; else
  // parts of it, though one may show a row of the other that its own rows point at
  const copies = (a: Map<string, Shape>, b: Map<string, Shape>) =>
    a === b ||
    [...a].filter(([at, shape]) => b.has(at) && title(textOf(shape)) === title(textOf(b.get(at)!)))
      .length *
      2 >
      Math.min(a.size, b.size)
  // a row found under its name tells more than one found by its key alone
  const weight = (rows: Map<string, Shape>) => hits(rows) + 2 * agree(rows)
  const found = [...tables]
    .filter(([, rows]) => whole(rows) || part(rows))
    .sort((a, b) => weight(b[1]) - weight(a[1]) || Number(sure(b[1])) - Number(sure(a[1])))
  if (!found.length) return
  // the drawing that is most like the table decides which it is, and its copies go with it
  const home = found[0][1]
  const likely = sure(home)
  // and so do the other parts of the table: drawings most of whose rows are rows of the table
  // that it does not have
  const beyond = (rows: Map<string, Shape>) =>
    [...rows.keys()].filter((at) => nodes.has(at) && !home.has(at)).length * 2 >= rows.size
  const mine = found.filter(
    ([, rows]) => copies(rows, home) || (likely && sure(rows)) || beyond(rows),
  )
  const scope = new Set(mine.map(([table]) => table))
  const near = new Map<string, string[]>()
  const beside = (at: string, other: string) => {
    const list = near.get(at)
    if (list) list.push(other)
    else near.set(at, [other])
  }
  for (const edge of spec.edges) {
    beside(edge.from, edge.to)
    beside(edge.to, edge.from)
  }
  const reached = new Set<string>()
  const drawings = mine.map(([table, rows]): Drawing => {
    const apart = new Map<string, Shape>()
    for (const [, other] of mine)
      if (!copies(rows, other))
        for (const [at, shape] of other) if (!apart.has(at)) apart.set(at, shape)
    // a new row goes to each drawing that has a row it is joined to
    const takes = new Set<string>()
    const from = [...rows.keys()]
    while (from.length)
      for (const at of near.get(from.pop()!) ?? []) {
        if (!nodes.has(at) || rows.has(at) || apart.has(at) || takes.has(at)) continue
        takes.add(at)
        reached.add(at)
        from.push(at)
      }
    return { table, rows, apart, takes }
  })
  // and one joined to nothing that is drawn, to the drawing with most of the table and its copies
  for (const { rows, apart, takes } of drawings)
    if (copies(rows, home))
      for (const at of nodes.keys())
        if (!rows.has(at) && !apart.has(at) && !reached.has(at)) takes.add(at)
  const sum = { added: new Set<string>(), changed: new Set<string>(), removed: new Set<string>() }
  let next = shapes
  for (const drawing of drawings) {
    const step = brought(next, spec, drawing, scope, id, declared)
    if (!step) continue
    next = step.shapes
    for (const part of ['added', 'changed', 'removed'] as const)
      for (const at of step[part]) sum[part].add(at)
  }
  return {
    shapes: next,
    added: sum.added.size,
    changed: sum.changed.size,
    removed: sum.removed.size,
    likely,
  }
}

interface Step {
  shapes: Shape[]
  added: Set<string>
  changed: Set<string>
  removed: Set<string>
}

function brought(
  shapes: Shape[],
  spec: DiagramSpec,
  { table, rows, apart, takes }: Drawing,
  scope: ReadonlySet<string>,
  id: () => string,
  declared: 'parent' | 'next',
): Step | undefined {
  const nodes = new Map(spec.nodes.map((node) => [node.id, node]))
  const own = (shape: Shape) => !!shape.key && !!shape.table && scope.has(shape.table)
  // the rows that say something else than the page shows: other words, or other lines
  const changed = new Set<string>()
  const said = (from: string, to: string) => changed.add(declared === 'parent' ? to : from)
  // a locked object is not edited or deleted, by the table either
  const left = [...rows].filter(([at, shape]) => !nodes.has(at) && !shape.locked)
  const gone = new Set(left.map(([, shape]) => shape.id))
  const rowOf = new Map([...rows].map(([at, shape]) => [shape.id, at]))
  const endOf = new Map([...apart].map(([at, shape]) => [shape.id, at]))
  const wanted = new Map(spec.edges.map((edge) => [lineKey(edge.from, edge.to), edge]))
  const joined = new Set<string>()
  let lines = 0
  const kept = shapes.flatMap((shape): Shape[] => {
    if (gone.has(shape.id)) return []
    if (shape.type !== 'arrow') {
      const node = nodes.get(rowOf.get(shape.id) ?? '')
      const words = textOf(shape) ?? ''
      if (!node || shape.locked || words === node.text) return [shape]
      changed.add(node.id)
      // room for the lines its words gained
      const more = Math.max(0, linesOf(node.text) - Math.max(2, linesOf(words))) * LINE_ROOM
      return [{ ...withText(shape, node.text), height: shape.height + more } as Shape]
    }
    const from = rowOf.get(shape.from ?? '')
    const to = rowOf.get(shape.to ?? '') ?? endOf.get(shape.to ?? '')
    if (from === undefined || to === undefined) {
      // a line of the table goes with the object at either end of it
      const ended = gone.has(shape.from ?? '') || gone.has(shape.to ?? '')
      return own(shape) && !shape.locked && ended ? [] : [shape]
    }
    const edge = wanted.get(lineKey(from, to))
    if (!edge) {
      if (!own(shape) || shape.locked) return [shape]
      lines++
      said(from, to)
      return []
    }
    joined.add(lineKey(from, to))
    if (!own(shape) || shape.locked || (shape.label ?? '') === (edge.label ?? '')) return [shape]
    said(from, to)
    const { label: _was, ...bare } = shape
    return [edge.label ? { ...bare, label: edge.label } : bare]
  })
  const placed = new Map(
    kept.flatMap((shape) => {
      const at = rowOf.get(shape.id)
      return at === undefined ? [] : [[at, shape] as const]
    }),
  )
  let board = kept
  // the pool most of the drawing sits in: its lanes are where the rows go, and the way it runs
  const seats = new Map<string, number>()
  for (const shape of placed.values()) {
    const group = laneAt(board, shape)?.group
    if (group) seats.set(group, (seats.get(group) ?? 0) + 1)
  }
  const pool = [...seats].sort((a, b) => b[1] - a[1])[0]?.[0]
  const lanes = () => (pool ? poolLanes(board, pool) : [])
  const down = pool ? Boolean(lanes()[0].vertical) : spec.direction !== 'right'
  const sits = (box: Box) => laneAt(lanes(), box)
  const labels = new Map((spec.lanes ?? []).map((lane) => [lane.id, lane.label]))
  // where the rows of each lane of the table sat, and the lanes that held rows at all
  const held = new Map<string, Map<string, number>>()
  const used = new Set<string>()
  for (const shape of rows.values()) {
    const lane = sits(shape)
    if (lane) used.add(lane.id)
  }
  for (const [at, shape] of placed) {
    const lane = sits(shape)
    if (!lane) continue
    const want = nodes.get(at)?.lane
    if (!want) continue
    const votes = held.get(want) ?? new Map<string, number>()
    votes.set(lane.id, (votes.get(lane.id) ?? 0) + 1)
    held.set(want, votes)
  }
  let touched = false
  // The lane of the board that a lane of the table is: the one of its name; or the one most
  // of its rows sit in under a name the table no longer has, which takes the name; or a new one.
  const laneFor = (want?: string): LaneShape | undefined => {
    const label = labels.get(want ?? '')
    if (!pool || !want || label === undefined) return
    const named = lanes().find((lane) => same(lane.text) === want)
    if (named) return named
    const most = [...(held.get(want) ?? [])].sort((a, b) => b[1] - a[1])[0]?.[0]
    const old = lanes().find((lane) => lane.id === most)
    touched = true
    if (old && !old.locked && !labels.has(same(old.text))) {
      const renamed = { ...old, text: label }
      board = board.map((shape) => (shape.id === old.id ? renamed : shape))
      return renamed
    }
    const added = id()
    board = addLane(board, pool, undefined, added, label)
    return lanes().find((lane) => lane.id === added)
  }
  const taken: Box[] = board.filter((shape) => shape.type !== 'arrow' && !holds(shape))
  // in a pool a row makes way along its lane, elsewhere across the flow
  const free = (box: Box): Box => {
    const spot = { ...box }
    while (taken.some((other) => overlaps(spot, other))) {
      if (pool ? down : !down) spot.y += box.height + GAP.across
      else spot.x += box.width + GAP.across
    }
    return spot
  }
  const seat = (lane: LaneShape, box: Box): Box =>
    down
      ? {
          ...box,
          x: lane.x + (lane.width - box.width) / 2,
          y: Math.max(box.y, lane.y + LANE_HEADER + LANE_PAD),
        }
      : {
          ...box,
          x: Math.max(box.x, lane.x + LANE_HEADER + LANE_PAD),
          y: lane.y + (lane.height - box.height) / 2,
        }
  // what the update put where it stands
  const seated = new Set<string>()
  // and of those, what it put into a lane, which the pool is made to hold
  const laned = new Set<string>()
  // a row the table gives another lane goes there, as far along the flow as it was
  for (const [at, shape] of [...placed]) {
    const lane = shape.locked ? undefined : laneFor(nodes.get(at)?.lane)
    if (!lane || sits(shape)?.id === lane.id) continue
    const was = taken.indexOf(shape)
    if (was >= 0) taken.splice(was, 1)
    const spot = free(seat(lane, shape))
    const moved = { ...shape, x: spot.x, y: spot.y }
    taken.push(moved)
    board = board.map((item) => (item.id === shape.id ? moved : item))
    placed.set(at, moved)
    seated.add(moved.id)
    laned.add(moved.id)
    changed.add(at)
  }
  const put = (node: DiagramSpec['nodes'][number], at: Point, near?: Shape) => {
    const shape = made(node, id)
    const lane = laneFor(node.lane) ?? (pool && near ? sits(near) : undefined)
    const box = { ...at, width: shape.width, height: shape.height }
    const spot = free(lane ? seat(lane, box) : box)
    const set = { ...shape, x: spot.x, y: spot.y, table }
    taken.push(set)
    board = [...board, set]
    placed.set(node.id, set)
    seated.add(set.id)
    if (lane) laned.add(set.id)
  }
  let waiting = spec.nodes.filter((node) => takes.has(node.id))
  const arrived = new Set(waiting.map((node) => node.id))
  while (waiting.length) {
    const later: typeof waiting = []
    for (const node of waiting) {
      const before = spec.edges.find((edge) => edge.to === node.id && placed.has(edge.from))
      const after = spec.edges.find((edge) => edge.from === node.id && placed.has(edge.to))
      const beside = placed.get(before?.from ?? after?.to ?? '')
      if (!beside) {
        later.push(node)
        continue
      }
      // after the last of those that already follow the same object, or else past it
      const mates = before
        ? spec.edges.flatMap((edge) => {
            const mate = edge.from === before.from ? placed.get(edge.to) : undefined
            return mate ? [mate] : []
          })
        : []
      // in a pool the lane says where across the flow a row goes
      const last = pool
        ? undefined
        : mates.reduce<Shape | undefined>(
            (far, mate) => (!far || (down ? mate.x > far.x : mate.y > far.y) ? mate : far),
            undefined,
          )
      if (last)
        put(
          node,
          down
            ? { x: last.x + last.width + GAP.across, y: last.y }
            : { x: last.x, y: last.y + last.height + GAP.across },
        )
      else {
        const step = before
          ? (down ? beside.height : beside.width) + GAP.along
          : -(down ? NODE.height : NODE.width) - GAP.along
        put(
          node,
          down ? { x: beside.x, y: beside.y + step } : { x: beside.x + step, y: beside.y },
          beside,
        )
      }
    }
    if (later.length === waiting.length) {
      // joined to nothing that is drawn: under the diagram
      const box = bounds([...placed.values()])
      put(later[0], pool ? box : { x: box.x, y: box.y + box.height + GAP.along })
      later.shift()
    }
    waiting = later
  }
  const links = spec.edges.flatMap((edge): Shape[] => {
    const from = placed.get(edge.from)
    const to = placed.get(edge.to) ?? apart.get(edge.to)
    if (!from || !to || joined.has(lineKey(edge.from, edge.to))) return []
    if (!connectable(from) || !connectable(to)) return []
    lines++
    said(edge.from, edge.to)
    return [
      {
        ...connector(id(), { x: from.x, y: from.y }, from.id, to.id),
        axis: down ? ('vertical' as const) : ('horizontal' as const),
        ...(edge.label ? { label: edge.label } : {}),
        ...(from.key && to.key ? { key: lineKey(from.key, to.key), table } : {}),
      },
    ]
  })
  for (const at of changed) if (arrived.has(at) || !nodes.has(at)) changed.delete(at)
  if (!changed.size && !arrived.size && !gone.size && !lines && !touched) return
  // new lines over the lanes and frames, under the objects they end at
  const back = board.reduce((last, shape, at) => (holds(shape) ? at + 1 : last), 0)
  const all = [...board.slice(0, back), ...links, ...board.slice(back)]
  const stood = pool ? fitted(all, pool, laned, used, labels, down) : all
  const stands = new Set([...placed.values()].map((shape) => shape.id))
  const led = new Set(links.map((line) => line.id))
  return {
    shapes: followConnectors(cleared(stood, stands, seated, led, own, down)),
    added: arrived,
    changed,
    removed: new Set(left.map(([at]) => at)),
  }
}

// The pool made to hold what the update put in it: a lane as thick as the rows it was given,
// all as long as they reach, and without the lanes the update emptied that the table has not.
function fitted(
  shapes: Shape[],
  pool: string,
  seated: ReadonlySet<string>,
  used: ReadonlySet<string>,
  labels: ReadonlyMap<string, string>,
  down: boolean,
): Shape[] {
  let next = shapes
  const lanes = () => poolLanes(next, pool)
  // what a lane carries with it: all that lies in it but the lines tied to objects
  const rides = (shape: Shape) =>
    shape.type !== 'lane' &&
    shape.type !== 'pool' &&
    !(shape.type === 'arrow' && (shape.from || shape.to))
  const inside = (lane: LaneShape) => next.filter((shape) => rides(shape) && laneAt([lane], shape))
  // a pool with a lane, a title or an object in it that is locked keeps its size
  const fixed = next.some(
    (shape) =>
      shape.locked &&
      (rides(shape) ? laneAt(lanes(), shape) : shape.group === pool && shape.type !== 'arrow'),
  )
  // the pool as long as what the update seated reaches: first, so that a lane that grows
  // carries all of it, and again after rows made way along a lane
  const reach = () => {
    const given = next.filter((shape) => seated.has(shape.id))
    const first = lanes()[0]
    if (fixed || !given.length || !first) return
    const far = Math.max(...given.map((s) => (down ? s.y + s.height : s.x + s.width))) + LANE_PAD
    const more = far - (down ? first.y + first.height : first.x + first.width)
    if (more > 0) next = resizeLane(next, first.id, down ? 0 : more, down ? more : 0)
  }
  reach()
  // what the update seated in a lane, by where it lies across the flow
  const seatedIn = (lane: LaneShape) =>
    next.filter((shape) => {
      const at = down ? shape.x + shape.width / 2 : shape.y + shape.height / 2
      const from = down ? lane.x : lane.y
      return seated.has(shape.id) && at >= from && at <= from + (down ? lane.width : lane.height)
    })
  for (const { id } of fixed ? [] : lanes()) {
    const lane = lanes().find((item) => item.id === id)!
    const held = new Set(seatedIn(lane).map((shape) => shape.id))
    const sizes = next
      .filter((shape) => held.has(shape.id))
      .map((shape) => (down ? shape.width : shape.height))
    const more = Math.max(0, ...sizes) + 2 * LANE_PAD - (down ? lane.width : lane.height)
    if (more <= 0) continue
    // the lane grows on its far side: what it was grown for goes to its new middle, and on
    // along the lane where something lies there
    next = resizeLane(next, id, down ? more : 0, down ? 0 : more)
    const wide = lanes().find((item) => item.id === id)!
    for (const row of held) {
      const shape = next.find((item) => item.id === row)!
      const others = next.filter((item) => item.id !== row && item.type !== 'arrow' && !holds(item))
      const spot = down
        ? { ...shape, x: wide.x + (wide.width - shape.width) / 2 }
        : { ...shape, y: wide.y + (wide.height - shape.height) / 2 }
      while (others.some((other) => overlaps(spot, other))) {
        if (down) spot.y += shape.height + GAP.across
        else spot.x += shape.width + GAP.across
      }
      next = next.map((item) => (item.id === row ? spot : item))
    }
  }
  reach()
  // a lane taken out lets the others close up, which a pool that keeps its size does not do
  if (fixed) return next
  for (const lane of lanes())
    if (used.has(lane.id) && !lane.locked && !labels.has(same(lane.text)) && !inside(lane).length)
      next = removeLane(next, lane.id)
  return next
}

// A line the update drew, or moved an end of, or stood a row on, is led beside the rows that
// lie between its ends instead of through them, and straight where an end moved clear of them.
function cleared(
  shapes: Shape[],
  rows: ReadonlySet<string>,
  seated: ReadonlySet<string>,
  led: ReadonlySet<string>,
  own: (shape: Shape) => boolean,
  down: boolean,
): Shape[] {
  const boxes = shapes.filter((shape) => rows.has(shape.id))
  const byId = new Map(boxes.map((shape) => [shape.id, shape]))
  const along = (box: Box) => (down ? [box.y, box.y + box.height] : [box.x, box.x + box.width])
  const across = (box: Box) => (down ? [box.x, box.x + box.width] : [box.y, box.y + box.height])
  const middle = (box: Box) => (across(box)[0] + across(box)[1]) / 2
  const sides = { after: 0, before: 0 }
  return shapes.map((shape) => {
    if (shape.type !== 'arrow' || shape.locked || !own(shape)) return shape
    if (!shape.route || shape.route === 'straight') return shape
    const from = byId.get(shape.from ?? '')
    const to = byId.get(shape.to ?? '')
    if (!from || !to) return shape
    const gap = [Math.min(along(from)[1], along(to)[1]), Math.max(along(from)[0], along(to)[0])]
    const band = [Math.min(middle(from), middle(to)), Math.max(middle(from), middle(to))]
    const between = boxes.filter(
      (box) =>
        box !== from &&
        box !== to &&
        along(box)[0] < gap[1] &&
        along(box)[1] > gap[0] &&
        across(box)[0] <= band[1] &&
        across(box)[1] >= band[0],
    )
    const ends = seated.has(from.id) || seated.has(to.id)
    if (!between.length) {
      // a line with an end moved is led anew: nothing in its way, it runs straight there
      if (!ends || !shape.detour) return shape
      const { detour: _was, ...bare } = shape
      return bare
    }
    const moved = ends || between.some((box) => seated.has(box.id))
    if (shape.detour || !(moved || led.has(shape.id))) return shape
    const after = sides.after <= sides.before
    const count = after ? ++sides.after : ++sides.before
    const side = down ? (after ? 'right' : 'left') : after ? 'bottom' : 'top'
    return { ...shape, detour: { side, offset: 24 + (count - 1) * 22 } as const }
  })
}
