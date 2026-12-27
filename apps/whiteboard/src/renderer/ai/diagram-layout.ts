import type { ArrowShape, Point, Shape } from '../../shared/board'
import { centerOf, connectable, followConnectors } from '../connectors'
import { bounds, type Box } from '../geometry'
import { LIBRARY, libraryEntry, libraryShape, type ShapeName } from '../shape-library'
import { LANE_HEADER, laneAt, poolLanes, sizePool, swimlaneShapes } from '../swimlanes'

export interface DiagramSpec {
  direction?: 'down' | 'right'
  // 'tree' and 'mindmap' are honoured only when the edges form one tree
  layout?: 'layered' | 'tree' | 'mindmap'
  title?: string
  lanes?: { id: string; label: string }[]
  // the layers or zones of an architecture, each drawn as a frame around its nodes
  tiers?: { id: string; label: string }[]
  // `shape` is 'note' or a shape-library name; anything else is drawn as a rectangle
  // `size` is the box of a node that is not the usual one, as a class with its rows;
  // `key` is the table row a node stands for, kept on its object
  nodes: {
    id: string
    text: string
    shape: string
    lane?: string
    tier?: string
    size?: { width: number; height: number }
    key?: string
  }[]
  edges: { from: string; to: string; label?: string }[]
}
export type Direction = 'down' | 'right'
export const NODE_SHAPES = ['note', ...Object.keys(LIBRARY)]
interface Graph {
  nodes: { id: string }[]
  edges: { from: string; to: string }[]
}

const NODE = { width: 190, height: 84 }
const GAP = { along: 92, across: 56 }
export const LANE_PAD = 28
// how much taller an object is for each line of its words past the second
export const LINE_ROOM = 22
const FILL: Record<string, string> = {
  ellipse: '#bbf7d0',
  terminator: '#bbf7d0',
  diamond: '#fef08a',
  decision: '#fef08a',
  note: '#bfdbfe',
  database: '#e9d5ff',
}

const keyed = (shape: Shape, key?: string): Shape => (key ? { ...shape, key } : shape)

export function nodeShape(kind: string, id: string, text: string): Shape {
  const def = libraryEntry(kind)
  const glyph = def && 'glyph' in def
  const box = { x: 0, y: 0, width: glyph ? 120 : NODE.width, height: glyph ? 104 : NODE.height }
  if (kind === 'note') return { ...box, id, type: 'note', color: FILL.note, text }
  const shape = libraryShape(def ? (kind as ShapeName) : 'rectangle', id, box)
  return { ...shape, color: FILL[kind] ?? shape.color, text } as Shape
}

/**
 * Layers by longest path from the roots (back edges of a cycle are ignored for
 * ranking), then orders each layer by the mean position of its parents.
 */
export function layerNodes(spec: Graph, walk?: string[]): string[][] {
  const ids = spec.nodes.map((node) => node.id)
  const known = new Set(ids)
  const edges = spec.edges.filter((e) => known.has(e.from) && known.has(e.to) && e.from !== e.to)
  const out = new Map(ids.map((id) => [id, [] as string[]]))
  const incoming = new Map(ids.map((id) => [id, 0]))
  for (const edge of edges) {
    out.get(edge.from)!.push(edge.to)
    incoming.set(edge.to, incoming.get(edge.to)! + 1)
  }
  // DFS from roots (then any unvisited node) to find back edges
  const state = new Map<string, 1 | 2>()
  const back = new Set<string>()
  const visit = (id: string) => {
    state.set(id, 1)
    for (const next of out.get(id)!) {
      if (state.get(next) === 1) back.add(`${id}\u0000${next}`)
      else if (!state.has(next)) visit(next)
    }
    state.set(id, 2)
  }
  for (const id of walk ?? ids) if (!incoming.get(id) && !state.has(id)) visit(id)
  for (const id of walk ?? ids) if (!state.has(id)) visit(id)
  const forward = edges.filter((e) => !back.has(`${e.from}\u0000${e.to}`))
  const rank = new Map(ids.map((id) => [id, 0]))
  for (let pass = 0; pass < ids.length; pass++) {
    let moved = false
    for (const edge of forward) {
      const want = rank.get(edge.from)! + 1
      if (rank.get(edge.to)! < want) {
        rank.set(edge.to, want)
        moved = true
      }
    }
    if (!moved) break
  }
  const layers: string[][] = []
  for (const id of ids) (layers[rank.get(id)!] ??= []).push(id)
  const position = new Map<string, number>()
  return layers.filter(Boolean).map((layer) => {
    const parents = (id: string) =>
      forward.filter((e) => e.to === id && position.has(e.from)).map((e) => position.get(e.from)!)
    const ordered = layer
      .map((id, index) => {
        const from = parents(id)
        return { id, key: from.length ? from.reduce((a, b) => a + b, 0) / from.length : index }
      })
      .sort((a, b) => a.key - b.key)
      .map((item) => item.id)
    ordered.forEach((id, index) => position.set(id, index))
    return ordered
  })
}

// Boxes with x across the flow and y along it, the first layer at 0 and each layer centered.
function place(layers: string[][], size: (id: string) => { across: number; along: number }) {
  const extent = (layer: string[]) =>
    layer.reduce((sum, id) => sum + size(id).across, (layer.length - 1) * GAP.across)
  const widest = Math.max(...layers.map(extent))
  const at = new Map<string, Box>()
  let along = 0
  for (const layer of layers) {
    const thick = Math.max(...layer.map((id) => size(id).along))
    let across = (widest - extent(layer)) / 2
    for (const id of layer) {
      const box = size(id)
      at.set(id, {
        x: across,
        y: along + (thick - box.along) / 2,
        width: box.across,
        height: box.along,
      })
      across += box.across + GAP.across
    }
    along += thick + GAP.along
  }
  return at
}

interface Tree {
  root: string
  children: Map<string, string[]>
}

/** The graph as a tree, when it is one: a single root and exactly one parent for every other node. */
export function treeOf(graph: Graph): Tree | undefined {
  const children = new Map(graph.nodes.map((node) => [node.id, [] as string[]]))
  const parent = new Map<string, string>()
  for (const { from, to } of graph.edges) {
    if (from === to || !children.has(from) || !children.has(to) || parent.get(to) === from) continue
    if (parent.has(to)) return
    parent.set(to, from)
    children.get(from)!.push(to)
  }
  const roots = graph.nodes.filter((node) => !parent.has(node.id))
  if (roots.length !== 1) return
  const seen = new Set<string>()
  const queue = [roots[0].id]
  for (let id = queue.pop(); id !== undefined; id = queue.pop()) {
    seen.add(id)
    queue.push(...children.get(id)!)
  }
  return seen.size === children.size ? { root: roots[0].id, children } : undefined
}

/**
 * A tidy tree in the coordinates of `place`: every parent centered over its children,
 * subtrees side by side with one gap between them, one row per depth.
 */
export function treePlace(
  tree: Tree,
  size: (id: string) => { across: number; along: number },
  gap = GAP,
) {
  const layers: string[][] = []
  for (let level = [tree.root]; level.length;) {
    layers.push(level)
    level = level.flatMap((id) => tree.children.get(id)!)
  }
  const tops: number[] = []
  const thick = layers.map((layer) => Math.max(...layer.map((id) => size(id).along)))
  thick.reduce((top, height, depth) => {
    tops[depth] = top
    return top + height + gap.along
  }, 0)
  const at = new Map<string, Box>()
  const shift = (id: string, by: number) => {
    at.get(id)!.x += by
    for (const child of tree.children.get(id)!) shift(child, by)
  }
  // places the subtree from `left` on and returns its right edge
  const put = (id: string, left: number, depth: number): number => {
    const box = size(id)
    const kids = tree.children.get(id)!
    let right = left
    kids.forEach((kid, index) => {
      right = put(kid, right + (index ? gap.across : 0), depth + 1)
    })
    let x = left
    if (kids.length) {
      const first = at.get(kids[0])!
      const last = at.get(kids[kids.length - 1])!
      x = (first.x + first.width / 2 + last.x + last.width / 2) / 2 - box.across / 2
      if (x < left) {
        for (const kid of kids) shift(kid, left - x)
        right += left - x
        x = left
      }
    }
    at.set(id, {
      x,
      y: tops[depth] + (thick[depth] - box.along) / 2,
      width: box.across,
      height: box.along,
    })
    return Math.max(right, x + box.across)
  }
  put(tree.root, 0, 0)
  return { at, layers }
}

// Each node in the lane it belongs to, at the rank of its layer along the flow; a lane is as
// thick as its fullest rank. Lanes start at 0 across, the flow starts after the lane header.
function lanePlace(
  layers: string[][],
  laneCount: number,
  laneOf: (id: string) => number,
  size: (id: string) => { across: number; along: number },
) {
  const cells = layers.map((layer) => {
    const cell = Array.from({ length: laneCount }, () => [] as string[])
    for (const id of layer) cell[laneOf(id)].push(id)
    return cell
  })
  const extent = (ids: string[]) =>
    ids.reduce((sum, id) => sum + size(id).across, Math.max(0, ids.length - 1) * (GAP.across / 2))
  const sizes = Array.from(
    { length: laneCount },
    (_, lane) => Math.max(NODE.height, ...cells.map((cell) => extent(cell[lane]))) + 2 * LANE_PAD,
  )
  const at = new Map<string, Box>()
  let along = LANE_HEADER + LANE_PAD
  layers.forEach((layer, rank) => {
    const deep = Math.max(...layer.map((id) => size(id).along))
    let top = 0
    cells[rank].forEach((ids, lane) => {
      let across = top + (sizes[lane] - extent(ids)) / 2
      for (const id of ids) {
        const box = size(id)
        at.set(id, {
          x: across,
          y: along + (deep - box.along) / 2,
          width: box.across,
          height: box.along,
        })
        across += box.across + GAP.across / 2
      }
      top += sizes[lane]
    })
    along += deep + GAP.along
  })
  return { at, sizes, length: along - GAP.along + LANE_PAD }
}

// edges that skip a layer or point back would cross the nodes between: run them beside the column
// an elbow, or the curve that leaves and enters as one: both are led by `axis` and `detour`
const cornered = (arrow: ArrowShape) => arrow.route === 'elbow' || arrow.route === 'curved'

function detours(layers: string[][], at: Map<string, Box>, down: boolean, always = false) {
  const rank = new Map<string, number>()
  layers.forEach((layer, depth) => layer.forEach((id) => rank.set(id, depth)))
  const lanes = { after: 0, before: 0 }
  return (edge: { from: string; to: string }): ArrowShape['detour'] => {
    const span = rank.get(edge.to)! - rank.get(edge.from)!
    if (span === 1) return undefined
    if (span > 1) {
      const from = at.get(edge.from)!
      const to = at.get(edge.to)!
      const fromAt = from.x + from.width / 2
      const toAt = to.x + to.width / 2
      // a wide, shallow elbow leaves through the side of its node, past that layer's siblings
      const sideways =
        Math.abs(toAt - fromAt) >= Math.abs(to.y + to.height / 2 - from.y - from.height / 2)
      const lo = Math.min(fromAt, toAt) - GAP.across / 2
      const hi = Math.max(fromAt, toAt) + GAP.across / 2
      const blocked = layers.slice(rank.get(edge.from)! + 1, rank.get(edge.to)!).some((layer) =>
        layer.some((id) => {
          const box = at.get(id)!
          return box.x + box.width >= lo && box.x <= hi
        }),
      )
      if (!blocked && !sideways && !always) return undefined
    }
    const after = span < 0 || lanes.after <= lanes.before
    const count = after ? ++lanes.after : ++lanes.before
    const side = down ? (after ? 'right' : 'left') : after ? 'bottom' : 'top'
    return { side, offset: 24 + (count - 1) * 22 }
  }
}

export const connector = (id: string, origin: Point, from: string, to: string): ArrowShape => ({
  id,
  type: 'arrow',
  x: origin.x,
  y: origin.y,
  width: 1,
  height: 1,
  color: '#253247',
  points: [
    { x: 0, y: 0 },
    { x: 1, y: 1 },
  ],
  from,
  to,
  route: 'elbow',
})

const BRANCH = ['#bfdbfe', '#bbf7d0', '#fef08a', '#fecdd3', '#e9d5ff', '#fed7aa']
const TOPIC_GAP = { along: 72, across: 18 }

// tall enough for the text at the board's own size, a wide character counting for two
function topicHeight(text: string, width: number, least: number): number {
  const perLine = Math.max(4, Math.floor((width - 28) / 9.5))
  const lines = text.split('\n').reduce((sum, line) => {
    const units = Array.from(line).reduce((n, char) => n + (char.codePointAt(0)! > 255 ? 2 : 1), 0)
    return sum + Math.max(1, Math.ceil(units / perLine))
  }, 0)
  return Math.max(least, lines * 22 + 22)
}

// Where every topic goes, from the top left corner of them all: the branches in `sides`
// to the right of the central topic and to its left, each side a tree on its side.
function mindPlace(
  tree: Tree,
  sides: [string[], string[]],
  box: (node: string) => { width: number; height: number },
): Map<string, Point> {
  const size = (node: string) => ({ across: box(node).height, along: box(node).width })
  const at = new Map<string, Point>([[tree.root, { x: 0, y: 0 }]])
  sides.forEach((side, left) => {
    if (!side.length) return
    const placed = treePlace(
      { root: tree.root, children: new Map(tree.children).set(tree.root, side) },
      size,
      TOPIC_GAP,
    ).at
    const home = placed.get(tree.root)!
    for (const [node, spot] of placed)
      if (node !== tree.root)
        at.set(node, {
          x: left ? box(tree.root).width - spot.y - spot.height : spot.y,
          y: spot.x - home.x,
        })
  })
  const corner = {
    x: Math.min(...[...at.values()].map((point) => point.x)),
    y: Math.min(...[...at.values()].map((point) => point.y)),
  }
  return new Map(
    [...at].map(([node, point]) => [node, { x: point.x - corner.x, y: point.y - corner.y }]),
  )
}

// The central topic in the middle, its branches fanned out to the right and then to the left,
// each in a colour of its own.
function mindMap(spec: DiagramSpec, tree: Tree, origin: Point, id: () => string): Shape[] {
  const main = tree.children.get(tree.root)!
  const branch = new Map<string, number>()
  main.forEach((top, index) => {
    for (let ids = [top]; ids.length; ids = ids.flatMap((node) => tree.children.get(node)!))
      for (const node of ids) branch.set(node, index)
  })
  const made = new Map<string, Shape>()
  for (const node of spec.nodes) {
    const words = node.text
    if (node.id === tree.root) {
      made.set(node.id, {
        id: id(),
        type: 'ellipse',
        x: 0,
        y: 0,
        width: 240,
        height: topicHeight(words, 170, 96),
        color: '#253247',
        textColor: '#ffffff',
        bold: true,
        text: words,
      })
      continue
    }
    const width = main.includes(node.id) ? 180 : 160
    made.set(node.id, {
      ...libraryShape('rounded', id(), {
        x: 0,
        y: 0,
        width,
        height: topicHeight(words, width, main.includes(node.id) ? 56 : 44),
      }),
      color: BRANCH[branch.get(node.id)! % BRANCH.length],
      text: words,
    } as Shape)
  }
  const half = Math.ceil(main.length / 2)
  const at = mindPlace(tree, [main.slice(0, half), main.slice(half)], (node) => made.get(node)!)
  const keys = new Map(spec.nodes.map((node) => [node.id, node.key]))
  const nodes = [...made].map(([node, shape]) => ({
    ...keyed(shape, keys.get(node)),
    x: origin.x + at.get(node)!.x,
    y: origin.y + at.get(node)!.y,
  }))
  const arrows = [...tree.children].flatMap(([from, kids]) =>
    kids.map((to): Shape => {
      const label = spec.edges.find((edge) => edge.from === from && edge.to === to)?.label
      return {
        ...connector(id(), origin, made.get(from)!.id, made.get(to)!.id),
        color: '#64748b',
        strokeWidth: 2,
        ends: 'none',
        axis: 'horizontal',
        ...(label ? { label } : {}),
      }
    }),
  )
  return followConnectors([...arrows, ...nodes])
}

const TIER_PAD = 28
const TIER_GAP = 64
const TIER_ROW = 6

// Every tier a band across the flow, its nodes side by side in the rows given; all the
// bands are as wide as the widest. Boxes are in the coordinates of `place`.
function tierPlace(rows: string[][][], size: (id: string) => { across: number; along: number }) {
  const extent = (ids: string[]) =>
    ids.reduce((sum, node) => sum + size(node).across, (ids.length - 1) * (GAP.across / 2))
  const inner = Math.max(...rows.flat().map(extent))
  const at = new Map<string, Box>()
  let along = 0
  const bands = rows.map((tier) => {
    const top = along
    along += TIER_PAD
    for (const row of tier) {
      const deep = Math.max(...row.map((node) => size(node).along))
      let across = TIER_PAD + (inner - extent(row)) / 2
      for (const node of row) {
        const box = size(node)
        at.set(node, {
          x: across,
          y: along + (deep - box.along) / 2,
          width: box.across,
          height: box.along,
        })
        across += box.across + GAP.across / 2
      }
      along += deep + TIER_PAD
    }
    const band = { x: 0, y: top, width: inner + 2 * TIER_PAD, height: along - top }
    along += TIER_GAP
    return band
  })
  return { at, bands, rows: rows.flat() }
}

// One row of a tier with the nodes that are joined to each other side by side, moved as
// little as that takes: a connector between two that are apart would run behind the others.
function besideMates(ids: string[], edges: readonly { from: string; to: string }[]): string[] {
  const index = new Map(ids.map((node, at) => [node, at]))
  const pairs = edges.flatMap((edge) => {
    const a = index.get(edge.from)
    const b = index.get(edge.to)
    return a === undefined || b === undefined || a === b ? [] : [[a, b]]
  })
  if (!pairs.length || ids.length < 3 || ids.length > TIER_ROW) return ids
  let best = ids.map((_, at) => at)
  let least = Infinity
  const order: number[] = []
  const spot: number[] = []
  const walk = () => {
    if (order.length < ids.length) {
      for (let node = 0; node < ids.length; node++) {
        if (spot[node] !== undefined) continue
        spot[node] = order.length
        order.push(node)
        walk()
        order.pop()
        delete spot[node]
      }
      return
    }
    const cost =
      pairs.reduce((sum, [a, b]) => sum + (Math.abs(spot[a] - spot[b]) - 1) * 100, 0) +
      order.reduce((sum, node, at) => sum + Math.abs(node - at), 0)
    if (cost < least) {
      least = cost
      best = [...order]
    }
  }
  walk()
  return best.map((at) => ids[at])
}

// A tier's nodes in rows of up to six. Nodes joined to each other, directly or through
// others, share a row whenever they fit in one, and sit side by side in it.
function seated(ids: string[], edges: readonly { from: string; to: string }[]): string[][] {
  if (ids.length <= TIER_ROW) return [besideMates(ids, edges)]
  const first = new Map(ids.map((node, at) => [node, at]))
  for (let grew = true; grew;) {
    grew = false
    for (const edge of edges) {
      const a = first.get(edge.from)
      const b = first.get(edge.to)
      if (a === undefined || b === undefined || a === b) continue
      first.set(edge.from, Math.min(a, b)).set(edge.to, Math.min(a, b))
      grew = true
    }
  }
  const sets = new Map<number, string[]>()
  for (const node of ids) sets.set(first.get(node)!, [...(sets.get(first.get(node)!) ?? []), node])
  const rows: string[][] = []
  for (const set of sets.values())
    for (let from = 0; from < set.length; from += TIER_ROW) {
      // a set too big for any row fills rows of its own; the rest go where there is room
      const part = set.slice(from, from + TIER_ROW)
      const row = rows.find((seats) => seats.length + part.length <= TIER_ROW)
      if (row) row.push(...part)
      else rows.push(part)
    }
  return rows.map((row) => besideMates(row, edges))
}

const MAX_LANE = 20000

// How a connector between two nodes in tiers runs: rows next to each other are joined
// through the gap between them; a call that skips a row would cross it, and runs outside
// the frames instead.
function tierRoutes(rows: string[][], at: Map<string, Box>, down: boolean, wide: number) {
  const row = new Map(rows.flatMap((ids, index) => ids.map((node) => [node, index] as const)))
  const detourFor = detours(rows, at, down, true)
  return (edge: { from: string; to: string }): Pick<ArrowShape, 'axis' | 'detour'> => {
    const span = row.get(edge.to)! - row.get(edge.from)!
    const beside = Math.abs(span) > 1 ? detourFor(edge) : undefined
    // the lane is measured from the nodes the call passes, which may end short of the frames
    const passed = rows
      .slice(
        Math.min(row.get(edge.from)!, row.get(edge.to)!) + 1,
        Math.max(row.get(edge.from)!, row.get(edge.to)!),
      )
      .flat()
      .concat(edge.from, edge.to)
      .map((node) => at.get(node)!)
    const far = beside?.side === 'right' || beside?.side === 'bottom'
    const short = far
      ? wide - Math.max(...passed.map((box) => box.x + box.width))
      : Math.min(...passed.map((box) => box.x))
    // a lane further out than a board stores would land inside the frames: join them directly
    const offset = beside ? beside.offset + short : 0
    return {
      ...(span ? { axis: down ? ('vertical' as const) : ('horizontal' as const) } : {}),
      ...(beside && offset <= MAX_LANE ? { detour: { ...beside, offset } } : {}),
    }
  }
}

// A tier's nodes in the order that keeps them near what they are joined to in the tiers before.
function tierOrder(
  tiers: string[][],
  edges: readonly { from: string; to: string }[],
): string[][][] {
  const spot = new Map<string, number>()
  return tiers.map((ids) => {
    const key = (node: string, index: number) => {
      const near = edges.flatMap((edge) => {
        const other = edge.from === node ? edge.to : edge.to === node ? edge.from : undefined
        return other !== undefined && spot.has(other) ? [spot.get(other)!] : []
      })
      return near.length
        ? near.reduce((sum, value) => sum + value, 0) / near.length
        : (index + 0.5) / ids.length
    }
    const ordered = seated(
      ids
        .map((node, index) => ({ node, key: key(node, index) }))
        .sort((a, b) => a.key - b.key)
        .map((item) => item.node),
      edges,
    )
    for (const row of ordered)
      row.forEach((node, index) => spot.set(node, (index + 0.5) / row.length))
    return ordered
  })
}

export function diagramShapes(spec: DiagramSpec, origin: Point, id: () => string): Shape[] {
  const lanes = [...new Map((spec.lanes ?? []).map((lane) => [lane.id, lane])).values()]
  const laneIds = new Map(lanes.map((lane, index) => [lane.id, index]))
  const pooled = lanes.length > 0
  const down = (spec.direction ?? (pooled ? 'right' : 'down')) !== 'right'
  const topics = !pooled && spec.layout === 'mindmap' ? treeOf(spec) : undefined
  if (topics) return mindMap(spec, topics, origin, id)
  const shapeIds = new Map<string, string>()
  const made = new Map(
    spec.nodes.map((node) => {
      const drawn = { ...nodeShape(node.shape, id(), node.text), ...node.size }
      // a table row's lines under its name all show
      const more = node.key ? Math.max(0, node.text.split('\n').length - 2) * LINE_ROOM : 0
      const shape = keyed({ ...drawn, height: drawn.height + more }, node.key)
      shapeIds.set(node.id, shape.id)
      return [node.id, shape]
    }),
  )
  const size = (nodeId: string) => {
    const { width, height } = made.get(nodeId)!
    return down ? { across: width, along: height } : { across: height, along: width }
  }
  // a tier nothing sits in is left out; a node without a known tier stays in the one before it
  const tierIds = new Map((spec.tiers ?? []).map((tier, index) => [tier.id, index]))
  const tierOf = new Map<string, number>()
  if (!pooled && tierIds.size)
    spec.nodes.reduce((last, node) => {
      const tier = tierIds.get(node.tier ?? '') ?? last
      tierOf.set(node.id, tier)
      return tier
    }, 0)
  const used = [...new Set(tierOf.values())].sort((a, b) => a - b)
  if (used.length) {
    const tiers = tierOrder(
      used.map((tier) => spec.nodes.filter((n) => tierOf.get(n.id) === tier).map((n) => n.id)),
      spec.edges,
    )
    const { at, bands, rows } = tierPlace(tiers, size)
    const routeFor = tierRoutes(rows, at, down, bands[0].width)
    const world = (box: Box) => ({
      x: origin.x + (down ? box.x : box.y),
      y: origin.y + (down ? box.y : box.x),
      width: down ? box.width : box.height,
      height: down ? box.height : box.width,
    })
    const frames = bands.map((band, index): Shape => ({
      ...world(band),
      id: id(),
      type: 'frame',
      color: '#ffffff',
      text: spec.tiers![used[index]].label,
    }))
    const nodes = rows.flat().map((node): Shape => {
      const { x, y } = world(at.get(node)!)
      return { ...made.get(node)!, x, y }
    })
    const arrows = spec.edges
      .filter((e) => shapeIds.has(e.from) && shapeIds.has(e.to) && e.from !== e.to)
      .map((edge): Shape => ({
        ...connector(id(), origin, shapeIds.get(edge.from)!, shapeIds.get(edge.to)!),
        ...routeFor(edge),
        ...(edge.label ? { label: edge.label } : {}),
      }))
    return followConnectors([...frames, ...arrows, ...nodes])
  }
  const tree = !pooled && spec.layout === 'tree' ? treeOf(spec) : undefined
  let layers = layerNodes(spec)
  let at: Map<string, Box>
  let start = origin
  let pool: Shape[] = []
  if (pooled) {
    // a node without a known lane stays in the lane of the node before it
    const laneOf = new Map<string, number>()
    spec.nodes.reduce((last, node) => {
      const lane = laneIds.get(node.lane ?? '') ?? last
      laneOf.set(node.id, lane)
      return lane
    }, 0)
    const placed = lanePlace(layers, lanes.length, (nodeId) => laneOf.get(nodeId)!, size)
    at = placed.at
    pool = swimlaneShapes(
      {
        title: spec.title,
        lanes: lanes.map((lane) => lane.label),
        orientation: down ? 'vertical' : 'horizontal',
        origin,
        laneSize: { length: placed.length, thickness: placed.sizes },
      },
      id,
    )
    const first = pool.find((shape) => shape.type === 'lane')!
    start = { x: first.x, y: first.y }
  } else if (tree) ({ at, layers } = treePlace(tree, size))
  else at = place(layers, size)
  const nodes: Shape[] = layers.flat().map((nodeId) => {
    const box = at.get(nodeId)!
    return {
      ...made.get(nodeId)!,
      x: start.x + (down ? box.x : box.y),
      y: start.y + (down ? box.y : box.x),
    }
  })
  const detourFor = detours(layers, at, down)
  const arrows: Shape[] = spec.edges
    .filter((e) => shapeIds.has(e.from) && shapeIds.has(e.to) && e.from !== e.to)
    .map((edge) => ({ edge, detour: detourFor(edge) }))
    .map(({ edge, detour }) => ({
      ...connector(id(), origin, shapeIds.get(edge.from)!, shapeIds.get(edge.to)!),
      ...(pooled || tree ? { axis: down ? ('vertical' as const) : ('horizontal' as const) } : {}),
      ...(detour ? { detour } : {}),
      ...(edge.label ? { label: edge.label } : {}),
    }))
  // arrows first so the nodes are drawn over the line ends
  return followConnectors([...pool, ...arrows, ...nodes])
}

interface Link {
  from: string
  to: string
  arrow: ArrowShape
}

// The frame a box sits in, the smallest when frames are nested.
function frameAt(shapes: readonly Shape[], box: Box): Shape | undefined {
  const x = box.x + box.width / 2
  const y = box.y + box.height / 2
  return shapes
    .filter(
      (frame) =>
        frame.type === 'frame' &&
        !frame.group &&
        x >= frame.x &&
        x <= frame.x + frame.width &&
        y >= frame.y &&
        y <= frame.y + frame.height,
    )
    .sort((a, b) => a.width * a.height - b.width * b.height)[0]
}

// A diagram whose objects all sit in frames that are stacked one after another, each as wide
// as the rest, is an architecture in tiers: laid out again tier by tier, each frame staying
// around its own objects. Frames around a diagram any other way are left to the usual layout.
function tidiedTiers(
  shapes: Shape[],
  members: Map<string, Shape[]>,
  fixed: ReadonlySet<string>,
  linked: Map<string, Box>,
  edges: Link[],
  direction?: Direction,
): Shape[] | undefined {
  const home = new Map<string, Shape>()
  for (const [unit, box] of linked) {
    const frame = frameAt(shapes, box)
    if (!frame) return
    home.set(unit, frame)
  }
  const frames = [...new Set(home.values())]
  if (frames.length < 2) return
  const all = bounds(frames)
  const middles = frames.map((frame) => centerOf(frame))
  const spread = (pick: (point: Point) => number) =>
    Math.max(...middles.map(pick)) - Math.min(...middles.map(pick))
  const stacked = spread((point) => point.y) >= spread((point) => point.x)
  frames.sort((a, b) => (stacked ? a.y - b.y : a.x - b.x))
  const flush = (a: number, b: number) => Math.abs(a - b) < 1
  const banded = frames.every((frame, index) => {
    const before = frames[index - 1]
    return stacked
      ? flush(frame.x, all.x) &&
          flush(frame.width, all.width) &&
          (!before || frame.y >= before.y + before.height)
      : flush(frame.y, all.y) &&
          flush(frame.height, all.height) &&
          (!before || frame.x >= before.x + before.width)
  })
  if (!banded) return
  // a frame around the tiers, or one inside a tier, would be left behind by them
  const nested = shapes.some(
    (shape) =>
      shape.type === 'frame' &&
      !frames.includes(shape) &&
      shape.x < all.x + all.width &&
      all.x < shape.x + shape.width &&
      shape.y < all.y + all.height &&
      all.y < shape.y + shape.height,
  )
  if (nested) return
  // whatever else stands in a tier is seated with it, not left behind when the frame moves
  const boxes = new Map(linked)
  for (const [unit, parts] of members) {
    if (boxes.has(unit) || !parts.every(connectable)) continue
    const box = bounds(parts)
    const frame = frameAt(shapes, box)
    if (!frame || !frames.includes(frame)) continue
    // a locked object cannot be seated again, and its tier cannot move away from it
    if (fixed.has(unit)) return shapes
    boxes.set(unit, box)
    home.set(unit, frame)
  }
  if (frames.some((frame) => frame.locked)) return shapes
  const down = direction ? direction === 'down' : stacked
  const tiers = tierOrder(
    frames.map((frame) =>
      [...boxes.keys()]
        .filter((unit) => home.get(unit) === frame)
        .sort((a, b) =>
          stacked ? boxes.get(a)!.x - boxes.get(b)!.x : boxes.get(a)!.y - boxes.get(b)!.y,
        ),
    ),
    edges,
  )
  const { at, bands, rows } = tierPlace(tiers, (unit) => {
    const box = boxes.get(unit)!
    return down
      ? { across: box.width, along: box.height }
      : { across: box.height, along: box.width }
  })
  const world = (box: Box): Box => ({
    x: all.x + (down ? box.x : box.y),
    y: all.y + (down ? box.y : box.x),
    width: down ? box.width : box.height,
    height: down ? box.height : box.width,
  })
  const band = new Map(frames.map((frame, index) => [frame.id, world(bands[index])]))
  const routeFor = tierRoutes(rows, at, down, bands[0].width)
  const routes = new Map(
    edges
      .filter((edge) => cornered(edge.arrow) && !edge.arrow.locked)
      .map((edge) => [edge.arrow.id, routeFor(edge)]),
  )
  let changed = false
  const next = shapes.map((shape): Shape => {
    const to = band.get(shape.id)
    if (to) {
      const same =
        to.x === shape.x &&
        to.y === shape.y &&
        to.width === shape.width &&
        to.height === shape.height
      if (same) return shape
      changed = true
      return { ...shape, ...to }
    }
    if (shape.type === 'arrow') {
      const route = routes.get(shape.id)
      if (!route) return shape
      const same =
        route.axis === shape.axis &&
        route.detour?.side === shape.detour?.side &&
        route.detour?.offset === shape.detour?.offset
      if (same) return shape
      changed = true
      const { detour: _, axis: __, shift: ___, ...rest } = shape
      return { ...rest, ...route }
    }
    const unit = unitOf(shape)
    const from = boxes.get(unit)
    if (!from) return shape
    const spot = world(at.get(unit)!)
    if (spot.x === from.x && spot.y === from.y) return shape
    changed = true
    return { ...shape, x: shape.x + spot.x - from.x, y: shape.y + spot.y - from.y }
  })
  return changed ? followConnectors(next) : shapes
}

const unitOf = (shape: Shape) => (shape.group ? `g:${shape.group}` : `s:${shape.id}`)

export function relayout(
  shapes: Shape[],
  ids: ReadonlySet<string>,
  direction?: Direction,
): Shape[] {
  return tidied(shapes, ids, direction) ?? shapes
}

/** The diagram laid out again: the list itself when it is tidy already, nothing when no connector joins the objects. */
export function tidied(
  shapes: Shape[],
  ids: ReadonlySet<string>,
  direction?: Direction,
): Shape[] | undefined {
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const members = new Map<string, Shape[]>()
  const fixed = new Set<string>()
  for (const shape of shapes) {
    if (shape.type === 'arrow') continue
    const unit = unitOf(shape)
    members.set(unit, [...(members.get(unit) ?? []), shape])
    if (shape.locked) fixed.add(unit)
  }
  const end = (id?: string) => {
    const shape = id ? byId.get(id) : undefined
    return shape && connectable(shape) && !fixed.has(unitOf(shape)) ? unitOf(shape) : undefined
  }
  let edges = shapes.flatMap((arrow) => {
    if (arrow.type !== 'arrow') return []
    const from = end(arrow.from)
    const to = end(arrow.to)
    return from && to && from !== to ? [{ from, to, arrow }] : []
  })
  const picked = new Set<string>()
  const touched = new Set<string>()
  for (const id of ids) {
    const shape = byId.get(id)
    if (shape?.type === 'arrow') {
      for (const unit of [end(shape.from), end(shape.to)]) if (unit) touched.add(unit)
    } else if (shape) picked.add(unitOf(shape))
  }
  if (picked.size >= 2) edges = edges.filter((edge) => picked.has(edge.from) && picked.has(edge.to))
  else if (ids.size) {
    const reached = new Set([...picked, ...touched])
    for (let grew = true; grew;) {
      grew = false
      for (const edge of edges)
        if (reached.has(edge.from) !== reached.has(edge.to)) {
          reached.add(edge.from).add(edge.to)
          grew = true
        }
    }
    edges = edges.filter((edge) => reached.has(edge.from))
  }
  if (!edges.length) return
  const boxes = new Map<string, Box>()
  for (const edge of edges)
    for (const unit of [edge.from, edge.to])
      if (!boxes.has(unit)) boxes.set(unit, bounds(members.get(unit)!))
  const middle = (unit: string) => {
    const box = boxes.get(unit)!
    return { x: box.x + box.width / 2, y: box.y + box.height / 2 }
  }
  const run = edges.reduce(
    (sum, edge) => ({
      x: sum.x + Math.abs(middle(edge.to).x - middle(edge.from).x),
      y: sum.y + Math.abs(middle(edge.to).y - middle(edge.from).y),
    }),
    { x: 0, y: 0 },
  )
  // a few picked objects are laid out on their own, whatever frames they stand in
  const tiered = picked.size < 2 && tidiedTiers(shapes, members, fixed, boxes, edges, direction)
  if (tiered) return tiered
  // a diagram drawn in the lanes of one pool keeps its lanes and runs the way the pool does
  const homes = new Map([...boxes].map(([unit, box]) => [unit, laneAt(shapes, box)]))
  const pool = [...homes.values()].reduce<string | undefined>(
    (group, lane) => (lane?.group === group ? group : undefined),
    homes.values().next().value?.group,
  )
  const rows = pool ? poolLanes(shapes, pool) : []
  const down = pool ? Boolean(rows[0].vertical) : direction ? direction === 'down' : run.y >= run.x
  const across = (unit: string) => (down ? boxes.get(unit)!.x : boxes.get(unit)!.y)
  const along = (unit: string) => (down ? boxes.get(unit)!.y : boxes.get(unit)!.x)
  // siblings keep their order across the flow; a loop starts at its first object along it
  const units = [...boxes.keys()].sort((a, b) => across(a) - across(b))
  const graph = { nodes: units.map((id) => ({ id })), edges }
  const size = (unit: string) => {
    const box = boxes.get(unit)!
    return down
      ? { across: box.width, along: box.height }
      : { across: box.height, along: box.width }
  }
  // a single root with one parent for every other object is an org chart: laid out as a tree
  const tree = pool ? undefined : treeOf(graph)
  // a tree of plain lines out of both sides of its root is a mind map, and stays one
  const sides =
    tree && !direction && edges.every((edge) => edge.arrow.ends === 'none')
      ? ([false, true] as const).map((left) =>
          tree.children
            .get(tree.root)!
            .filter((kid) => middle(kid).x < middle(tree.root).x === left)
            .sort((a, b) => middle(a).y - middle(b).y),
        )
      : undefined
  // one main branch is drawn to the right alone
  const mind =
    tree &&
    sides &&
    (sides.every((side) => side.length) ||
      (tree.children.get(tree.root)!.length === 1 &&
        edges.every((edge) => edge.arrow.axis === 'horizontal')))
  for (const kids of tree?.children.values() ?? [])
    kids.sort((a, b) => (mind ? middle(a).y - middle(b).y : across(a) - across(b)))
  const axis: ArrowShape['axis'] = mind
    ? 'horizontal'
    : pool || tree
      ? down
        ? 'vertical'
        : 'horizontal'
      : undefined
  let layers = layerNodes(
    graph,
    [...units].sort((a, b) => along(a) - along(b)),
  )
  let at: Map<string, Box>
  let origin: Point = bounds([...boxes.values()])
  const fitted = pool
    ? lanePlace(layers, rows.length, (unit) => rows.indexOf(homes.get(unit)!), size)
    : undefined
  if (fitted) {
    at = fitted.at
    origin = bounds(rows)
  } else if (tree) ({ at, layers } = treePlace(tree, size))
  else at = place(layers, size)
  const spots =
    tree && mind
      ? mindPlace(tree, sides as [string[], string[]], (unit) => boxes.get(unit)!)
      : undefined
  const moves = new Map<string, Point>()
  for (const [unit, box] of boxes) {
    const to = spots ? spots.get(unit)! : at.get(unit)!
    moves.set(unit, {
      x: origin.x + (down || spots ? to.x : to.y) - box.x,
      y: origin.y + (down || spots ? to.y : to.x) - box.y,
    })
  }
  const detourFor = spots ? () => undefined : detours(layers, at, down)
  const lanes = new Map<string, ArrowShape['detour']>()
  for (const edge of edges)
    if (cornered(edge.arrow) && !edge.arrow.locked) lanes.set(edge.arrow.id, detourFor(edge))
  let changed = false
  const next = shapes.map((shape) => {
    if (shape.type === 'arrow' && lanes.has(shape.id)) {
      const detour = lanes.get(shape.id)
      if (
        detour?.side === shape.detour?.side &&
        detour?.offset === shape.detour?.offset &&
        axis === shape.axis
      )
        return shape
      changed = true
      const { detour: _, axis: __, shift: ___, ...rest } = shape
      return { ...rest, ...(axis ? { axis } : {}), ...(detour ? { detour } : {}) }
    }
    // a loose arrow in a group travels with it; attached ones follow their objects
    if (shape.type === 'arrow' && (shape.from || shape.to || shape.locked)) return shape
    const move = moves.get(unitOf(shape))
    if (!move || (!move.x && !move.y)) return shape
    changed = true
    return { ...shape, x: shape.x + move.x, y: shape.y + move.y }
  })
  if (pool && fitted) {
    const sized = sizePool(next, pool, fitted.sizes, fitted.length)
    return sized === next && !changed ? shapes : followConnectors(sized)
  }
  return changed ? followConnectors(next) : shapes
}
