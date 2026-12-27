import { MAX_PAGE_OBJECTS, type ArrowShape, type Shape } from '../shared/board'
import { connectable, followConnectors } from './connectors'
import { tidied, treeOf } from './ai/diagram-layout'
import { libraryShape } from './shape-library'

const BRANCH = ['#bfdbfe', '#bbf7d0', '#fef08a', '#fecdd3', '#e9d5ff', '#fed7aa']
const GAP = { along: 72, across: 18 }
const WORDED = new Set(['rectangle', 'ellipse', 'diamond', 'note', 'text'])
const LOOK = new Set<string>([
  'type',
  'shape',
  'outline',
  'color',
  'fontSize',
  'roomy',
  'textColor',
  'align',
  'halo',
  'stroke',
  'strokeWidth',
  'noFill',
  'bold',
  'italic',
  'underline',
  'valign',
  'dash',
  'fillOpacity',
  'gradient',
])

interface MindMap {
  root: string
  parent: Map<string, string>
  children: Map<string, string[]>
  lines: ArrowShape[]
  // the central topic is also joined to an object that is no topic: a locked or grouped one
  pinned: boolean
}

const middle = (shape: Shape) => ({
  x: shape.x + shape.width / 2,
  y: shape.y + shape.height / 2,
})

/**
 * The mind map the object is a topic of: a tree of plain lines with branches on both sides of
 * its central topic, or a single branch running across. The rule a re-layout keeps one by.
 */
export function mindMapOf(shapes: readonly Shape[], id: string): MindMap | undefined {
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const topic = (at?: string) => {
    const shape = at ? byId.get(at) : undefined
    return shape && connectable(shape) && !shape.group && !shape.locked ? shape : undefined
  }
  if (!topic(id)) return
  const all = shapes.filter(
    (shape): shape is ArrowShape =>
      shape.type === 'arrow' && Boolean(topic(shape.from) && topic(shape.to)),
  )
  const reached = new Set([id])
  for (let grew = true; grew;) {
    grew = false
    for (const line of all)
      if (reached.has(line.from!) !== reached.has(line.to!)) {
        reached.add(line.from!).add(line.to!)
        grew = true
      }
  }
  const lines = all.filter((line) => reached.has(line.from!))
  if (!lines.length || lines.some((line) => line.ends !== 'none')) return
  const tree = treeOf({
    nodes: [...reached].map((node) => ({ id: node })),
    edges: lines.map((line) => ({ from: line.from!, to: line.to! })),
  })
  if (!tree) return
  const root = byId.get(tree.root)!
  const main = tree.children.get(tree.root)!
  const left = main.filter((kid) => middle(byId.get(kid)!).x < middle(root).x)
  const both = left.length > 0 && left.length < main.length
  const one = main.length === 1 && lines.every((line) => line.axis === 'horizontal')
  if (!both && !one) return
  const parent = new Map<string, string>()
  for (const [from, kids] of tree.children) for (const kid of kids) parent.set(kid, from)
  const pinned = shapes.some(
    (shape) =>
      shape.type === 'arrow' &&
      !lines.includes(shape) &&
      (shape.from === tree.root || shape.to === tree.root) &&
      byId.has(shape.from ?? '') &&
      byId.has(shape.to ?? ''),
  )
  return { root: tree.root, parent, children: tree.children, lines, pinned }
}

/**
 * The mind map with a new empty topic: a subtopic of the object, or with `sibling` a topic
 * beside it under the same parent, right after it. The new topic looks like the topics it
 * joins and the map is laid out again. Nothing when the object is no topic of a mind map, or
 * is the central topic asked for a sibling.
 */
export function withTopic(
  shapes: Shape[],
  id: string,
  sibling: boolean,
  newId: () => string,
): { shapes: Shape[]; topic: string } | undefined {
  const map = mindMapOf(shapes, id)
  if (!map) return
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const under = sibling ? map.parent.get(id) : id
  if (!under) return
  // a collapsed topic opens to take its new subtopic
  if (byId.get(under)!.folded) {
    const opened = withFold(shapes, under, false)
    return opened && withTopic(opened, id, sibling, newId)
  }
  const parent = byId.get(under)!
  const center = byId.get(map.root)!
  const kids = map.children.get(under)!.map((kid) => byId.get(kid)!)
  const leftOf = (shape: Shape) => middle(shape).x < middle(center).x
  // a main topic goes to the side with fewer of them; a deeper one stays on its branch's side
  const sides = [kids.filter((kid) => !leftOf(kid)), kids.filter(leftOf)]
  const beside = sibling ? byId.get(id)! : undefined
  // beside the one main topic of a map with a single branch, it starts the other side
  const across = Boolean(beside) && under === map.root && kids.length === 1
  // where a branch that stays put may already stand on that side, the map is left as it is
  if (across && map.pinned) return
  const left = beside
    ? leftOf(beside) !== across
    : under === map.root
      ? sides[1].length < sides[0].length
      : leftOf(parent)
  const peers = under === map.root ? sides[left ? 1 : 0] : kids
  // a topic is a shape with words: a picture or a drawing among them is not one to copy
  const worded = (shape?: Shape) => (shape && WORDED.has(shape.type) ? shape : undefined)
  const up: Shape[] = []
  for (let at: string | undefined = under; at && at !== map.root; at = map.parent.get(at))
    up.push(byId.get(at)!)
  // the topic it is made like: the one beside it, the nearest of those it joins, or failing
  // them the nearest topic above it on its branch
  const peer = [beside, ...[...peers].reverse(), ...kids].find(worded)
  const above = up.find(worded)
  const made = newId()
  const lookOf = (shape: Shape) =>
    Object.fromEntries(Object.entries(shape).filter(([key]) => LOOK.has(key)))
  const base = (
    peer
      ? { ...lookOf(peer), width: peer.width, height: peer.height }
      : above
        ? {
            ...lookOf(above),
            width: Math.min(above.width, 160),
            height: Math.min(above.height, 44),
          }
        : libraryShape('rounded', made, { x: 0, y: 0, width: 180, height: 56 })
  ) as Shape
  // a main topic takes the next colour of the branches
  const fresh = under === map.root
  const x = left ? parent.x - GAP.along - base.width : parent.x + parent.width + GAP.along
  const below = peers.length
    ? Math.max(...peers.map((peer) => peer.y + peer.height)) + GAP.across
    : middle(parent).y - base.height / 2
  const topic = {
    ...base,
    ...(fresh ? { color: BRANCH[kids.length % BRANCH.length] } : {}),
    id: made,
    text: '',
    x: beside && !across ? beside.x : x,
    // right after the topic it stands beside: its middle just under that one's
    y: beside ? middle(beside).y + 1 - base.height / 2 : below,
  } as Shape
  const sample = map.lines.find((line) => line.to === id) ?? map.lines[0]
  const {
    label: _label,
    labelAt: _labelAt,
    fromAt: _fromAt,
    toAt: _toAt,
    detour: _detour,
    link: _link,
    ...plain
  } = sample
  const line: ArrowShape = {
    ...plain,
    id: newId(),
    from: under,
    to: made,
    x: 0,
    y: 0,
    width: 1,
    height: 1,
    points: [
      { x: 0, y: 0 },
      { x: 1, y: 1 },
    ],
  }
  const next = followConnectors([...shapes, line, topic])
  return { shapes: tidied(next, new Set([made])) ?? next, topic: made }
}

// The topic an object would hang under one level up or down, and where it would be put.
function levelSpot(shapes: readonly Shape[], map: MindMap, id: string, up: boolean) {
  const from = map.parent.get(id)
  if (!from) return
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const topic = byId.get(id)!
  const center = byId.get(map.root)!
  const leftOf = (shape: Shape) => middle(shape).x < middle(center).x
  if (up) {
    const above = map.parent.get(from)
    if (!above) return
    const parent = byId.get(from)!
    // out of the one main topic of a single branch it starts the other side
    const across = above === map.root && map.children.get(above)!.length === 1
    if (across && map.pinned) return
    return {
      under: above,
      x: !across
        ? parent.x
        : leftOf(parent)
          ? center.x + center.width + GAP.along
          : center.x - GAP.along - topic.width,
      y: middle(parent).y + 1 - topic.height / 2,
    }
  }
  const before = map.children
    .get(from)!
    .map((kid) => byId.get(kid)!)
    .filter((kid) => leftOf(kid) === leftOf(topic) && middle(kid).y < middle(topic).y)
    .sort((a, b) => middle(b).y - middle(a).y)[0]
  if (!before) return
  const kids = map.children.get(before.id)!.map((kid) => byId.get(kid)!)
  return {
    under: before.id,
    x: topic.x,
    y: kids.length ? Math.max(...kids.map((kid) => kid.y + kid.height)) : topic.y,
  }
}

/** Whether the topic has a level to go to: one above it, or with `up` false a topic to go under. */
export function hasLevel(shapes: readonly Shape[], id: string, up: boolean): boolean {
  const map = mindMapOf(shapes, id)
  return Boolean(map && levelSpot(shapes, map, id, up))
}

/**
 * The mind map with the topic one level up, right after the topic it was under, or with
 * `up` false one level down, as the last subtopic of the topic above it. Its own subtopics
 * go with it. Nothing when there is no such level: a main topic has none above, the first
 * topic of its parent none to go under.
 */
export function withLevel(shapes: Shape[], id: string, up: boolean): Shape[] | undefined {
  const map = mindMapOf(shapes, id)
  const spot = map && levelSpot(shapes, map, id, up)
  if (!map || !spot) return
  // a collapsed topic opens to take the topic under it
  if (shapes.find((shape) => shape.id === spot.under)?.folded) {
    const opened = withFold(shapes, spot.under, false)
    return opened && withLevel(opened, id, up)
  }
  const moved = shapes.map((shape): Shape => {
    if (shape.id === id) return { ...shape, x: spot.x, y: spot.y }
    if (shape.type !== 'arrow' || shape.to !== id || !map.lines.includes(shape)) return shape
    const { fromAt: _fromAt, toAt: _toAt, detour: _detour, shift: _shift, ...plain } = shape
    return { ...plain, from: spot.under }
  })
  const next = followConnectors(moved)
  const tidy = tidied(next, new Set([id])) ?? next
  return mindMapOf(tidy, id) ? tidy : undefined
}

/** What a collapsed topic keeps: its subtopics and the lines to them, placed from its corner. */
export const branchOf = (shape: Shape): Shape[] => (shape.folded as Shape[] | undefined) ?? []

const topicsIn = (branch: Shape[]): number =>
  branch.reduce(
    (sum, shape) => sum + (shape.type === 'arrow' ? 0 : 1 + topicsIn(branchOf(shape))),
    0,
  )

/**
 * How many subtopics a topic has under it, all the way down: what a collapsed one keeps, or
 * what collapsing it on its mind map would put away. `left` tells the side they are on.
 */
export function subtopics(
  shapes: readonly Shape[],
  id: string,
): { count: number; left: boolean } | undefined {
  const topic = shapes.find((shape) => shape.id === id)
  if (!topic) return
  if (topic.folded) {
    const first = branchOf(topic).find((shape) => shape.type !== 'arrow')
    return (
      first && {
        count: topicsIn(branchOf(topic)),
        left: first.x + first.width / 2 < topic.width / 2,
      }
    )
  }
  const map = mindMapOf(shapes, id)
  const count = map ? under(map, id).size : 0
  if (!map || !count) return
  const center = shapes.find((shape) => shape.id === map.root)!
  return { count, left: id !== map.root && middle(topic).x < middle(center).x }
}

function under(map: MindMap, id: string): Set<string> {
  const all = new Set<string>()
  const queue = [...map.children.get(id)!]
  for (let at = queue.pop(); at !== undefined; at = queue.pop()) {
    all.add(at)
    queue.push(...map.children.get(at)!)
  }
  return all
}

const shifted = (shape: Shape, x: number, y: number): Shape => ({
  ...shape,
  x: shape.x + x,
  y: shape.y + y,
})

/**
 * The board with the topic collapsed: its subtopics and every line to them leave the page and
 * are kept in the topic, and the map closes up. With `collapsed` false they are back beside
 * it and laid out. Only a topic of a mind map with subtopics collapses; a collapsed topic
 * opens wherever it is. Nothing when it is as asked already, or the page has no room.
 */
export function withFold(shapes: Shape[], id: string, collapsed: boolean): Shape[] | undefined {
  const topic = shapes.find((shape) => shape.id === id)
  // a locked topic is left as it is, open or collapsed
  if (!topic || topic.locked || Boolean(topic.folded) === collapsed) return
  let next: Shape[]
  if (collapsed) {
    const map = mindMapOf(shapes, id)
    const topics = map ? under(map, id) : new Set<string>()
    if (!topics.size) return
    const goes = (shape: Shape) =>
      topics.has(shape.id) ||
      (shape.type === 'arrow' && (topics.has(shape.from ?? '') || topics.has(shape.to ?? '')))
    const folded = shapes.filter(goes).map((shape) => shifted(shape, -topic.x, -topic.y))
    next = shapes
      .filter((shape) => !goes(shape))
      .map((shape) => (shape === topic ? { ...topic, folded } : shape))
  } else {
    const { folded: _folded, ...open } = topic
    const taken = new Set(shapes.map((shape) => shape.id))
    const back = branchOf(topic)
      .filter((shape) => !taken.has(shape.id))
      .map((shape) => shifted(shape, topic.x, topic.y))
    if (shapes.length + back.length > MAX_PAGE_OBJECTS) return
    for (const shape of back) taken.add(shape.id)
    next = [...shapes.map((shape) => (shape === topic ? (open as Shape) : shape)), ...back].map(
      (shape) => {
        // a line out of the branch to an object that has gone since ends where it ended
        if (shape.type !== 'arrow' || [shape.from, shape.to].every((end) => !end || taken.has(end)))
          return shape
        const { from, to, fromAt, toAt, ...loose } = shape
        return {
          ...loose,
          ...(from && taken.has(from) ? { from, ...(fromAt ? { fromAt } : {}) } : {}),
          ...(to && taken.has(to) ? { to, ...(toAt ? { toAt } : {}) } : {}),
        }
      },
    )
    next = followConnectors(next)
  }
  return tidied(next, new Set([id])) ?? next
}

const keeps = (branch: Shape[], id: string): boolean =>
  branch.some((shape) => shape.id === id || keeps(branchOf(shape), id))

/** Every object collapsed topics keep, all the way down, placed as its topic keeps it. */
export function kept(shapes: readonly Shape[], reach = false): Shape[] {
  return shapes.flatMap((shape) => {
    // with `reach`, only what can be opened: a locked topic keeps its branch to itself
    const branch = reach && shape.locked ? [] : branchOf(shape)
    return branch.length ? [...branch, ...kept(branch, reach)] : []
  })
}

/** The board with the collapsed topics that keep the object opened, so it is on the page. */
export function revealed(shapes: Shape[], id: string): Shape[] {
  let next = shapes
  for (let tries = MAX_PAGE_OBJECTS; tries > 0; tries--) {
    const shut = next.find((shape) => keeps(branchOf(shape), id))
    const opened = shut && withFold(next, shut.id, false)
    if (!opened) break
    next = opened
  }
  return next
}
