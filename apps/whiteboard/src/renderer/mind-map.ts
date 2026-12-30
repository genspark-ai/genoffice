import {
  MAX_PAGE_OBJECTS,
  type ArrowShape,
  type MindStructure,
  type Point,
  type Shape,
  type TopicPicture,
} from '../shared/board'
import { connectable, followConnectors } from './connectors'
import {
  LIST_INDENT,
  LIST_TRUNK,
  connector,
  inRow,
  placeAmong,
  summarySide,
  tidied,
  topicHeight,
  treeOf,
} from './ai/diagram-layout'
import { bounds, extent } from './geometry'
import { marksWidth, withMarker } from '../shared/mind-markers'
import {
  MAP_THEMES,
  MAP_THEME_NAMES,
  type MapTheme,
  type ThemeColours,
} from '../shared/mind-themes'
import { labelRoom, pictureRoom } from './shape-layout'
import { libraryShape } from './shape-library'

const GAP = { along: 72, across: 18 }
const WORDED = new Set(['rectangle', 'ellipse', 'diamond', 'note', 'text'])
const LOOK = new Set<string>([
  'type',
  'shape',
  'outline',
  'color',
  'font',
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
const middleIn = (shape: Shape, frame: Shape) => {
  const { x, y } = middle(shape)
  return x >= frame.x && x <= frame.x + frame.width && y >= frame.y && y <= frame.y + frame.height
}

const topicIn = (byId: Map<string, Shape>) => (at?: string) => {
  const shape = at ? byId.get(at) : undefined
  return shape && connectable(shape) && !shape.group && !shape.locked ? shape : undefined
}
// every line between two topics, and the topics a set of them joins to the one given
function reach(lines: readonly ArrowShape[], id: string): Set<string> {
  const reached = new Set([id])
  for (let grew = true; grew;) {
    grew = false
    for (const line of lines)
      if (reached.has(line.from!) !== reached.has(line.to!)) {
        reached.add(line.from!).add(line.to!)
        grew = true
      }
  }
  return reached
}

/**
 * The mind map the object is a topic of: the tree its branches make, the lines marked as
 * such. Any other line between topics is a relationship, which a map may have any number of.
 */
export function mindMapOf(shapes: readonly Shape[], id: string): MindMap | undefined {
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const topic = topicIn(byId)
  if (!topic(id)) return
  const joined = shapes.filter(
    (shape): shape is ArrowShape =>
      shape.type === 'arrow' && Boolean(topic(shape.from) && topic(shape.to)),
  )
  const all = joined.filter((line) => line.branch)
  const reached = reach(all, id)
  const lines = all.filter((line) => reached.has(line.from!))
  if (!lines.length) return
  const tree = treeOf({
    nodes: [...reached].map((node) => ({ id: node })),
    edges: lines.map((line) => ({ from: line.from!, to: line.to! })),
  })
  if (!tree) return
  const parent = new Map<string, string>()
  for (const [from, kids] of tree.children) for (const kid of kids) parent.set(kid, from)
  const pinned = shapes.some(
    (shape) =>
      shape.type === 'arrow' &&
      !lines.includes(shape) &&
      // a relationship to another topic of the map moves with it; one out of the map does not
      !(reached.has(shape.from ?? '') && reached.has(shape.to ?? '')) &&
      (shape.from === tree.root || shape.to === tree.root) &&
      byId.has(shape.from ?? '') &&
      byId.has(shape.to ?? ''),
  )
  return { root: tree.root, parent, children: tree.children, lines, pinned }
}

const structureIn = (shapes: readonly Shape[], map: MindMap): MindStructure =>
  shapes.find((shape) => shape.id === map.root)?.structure ?? 'map'

/** The structure of the mind map the object is a topic of. */
export function structureOf(shapes: readonly Shape[], id: string): MindStructure | undefined {
  const map = mindMapOf(shapes, id)
  return map && structureIn(shapes, map)
}

const marked = (shape: Shape): Shape => {
  const kept = shape.folded as Shape[] | undefined
  // what a collapsed topic keeps was a part of its mind map
  const folded = kept?.map((item) =>
    marked(item.type === 'arrow' && item.ends === 'none' ? { ...item, branch: true } : item),
  )
  return folded ? { ...shape, folded } : shape
}

/**
 * The page of a board saved before the branches of a mind map were marked, with them marked:
 * a tree of plain lines with branches on both sides of its root, or a single branch running
 * across, was a mind map, and a line with a head between its topics a relationship.
 */
export function branched(shapes: readonly Shape[]): Shape[] {
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const topic = topicIn(byId)
  const joined = shapes.filter(
    (shape): shape is ArrowShape =>
      shape.type === 'arrow' && Boolean(topic(shape.from) && topic(shape.to)),
  )
  const plain = joined.filter((line) => line.ends === 'none')
  const headed = joined.filter((line) => line.ends !== 'none')
  const seen = new Set<string>()
  const branches = new Set<string>()
  for (const start of plain) {
    if (seen.has(start.from!)) continue
    const reached = reach(plain, start.from!)
    for (const id of reached) seen.add(id)
    const lines = plain.filter((line) => reached.has(line.from!))
    const on = (line: ArrowShape) => reached.has(line.from!) || reached.has(line.to!)
    // a headed line out of the tree into a drawing of headed lines made it part of that
    const leaves = headed.some((line) => {
      if (reached.has(line.from!) === reached.has(line.to!)) return false
      const outer = reached.has(line.from!) ? line.to : line.from
      return headed.some((other) => (other.from === outer || other.to === outer) && !on(other))
    })
    const tree =
      !leaves &&
      treeOf({
        nodes: [...reached].map((node) => ({ id: node })),
        edges: lines.map((line) => ({ from: line.from!, to: line.to! })),
      })
    if (!tree) continue
    const root = byId.get(tree.root)!
    const main = tree.children.get(tree.root)!
    const left = main.filter((kid) => middle(byId.get(kid)!).x < middle(root).x).length
    const both = left > 0 && left < main.length
    const one = main.length === 1 && lines.every((line) => line.axis === 'horizontal')
    if (both || one) for (const line of lines) branches.add(line.id)
  }
  return shapes.map((shape) =>
    marked(branches.has(shape.id) ? ({ ...shape, branch: true } as Shape) : shape),
  )
}

// a branch drawn as another is, between two other topics
function branchLike(sample: ArrowShape, id: string, from: string, to: string): ArrowShape {
  const {
    label: _label,
    labelAt: _labelAt,
    fromAt: _fromAt,
    toAt: _toAt,
    detour: _detour,
    shift: _shift,
    link: _link,
    key: _key,
    table: _table,
    ...plain
  } = sample
  return {
    ...plain,
    id,
    from,
    to,
    x: 0,
    y: 0,
    width: 1,
    height: 1,
    points: [
      { x: 0, y: 0 },
      { x: 1, y: 1 },
    ],
  }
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
  text = '',
): { shapes: Shape[]; topic: string } | undefined {
  const map = mindMapOf(shapes, id)
  if (!map) return
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const under = sibling ? map.parent.get(id) : id
  if (!under) return
  // a collapsed topic opens to take its new subtopic
  if (byId.get(under)!.folded) {
    const opened = withFold(shapes, under, false)
    return opened && withTopic(opened, id, sibling, newId, text)
  }
  const parent = byId.get(under)!
  const center = byId.get(map.root)!
  const kids = map.children.get(under)!.map((kid) => byId.get(kid)!)
  const leftOf = (shape: Shape) => middle(shape).x < middle(center).x
  // a main topic goes to the side with fewer of them; a deeper one stays on its branch's side
  const sides = [kids.filter((kid) => !leftOf(kid)), kids.filter(leftOf)]
  const beside = sibling ? byId.get(id)! : undefined
  // beside the one main topic of a map with a single branch, it starts the other side
  const structure = structureIn(shapes, map)
  const across = structure === 'map' && Boolean(beside) && under === map.root && kids.length === 1
  // where a branch that stays put may already stand on that side, the map is left as it is
  if (across && map.pinned) return
  // a map drawn to one side only goes on that way
  const oneSided = kids.length > 1 && sides.some((side) => !side.length)
  const left = beside
    ? leftOf(beside) !== across
    : under === map.root
      ? structure !== 'map'
        ? structure === 'left'
        : oneSided
          ? sides[1].length > 0
          : sides[1].length < sides[0].length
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
  const like = (
    peer
      ? {
          ...lookOf(peer),
          width: peer.width - marksWidth(peer.marks?.length ?? 0),
          height: Math.max(1, peer.height - pictureRoom(peer.picture).height),
        }
      : above
        ? {
            ...lookOf(above),
            width: Math.min(above.width, 160),
            height: Math.min(above.height, 44),
          }
        : libraryShape('rounded', made, { x: 0, y: 0, width: 180, height: 56 })
  ) as Shape
  // made with its words it is as tall as they need, not as the topic it is made like
  const least = Math.min(like.height, under === map.root ? 56 : 44)
  const base = (text ? { ...like, height: topicHeight(text, like.width, least) } : like) as Shape
  // a main topic takes the next colour of the branches
  const fresh = under === map.root
  const x = left ? parent.x - GAP.along - base.width : parent.x + parent.width + GAP.along
  const below = peers.length
    ? Math.max(...peers.map((peer) => peer.y + peer.height)) + GAP.across
    : middle(parent).y - base.height / 2
  // in a row or a list only the place among the others counts: the layout sets the rest
  const last = (side: (shape: Shape) => number) => Math.max(...kids.map(side))
  const spot = inRow(structure, under === map.root)
    ? {
        x: beside
          ? middle(beside).x + 1 - base.width / 2
          : kids.length
            ? last((kid) => kid.x + kid.width) + GAP.across
            : middle(parent).x - base.width / 2,
        y: beside
          ? middle(beside).y - base.height / 2
          : structure === 'org'
            ? parent.y + parent.height + GAP.along
            : middle(parent).y - base.height / 2,
      }
    : structure === 'tree'
      ? {
          x: beside ? beside.x : parent.x + LIST_INDENT,
          y: beside
            ? middle(beside).y + 1 - base.height / 2
            : (kids.length ? last((kid) => kid.y + kid.height) : parent.y + parent.height) +
              GAP.across,
        }
      : {
          x: beside && !across ? beside.x : x,
          // right after the topic it stands beside: its middle just under that one's
          y: beside ? middle(beside).y + 1 - base.height / 2 : below,
        }
  const topic = {
    ...base,
    ...(fresh
      ? { color: branchColours(shapes, map)[kids.length % branchColours(shapes, map).length] }
      : {}),
    id: made,
    text,
    ...spot,
  } as Shape
  const sample = map.lines.find((line) => line.to === id) ?? map.lines[0]
  const line = branchLike(sample, newId(), under, made)
  const next = followConnectors([...shapes, line, topic])
  return { shapes: tidied(next, new Set([made])) ?? next, topic: made }
}

/**
 * The mind map with a new empty topic between the object and the topic it hangs from: the
 * object and all under it go one level down. Nothing for the central topic, or an object
 * that is no topic of a mind map.
 */
export function withParent(
  shapes: Shape[],
  id: string,
  newId: () => string,
): { shapes: Shape[]; topic: string } | undefined {
  const map = mindMapOf(shapes, id)
  const under = map?.parent.get(id)
  const branch = map?.lines.find((line) => line.to === id)
  if (!map || !under || !branch) return
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const [topic, center] = [byId.get(id)!, byId.get(map.root)!]
  const left = middle(topic).x < middle(center).x
  const made = newId()
  const {
    folded: _folded,
    link: _link,
    key: _key,
    table: _table,
    marks,
    labels: _labels,
    picture,
    ...like
  } = topic
  const parent = {
    ...like,
    id: made,
    width: topic.width - marksWidth(marks?.length ?? 0),
    height: Math.max(1, topic.height - pictureRoom(picture).height),
    ...('text' in topic ? { text: '' } : {}),
  } as Shape
  const step = (left ? -1 : 1) * (topic.width + GAP.along)
  const next = followConnectors([
    ...shapes.map((shape): Shape => {
      if (shape.id === id) return { ...shape, x: shape.x + step }
      if (shape !== branch) return shape
      const { fromAt: _fromAt, toAt: _toAt, detour: _detour, shift: _shift, ...plain } = branch
      return { ...plain, to: made }
    }),
    branchLike(branch, newId(), made, id),
    parent,
  ])
  return { shapes: tidied(next, new Set([made])) ?? next, topic: made }
}

/** A relationship between two topics: a dashed curve with a head, round what is in its way. */
export const relationship = (id: string, from: string, to: string, label?: string): ArrowShape => ({
  ...connector(id, { x: 0, y: 0 }, from, to),
  route: 'curved',
  avoid: true,
  dash: 'dash',
  color: '#64748b',
  strokeWidth: 2,
  ...(label ? { label } : {}),
})

/**
 * The board with a relationship from a topic of a mind map to another object. Nothing when
 * the first is no topic, the other cannot take a line, or a line joins the two already.
 */
export function withRelationship(
  shapes: Shape[],
  from: string,
  to: string,
  newId: () => string,
): { shapes: Shape[]; line: string } | undefined {
  const other = shapes.find((shape) => shape.id === to)
  if (from === to || !other || !connectable(other) || !mindMapOf(shapes, from)) return
  const joined = shapes.some(
    (shape) =>
      shape.type === 'arrow' &&
      ((shape.from === from && shape.to === to) || (shape.from === to && shape.to === from)),
  )
  if (joined) return
  const line = relationship(newId(), from, to)
  return { shapes: followConnectors([...shapes, line]), line: line.id }
}

const SPAN_PAD = 8

/**
 * The topics of one mind map among the objects given, when they are all such topics: what a
 * boundary can be drawn around.
 */
export function topicsOf(shapes: readonly Shape[], ids: readonly string[]): MindMap | undefined {
  const map = ids.length ? mindMapOf(shapes, ids[0]) : undefined
  return map && ids.every((id) => id === map.root || map.parent.has(id)) ? map : undefined
}

/**
 * The board with a frame around the topics given and all under them, named `title`: the
 * boundary of that part of their mind map, or with `summary` its summary, a brace on their
 * outer side with the name beyond it. Nothing when they are not topics of one mind map.
 */
export function withBoundary(
  shapes: Shape[],
  ids: readonly string[],
  newId: () => string,
  title = '',
  summary = false,
): { shapes: Shape[]; frame: string } | undefined {
  const map = topicsOf(shapes, ids)
  if (!map) return
  const held = new Set(ids.flatMap((id) => [id, ...under(map, id)]))
  const box = bounds(
    shapes
      .filter((shape) => held.has(shape.id))
      .map((shape) => ({ ...extent(shape), height: extent(shape).height + labelRoom(shape) })),
  )
  const frame: Shape = {
    id: newId(),
    type: 'frame',
    x: box.x - SPAN_PAD,
    y: box.y - SPAN_PAD,
    width: box.width + SPAN_PAD * 2,
    height: box.height + SPAN_PAD * 2,
    color: '#ffffff',
    text: title,
    ...(summary
      ? {
          summary: summarySide(
            structureIn(shapes, map),
            box,
            shapes.find((shape) => shape.id === map.root)!,
          ),
        }
      : {}),
  }
  // under the topics, so that a click on one still lands on it
  return { shapes: [frame, ...shapes], frame: frame.id }
}

// the board with the topics given changed and their maps laid out again around them
function withTopics(
  shapes: Shape[],
  ids: readonly string[],
  change: (topic: Shape) => Shape,
): Shape[] | undefined {
  // a topic of a mind map, or what was one and still carries them
  const picked = new Set(
    shapes
      .filter(
        (shape) =>
          ids.includes(shape.id) &&
          (mindMapOf(shapes, shape.id) ||
            shape.marks?.length ||
            shape.labels?.length ||
            shape.picture),
      )
      .map((shape) => shape.id),
  )
  let changed = false
  let next = shapes.map((shape) => {
    if (!picked.has(shape.id) || shape.locked) return shape
    const to = change(shape)
    changed ||= to !== shape
    return to
  })
  if (!changed) return
  next = followConnectors(next)
  const roots = new Set([...picked].flatMap((id) => mindMapOf(next, id)?.root ?? []))
  for (const root of roots) next = tidied(next, new Set([root])) ?? next
  return next
}

/**
 * The board with the marker on the topics given, each as much wider as the marker is, or off
 * them when they all carry it. On a topic it takes the place of another of its group.
 * Nothing when none of them is a topic of a mind map.
 */
export function withMark(
  shapes: Shape[],
  ids: readonly string[],
  name: string,
): Shape[] | undefined {
  const topics = shapes.filter((shape) => ids.includes(shape.id))
  const off = topics.length > 0 && topics.every((topic) => topic.marks?.includes(name))
  return withTopics(shapes, ids, (topic) =>
    !off && topic.marks?.includes(name) ? topic : withMarksOn(topic, withMarker(topic.marks, name)),
  )
}

const withMarksOn = (topic: Shape, marks: readonly string[]): Shape => {
  const { marks: _marks, ...plain } = topic
  const width = topic.width + marksWidth(marks.length) - marksWidth(topic.marks?.length ?? 0)
  return { ...plain, width, ...(marks.length ? { marks: [...marks] } : {}) } as Shape
}

/** The board with the topics given carrying these markers and no others, one of a group. */
export function withMarks(
  shapes: Shape[],
  ids: readonly string[],
  names: readonly string[],
): Shape[] | undefined {
  const marks = names.reduce<string[]>(
    (had, name) => (had.includes(name) ? had : withMarker(had, name)),
    [],
  )
  return withTopics(shapes, ids, (topic) =>
    (topic.marks ?? []).join() === marks.join() ? topic : withMarksOn(topic, marks),
  )
}

/** The theme the map is in: the one its central topic and its branch lines are coloured as. */
// the map a theme colours: that of the topic, or a central topic collapsed over all of its own
function themed(shapes: readonly Shape[], id: string): Pick<MindMap, 'root' | 'lines'> | undefined {
  const map = mindMapOf(shapes, id)
  if (map) return map
  const alone = shapes.find((shape) => shape.id === id)
  const central =
    alone &&
    !alone.locked &&
    branchOf(alone).some((line) => line.type === 'arrow' && line.branch && line.from === id)
  return central ? { root: id, lines: [] } : undefined
}

/** Whether the object is a topic of a mind map, a central topic collapsed over the rest too. */
export const isTopic = (shapes: readonly Shape[], id: string): boolean =>
  themed(shapes, id) !== undefined

// what words are drawn in when a topic names no colour for them
const INK = '#253247'

/**
 * Whether the mind map of the topic is in the colours of a theme: its central topic, its
 * lines, and every main topic with a fill in one of the theme's branch colours.
 */
export function wearsTheme(
  shapes: readonly Shape[],
  id: string,
  theme: Omit<ThemeColours, 'branch'> & { branch: readonly string[] },
): boolean {
  const map = themed(shapes, id)
  const center = map && shapes.find((shape) => shape.id === map.root)
  if (!map || !center) return false
  const is = (a: string | undefined, b: string) => a?.toLowerCase() === b.toLowerCase()
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  // what collapsed topics keep is of the map too: its lines, and under a collapsed central
  // topic its main topics
  const keptIn = (topic: Shape): Shape[] =>
    branchOf(topic).flatMap((item) => [item, ...keptIn(item)])
  const kept = [center, ...map.lines.flatMap((line) => byId.get(line.to ?? '') ?? [])].flatMap(
    keptIn,
  )
  const lines = [...map.lines, ...kept.filter((item) => item.type === 'arrow' && item.branch)]
  const main = [
    ...(mindMapOf(shapes, id)?.children.get(map.root) ?? []).map((each) => byId.get(each)!),
    ...branchOf(center).filter((item) =>
      branchOf(center).some(
        (line) =>
          line.type === 'arrow' && line.branch && line.from === map.root && line.to === item.id,
      ),
    ),
  ]
  return (
    is(center.color, theme.center) &&
    (!theme.words || is(center.textColor ?? INK, theme.words)) &&
    lines.every((line) => is(line.color, theme.line)) &&
    main.every((topic) => topic.noFill || theme.branch.some((colour) => is(topic.color, colour)))
  )
}

export function themeOf(shapes: readonly Shape[], id: string): MapTheme | undefined {
  return MAP_THEME_NAMES.find((name) => wearsTheme(shapes, id, MAP_THEMES[name]))
}

/**
 * The colours the mind map of the topic is in, as a theme: its central topic, its lines, and
 * the colours of its main topics in turn. Nothing when it has no main topic with a fill.
 */
export function themeFrom(shapes: readonly Shape[], id: string): ThemeColours | undefined {
  const map = mindMapOf(shapes, id)
  const center = map && shapes.find((shape) => shape.id === map.root)
  if (!map || !center) return
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const branch: string[] = []
  for (const main of map.children.get(map.root) ?? []) {
    const colour = byId.get(main)!.noFill ? undefined : byId.get(main)!.color.toLowerCase()
    if (colour && !branch.includes(colour) && branch.length < 12) branch.push(colour)
  }
  if (!branch.length) return
  return {
    center: center.color.toLowerCase(),
    ...(center.textColor ? { words: center.textColor.toLowerCase() } : {}),
    line: (map.lines[0]?.color ?? MAP_THEMES.classic.line).toLowerCase(),
    branch,
  }
}

/** Whether two themes are the same colours. */
export const sameTheme = (a: ThemeColours, b: ThemeColours): boolean =>
  a.center === b.center &&
  a.words === b.words &&
  a.line === b.line &&
  a.branch.join() === b.branch.join()

// the colours a new main topic takes its own from: those of the map's theme, or with no
// theme those its main topics are in
const branchColours = (shapes: readonly Shape[], map: Pick<MindMap, 'root'>): readonly string[] => {
  const named = themeOf(shapes, map.root)
  if (named) return MAP_THEMES[named].branch
  const own = themeFrom(shapes, map.root)?.branch
  return own ?? MAP_THEMES.classic.branch
}

/**
 * The mind map of the topic in the colours of a theme: its central topic, every branch in the
 * next colour with all its topics, and its lines. A topic without a fill, or locked, keeps its own.
 */
export function withTheme(
  shapes: Shape[],
  id: string,
  name: MapTheme | ThemeColours,
): Shape[] | undefined {
  const map = themed(shapes, id)
  if (!map) return
  const theme: Omit<ThemeColours, 'branch'> & { branch: readonly string[] } =
    typeof name === 'string' ? MAP_THEMES[name] : name
  const children = mindMapOf(shapes, id)?.children
  const colour = new Map<string, string>()
  children?.get(map.root)!.forEach((main, index) => {
    for (let at = [main]; at.length; at = at.flatMap((topic) => children.get(topic) ?? []))
      for (const topic of at) colour.set(topic, theme.branch[index % theme.branch.length])
  })
  const lines = new Set(map.lines.map((line) => line.id))
  let changed = false
  const painted = (shape: Shape, to: { color: string; textColor?: string }): Shape => {
    if (shape.locked) return shape
    const same = to.color === shape.color && (to.textColor ?? shape.textColor) === shape.textColor
    changed ||= !same
    return same ? shape : ({ ...shape, ...to } as Shape)
  }
  // what a collapsed topic keeps: its branch in the topic's colour, or under the central
  // topic each branch in the next
  const kept = (topic: Shape, own?: string): Shape => {
    const inside = branchOf(topic)
    if (!inside.length || topic.locked) return topic
    const under = new Map<string, string[]>()
    for (const line of inside)
      if (line.type === 'arrow' && line.branch && line.from && line.to)
        under.set(line.from, [...(under.get(line.from) ?? []), line.to])
    const colours = new Map<string, string>()
    const spread = (from: string, given?: string) =>
      (under.get(from) ?? []).forEach((kid, index) => {
        const mine = given ?? theme.branch[index % theme.branch.length]
        colours.set(kid, mine)
        spread(kid, mine)
      })
    spread(topic.id, own)
    const before = changed
    const folded = inside.map((item) => {
      const mine = colours.get(item.id)
      const next =
        item.type === 'arrow' && item.branch
          ? painted(item, { color: theme.line })
          : mine && WORDED.has(item.type) && !item.noFill
            ? painted(item, { color: mine })
            : item
      return kept(next, mine)
    })
    return changed === before && folded.every((item, at) => item === inside[at])
      ? topic
      : ({ ...topic, folded } as Shape)
  }
  const next = shapes.map((shape): Shape => {
    if (shape.id === map.root)
      return kept(
        painted(shape, {
          color: theme.center,
          ...(theme.words ? { textColor: theme.words } : {}),
        }),
      )
    if (lines.has(shape.id)) return painted(shape, { color: theme.line })
    const mine = colour.get(shape.id)
    if (!mine) return shape
    return kept(
      WORDED.has(shape.type) && !shape.noFill ? painted(shape, { color: mine }) : shape,
      mine,
    )
  })
  return changed ? next : undefined
}

/** A topic of the kind that takes a picture over its words. */
export const takesPicture = (shape: Shape): boolean => WORDED.has(shape.type)

/**
 * The board with a picture in the topic, or without the one it has: the topic is as much taller
 * as the picture, wide enough for it, and its map makes room.
 */
export function withPicture(
  shapes: Shape[],
  id: string,
  picture?: TopicPicture,
): Shape[] | undefined {
  return withTopics(shapes, [id], (topic) => {
    if (!WORDED.has(topic.type) || (!picture && !topic.picture)) return topic
    const { picture: had, ...plain } = topic
    const same =
      had?.src === picture?.src && had?.width === picture?.width && had?.height === picture?.height
    if (picture && same) return topic
    const [was, room] = [pictureRoom(had), pictureRoom(picture)]
    return {
      ...plain,
      width: Math.max(topic.width, room.width),
      height: Math.max(1, topic.height - was.height + room.height),
      ...(picture ? { picture } : {}),
    } as Shape
  })
}

/** The board with the topics given labelled so, and their maps making room for the labels. */
export function withLabels(
  shapes: Shape[],
  ids: readonly string[],
  labels: readonly string[],
): Shape[] | undefined {
  return withTopics(shapes, ids, (topic) => {
    if ((topic.labels ?? []).join('\n') === labels.join('\n')) return topic
    const { labels: _labels, ...plain } = topic
    return { ...plain, ...(labels.length ? { labels: [...labels] } : {}) } as Shape
  })
}

/**
 * The lines that would become the branches of a mind map if the objects given, a tree of
 * them joined by lines, were made one. Nothing when they are no such tree, or are one already.
 */
function treeLines(shapes: readonly Shape[], ids: ReadonlySet<string>): ArrowShape[] | undefined {
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const topic = topicIn(byId)
  const topics = [...ids].filter((id) => topic(id))
  const lines = shapes.filter(
    (shape): shape is ArrowShape =>
      shape.type === 'arrow' && ids.has(shape.from ?? '') && ids.has(shape.to ?? ''),
  )
  if (topics.length < 2 || lines.length !== topics.length - 1) return
  if (lines.some((line) => !topic(line.from) || !topic(line.to)) || lines.every((l) => l.branch))
    return
  const tree = treeOf({
    nodes: topics.map((id) => ({ id })),
    edges: lines.map((line) => ({ from: line.from!, to: line.to! })),
  })
  return tree ? lines : undefined
}

/** Whether the objects given are a tree of objects and lines that can be made a mind map. */
export const canBeMindMap = (shapes: readonly Shape[], ids: ReadonlySet<string>): boolean =>
  Boolean(treeLines(shapes, ids))

/** The board with the tree of objects given made a mind map: its lines are its branches. */
export function asMindMap(shapes: Shape[], ids: ReadonlySet<string>): Shape[] | undefined {
  const lines = treeLines(shapes, ids)
  if (!lines) return
  const branches = new Set(lines.map((line) => line.id))
  // a line that was one of another mind map's is this one's now
  return shapes.map((shape) =>
    branches.has(shape.id) ? ({ ...shape, branch: true } as Shape) : shape,
  )
}

// The topic an object would hang under one level up or down, and where it would be put.
function levelSpot(shapes: readonly Shape[], map: MindMap, id: string, up: boolean) {
  const from = map.parent.get(id)
  if (!from) return
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const topic = byId.get(id)!
  const center = byId.get(map.root)!
  const leftOf = (shape: Shape) => middle(shape).x < middle(center).x
  const structure = structureIn(shapes, map)
  const among = (under: string) => {
    const place = placeAmong(structure, under === map.root, middle(center))
    return (shape: Shape) => place(middle(shape))
  }
  if (up) {
    const above = map.parent.get(from)
    if (!above) return
    const parent = byId.get(from)!
    // out of the one main topic of a single branch it starts the other side
    const across =
      structure === 'map' && above === map.root && map.children.get(above)!.length === 1
    if (across && map.pinned) return
    if (inRow(structure, above === map.root))
      return {
        under: above,
        x: middle(parent).x + 1 - topic.width / 2,
        y: middle(parent).y - topic.height / 2,
      }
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
  const along = among(from)
  const before = map.children
    .get(from)!
    .map((kid) => byId.get(kid)!)
    .filter(
      (kid) => (structure !== 'map' || leftOf(kid) === leftOf(topic)) && along(kid) < along(topic),
    )
    .sort((a, b) => along(b) - along(a))[0]
  if (!before) return
  const kids = map.children.get(before.id)!.map((kid) => byId.get(kid)!)
  const row = inRow(structure, false)
  return {
    under: before.id,
    x: row && kids.length ? Math.max(...kids.map((kid) => kid.x + kid.width)) : topic.x,
    y: !row && kids.length ? Math.max(...kids.map((kid) => kid.y + kid.height)) : topic.y,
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

/**
 * The mind map the object is a topic of laid out in another structure, its topics in the
 * order they were in. Collapsed topics stay collapsed. Nothing when it is in that structure
 * already or the object is no topic of a mind map.
 */
export function withStructure(
  shapes: Shape[],
  id: string,
  structure: MindStructure,
): Shape[] | undefined {
  const map = mindMapOf(shapes, id)
  const was = map && structureIn(shapes, map)
  if (!map || was === structure) return
  // what a collapsed topic keeps is laid out with the rest, then put away again: it is on
  // the page only meanwhile, so the room on the page does not count
  let next = shapes
  const shut: string[] = []
  for (;;) {
    const open = mindMapOf(next, map.root)
    const topics = open ? [open.root, ...open.parent.keys()] : []
    const folded = next.find((shape) => shape.folded && topics.includes(shape.id))
    if (!folded) break
    const opened = withFold(next, folded.id, false, Infinity)
    if (!opened) return
    next = opened
    shut.push(folded.id)
  }
  next = next.map((shape): Shape => {
    if (shape.id !== map.root) return shape
    const { structure: _structure, ...plain } = shape
    return (structure === 'map' ? plain : { ...plain, structure }) as Shape
  })
  next = tidied(next, new Set([map.root]), undefined, was) ?? next
  for (const topic of shut.reverse()) next = withFold(next, topic, true) ?? next
  return next
}

/** What a collapsed topic keeps: its subtopics and the lines to them, placed from its corner. */
export const branchOf = (shape: Shape): Shape[] => (shape.folded as Shape[] | undefined) ?? []

const topicsIn = (branch: Shape[]): number =>
  branch.reduce((sum, shape) => sum + (connectable(shape) ? 1 + topicsIn(branchOf(shape)) : 0), 0)

/**
 * How many subtopics a topic has under it, all the way down: what a collapsed one keeps, or
 * what collapsing it on its mind map would put away. `left` tells the side they are on.
 */
export function subtopics(
  shapes: readonly Shape[],
  id: string,
): { count: number; left: boolean; below?: number } | undefined {
  const topic = shapes.find((shape) => shape.id === id)
  if (!topic) return
  const map = mindMapOf(shapes, id)
  const structure = map ? structureIn(shapes, map) : (topic.structure ?? 'map')
  // under the topic in an org chart, at the trunk of a list: how far along its lower edge
  const below =
    structure === 'org'
      ? { below: 0.5 }
      : structure === 'tree'
        ? { below: Math.min(1, LIST_TRUNK / topic.width) }
        : {}
  if (topic.folded) {
    const first = branchOf(topic).find((shape) => shape.type !== 'arrow')
    return (
      first && {
        count: topicsIn(branchOf(topic)),
        left: first.x + first.width / 2 < topic.width / 2,
        ...below,
      }
    )
  }
  const count = map ? under(map, id).size : 0
  if (!map || !count) return
  const center = shapes.find((shape) => shape.id === map.root)!
  return { count, left: id !== map.root && middle(topic).x < middle(center).x, ...below }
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
export function withFold(
  shapes: Shape[],
  id: string,
  collapsed: boolean,
  room = MAX_PAGE_OBJECTS,
): Shape[] | undefined {
  const topic = shapes.find((shape) => shape.id === id)
  // a locked topic is left as it is, open or collapsed
  if (!topic || topic.locked || Boolean(topic.folded) === collapsed) return
  let next: Shape[]
  let back: Shape[] = []
  if (collapsed) {
    const map = mindMapOf(shapes, id)
    const topics = map ? under(map, id) : new Set<string>()
    if (!topics.size) return
    // a frame around nothing but topics that go is put away with them
    const framed = new Set(
      shapes.flatMap((frame) => {
        if (frame.type !== 'frame' || frame.group || frame.locked) return []
        const held = shapes.filter((shape) => connectable(shape) && middleIn(shape, frame))
        return held.length && held.every((shape) => topics.has(shape.id)) ? [frame.id] : []
      }),
    )
    const goes = (shape: Shape) =>
      topics.has(shape.id) ||
      framed.has(shape.id) ||
      (shape.type === 'arrow' && (topics.has(shape.from ?? '') || topics.has(shape.to ?? '')))
    const folded = shapes.filter(goes).map((shape) => shifted(shape, -topic.x, -topic.y))
    next = shapes
      .filter((shape) => !goes(shape))
      .map((shape) => (shape === topic ? { ...topic, folded } : shape))
  } else {
    const { folded: _folded, ...open } = topic
    const taken = new Set(shapes.map((shape) => shape.id))
    back = branchOf(topic)
      .filter((shape) => !taken.has(shape.id))
      .map((shape) => shifted(shape, topic.x, topic.y))
    if (shapes.length + back.length > room) return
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
  const done = tidied(next, new Set([id])) ?? next
  const came = new Set(back.filter(connectable).map((shape) => shape.id))
  if (!came.size) return done
  // a frame the topic stood in while collapsed goes on around what it kept
  // as when the map is laid out: a frame with anything but its topics in it is left alone
  const map = mindMapOf(shapes, id)
  const mapped = (shape: Shape) =>
    shape.id === id || shape.id === map?.root || map?.parent.has(shape.id)
  const around = new Set(
    shapes.flatMap((frame) =>
      frame.type === 'frame' &&
      !frame.group &&
      !frame.locked &&
      middleIn(topic, frame) &&
      shapes.every((shape) => !connectable(shape) || !middleIn(shape, frame) || mapped(shape))
        ? [frame.id]
        : [],
    ),
  )
  const box = bounds(done.filter((shape) => came.has(shape.id)))
  return done.map((frame) => {
    if (!around.has(frame.id)) return frame
    const x = Math.min(frame.x, box.x - SPAN_PAD)
    const y = Math.min(frame.y, box.y - SPAN_PAD)
    return {
      ...frame,
      x,
      y,
      width: Math.max(frame.x + frame.width, box.x + box.width + SPAN_PAD) - x,
      height: Math.max(frame.y + frame.height, box.y + box.height + SPAN_PAD) - y,
    }
  })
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

/**
 * A drawing from another app with the branches of its mind maps marked: a tree of three
 * topics or more that spreads out from its root, not all down or all up from it, is read as
 * a mind map, whatever heads its lines carry.
 */
export function asMindMaps(shapes: readonly Shape[]): Shape[] {
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const topic = topicIn(byId)
  const joined = shapes.filter(
    (shape): shape is ArrowShape =>
      shape.type === 'arrow' && Boolean(topic(shape.from) && topic(shape.to)),
  )
  const seen = new Set<string>()
  const branches = new Set<string>()
  for (const start of joined) {
    if (seen.has(start.from!)) continue
    const reached = reach(joined, start.from!)
    for (const id of reached) seen.add(id)
    const lines = joined.filter((line) => reached.has(line.from!))
    const ends = lines.map((line) => [byId.get(line.from!)!, byId.get(line.to!)!])
    // a chart that goes all the way down, or up, from its top is a tree of another kind
    const stacked =
      ends.every(([from, to]) => to.y >= from.y + from.height) ||
      ends.every(([from, to]) => to.y + to.height <= from.y)
    const tree =
      !stacked &&
      reached.size > 2 &&
      treeOf({
        nodes: [...reached].map((node) => ({ id: node })),
        edges: lines.map((line) => ({ from: line.from!, to: line.to! })),
      })
    if (tree) for (const line of lines) branches.add(line.id)
  }
  return branches.size
    ? shapes.map((shape) =>
        branches.has(shape.id) ? ({ ...shape, branch: true } as Shape) : shape,
      )
    : [...shapes]
}

// the frames around nothing but the topics given
const framesOf = (shapes: readonly Shape[], topics: ReadonlySet<string>): string[] =>
  shapes.flatMap((frame) => {
    if (frame.type !== 'frame' || frame.group || frame.locked) return []
    const inside = shapes.filter((each) => connectable(each) && middleIn(each, frame))
    return inside.length && inside.every((each) => topics.has(each.id)) ? [frame.id] : []
  })

/**
 * What the picked objects take along when they are copied: a topic of a mind map all under
 * it, the central topic its whole map, with the lines among those topics and the frames
 * around nothing else.
 */
export function copiedWith(shapes: readonly Shape[], ids: ReadonlySet<string>): Set<string> {
  const topics = new Set<string>()
  for (const id of ids) {
    if (topics.has(id)) continue
    const map = mindMapOf(shapes, id)
    if (map) for (const topic of under(map, id).add(id)) topics.add(topic)
  }
  const all = new Set([...ids, ...topics, ...framesOf(shapes, topics)])
  for (const shape of shapes)
    if (shape.type === 'arrow' && topics.has(shape.from ?? '') && topics.has(shape.to ?? ''))
      all.add(shape.id)
  return all
}

/**
 * The picked objects as they are copied, with all `copiedWith` adds. A branch copied without
 * its central topic goes on in the structure of the map it is from.
 */
export function copyOf(shapes: readonly Shape[], ids: ReadonlySet<string>): Shape[] {
  const all = copiedWith(shapes, ids)
  return shapes
    .filter((shape) => all.has(shape.id))
    .map((shape) => {
      const map = shape.type === 'arrow' ? undefined : mindMapOf(shapes, shape.id)
      const from = map?.parent.get(shape.id)
      const structure = map && structureIn(shapes, map)
      return !from || all.has(from) || !structure || structure === 'map'
        ? shape
        : ({ ...shape, structure } as Shape)
    })
}

/**
 * The board after the picked topics of mind maps are deleted as a mind map deletes them: all
 * under a topic goes with it, with the lines to them and the frames left around nothing, and
 * the map closes up. A central topic stays while a topic not deleted hangs from it, unless
 * it is cut: then its map goes with it, as it was copied. `rest` is what was picked and is no
 * topic of a map, `next` the topic beside the first one deleted. Nothing when no topic of a
 * map was picked.
 */
export function withoutBranches(
  shapes: Shape[],
  ids: ReadonlySet<string>,
  cut = false,
): { shapes: Shape[]; rest: Set<string>; next?: string } | undefined {
  const maps = new Map<string, MindMap | undefined>()
  const mapOf = (id: string) => {
    if (!maps.has(id)) {
      const map = mindMapOf(shapes, id)
      maps.set(id, map)
      if (map) for (const topic of [map.root, ...map.parent.keys()]) maps.set(topic, map)
    }
    return maps.get(id)
  }
  const rest = new Set(ids)
  const gone = new Set<string>()
  const picked: string[] = []
  for (const id of ids) {
    const map = mapOf(id)
    if (!map) continue
    rest.delete(id)
    if (id === map.root && !cut) continue
    if (id !== map.root) picked.push(id)
    for (const topic of under(map, id).add(id)) gone.add(topic)
  }
  if (rest.size === ids.size) return
  for (const id of ids) {
    const map = mapOf(id)
    if (map?.root === id && [...map.parent.keys()].every((topic) => gone.has(topic))) gone.add(id)
  }
  if (!gone.size) return { shapes, rest }
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const first = picked.find((id) => !gone.has(mapOf(id)!.parent.get(id)!))
  const from = first && mapOf(first)!.parent.get(first)!
  // beside it in the order its map is read, and on a map to both sides only the main
  // topics on its side
  const structure = first ? structureIn(shapes, mapOf(first)!) : 'map'
  const place = first
    ? placeAmong(structure, from === mapOf(first)!.root, middle(byId.get(mapOf(first)!.root)!))
    : undefined
  const along = (id: string) => place!(middle(byId.get(id)!))
  const sideOf = (id: string) => middle(byId.get(id)!).x < middle(byId.get(mapOf(id)!.root)!).x
  const beside =
    first &&
    mapOf(first)!
      .children.get(from!)!
      .filter((kid) => !gone.has(kid) && (structure !== 'map' || sideOf(kid) === sideOf(first)))
      .sort((a, b) => Math.abs(along(a) - along(first)) - Math.abs(along(b) - along(first)))[0]
  const topics = new Set(gone)
  for (const frame of framesOf(shapes, topics)) gone.add(frame)
  for (const shape of shapes)
    if (shape.type === 'arrow' && (topics.has(shape.from ?? '') || topics.has(shape.to ?? '')))
      gone.add(shape.id)
  let next = shapes.filter((shape) => !gone.has(shape.id))
  const roots = new Set(picked.map((id) => mapOf(id)!.root).filter((root) => !gone.has(root)))
  for (const root of roots) next = tidied(next, new Set([root])) ?? next
  return { shapes: next, rest, next: beside ?? from }
}

const REACH = 320

/**
 * What a topic of a mind map takes along when it is dragged: all under it and the lines among
 * them, and for the central topic of a timeline or a fishbone, whose lines are drawn where
 * the map stands, the frames around its topics too. Nothing for the central topic of another
 * map, or an object of no map.
 */
export function branchWith(shapes: readonly Shape[], id: string): Set<string> | undefined {
  const map = mindMapOf(shapes, id)
  const structure = map && structureIn(shapes, map)
  const whole = structure === 'timeline' || structure === 'fishbone'
  if (!map || (id === map.root && !whole)) return
  const topics = under(map, id).add(id)
  const all = new Set(id === map.root ? [...topics, ...framesOf(shapes, topics)] : topics)
  for (const shape of shapes)
    if (shape.type === 'arrow' && topics.has(shape.from ?? '') && topics.has(shape.to ?? ''))
      all.add(shape.id)
  return all
}

/**
 * The topic a dragged one would hang from if it were dropped with its middle at `at`: the
 * nearest topic of its map that the point lies outward of, on that topic's side of the central
 * one. Nothing for the central topic, a topic of no map, or a drop too far from the map.
 */
export function dropUnder(shapes: readonly Shape[], id: string, at: Point): string | undefined {
  const map = mindMapOf(shapes, id)
  if (!map || id === map.root) return
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const center = byId.get(map.root)!
  const own = under(map, id).add(id)
  const left = at.x < middle(center).x
  const structure = structureIn(shapes, map)
  const hangs = structure === 'org' || structure === 'tree'
  const all = hangs
    ? bounds(
        [map.root, ...map.parent.keys()]
          .filter((each) => !own.has(each))
          .map((each) => byId.get(each)!),
      )
    : undefined
  let best: { id: string; far: number } | undefined
  const lined = structure === 'timeline' || structure === 'fishbone'
  if (lined) {
    // right of a topic under a main one it hangs from that topic; anywhere else about a
    // main topic and what is under it, from the main topic; failing them from the central one
    const boxOf = (ids: string[]) =>
      bounds(ids.filter((each) => !own.has(each)).map((each) => byId.get(each)!))
    const off = (box: { x: number; y: number; width: number; height: number }) =>
      Math.hypot(
        Math.max(box.x - at.x, 0, at.x - box.x - box.width),
        Math.max(box.y - at.y, 0, at.y - box.y - box.height),
      )
    const near = (ids: string[], far: (id: string) => number, reach: number) =>
      ids
        .filter((each) => !own.has(each) && !byId.get(each)!.locked)
        .map((each) => ({ id: each, far: far(each) }))
        .filter((each) => each.far <= reach)
        .sort((a, b) => a.far - b.far)[0]?.id
    const main = map.children.get(map.root)!
    const deep = [...map.parent.keys()].filter((each) => !main.includes(each))
    // on a topic it is among that topic's own, or under it when that is a main topic: the
    // topics near the place have no say
    const on = [map.root, ...map.parent.keys()].find(
      (each) => !own.has(each) && !off(byId.get(each)!),
    )
    const takes = on && deep.includes(on) ? map.parent.get(on)! : on
    if (takes && !byId.get(takes)!.locked) return takes
    return (
      near(
        deep,
        (each) => {
          const shape = byId.get(each)!
          const out = at.x - shape.x - shape.width
          const span = boxOf([each, ...under(map, each)])
          return out < 0
            ? Infinity
            : // level with the topic counts for more than near it: the lists stand close
              Math.hypot(out, 3 * Math.max(span.y - at.y, 0, at.y - span.y - span.height))
        },
        REACH / 3,
      ) ??
      near(main, (each) => off(boxOf([each, ...under(map, each)])), GAP.along) ??
      (off(boxOf([map.root, ...map.parent.keys()])) <= REACH ? map.root : undefined)
    )
  }
  for (const topic of [map.root, ...map.parent.keys()]) {
    if (own.has(topic)) continue
    const shape = byId.get(topic)!
    if (shape.locked) continue
    const central = topic === map.root
    if (all) {
      // under a topic is below it: within its branch in an org chart, set in past it in a list
      const out = at.y - shape.y - shape.height
      if (out < 0 && !central) continue
      const edge = at.x - byId.get(id)!.width / 2
      if (structure === 'tree' && !central && edge < shape.x + LIST_INDENT / 2) continue
      const span =
        structure === 'tree' || central
          ? all
          : bounds(
              [topic, ...under(map, topic)]
                .filter((each) => !own.has(each))
                .map((each) => byId.get(each)!),
            )
      const beside = Math.max(span.x - at.x, 0, at.x - span.x - span.width)
      const beyond = Math.max(span.y - at.y, 0, at.y - span.y - span.height)
      // a list takes the lowest topic above the place; an org chart the nearest branch
      const far = structure === 'tree' ? Math.max(out, 0) : Math.hypot(Math.max(out, 0), beside)
      if ((structure === 'tree' ? Math.hypot(beside, beyond) : far) > REACH) continue
      if (!best || far < best.far) best = { id: topic, far }
      continue
    }
    if (!central && middle(shape).x < middle(center).x !== left) continue
    const edge = left ? shape.x : shape.x + shape.width
    const out = left ? edge - at.x : at.x - edge
    // beside or behind a topic is not under it; the central one takes what nothing else does
    if (out < 0 && !central) continue
    // as near as the point is to the topic and what already hangs from it
    const span = bounds(
      (central ? [topic] : [topic, ...under(map, topic)])
        .filter((each) => !own.has(each))
        .map((each) => byId.get(each)!),
    )
    const off = Math.max(span.y - at.y, 0, at.y - span.y - span.height)
    const far = Math.hypot(Math.max(out, 0), off)
    if (far <= REACH && (!best || far < best.far)) best = { id: topic, far }
  }
  return best?.id
}

/**
 * The board after a topic of a mind map is dropped with its middle at `at`: it hangs from the
 * topic `dropUnder` names, among that one's subtopics where it was dropped, and all under it
 * goes with it. Nothing when there is no such topic.
 */
export function withDrop(shapes: Shape[], id: string, at: Point): Shape[] | undefined {
  const to = dropUnder(shapes, id, at)
  if (!to) return
  // a collapsed topic opens to take it: it is still the one the topic was dropped on
  const open = shapes.find((shape) => shape.id === to)?.folded
    ? withFold(shapes, to, false)
    : shapes
  const map = open && mindMapOf(open, id)
  if (!open || !map) return
  const byId = new Map(open.map((shape) => [shape.id, shape]))
  const topic = byId.get(id)!
  const parent = byId.get(to)!
  const center = byId.get(map.root)!
  const left = to === map.root ? at.x < middle(center).x : middle(parent).x < middle(center).x
  // among the subtopics as far down the topic it hangs from as it was dropped, or in an org
  // chart as far across it
  const was = shapes.find((shape) => shape.id === to)!
  const structure = structureIn(open, map)
  const row = inRow(structure, to === map.root)
  const x = row
    ? at.x + middle(parent).x - middle(was).x - topic.width / 2
    : left
      ? parent.x - GAP.along - topic.width
      : parent.x + parent.width + GAP.along
  const y =
    structure === 'org'
      ? parent.y + parent.height + GAP.along
      : at.y + middle(parent).y - middle(was).y - topic.height / 2
  return hung(open, map, id, to, { x, y })
}

// the map with a topic at a new place hanging from another of its topics, laid out again
function hung(
  shapes: Shape[],
  map: MindMap,
  id: string,
  to: string,
  at: Point,
): Shape[] | undefined {
  const moved = shapes.map((shape): Shape => {
    if (shape.id === id) return { ...shape, ...at }
    if (shape.type !== 'arrow' || shape.to !== id || !map.lines.includes(shape)) return shape
    const { fromAt: _fromAt, toAt: _toAt, detour: _detour, shift: _shift, ...plain } = shape
    return { ...plain, from: to }
  })
  const next = followConnectors(moved)
  const tidy = tidied(next, new Set([id])) ?? next
  return mindMapOf(tidy, id) ? tidy : undefined
}

/**
 * The board with a topic of a mind map right before or after another topic of the same map,
 * hanging from the topic that one hangs from, and all under it going with it. Nothing when
 * the other is the central topic, the topic itself or one under it.
 */
export function withTopicBeside(
  shapes: Shape[],
  id: string,
  other: string,
  after: boolean,
): Shape[] | undefined {
  const map = mindMapOf(shapes, id)
  const to = map?.parent.get(other)
  if (!map || !to || id === map.root || under(map, id).add(id).has(other)) return
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const [topic, beside] = [byId.get(id)!, byId.get(other)!]
  if (topic.locked) return
  // a step past the other one the way the topics under theirs are read
  const step = after ? 1 : -1
  const row = inRow(structureIn(shapes, map), to === map.root)
  // topics are read by the middle of their box, labels under them and all
  const tall = (shape: Shape) => shape.height + labelRoom(shape)
  return hung(shapes, map, id, to, {
    x: middle(beside).x - topic.width / 2 + (row ? step : 0),
    y: beside.y + (tall(beside) - tall(topic)) / 2 + (row ? 0 : step),
  })
}

/**
 * The board with a topic of a mind map hung from another topic of the same map, after the
 * subtopics that one has, and all under it going with it. Nothing when it hangs there
 * already, or the other is the topic itself or one under it.
 */
export function withTopicUnder(shapes: Shape[], id: string, to: string): Shape[] | undefined {
  const was = mindMapOf(shapes, id)
  if (!was || id === was.root || id === to || was.parent.get(id) === to) return
  if (mindMapOf(shapes, to)?.root !== was.root || under(was, id).has(to)) return
  const open = shapes.find((shape) => shape.id === to)?.folded
    ? withFold(shapes, to, false)
    : shapes
  const map = open && mindMapOf(open, id)
  if (!open || !map) return
  const byId = new Map(open.map((shape) => [shape.id, shape]))
  const [topic, parent, center] = [byId.get(id)!, byId.get(to)!, byId.get(map.root)!]
  const kids = map.children.get(to)!.map((kid) => byId.get(kid)!)
  const structure = structureIn(open, map)
  const row = inRow(structure, to === map.root)
  const left = middle(to === map.root ? topic : parent).x < middle(center).x
  const below = parent.y + parent.height + GAP.along
  const x = row
    ? Math.max(parent.x, ...kids.map((kid) => kid.x + kid.width + GAP.across))
    : left
      ? parent.x - GAP.along - topic.width
      : parent.x + parent.width + GAP.along
  const y = row
    ? structure === 'org'
      ? below
      : (kids[0]?.y ?? below)
    : Math.max(parent.y, ...kids.map((kid) => kid.y + kid.height + GAP.across))
  return hung(open, map, id, to, { x, y })
}

/**
 * The topic an arrow key goes to from a topic of a mind map: away from the central topic to
 * the nearest subtopic, towards it to the topic it hangs from, up or down to the nearest topic
 * above or below at the same depth on that side.
 */
export function neighbour(
  shapes: readonly Shape[],
  id: string,
  key: 'left' | 'right' | 'up' | 'down',
): string | undefined {
  const map = mindMapOf(shapes, id)
  if (!map) return
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const center = byId.get(map.root)!
  const topic = byId.get(id)!
  const leftOf = (shape: Shape) => middle(shape).x < middle(center).x
  const structure = structureIn(shapes, map)
  if (structure === 'timeline' || structure === 'fishbone') {
    // the main topics are walked along the line, what is under one up and down its list
    const kids = map.children.get(id)!.map((kid) => byId.get(kid)!)
    const from = map.parent.get(id)
    const closest = (among: Shape[], side: (shape: Shape) => number) =>
      among.filter((shape) => side(shape) > 0).sort((a, b) => side(a) - side(b))[0]?.id
    if (!from) {
      const first = placeAmong(structure, true, middle(center))
      return key === 'right'
        ? kids.sort((a, b) => first(middle(a)) - first(middle(b)))[0]?.id
        : undefined
    }
    const place = placeAmong(structure, from === map.root, middle(center))
    const beside = (forth: boolean) =>
      closest(
        map.children
          .get(from)!
          .filter((kid) => kid !== id)
          .map((kid) => byId.get(kid)!),
        (kid) => (place(middle(kid)) - place(middle(topic))) * (forth ? 1 : -1),
      )
    const down = key === 'down'
    if (from === map.root) {
      if (key === 'left' || key === 'right')
        return beside(key === 'right') ?? (key === 'left' ? from : undefined)
      return closest(kids, (kid) => (middle(kid).y - middle(topic).y) * (down ? 1 : -1))
    }
    if (key === 'left') return from
    if (key === 'right')
      return closest(kids, (kid) => Math.abs(middle(kid).y - middle(topic).y) + 1)
    const parent = byId.get(from)!
    const back = (middle(parent).y - middle(topic).y) * (down ? 1 : -1) > 0
    return beside(down) ?? (back && map.parent.get(from) === map.root ? from : undefined)
  }
  if (structure === 'org' || structure === 'tree') {
    // an org chart is walked across its rows and up and down its levels; a list up and down
    // its lines, in to the subtopics and back out
    const row = structure === 'org'
    const along = (shape: Shape) => (row ? middle(shape).x : middle(shape).y)
    const first = map.children
      .get(id)!
      .map((kid) => byId.get(kid)!)
      .sort((a, b) => along(a) - along(b))[0]?.id
    if (key === (row ? 'down' : 'right')) return first
    if (key === (row ? 'up' : 'left')) return map.parent.get(id)
    if (id === map.root) return !row && key === 'down' ? first : undefined
    const depthOf = (at: string): number =>
      map.parent.has(at) ? 1 + depthOf(map.parent.get(at)!) : 0
    const forth = key === (row ? 'right' : 'down')
    const peer = [...map.parent.keys()]
      .filter((at) => at !== id && depthOf(at) === depthOf(id))
      .map((at) => byId.get(at)!)
      .filter((shape) => (forth ? along(shape) > along(topic) : along(shape) < along(topic)))
      .sort((a, b) => Math.abs(along(a) - along(topic)) - Math.abs(along(b) - along(topic)))[0]
    return peer?.id ?? (!row && !forth ? map.parent.get(id) : undefined)
  }
  const nearest = (among: string[]) =>
    among
      .map((kid) => byId.get(kid)!)
      .sort(
        (a, b) => Math.abs(middle(a).y - middle(topic).y) - Math.abs(middle(b).y - middle(topic).y),
      )[0]?.id
  if (key === 'left' || key === 'right') {
    const kids = map.children.get(id)!
    if (id === map.root)
      return nearest(kids.filter((kid) => leftOf(byId.get(kid)!) === (key === 'left')))
    return leftOf(topic) === (key === 'left') ? nearest(kids) : map.parent.get(id)
  }
  if (id === map.root) return
  const depth = (at: string): number => (map.parent.has(at) ? 1 + depth(map.parent.get(at)!) : 0)
  const level = depth(id)
  const peers = [...map.parent.keys()]
    .filter((at) => at !== id && depth(at) === level && leftOf(byId.get(at)!) === leftOf(topic))
    .map((at) => byId.get(at)!)
    .filter((shape) =>
      key === 'up' ? middle(shape).y < middle(topic).y : middle(shape).y > middle(topic).y,
    )
    .sort(
      (a, b) => Math.abs(middle(a).y - middle(topic).y) - Math.abs(middle(b).y - middle(topic).y),
    )
  return peers[0]?.id
}
