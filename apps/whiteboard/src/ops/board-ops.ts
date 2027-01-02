import { z } from 'zod'
import { MAP_THEMES, MAP_THEME_NAMES, themeColoursSchema } from '../shared/mind-themes'
import {
  ARROW_HEADS,
  MAX_PAGES,
  MAX_TOPIC_PICTURE,
  MIND_STRUCTURES,
  boardFields,
  fontName,
  linkFrom,
  pageLink,
  shapeSchema,
  textOf,
  topicPictureSize,
  withText,
  type ArrowShape,
  type Canvas,
  type Shape,
  withColor,
} from '../shared/board'
import {
  align,
  copyShapes,
  distribute,
  group,
  reorder,
  setLocked,
  ungroup,
  withGroups,
} from '../renderer/arrange'
import { diagramShapes, tidied } from '../renderer/ai/diagram-layout'
import { sequenceShapes } from '../renderer/ai/sequence-layout'
import { bounds } from '../renderer/geometry'
import {
  asMindMap,
  mindMapOf,
  withBoundary,
  withFold,
  withLabels,
  withMarks,
  withPicture,
  withRelationship,
  withStructure,
  withTheme,
  wearsTheme,
  isTopic,
  withTopic,
  withTopicUnder,
  withoutBranches,
} from '../renderer/mind-map'
import {
  arrowThrough,
  centerOf,
  connectable,
  followConnectors,
  routePoints,
} from '../renderer/connectors'
import { libraryEntry, libraryShape, type ShapeName } from '../renderer/shape-library'
import { pivot, rotatable, rotateShapes, turnable, withTurn } from '../renderer/rotate'
import { withStyle } from '../renderer/style'
import { withLink } from '../renderer/link'
import {
  addLane,
  copyOffset,
  isHolder,
  removeWithPools,
  swimlaneShapes,
  withPoolLinks,
  withPools,
} from '../renderer/swimlanes'
import { detectMapping } from '../renderer/table-data/columns'
import { tableShapes, tableSpec } from '../renderer/table-data/diagram'
import { MAX_TABLE_COLUMNS, MAX_TABLE_ROWS } from '../renderer/table-data/rows'
import { pictureSize } from '../shared/picture-size'
import { MARKER_GROUPS, MAX_LABEL, MAX_LABELS, MAX_MARKS } from '../shared/mind-markers'
import { diagramSchema, sequenceSchema } from './diagram-spec'
import { ADD_SHAPES, OP_COLORS, type OpName } from './op-catalog'

export const MAX_OPS = 200
const NO_SHAPES: ReadonlyMap<string, Shape> = new Map()
const MAX_OBJECTS = 5000

const { coordinate, size, color } = boardFields
const key = z.string().min(1).max(100)
const ids = z.union([key, z.array(key).min(1).max(500)]).transform((id) => [id].flat())
const offset = z.number().min(-2e7).max(2e7)
const route = z.enum(['straight', 'elbow', 'curved'])

const look = {
  // '' sets the text in the board's own family again
  font: z.union([fontName, z.literal('')]).optional(),
  fontSize: z.number().min(4).max(200).optional(),
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  underline: z.boolean().optional(),
  valign: z.enum(['top', 'middle', 'bottom']).optional(),
  align: z.enum(['left', 'center', 'right']).optional(),
  textColor: color.optional(),
  stroke: z.union([color, z.literal('none')]).optional(),
  strokeWidth: z.number().min(0.5).max(24).optional(),
  dash: z.enum(['solid', 'dash', 'dot', 'dashDot']).optional(),
  noFill: z.boolean().optional(),
  fillOpacity: z.number().min(0).max(1).optional(),
  ends: z.enum(['none', 'end', 'both']).optional(),
  head: z.enum(['open', ...ARROW_HEADS]).optional(),
  startHead: z.enum(['none', 'open', ...ARROW_HEADS]).optional(),
  endHead: z.enum(['none', 'open', ...ARROW_HEADS]).optional(),
  avoid: z.boolean().optional(),
}
const LOOK = Object.keys(look) as (keyof typeof look)[]
// the kinds one worded shape can be made into another of
const RESHAPES: readonly string[] = ADD_SHAPES.filter((name) => name !== 'frame')
const WORDED = new Set(['note', 'text', 'ellipse', 'diamond', 'comment', 'rectangle'])
const PICTURE = /^data:image\/(png|jpeg|gif|webp);base64,([A-Za-z0-9+/]+={0,2})$/
const isPoolPart = (shape: Shape) => shape.type === 'lane' || shape.type === 'pool'
// the bytes base64 text stands for; none when it is not base64 to its end
function bytesOf(text: string): Uint8Array {
  try {
    return Uint8Array.from(atob(text), (char) => char.charCodeAt(0))
  } catch {
    return new Uint8Array()
  }
}
// the longer side of a picture placed without a size
const PICTURE_SIDE = 400
const MARKERS: readonly string[] = MARKER_GROUPS.flatMap(([, names]) => names)
// where a diagram is put: at a corner given whole, or clear of what the page holds
const corner = { x: coordinate.optional(), y: coordinate.optional() }
const placed = (op: { x?: number; y?: number }) => (op.x === undefined) === (op.y === undefined)

export const opSchema = z.discriminatedUnion('op', [
  z.object({
    op: z.literal('add'),
    shape: z.string().refine((name) => ADD_SHAPES.includes(name)),
    x: coordinate,
    y: coordinate,
    width: size.optional(),
    height: size.optional(),
    text: z.string().max(20000).optional(),
    color: color.optional(),
    id: key.optional(),
  }),
  z
    .object({
      op: z.literal('update'),
      id: ids,
      text: z.string().max(20000).optional(),
      color: color.optional(),
      route: route.optional(),
    })
    .refine((op) => op.text !== undefined || op.color !== undefined || op.route !== undefined),
  z
    .object({
      op: z.literal('move'),
      id: ids,
      x: coordinate.optional(),
      y: coordinate.optional(),
      dx: offset.optional(),
      dy: offset.optional(),
    })
    .refine((op) =>
      op.x !== undefined || op.y !== undefined
        ? op.x !== undefined && op.y !== undefined && op.dx === undefined && op.dy === undefined
        : op.dx !== undefined || op.dy !== undefined,
    ),
  z.object({ op: z.literal('resize'), id: ids, width: size, height: size }),
  z
    .object({
      op: z.literal('rotate'),
      id: ids,
      angle: z.number().min(-360).max(360).optional(),
      by: z.number().min(-360).max(360).optional(),
    })
    .refine((op) => (op.angle === undefined) !== (op.by === undefined)),
  z.object({ op: z.literal('delete'), id: ids }),
  z.object({
    op: z.literal('connect'),
    from: key,
    to: key,
    label: z.string().max(200).optional(),
    route: route.optional(),
    avoid: z.boolean().optional(),
    color: color.optional(),
  }),
  z.object({ op: z.literal('disconnect'), from: key, to: key }),
  z.object({ op: z.literal('lock'), id: ids }),
  z.object({ op: z.literal('unlock'), id: ids }),
  z.object({
    op: z.literal('order'),
    id: ids,
    to: z.enum(['front', 'forward', 'backward', 'back']),
  }),
  z
    .object({ op: z.literal('style'), id: ids, ...look })
    .refine((op) => LOOK.some((key) => op[key] !== undefined)),
  z.object({
    op: z.literal('align'),
    id: ids,
    edge: z.enum(['left', 'center', 'right', 'top', 'middle', 'bottom']),
  }),
  z.object({ op: z.literal('distribute'), id: ids, axis: z.enum(['horizontal', 'vertical']) }),
  z.object({ op: z.literal('group'), id: ids }),
  z.object({ op: z.literal('ungroup'), id: ids }),
  z.object({
    op: z.literal('layout'),
    id: ids.optional(),
    direction: z.enum(['down', 'right']).optional(),
  }),
  z
    .object({ op: z.literal('diagram'), ...corner, ...diagramSchema.shape })
    .refine(placed)
    .refine((op) => new Set(op.nodes.map((node) => node.id)).size === op.nodes.length),
  z.object({ op: z.literal('sequence'), ...corner, ...sequenceSchema.shape }).refine(placed),
  z
    .object({
      op: z.literal('topic'),
      under: key.optional(),
      beside: key.optional(),
      text: z.string().max(20000).optional(),
      id: key.optional(),
    })
    .refine((op) => (op.under === undefined) !== (op.beside === undefined)),
  z.object({ op: z.literal('reparent'), id: key, under: key }),
  z.object({
    op: z.literal('mindmap'),
    id: key,
    structure: z.enum(['map', ...MIND_STRUCTURES]).optional(),
  }),
  z.object({ op: z.literal('structure'), id: key, structure: z.enum(['map', ...MIND_STRUCTURES]) }),
  z.object({
    op: z.literal('theme'),
    id: key,
    theme: z.union([z.enum(MAP_THEME_NAMES), themeColoursSchema]),
  }),
  z.object({
    op: z.literal('mark'),
    id: ids,
    markers: z.array(z.string().refine((name) => MARKERS.includes(name))).max(MAX_MARKS),
  }),
  z.object({
    op: z.literal('label'),
    id: ids,
    labels: z.array(z.string().trim().min(1).max(MAX_LABEL)).max(MAX_LABELS),
  }),
  z.object({ op: z.literal('fold'), id: ids, open: z.boolean().optional() }),
  z.object({ op: z.literal('boundary'), id: ids, title: z.string().trim().max(200).optional() }),
  z.object({ op: z.literal('summary'), id: ids, title: z.string().trim().max(200) }),
  z.object({ op: z.literal('relate'), from: key, to: key, label: z.string().max(200).optional() }),
  z.object({ op: z.literal('copy'), id: ids, dx: offset.optional(), dy: offset.optional() }),
  z
    .object({
      op: z.literal('link'),
      id: ids,
      to: z.string().max(2000).optional(),
      page: z.number().int().min(1).max(MAX_PAGES).optional(),
    })
    .refine((op) => op.to === undefined || op.page === undefined),
  z.object({
    op: z.literal('reshape'),
    id: ids,
    shape: z.string().refine((name) => RESHAPES.includes(name)),
  }),
  z
    .object({
      op: z.literal('picture'),
      src: z.string().max(12_000_000).optional(),
      on: key.optional(),
      x: coordinate.optional(),
      y: coordinate.optional(),
      width: size.optional(),
      height: size.optional(),
      id: key.optional(),
    })
    .refine((op) => (op.width === undefined) === (op.height === undefined))
    // on the board at a place, or in a topic, where none takes the one it has out
    .refine((op) =>
      op.on === undefined
        ? op.src !== undefined && op.x !== undefined && op.y !== undefined
        : op.x === undefined && op.y === undefined && op.id === undefined,
    ),
  z
    .object({
      op: z.literal('pool'),
      ...corner,
      lanes: z.array(z.string().max(200)).min(1).max(20),
      title: z.string().trim().max(200).optional(),
      columns: z.boolean().optional(),
      length: size.optional(),
      names: z.array(key).max(20).optional(),
    })
    .refine(placed),
  z.object({
    op: z.literal('lane'),
    after: key,
    text: z.string().max(200).optional(),
    id: key.optional(),
  }),
  z
    .object({
      op: z.literal('table'),
      ...corner,
      rows: z
        .array(z.array(z.string().max(2000)).max(MAX_TABLE_COLUMNS))
        .min(2)
        .max(MAX_TABLE_ROWS),
    })
    .refine(placed),
])

export type BoardOp = z.infer<typeof opSchema>
export type RejectReason = 'invalid' | 'missing' | 'locked' | 'unsupported' | 'limit'
export interface AppliedOp {
  index: number
  op: OpName
  ids: string[]
}
export interface RejectedOp {
  index: number
  op?: string
  reason: RejectReason
}
export interface OpsResult<T extends Canvas = Canvas> {
  board: T
  applied: AppliedOp[]
  rejected: RejectedOp[]
}

/** The entries that are operations, each with its place in the list; the rest are reported. */
export function parseOps(raw: readonly unknown[]) {
  const ops: { index: number; op: BoardOp }[] = []
  const rejected: RejectedOp[] = []
  raw.forEach((entry, index) => {
    const name = (entry as { op?: unknown } | null)?.op
    const op = typeof name === 'string' ? name.slice(0, 40) : undefined
    const parsed = index < MAX_OPS ? opSchema.safeParse(entry) : undefined
    if (parsed?.success) ops.push({ index, op: parsed.data })
    else rejected.push({ index, op, reason: parsed ? 'invalid' : 'limit' })
  })
  return { ops, rejected }
}

const BASIC = {
  note: { width: 180, height: 150, color: OP_COLORS.yellow },
  text: { width: 270, height: 55, color: OP_COLORS.white },
  frame: { width: 500, height: 300, color: OP_COLORS.white },
  comment: { width: 150, height: 100, color: OP_COLORS.blue },
} as const

function added(op: Extract<BoardOp, { op: 'add' }>, id: string): Shape {
  const basic = Object.hasOwn(BASIC, op.shape) ? BASIC[op.shape as keyof typeof BASIC] : undefined
  const def = basic ?? libraryEntry(op.shape)!
  const box = {
    x: op.x,
    y: op.y,
    width: op.width ?? def.width,
    height: op.height ?? def.height,
  }
  const shape: Shape = basic
    ? { ...box, id, type: op.shape as keyof typeof BASIC, color: basic.color, text: '' }
    : libraryShape(op.shape as ShapeName, id, box)
  return { ...withText(shape, op.text ?? ''), ...(op.color ? { color: op.color } : {}) } as Shape
}

type Outcome = { shapes: Shape[]; ids: string[]; skipped?: RejectReason } | RejectReason

/**
 * Applies the operations in order to a copy of the board. An operation that cannot be
 * applied is reported and the rest still apply; `alias` maps the ids a caller handed
 * out (and the ids `add` names) to object ids.
 */
export function applyOps<T extends Canvas>(
  board: T,
  raw: readonly unknown[],
  options: {
    id: () => string
    alias?: ReadonlyMap<string, string>
    /** the ids of the board's pages in order, for a link to one */
    pages?: readonly string[]
    /** takes each name an "add" gives its object */
    learned?: Map<string, string>
  },
): OpsResult<T> {
  const { ops, rejected } = parseOps(raw)
  const applied: AppliedOp[] = []
  const alias = new Map(options.alias)
  const real = (id: string) => alias.get(id) ?? id
  // the names an operation gives, kept once it is
  let named: [string, string][] = []
  const name = (given: string, id: string) => named.push([given, id])
  let shapes = board.shapes

  // the objects named by `id`, and why some of them are left out
  const pick = (named: string[], usable: (shape: Shape) => RejectReason | undefined) => {
    const byId = new Map(shapes.map((shape) => [shape.id, shape]))
    const found = new Set<string>()
    let skipped: RejectReason | undefined
    for (const id of named.map(real)) {
      const shape = byId.get(id)
      const why = shape ? usable(shape) : 'missing'
      if (why) skipped ??= why
      else found.add(id)
    }
    return { found, skipped }
  }
  const unlocked = (shape: Shape) => (shape.locked ? 'locked' : undefined)
  const change = (
    named: string[],
    usable: (shape: Shape) => RejectReason | undefined,
    each: (shape: Shape) => Shape,
  ): Outcome => {
    const { found, skipped } = pick(named, usable)
    if (!found.size) return skipped ?? 'missing'
    const next = shapes.map((shape) => (found.has(shape.id) ? each(shape) : shape))
    return { shapes: followConnectors(next), ids: [...found], skipped }
  }

  // under what the page holds, where nothing stands yet
  const origin = (op: { x?: number; y?: number }) => {
    if (op.x !== undefined && op.y !== undefined) return { x: op.x, y: op.y }
    if (!shapes.length) return { x: 0, y: 0 }
    const box = bounds(shapes)
    return { x: box.x, y: box.y + box.height + 120 }
  }

  const run = (op: BoardOp): Outcome => {
    switch (op.op) {
      case 'add': {
        if (shapes.length >= MAX_OBJECTS) return 'limit'
        if (op.shape === 'text' && !op.text?.trim()) return 'invalid'
        const id = options.id()
        if (op.id) name(op.id, id)
        return { shapes: [...shapes, added(op, id)], ids: [id] }
      }
      case 'update':
        return change(
          op.id,
          (shape) =>
            unlocked(shape) ??
            (op.color !== undefined ||
            (op.text !== undefined && textOf(shape) !== undefined) ||
            (op.route !== undefined && shape.type === 'arrow')
              ? undefined
              : 'unsupported'),
          (shape) => {
            let next = op.text === undefined ? shape : withText(shape, op.text)
            if (op.color) next = withColor(next, op.color)
            if (op.route && next.type === 'arrow') {
              const turned = (next.route ?? 'straight') !== op.route
              const { axis: _axis, detour: _detour, shift: _shift, avoid, ...rest } = next
              next = {
                ...rest,
                route: op.route,
                ...(avoid && op.route !== 'straight' ? { avoid } : {}),
              }
              if (turned) {
                // nor is the place of the label one on the new path
                delete next.labelAt
                // the points of the old route are not bends of the new one: the line starts
                // again from its two ends, as the route buttons do. Attached ends are routed
                // with their objects; a free line between its own ends.
                const ends = [next.points[0], next.points[next.points.length - 1]].map((p) => ({
                  x: next.x + p.x,
                  y: next.y + p.y,
                }))
                const straight = arrowThrough(next, ends)
                next =
                  op.route === 'straight' || next.from || next.to
                    ? straight
                    : arrowThrough(straight, routePoints(straight, NO_SHAPES))
              }
            }
            return next
          },
        )
      case 'move': {
        const { found, skipped } = pick(
          op.id,
          (shape) =>
            unlocked(shape) ??
            (shape.type === 'arrow' && (shape.from || shape.to) ? 'unsupported' : undefined),
        )
        if (!found.size) return skipped ?? 'missing'
        const shift = new Map<string, { dx: number; dy: number }>()
        for (const shape of shapes) {
          if (!found.has(shape.id)) continue
          const by =
            op.x !== undefined && op.y !== undefined
              ? { dx: op.x - shape.x, dy: op.y - shape.y }
              : { dx: op.dx ?? 0, dy: op.dy ?? 0 }
          const unit =
            shape.type === 'lane' || shape.type === 'pool' || isHolder(shape)
              ? withPools(shapes, new Set([shape.id]))
              : [shape.id]
          for (const id of unit) if (!shift.has(id)) shift.set(id, by)
        }
        const next = shapes.map((shape) => {
          const by = shift.get(shape.id)
          return by && !shape.locked ? { ...shape, x: shape.x + by.dx, y: shape.y + by.dy } : shape
        })
        return { shapes: followConnectors(next), ids: [...found], skipped }
      }
      case 'resize':
        return change(
          op.id,
          (shape) =>
            unlocked(shape) ??
            (['arrow', 'pen', 'lane', 'pool'].includes(shape.type) ? 'unsupported' : undefined),
          (shape) => ({ ...shape, width: op.width, height: op.height }),
        )
      case 'rotate': {
        const by = op.by
        const { found: named, skipped } = pick(
          op.id,
          (shape) =>
            unlocked(shape) ??
            ((by === undefined ? rotatable(shape) : turnable([shape])) ? undefined : 'unsupported'),
        )
        if (!named.size) return skipped ?? 'missing'
        if (by === undefined) {
          const next = shapes.map((shape) =>
            named.has(shape.id) ? withTurn(shape, op.angle!) : shape,
          )
          return { shapes: followConnectors(next), ids: [...named], skipped }
        }
        // a group turns whole, as it does on the board
        const found = withGroups(shapes, named)
        const turning = shapes.filter((shape) => found.has(shape.id))
        const next = rotateShapes(shapes, found, by, pivot(turning))
        if (next === shapes) return skipped ?? 'unsupported'
        return { shapes: followConnectors(next), ids: [...found], skipped }
      }
      case 'delete': {
        const { found, skipped } = pick(op.id, unlocked)
        if (!found.size) return skipped ?? 'missing'
        // a topic of a mind map goes with all under it, as it does on the board
        const maps = withoutBranches(shapes, found)
        const left = maps ? maps.shapes : shapes
        const next = followConnectors(removeWithPools(left, maps ? maps.rest : found))
        const kept = new Set(next.map((shape) => shape.id))
        return {
          shapes: next,
          ids: shapes.filter((shape) => !kept.has(shape.id)).map((shape) => shape.id),
          skipped,
        }
      }
      case 'connect': {
        const [from, to] = [real(op.from), real(op.to)]
        const ends = pick([from, to], (shape) => (connectable(shape) ? undefined : 'unsupported'))
        if (ends.skipped) return ends.skipped
        if (from === to) return 'invalid'
        if (shapes.length >= MAX_OBJECTS) return 'limit'
        const byId = new Map(shapes.map((shape) => [shape.id, shape]))
        const id = options.id()
        const arrow = arrowThrough(
          {
            id,
            type: 'arrow',
            color: op.color ?? OP_COLORS.ink,
            x: 0,
            y: 0,
            width: 1,
            height: 1,
            points: [],
            from,
            to,
            ...(op.route ? { route: op.route } : {}),
            ...(op.avoid && op.route && op.route !== 'straight' ? { avoid: true } : {}),
            ...(op.label ? { label: op.label } : {}),
          },
          [centerOf(byId.get(from)!), centerOf(byId.get(to)!)],
        )
        return { shapes: followConnectors([...shapes, arrow]), ids: [id] }
      }
      case 'disconnect': {
        const [a, b] = [real(op.from), real(op.to)]
        const between = (shape: Shape): shape is ArrowShape =>
          shape.type === 'arrow' &&
          ((shape.from === a && shape.to === b) || (shape.from === b && shape.to === a))
        const links = shapes.filter(between)
        if (!links.length) return 'missing'
        const gone = new Set(links.filter((link) => !link.locked).map((link) => link.id))
        if (!gone.size) return 'locked'
        return {
          shapes: shapes.filter((shape) => !gone.has(shape.id)),
          ids: [...gone],
          skipped: gone.size < links.length ? 'locked' : undefined,
        }
      }
      case 'lock':
      case 'unlock': {
        const { found, skipped } = pick(op.id, () => undefined)
        if (!found.size) return skipped ?? 'missing'
        return { shapes: setLocked(shapes, found, op.op === 'lock'), ids: [...found], skipped }
      }
      case 'order': {
        const { found, skipped } = pick(op.id, () => undefined)
        if (!found.size) return skipped ?? 'missing'
        return { shapes: reorder(shapes, found, op.to), ids: [...found], skipped }
      }
      case 'style': {
        const { op: _op, id: _id, ...patch } = op
        return change(
          op.id,
          (shape) => unlocked(shape) ?? (withStyle(shape, patch) ? undefined : 'unsupported'),
          (shape) => withStyle(shape, patch)!,
        )
      }
      case 'align':
      case 'distribute':
      case 'group':
      case 'ungroup': {
        const { found: named, skipped } = pick(op.id, unlocked)
        if (!named.size) return skipped ?? 'missing'
        // a group is lined up, spaced, joined and dissolved whole, as it is on the board
        const found = withGroups(shapes, named)
        const next =
          op.op === 'align'
            ? align(shapes, found, op.edge)
            : op.op === 'distribute'
              ? distribute(shapes, found, op.axis)
              : op.op === 'group'
                ? group(shapes, found, options.id())
                : ungroup(shapes, found)
        // too few objects to line up, space out or put together, or no group to dissolve
        if (next === shapes) return skipped ?? 'unsupported'
        return { shapes: followConnectors(next), ids: [...found], skipped }
      }
      case 'layout': {
        const { found, skipped } = op.id
          ? pick(op.id, () => undefined)
          : { found: new Set<string>() }
        if (op.id && !found.size) return skipped ?? 'missing'
        const next = tidied(shapes, found, op.direction)
        // nothing here is joined by connectors
        if (!next) return 'unsupported'
        const moved = next.filter((shape, at) => shape !== shapes[at]).map((shape) => shape.id)
        return { shapes: next, ids: moved, skipped }
      }
      case 'diagram':
      case 'sequence': {
        const made: string[] = []
        const id = () => {
          made.push(options.id())
          return made[made.length - 1]
        }
        const at = origin(op)
        let drawn: Shape[]
        if (op.op === 'diagram') {
          const { op: _op, x: _x, y: _y, ...spec } = op
          const names = new Set(spec.nodes.map((node) => node.id))
          if (spec.edges.some((edge) => !names.has(edge.from) || !names.has(edge.to)))
            return 'invalid'
          drawn = diagramShapes(spec, at, id)
          // the first ids a diagram takes are its nodes', in their order
          spec.nodes.forEach((node, index) => name(node.id, made[index]))
        } else {
          const { op: _op, x: _x, y: _y, ...spec } = op
          const names = new Set(spec.participants.map((part) => part.id))
          if (spec.messages.some((line) => !names.has(line.from) || !names.has(line.to)))
            return 'invalid'
          drawn = sequenceShapes(spec, at, id)
        }
        if (shapes.length + drawn.length > MAX_OBJECTS) return 'limit'
        return { shapes: [...shapes, ...drawn], ids: drawn.map((shape) => shape.id) }
      }
      case 'topic': {
        if (shapes.length + 2 > MAX_OBJECTS) return 'limit'
        const at = real(op.under ?? op.beside!)
        if (!shapes.some((shape) => shape.id === at)) return 'missing'
        const grown = withTopic(shapes, at, op.beside !== undefined, options.id, op.text)
        if (!grown) return 'unsupported'
        // a collapsed topic opened to take it, and what it held is on the page again
        if (grown.shapes.length > MAX_OBJECTS) return 'limit'
        if (op.id) name(op.id, grown.topic)
        return { shapes: grown.shapes, ids: [grown.topic] }
      }
      case 'reparent': {
        const [id, to] = [real(op.id), real(op.under)]
        const ends = pick([id, to], unlocked)
        if (ends.skipped) return ends.skipped
        const next = withTopicUnder(shapes, id, to)
        if (next && next.length > MAX_OBJECTS) return 'limit'
        return next ? { shapes: next, ids: [id] } : 'unsupported'
      }
      case 'mindmap': {
        const id = real(op.id)
        if (!shapes.some((shape) => shape.id === id)) return 'missing'
        // every object a line joins to this one, however far
        const tree = new Set([id])
        for (let grew = true; grew;) {
          grew = false
          for (const shape of shapes) {
            if (shape.type !== 'arrow' || !shape.from || !shape.to) continue
            if (tree.has(shape.from) === tree.has(shape.to)) continue
            tree.add(shape.from).add(shape.to)
            grew = true
          }
        }
        const marked = asMindMap(shapes, tree)
        const map = marked && mindMapOf(marked, id)
        if (!marked || !map) return 'unsupported'
        const tidy = tidied(marked, new Set([map.root])) ?? marked
        const next = (op.structure && withStructure(tidy, map.root, op.structure)) || tidy
        return { shapes: next, ids: [map.root, ...map.parent.keys()] }
      }
      case 'structure': {
        const id = real(op.id)
        if (!shapes.some((shape) => shape.id === id)) return 'missing'
        const next = withStructure(shapes, id, op.structure)
        return next ? { shapes: next, ids: [mindMapOf(next, id)!.root] } : 'unsupported'
      }
      case 'theme': {
        const id = real(op.id)
        const on = shapes.find((shape) => shape.id === id)
        if (!on) return 'missing'
        if (on.locked) return 'locked'
        const next = withTheme(shapes, id, op.theme)
        const root = mindMapOf(shapes, id)?.root ?? id
        if (next) return { shapes: next, ids: [root] }
        // a map in those colours already is left as it is; one kept from them is locked
        const theme = typeof op.theme === 'string' ? MAP_THEMES[op.theme] : op.theme
        if (wearsTheme(shapes, id, theme)) return { shapes, ids: [root] }
        return isTopic(shapes, id) ? 'locked' : 'unsupported'
      }
      case 'mark':
      case 'label':
      case 'fold': {
        const { found, skipped } = pick(op.id, unlocked)
        if (!found.size) return skipped ?? 'missing'
        if (op.op === 'fold') {
          // one folded inside another that folds is put away with it
          let next = shapes
          const done: string[] = []
          for (const id of found) {
            const folded = withFold(next, id, !op.open, MAX_OBJECTS)
            if (!folded) continue
            next = folded
            done.push(id)
          }
          const kept = new Set(next.map((shape) => shape.id))
          const ids = done.filter((id) => kept.has(id))
          return ids.length ? { shapes: next, ids, skipped } : (skipped ?? 'unsupported')
        }
        const next =
          op.op === 'mark'
            ? withMarks(shapes, [...found], op.markers)
            : withLabels(shapes, [...found], op.labels)
        return next ? { shapes: next, ids: [...found], skipped } : (skipped ?? 'unsupported')
      }
      case 'boundary':
      case 'summary': {
        const { found, skipped } = pick(op.id, () => undefined)
        if (skipped) return skipped
        if (shapes.length >= MAX_OBJECTS) return 'limit'
        const framed = withBoundary(
          shapes,
          [...found],
          options.id,
          op.title ?? '',
          op.op === 'summary',
        )
        return framed ? { shapes: framed.shapes, ids: [framed.frame] } : 'unsupported'
      }
      case 'copy': {
        const { found, skipped } = pick(op.id, () => undefined)
        if (!found.size) return skipped ?? 'missing'
        // a lane goes with its pool, and a line with the objects it joins
        const scope = withPoolLinks(shapes, found)
        const items = shapes.filter(
          (shape) =>
            scope.has(shape.id) ||
            (shape.type === 'arrow' &&
              Boolean(shape.from && shape.to) &&
              scope.has(shape.from!) &&
              scope.has(shape.to!)),
        )
        if (shapes.length + items.length > MAX_OBJECTS) return 'limit'
        const by =
          op.dx === undefined && op.dy === undefined
            ? copyOffset(shapes, items)
            : { x: op.dx ?? 0, y: op.dy ?? 0 }
        const copies = copyShapes(items, by, options.id).map((copy) => {
          const { locked: _locked, ...free } = copy
          return free as Shape
        })
        return {
          shapes: followConnectors([...shapes, ...copies]),
          ids: copies.map((copy) => copy.id),
          skipped,
        }
      }
      case 'link': {
        const { found, skipped } = pick(op.id, unlocked)
        if (!found.size) return skipped ?? 'missing'
        const page = op.page === undefined ? undefined : options.pages?.[op.page - 1]
        if (op.page !== undefined && !page) return options.pages ? 'missing' : 'unsupported'
        const link = page ? pageLink(page) : op.to?.trim() ? linkFrom(op.to) : undefined
        if (op.to?.trim() && !link) return 'invalid'
        const next = withLink(shapes, found, link)
        return next === shapes
          ? (skipped ?? 'unsupported')
          : { shapes: next, ids: [...found], skipped }
      }
      case 'reshape':
        return change(
          op.id,
          (shape) => unlocked(shape) ?? (WORDED.has(shape.type) ? undefined : 'unsupported'),
          (shape) => {
            const made = added(
              { op: 'add', shape: op.shape, x: shape.x, y: shape.y, text: textOf(shape) ?? '' },
              shape.id,
            )
            // what the shape was drawn as goes; where it is, what it says and how it looks stay
            const {
              type: _type,
              shape: _shape,
              outline: _outline,
              holds: _holds,
              text: _text,
              ...kept
            } = shape as Shape & {
              shape?: string
              outline?: unknown
              holds?: boolean
              text?: string
            }
            const { color: _color, width: _width, height: _height, ...kind } = made
            return { ...kept, ...kind } as Shape
          },
        )
      case 'picture': {
        if (op.on !== undefined && op.src === undefined) {
          const on = pick([real(op.on)], unlocked)
          if (on.skipped) return on.skipped
          const next = withPicture(shapes, real(op.on))
          return next ? { shapes: next, ids: [real(op.on)] } : 'unsupported'
        }
        if (op.on === undefined && shapes.length >= MAX_OBJECTS) return 'limit'
        const held = PICTURE.exec(op.src!)
        // the size is in the head of the file, after what a camera wrote about the shot
        // padded or not, base64 never ends one character into a group of four
        const whole = held && held[2].replace(/=+$/, '').length % 4 !== 1
        const read = whole && pictureSize(bytesOf(held[2].slice(0, 400_000)))
        if (!held || !read || read.kind !== held[1]) return 'invalid'
        if (op.on !== undefined) {
          const on = pick([real(op.on)], unlocked)
          if (on.skipped) return on.skipped
          if (op.src!.length > MAX_TOPIC_PICTURE) return 'limit'
          const sized = topicPictureSize(op.width ?? read.width, op.height ?? read.height)
          const next = withPicture(shapes, real(op.on), { src: op.src!, ...sized })
          return next ? { shapes: next, ids: [real(op.on)] } : 'unsupported'
        }
        const scale = Math.min(1, PICTURE_SIDE / Math.max(read.width, read.height))
        const id = options.id()
        if (op.id) name(op.id, id)
        const shape: Shape = {
          id,
          type: 'image',
          color: '#ffffff',
          x: op.x!,
          y: op.y!,
          width: op.width ?? Math.max(1, Math.round(read.width * scale)),
          height: op.height ?? Math.max(1, Math.round(read.height * scale)),
          src: op.src!,
        }
        return { shapes: [...shapes, shape], ids: [id] }
      }
      case 'pool': {
        if (shapes.length + op.lanes.length + (op.title ? 1 : 0) > MAX_OBJECTS) return 'limit'
        const drawn = swimlaneShapes(
          {
            lanes: op.lanes,
            orientation: op.columns ? 'vertical' : 'horizontal',
            origin: origin(op),
            ...(op.title ? { title: op.title } : {}),
            ...(op.length
              ? { laneSize: { length: op.length, thickness: op.columns ? 260 : 150 } }
              : {}),
          },
          options.id,
        )
        const lanes = drawn.filter((shape) => shape.type === 'lane')
        op.names?.forEach((given, index) => lanes[index] && name(given, lanes[index].id))
        // behind what stands where it is drawn
        return { shapes: [...drawn, ...shapes], ids: lanes.map((lane) => lane.id) }
      }
      case 'lane': {
        if (shapes.length >= MAX_OBJECTS) return 'limit'
        const after = shapes.find((shape) => shape.id === real(op.after))
        if (!after) return 'missing'
        if (after.type !== 'lane' || !after.group) return 'unsupported'
        // the lanes of the pool and its title all make room for the new one
        const pool = shapes.filter((shape) => shape.group === after.group && isPoolPart(shape))
        if (pool.some((shape) => shape.locked)) return 'locked'
        const id = options.id()
        if (op.id) name(op.id, id)
        return {
          shapes: followConnectors(addLane(shapes, after.group, after.id, id, op.text ?? '')),
          ids: [id],
        }
      }
      case 'table': {
        const wide = Math.max(...op.rows.map((row) => row.length))
        if (wide < 2) return 'invalid'
        const rows = op.rows.map((row) => Array.from({ length: wide }, (_, at) => row[at] ?? ''))
        const { spec } = tableSpec(rows, detectMapping(rows))
        if (!spec.nodes.length) return 'unsupported'
        const drawn = tableShapes(spec, origin(op), options.id)
        if (shapes.length + drawn.length > MAX_OBJECTS) return 'limit'
        return { shapes: [...shapes, ...drawn], ids: drawn.map((shape) => shape.id) }
      }
      case 'relate': {
        const [from, to] = [real(op.from), real(op.to)]
        const ends = pick([from, to], () => undefined)
        if (ends.skipped) return ends.skipped
        if (shapes.length >= MAX_OBJECTS) return 'limit'
        const joined = withRelationship(shapes, from, to, options.id)
        if (!joined) return 'unsupported'
        const label = op.label
        return {
          shapes: label
            ? joined.shapes.map((shape) =>
                shape.id === joined.line ? ({ ...shape, label } as Shape) : shape,
              )
            : joined.shapes,
          ids: [joined.line],
        }
      }
    }
  }

  for (const { index, op } of ops) {
    const before = new Set(shapes)
    named = []
    let outcome = run(op)
    // a change that leaves the board model (a size or position out of range) is not kept
    if (
      typeof outcome !== 'string' &&
      outcome.shapes.some((shape) => !before.has(shape) && !shapeSchema.safeParse(shape).success)
    )
      outcome = 'invalid'
    if (typeof outcome === 'string') {
      rejected.push({ index, op: op.op, reason: outcome })
      continue
    }
    shapes = outcome.shapes
    for (const [given, id] of named) {
      alias.set(given, id)
      options.learned?.set(given, id)
    }
    applied.push({ index, op: op.op, ids: outcome.ids })
    if (outcome.skipped) rejected.push({ index, op: op.op, reason: outcome.skipped })
  }
  rejected.sort((a, b) => a.index - b.index)
  return { board: shapes === board.shapes ? board : { ...board, shapes }, applied, rejected }
}

/** How many objects each kind of operation in the list names, in the order they first appear. */
export function summarizeOps(raw: readonly unknown[]): { op: OpName; count: number }[] {
  const counts = new Map<OpName, number>()
  for (const { op } of parseOps(raw).ops)
    counts.set(
      op.op,
      (counts.get(op.op) ?? 0) + ('id' in op && Array.isArray(op.id) ? op.id.length : 1),
    )
  return [...counts].map(([op, count]) => ({ op, count }))
}
