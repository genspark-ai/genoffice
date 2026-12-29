import { z } from 'zod'
import {
  ARROW_HEADS,
  boardFields,
  shapeSchema,
  textOf,
  withText,
  type ArrowShape,
  type Canvas,
  type Shape,
  withColor,
} from '../shared/board'
import {
  align,
  distribute,
  group,
  reorder,
  setLocked,
  ungroup,
  withGroups,
} from '../renderer/arrange'
import { tidied } from '../renderer/ai/diagram-layout'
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
import { isHolder, removeWithPools, withPools } from '../renderer/swimlanes'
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
}
const LOOK = Object.keys(look) as (keyof typeof look)[]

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
    /** takes each name an "add" gives its object */
    learned?: Map<string, string>
  },
): OpsResult<T> {
  const { ops, rejected } = parseOps(raw)
  const applied: AppliedOp[] = []
  const alias = new Map(options.alias)
  const real = (id: string) => alias.get(id) ?? id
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

  const run = (op: BoardOp): Outcome => {
    switch (op.op) {
      case 'add': {
        if (shapes.length >= MAX_OBJECTS) return 'limit'
        if (op.shape === 'text' && !op.text?.trim()) return 'invalid'
        const id = options.id()
        if (op.id) {
          alias.set(op.id, id)
          options.learned?.set(op.id, id)
        }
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
              const { axis: _axis, detour: _detour, shift: _shift, ...rest } = next
              next = { ...rest, route: op.route }
              if (turned) {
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
        return {
          shapes: followConnectors(removeWithPools(shapes, found)),
          ids: [...found],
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
    }
  }

  for (const { index, op } of ops) {
    const before = new Set(shapes)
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
