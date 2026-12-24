import { z } from 'zod'

export const BOARD_EXTENSION = 'board'
// what a board was saved as before .board; such a file opens and saves under its own name
export const LEGACY_BOARD_EXTENSION = 'whiteboard'
export const BOARD_EXTENSIONS = [BOARD_EXTENSION, LEGACY_BOARD_EXTENSION] as const
export const MAX_BOARD_BYTES = 32 * 1024 * 1024
const MAX_LINK = 2000
const LINK = /^(?:https?:\/\/|mailto:)\S+$/i
const coordinate = z.number().min(-1e7).max(1e7)
const size = z.number().positive().max(1e7)
const color = z.string().regex(/^#[0-9a-f]{6}$/i)
const point = z.object({ x: coordinate, y: coordinate })
export const boardFields = { coordinate, size, color }
const paint = z.union([color, z.literal('none')])
const share = z.number().min(0).max(1)
const stops = z
  .array(z.object({ offset: share, color }))
  .min(2)
  .max(10)
// a fill that runs through its stops: along `angle` (degrees clockwise from left to right),
// or outward from the point `cx`,`cy` of the object's box
const gradient = z.union([
  z.object({ kind: z.literal('linear'), angle: z.number().min(0).max(360), stops }),
  z.object({ kind: z.literal('radial'), cx: share, cy: share, stops }),
])
// What an imported drawing carries beyond the board's own look; every field is optional.
const look = {
  fontSize: z.number().min(1).max(400).optional(),
  // the size was picked on the board: its padding, corners and top-anchored text stay
  roomy: z.boolean().optional(),
  textColor: color.optional(),
  align: z.enum(['left', 'center', 'right']).optional(),
  // the colour around the letters, where a line runs behind them
  halo: color.optional(),
  stroke: paint.optional(),
  strokeWidth: z.number().min(0.1).max(64).optional(),
  noFill: z.boolean().optional(),
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  dash: z.enum(['dash', 'dot', 'dashDot']).optional(),
  fillOpacity: share.optional(),
  gradient: gradient.optional(),
}
// a line jump's shape, as Visio draws it: an arc, a gap, a square step or a two-sided peak
const JUMP_STYLES = ['arc', 'gap', 'square', 'sharp'] as const
// The board's line jumps, as a Visio page's: every line hops the lines it crosses in one style,
// either over those drawn below it or, set to an axis, with its runs along that axis over the
// lines across them. `hidden` keeps the choice while no line shows a hop.
const lineJumps = z.object({
  style: z.enum(JUMP_STYLES),
  on: z.enum(['horizontal', 'vertical']).optional(),
  hidden: z.boolean().optional(),
})
const shapeBase = {
  ...look,
  id: z.string().min(1).max(100),
  x: coordinate,
  y: coordinate,
  width: size,
  height: size,
  color,
  group: z.string().min(1).max(100).optional(),
  locked: z.boolean().optional(),
  // a web or mail address the object opens
  link: z
    .string()
    .max(MAX_LINK)
    .regex(LINK)
    .refine((value) => URL.canParse(value))
    .optional(),
}
// degrees clockwise about the middle of the box, which stays the upright one
const rotation = z.number().min(0).max(360).optional()
const shape = z.discriminatedUnion('type', [
  z.object({
    ...shapeBase,
    rotation,
    type: z.enum(['note', 'text', 'ellipse', 'diamond', 'comment']),
    text: z.string().max(20000).default(''),
  }),
  z.object({
    ...shapeBase,
    type: z.enum(['frame', 'pool']),
    text: z.string().max(20000).default(''),
  }),
  z.object({
    ...shapeBase,
    rotation,
    type: z.literal('rectangle'),
    text: z.string().max(20000).default(''),
    // a shape-library entry; an unknown name is kept and drawn as a rectangle
    shape: z.string().min(1).max(40).optional(),
    // its own outlines in a 0..1 box, drawn instead of the rectangle; a part without
    // a fill or stroke takes the object's
    outline: z
      .array(
        z.object({
          d: z
            .string()
            .min(1)
            .max(60000)
            .regex(/^[MLCZ0-9 .-]+$/),
          fill: paint.optional(),
          stroke: paint.optional(),
          opacity: share.optional(),
          gradient: gradient.optional(),
        }),
      )
      .min(1)
      .max(200)
      .optional(),
  }),
  z.object({
    ...shapeBase,
    type: z.literal('lane'),
    text: z.string().max(20000).default(''),
    // a column with its header on top, instead of a row with its header on the left
    vertical: z.boolean().optional(),
  }),
  z.object({
    ...shapeBase,
    type: z.literal('pen'),
    points: z.array(point).min(2).max(12000),
  }),
  z.object({
    ...shapeBase,
    type: z.literal('arrow'),
    points: z.array(point).min(2).max(64),
    // ids of the objects the ends are attached to; the path follows them when they move
    from: z.string().min(1).max(100).optional(),
    to: z.string().min(1).max(100).optional(),
    route: z.enum(['straight', 'elbow', 'curved']).optional(),
    // the way an elbow leaves and enters while its objects are apart along it
    axis: z.enum(['horizontal', 'vertical']).optional(),
    // an elbow that runs beside both objects instead of between them
    detour: z
      .object({
        side: z.enum(['left', 'right', 'top', 'bottom']),
        offset: z.number().min(0).max(20000),
      })
      .optional(),
    label: z.string().max(200).optional(),
    // where along the line its label sits, from start (0) to end (1); without it, halfway
    labelAt: share.optional(),
    // the label keeps its own lines instead of wrapping to the board's label width
    nowrap: z.boolean().optional(),
    // a fixed point of the attached object an end meets, as a share of its box: a port
    fromAt: z.object({ x: share, y: share }).optional(),
    toAt: z.object({ x: share, y: share }).optional(),
    // which ends carry a head; without it, the last point does
    ends: z.enum(['none', 'both']).optional(),
    // how a head is drawn; without it, as two open strokes
    head: z.enum(['triangle', 'oval', 'diamond']).optional(),
    // its own line jumps, over the board's (lineJumps): never, or always in one style; without
    // it, it hops as the board says
    jump: z.enum(['never', ...JUMP_STYLES]).optional(),
  }),
  z.object({
    ...shapeBase,
    rotation,
    type: z.literal('image'),
    src: z
      .string()
      .max(12_000_000)
      .regex(/^data:image\/(?:png|jpeg|gif|webp);base64,[A-Za-z0-9+/=]+$/),
  }),
])

export const shapeSchema = shape

export const boardSchema = z.object({
  format: z.literal('genoffice-whiteboard'),
  version: z.literal(1),
  title: z.string().max(200),
  lineJumps: lineJumps.optional(),
  shapes: z
    .array(shape)
    .max(5000)
    .refine(
      (shapes) => new Set(shapes.map((item) => item.id)).size === shapes.length,
      'Duplicate object IDs',
    ),
})

export type Board = z.infer<typeof boardSchema>
export type Shape = z.infer<typeof shape>
export type Point = z.infer<typeof point>
export type Gradient = z.infer<typeof gradient>
export type TextShape = Extract<Shape, { text: string }>
export type ArrowShape = Extract<Shape, { type: 'arrow' }>
export type LaneShape = Extract<Shape, { type: 'lane' }>
export type LineJumps = z.infer<typeof lineJumps>
export type JumpStyle = LineJumps['style']

/** The address typed for a link as the board keeps one: a bare one is a web or mail address. */
export function linkFrom(text: string): string | undefined {
  const typed = text.trim()
  if (!typed) return
  const link = /^(?:[a-z][a-z0-9+.-]*:\/\/|mailto:)/i.test(typed)
    ? typed
    : /^[^\s/@]+@[^\s/@]+$/.test(typed)
      ? `mailto:${typed}`
      : `https://${typed}`
  return link.length <= MAX_LINK && LINK.test(link) && URL.canParse(link) ? link : undefined
}

/** How far the object is turned, in degrees clockwise. */
export function turnOf(shape: Shape): number {
  return ('rotation' in shape && shape.rotation) || 0
}

/** The words an object shows: its text, or the label of an arrow. */
export function textOf(shape: Shape): string | undefined {
  if ('text' in shape) return shape.text
  if (shape.type === 'arrow') return shape.label ?? ''
}

export function withText(shape: Shape, text: string): Shape {
  if ('text' in shape) return { ...shape, text }
  if (shape.type === 'arrow') return { ...shape, label: text.slice(0, 200) }
  return shape
}

/** The object in `color`; a hollow, clear or graded imported shape is filled by it. */
export function withColor(shape: Shape, color: string): Shape {
  const { noFill: _hollow, gradient: _graded, ...filled } = shape
  // a fill nothing shows of is hollow too
  if (filled.fillOpacity === 0) delete filled.fillOpacity
  const own = (part: { fill?: string; gradient?: unknown; opacity?: number }) =>
    !part.fill && (part.gradient !== undefined || part.opacity === 0)
  if (filled.type !== 'rectangle' || !filled.outline?.some(own))
    return { ...filled, color } as Shape
  // a part without a colour of its own takes the object's, so its gradient and a fill nothing
  // shows of go too
  const outline = filled.outline.map((part) => {
    if (part.fill) return part
    const { gradient: _run, ...flat } = part
    if (flat.opacity === 0) delete flat.opacity
    return flat
  })
  return { ...filled, outline, color }
}

export function blankBoard(title: string): Board {
  return { format: 'genoffice-whiteboard', version: 1, title, shapes: [] }
}

/** The board without `id` when that object is text with nothing in it. */
export function withoutEmptyText(board: Board, id: string): Board | undefined {
  const shape = board.shapes.find((item) => item.id === id)
  if (shape?.type !== 'text' || shape.text.trim()) return
  return { ...board, shapes: board.shapes.filter((item) => item !== shape) }
}

export function encodeBoard(board: unknown): string {
  const json = JSON.stringify(boardSchema.parse(board))
  if (json.length > MAX_BOARD_BYTES || new TextEncoder().encode(json).length > MAX_BOARD_BYTES) {
    throw new Error('The whiteboard is too large to save.')
  }
  return json
}
