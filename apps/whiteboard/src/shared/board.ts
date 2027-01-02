import { z } from 'zod'
import { MARKER_NAME, MAX_LABEL, MAX_LABELS, MAX_MARKS } from './mind-markers'

export const BOARD_EXTENSION = 'board'
// what a board was saved as before .board; such a file opens and saves under its own name
export const LEGACY_BOARD_EXTENSION = 'whiteboard'
export const BOARD_EXTENSIONS = [BOARD_EXTENSION, LEGACY_BOARD_EXTENSION] as const
export const MAX_BOARD_BYTES = 32 * 1024 * 1024
export const MAX_PAGES = 200
export const MAX_PAGE_OBJECTS = 5000
const MAX_LINK = 2000
export const MAX_KEY = 200
const LINK = /^(?:https?:\/\/|mailto:)\S+$/i
const PAGE_LINK = '#page='
// the most a picture in a topic takes: its data as text, and its size on the board
export const MAX_TOPIC_PICTURE = 4_000_000
export const TOPIC_PICTURE = { width: 320, height: 240 }
/** A picture's size in a topic: its own, brought down to what a topic shows. */
export function topicPictureSize(width: number, height: number): { width: number; height: number } {
  const scale = Math.min(1, TOPIC_PICTURE.width / width, TOPIC_PICTURE.height / height)
  return {
    width: Math.max(1, Math.round(width * scale)),
    height: Math.max(1, Math.round(height * scale)),
  }
}
export interface TopicPicture {
  src: string
  width: number
  height: number
}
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
/** A font's family name, as a system knows it: nothing that would end the quotes it is written in. */
export const fontName = z
  .string()
  .trim()
  .min(1)
  .max(80)
  .regex(/^[^"'\\<>;{}\p{Cc}]+$/u)
const look = {
  // the family the text is set in; the board's own without it
  font: fontName.optional(),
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
  underline: z.boolean().optional(),
  // where the text stands in its block, top to bottom; without it, as the object sets it
  valign: z.enum(['top', 'middle', 'bottom']).optional(),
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
// How an end of a line is marked beyond the two open strokes: solid and hollow heads, and the
// marks of an entity-relationship line (how many of the thing at that end take part).
export const ARROW_HEADS = [
  'triangle',
  'oval',
  'diamond',
  'hollowTriangle',
  'hollowDiamond',
  'hollowOval',
  'bar',
  'cross',
  'one',
  'onlyOne',
  'many',
  'zeroOrOne',
  'oneOrMany',
  'zeroOrMany',
] as const
/**
 * How a mind map is laid out when it is not to both sides of its central topic: to one side
 * (a logic chart), downwards level by level (an org chart), as an indented list (a tree),
 * along a line (a timeline), or on the bones of a fish (a fishbone).
 */
export const MIND_STRUCTURES = ['right', 'left', 'org', 'tree', 'timeline', 'fishbone'] as const
export type MindStructure = (typeof MIND_STRUCTURES)[number] | 'map'
export const SUMMARY_SIDES = ['right', 'left', 'down', 'up'] as const
export type SummarySide = (typeof SUMMARY_SIDES)[number]
/** An object kept in a collapsed topic: a shape of the board, checked as one. */
export interface FoldedShape {
  id: string
  folded?: FoldedShape[]
  type: string
  x: number
  y: number
  width: number
  height: number
}
// set once the shapes are declared: a kept object is checked as any other
let isShape: (value: unknown) => boolean = () => false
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
  // the subtopics of a collapsed mind-map topic and the lines to them, kept off the page and
  // placed from the topic's corner; they come back when it opens
  folded: z
    .array(z.custom<FoldedShape>((value) => isShape(value)))
    .max(MAX_PAGE_OBJECTS)
    .optional(),
  // on the central topic of a mind map: the structure the map is laid out in
  structure: z.enum(MIND_STRUCTURES).optional(),
  // on a topic of a mind map: its markers, by name, drawn before its words
  marks: z.array(z.string().regex(MARKER_NAME)).max(MAX_MARKS).optional(),
  // on a topic of a mind map: its labels, drawn under it
  labels: z.array(z.string().min(1).max(MAX_LABEL)).max(MAX_LABELS).optional(),
  // on a topic of a mind map: a picture in its box, over its words, at the size given
  picture: z
    .object({
      src: z
        .string()
        .max(MAX_TOPIC_PICTURE)
        .regex(/^data:image\/(?:png|jpeg|gif|webp);base64,[A-Za-z0-9+/=]+$/),
      width: z.number().min(1).max(TOPIC_PICTURE.width),
      height: z.number().min(1).max(TOPIC_PICTURE.height),
    })
    .optional(),
  // what the object opens: a web or mail address, or a page of the board (pageLink)
  link: z
    .string()
    .max(MAX_LINK)
    .refine((value) =>
      linkedPage(value) !== undefined
        ? value.length <= PAGE_LINK.length + 100
        : LINK.test(value) && URL.canParse(value),
    )
    .optional(),
  // the row of a table the object was drawn from, by which a later copy of the table finds it
  key: z.string().min(1).max(MAX_KEY).optional(),
  // the table that row is of: one id for all the objects and lines drawn from one table
  table: z.string().min(1).max(100).optional(),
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
    type: z.literal('pool'),
    text: z.string().max(20000).default(''),
  }),
  z.object({
    ...shapeBase,
    type: z.literal('frame'),
    text: z.string().max(20000).default(''),
    // a Visio container: a solid outline, its box painted and its name in a title bar
    // where the container has them
    container: z
      .object({
        fill: color.optional(),
        heading: z.object({ height: size, color }).optional(),
      })
      .optional(),
    // a page of a Visio drawing on a board saved before boards had pages
    page: z.boolean().optional(),
    // a summary of a mind map: no outline but a brace on this side of what it is around,
    // its name beyond the brace
    summary: z.enum(SUMMARY_SIDES).optional(),
  }),
  z.object({
    ...shapeBase,
    rotation,
    type: z.literal('rectangle'),
    text: z.string().max(20000).default(''),
    // a box that carries what lies wholly inside it, as a frame does
    holds: z.boolean().optional(),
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
    // an elbow that runs beside both objects instead of between them. `from` and `to` are how far
    // along that side of its object an end sits; without them it faces the gap between the two
    detour: z
      .object({
        side: z.enum(['left', 'right', 'top', 'bottom']),
        offset: z.number().min(0).max(20000),
        from: z.number().min(0).max(1).optional(),
        to: z.number().min(0).max(1).optional(),
      })
      .optional(),
    // an elbow or curve that goes round the objects in its way instead of through them
    avoid: z.boolean().optional(),
    // how far the middle run of an elbow is set aside from halfway between its ends: across
    // (`x`) for a run that goes up and down, up or down (`y`) for one that goes across. It
    // applies while the elbow has a run that way.
    shift: z
      .object({
        x: z.number().min(-20000).max(20000).optional(),
        y: z.number().min(-20000).max(20000).optional(),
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
    // a branch of a mind map, from a topic to its subtopic, however the line is drawn
    branch: z.boolean().optional(),
    // how a head is drawn; without it, as two open strokes
    head: z.enum(ARROW_HEADS).optional(),
    // the start's own mark, whatever `ends` says; without it, the start is marked as the end
    // is when both ends carry a head
    tail: z.enum(['open', ...ARROW_HEADS]).optional(),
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
isShape = (value) => shape.safeParse(value).success

// what collapsed topics keep comes back on the page: its ids are the page's too
const idsOf = (shapes: readonly { id: string; folded?: FoldedShape[] }[]): string[] =>
  shapes.flatMap((item) => [item.id, ...idsOf(item.folded ?? [])])
const unique = (shapes: readonly { id: string; folded?: FoldedShape[] }[]) => {
  const ids = idsOf(shapes)
  return new Set(ids).size === ids.length
}
const shapes = z.array(shape).max(MAX_PAGE_OBJECTS)

const page = z.object({
  id: z.string().min(1).max(100),
  // what its tab says; without one, the tab says its number
  name: z.string().max(100).optional(),
  lineJumps: lineJumps.optional(),
  // the size of the Visio page it came from, which it has again in a Visio drawing
  size: z.object({ width: size, height: size }).optional(),
  shapes,
})

export const boardSchema = z.object({
  format: z.literal('genoffice-whiteboard'),
  version: z.literal(2),
  title: z.string().max(200),
  // the branches of its mind maps are marked on their lines (`branch`); a board saved before
  // they were has them found by their look when it is read
  branches: z.literal(true).optional(),
  // each a canvas of its own, without edges
  pages: z
    .array(page)
    .min(1)
    .max(MAX_PAGES)
    .refine(unique, 'Duplicate page IDs')
    .refine((pages) => unique(pages.flatMap((item) => item.shapes)), 'Duplicate object IDs'),
})

/** A board as it was saved before it had pages: one canvas, a Visio drawing's pages as frames on it. */
export const boardV1Schema = z.object({
  format: z.literal('genoffice-whiteboard'),
  version: z.literal(1),
  title: z.string().max(200),
  lineJumps: lineJumps.optional(),
  shapes: shapes.refine(unique, 'Duplicate object IDs'),
})

export type Board = z.infer<typeof boardSchema>
export type BoardV1 = z.infer<typeof boardV1Schema>
export type Page = z.infer<typeof page>
/** What a page's objects are worked on as: a page, or anything else that holds objects. */
export interface Canvas {
  shapes: Shape[]
  lineJumps?: LineJumps
}
export type Shape = z.infer<typeof shape>
export type Point = z.infer<typeof point>
export type Gradient = z.infer<typeof gradient>
export type TextShape = Extract<Shape, { text: string }>
export type ArrowShape = Extract<Shape, { type: 'arrow' }>
export type LaneShape = Extract<Shape, { type: 'lane' }>
export type ArrowHead = (typeof ARROW_HEADS)[number]
/** What an end of a line shows: nothing, the two open strokes, or a head. */
export type LineEnd = 'none' | 'open' | ArrowHead
export type LineJumps = z.infer<typeof lineJumps>
export type JumpStyle = LineJumps['style']

/** The address typed for a link as the board keeps one: a bare one is a web or mail address. */
/** The link that turns the board to the page with that id. */
export const pageLink = (id: string): string => PAGE_LINK + id

/** The id of the page a link turns to; nothing for an address. */
export function linkedPage(link: string | undefined): string | undefined {
  return link?.startsWith(PAGE_LINK) && link.length > PAGE_LINK.length
    ? link.slice(PAGE_LINK.length)
    : undefined
}

/** What each end of the line shows. */
export function lineEnds(arrow: ArrowShape): { start: LineEnd; end: LineEnd } {
  const head = arrow.head ?? 'open'
  return {
    start: arrow.tail ?? (arrow.ends === 'both' ? head : 'none'),
    end: arrow.ends === 'none' ? 'none' : head,
  }
}

/** The line with its ends shown so, kept the one way a line with those ends is. */
export function withLineEnds(arrow: ArrowShape, start: LineEnd, end: LineEnd): ArrowShape {
  const { ends: _ends, head: _head, tail: _tail, ...plain } = arrow
  return {
    ...plain,
    ...(end === 'none' ? { ends: 'none' } : start === end ? { ends: 'both' } : {}),
    ...(end !== 'none' && end !== 'open' ? { head: end } : {}),
    ...(start !== 'none' && start !== end ? { tail: start } : {}),
  }
}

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

export function blankBoard(title: string, id: () => string): Board {
  return {
    format: 'genoffice-whiteboard',
    version: 2,
    title,
    branches: true,
    pages: [{ id: id(), shapes: [] }],
  }
}

/** The page with that id, or the first one where the board has no such page. */
export function pageOf(board: Board, id?: string): Page {
  return board.pages.find((item) => item.id === id) ?? board.pages[0]
}

/** One page under the board's title: what a reader that takes a page at a time is given. */
export interface PageView extends Canvas {
  title: string
  // which page it is, counted from 1, and how many the board has
  page: number
  pages: number
  name?: string
  /** every page in order, where the board has more than one */
  list?: { name?: string; objects: number }[]
}

export function pageView(board: Board, id?: string): PageView {
  const { shapes, lineJumps, name } = pageOf(board, id)
  return {
    title: board.title,
    page: board.pages.findIndex((item) => item.shapes === shapes) + 1,
    pages: board.pages.length,
    ...(name ? { name } : {}),
    ...(lineJumps ? { lineJumps } : {}),
    ...(board.pages.length > 1
      ? {
          list: board.pages.map((item) => ({
            ...(item.name ? { name: item.name } : {}),
            objects: item.shapes.length,
          })),
        }
      : {}),
    shapes,
  }
}

/** The board with `next` in the place of the page that has its id. */
export function withPage(board: Board, next: Page): Board {
  return { ...board, pages: board.pages.map((item) => (item.id === next.id ? next : item)) }
}

/** The canvas without `id` when that object is text with nothing in it. */
export function withoutEmptyText<T extends Canvas>(canvas: T, id: string): T | undefined {
  const shape = canvas.shapes.find((item) => item.id === id)
  if (shape?.type !== 'text' || shape.text.trim()) return
  return { ...canvas, shapes: canvas.shapes.filter((item) => item !== shape) }
}

export function encodeBoard(board: unknown): string {
  const json = JSON.stringify(boardSchema.parse(board))
  if (json.length > MAX_BOARD_BYTES || new TextEncoder().encode(json).length > MAX_BOARD_BYTES) {
    throw new Error('The whiteboard is too large to save.')
  }
  return json
}
