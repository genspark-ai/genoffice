import type {
  VisioBox,
  VisioConnector,
  VisioDocument,
  VisioFill,
  VisioLine,
  VisioPage,
  VisioPath,
  VisioSegment,
  VisioShape,
  VisioShapeKind,
  VisioTextStyle,
  VisioJump,
} from '@genoffice/vsdx-reader'
import {
  MAX_PAGES,
  MAX_PAGE_OBJECTS,
  boardSchema,
  shapeSchema,
  turnOf,
  withLineEnds,
  type ArrowShape,
  type Board,
  type LineEnd,
  type Gradient,
  type Point,
  type Page,
  type Shape,
  fontName,
} from '../shared/board'
import type { VisioNote, VisioNoteKind } from '../shared/visio'
import {
  arrowThrough,
  centerOf,
  connectable,
  followConnectors,
  routePoints,
} from '../renderer/connectors'
import { turnedPoint } from '../renderer/geometry'
import { layoutOf } from '../renderer/shape-layout'
import { libraryEntry, shapeDef, type ShapeName } from '../renderer/shape-library'
import { LANE_HEADER, POOL_TITLE, swimlaneShapes } from '../renderer/swimlanes'
import { bitmapPixels, cutPixels, pixelCount, pngOf, type Pixels } from './bitmap'
import { metafileParts } from './metafile'

export interface VisioToBoardOptions {
  title: string
  maxShapes?: number
  maxImageBytes?: number
  maxTotalImageBytes?: number
  /** how a bitmap's pixels are kept; a PNG when absent or when it gives nothing */
  encodePicture?: (pixels: Pixels) => { mime: string; bytes: Uint8Array } | undefined
  /** a picture brought down to the size given in px; nothing when it already fits or cannot be read */
  fitPicture?: (
    picture: Picture,
    width: number,
    height: number,
    crop?: NonNullable<VisioShape['image']>['crop'],
  ) => Picture | undefined
}

type Picture = { mime: string; bytes: Uint8Array }

const LIMIT = 1e7
const INK = '#253247'
const MAX_OUTLINE_PARTS = 200
const MAX_OUTLINE_LENGTH = 60000
const IMAGE_MIME = /^image\/(png|jpeg|gif)$/
const METAFILE_MIME = /^image\/(x-)?emf$/
const MAX_IMAGE_SRC = 11_999_000
// a picture this heavy is worth cutting down to what the board shows of it
const LARGE_PICTURE = 512 * 1024
// Decoding runs in the main process, and a small file can state huge pictures many times over.
const MAX_PICTURE_PIXELS = 256 * 1024 * 1024
const MAX_DECODED_PIXELS = 4 * 1024 * 1024 * 1024
// a bitmap is read pixel by pixel here, which takes several times a decoder's own loop
const BITMAP_COST = 4

const LIBRARY_KIND: Partial<Record<VisioShapeKind, ShapeName>> = {
  roundedRectangle: 'rounded',
  terminator: 'terminator',
  parallelogram: 'data',
  document: 'document',
  cylinder: 'database',
  hexagon: 'preparation',
  triangle: 'triangle',
  cloud: 'cloud',
}

// Stencil names the reader has no kind for, matched against the master name.
const LIBRARY_NAME: [RegExp, ShapeName][] = [
  [/predefined|subprocess/, 'predefined'],
  [/manual input/, 'manualInput'],
  [/off-page/, 'offPage'],
  [/on-page/, 'connector'],
  [/delay/, 'delay'],
  [/display/, 'display'],
  [/\bfirewall\b/, 'firewall'],
  [/\brouter\b/, 'router'],
  [/\bswitch\b/, 'switch'],
  [/\bserver\b/, 'server'],
  [/\blaptop\b/, 'laptop'],
  [/\bpc\b|\bdesktop\b|\bworkstation\b|\bmonitor\b/, 'desktop'],
  [/\bphone\b|\bmobile\b/, 'mobile'],
  [/\buser\b|\bperson\b|\bactor\b/, 'user'],
  [/\bglobe\b|\binternet\b/, 'globe'],
  [/\bstorage\b|\bdisk\b/, 'storage'],
  [/\bqueue\b/, 'queue'],
  [/\bfile\b/, 'file'],
  [/\block\b/, 'lock'],
  [/\bgear\b|\bsettings\b/, 'gear'],
]

const QUARTER_TURNS = new Set<VisioShapeKind>([
  'rectangle',
  'roundedRectangle',
  'ellipse',
  'diamond',
  'unknown',
  'text',
  'container',
  'swimlane',
  'group',
])
const HALF_TURNS = new Set<VisioShapeKind>(['terminator', 'hexagon', 'parallelogram'])
const MIRRORED_ACROSS = new Set<VisioShapeKind>(['parallelogram', 'image'])
const MIRRORED_DOWN = new Set<VisioShapeKind>([
  'triangle',
  'document',
  'cylinder',
  'parallelogram',
  'image',
])

interface Context {
  scale: number
  nextId(): string
  count: Record<VisioNoteKind, number>
  imageBytes: number
  imageBudget: number
  maxImageBytes: number
  pixelsLeft: number
  // a picture shown again the same way (a background under every page) is decoded once
  decoded: WeakMap<Uint8Array, Map<string, Picture | undefined>>
  encodePicture?: VisioToBoardOptions['encodePicture']
  fitPicture?: VisioToBoardOptions['fitPicture']
  // what a connector on the page being read hops by, where the page's line jumps are not the
  // board's: the page's own style, or never
  pageJump?: NonNullable<ArrowShape['jump']>
}

type Part = { d: string; fill?: string; stroke?: string; opacity?: number; gradient?: Gradient }
type Dash = 'dash' | 'dot' | 'dashDot'

/** A shape's own outlines, laid out in the box around them. */
interface Drawing {
  box: VisioBox
  parts: Part[]
  color: string
  // the fill words on the drawing are read against: one that shows
  ground: string
  stroke: string
  weight: number
  dash?: Dash
  // the one way every filled part is filled, kept on the object so it can be recolored
  filling: { fillOpacity?: number; gradient?: Gradient }
}

interface Placed {
  shape: VisioShape
  box: VisioBox
  text: string
  fill: string | null
  line: VisioLine
  kind: VisioShapeKind
  group?: string
  drawing?: Drawing
  // degrees clockwise the board's own shape is turned by
  turn?: number
  // parts whose words stay where each part puts them, with the fill that shows behind them
  labels?: { part: VisioShape; behind: string | null }[]
  heading?: { height: number; color: string; style?: VisioTextStyle }
  // how much of a container's fill shows, where it is not all of it
  opacity?: number
  // a lane's header as the drawing paints it
  band?: Pick<Shape, 'color' | 'textColor' | 'stroke'>
}

const hex = (color: string | null | undefined): string | null =>
  color && /^#[0-9a-f]{6}$/i.test(color) ? color.toLowerCase() : null

function luminance(color: string): number {
  const channel = (at: number) => {
    const value = parseInt(color.slice(at, at + 2), 16) / 255
    return value <= 0.03928 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4
  }
  return 0.2126 * channel(1) + 0.7152 * channel(3) + 0.0722 * channel(5)
}

const contrast = (a: string, b: string): number => {
  const [light, dark] = [luminance(a), luminance(b)].sort((x, y) => y - x)
  return (light + 0.05) / (dark + 0.05)
}

const clamp = (value: number, low: number, high: number): number =>
  Math.min(high, Math.max(low, value))

// Text that would vanish against what is behind it falls back to the board's ink.
function lettering(style: VisioTextStyle, behind: string | null) {
  const color = hex(style.color)
  const readable = color !== null && contrast(color, behind ?? '#ffffff') >= 1.6
  const font = fontName.safeParse(style.font)
  return {
    ...(font.success ? { font: font.data } : {}),
    fontSize: clamp(Math.round(style.size * 2) / 2, 4, 200),
    ...(readable && color !== INK ? { textColor: color } : {}),
    ...(style.bold ? { bold: true } : {}),
    ...(style.italic ? { italic: true } : {}),
    ...(style.underline ? { underline: true } : {}),
  }
}

const dashOf = (line: VisioLine): Dash | undefined =>
  line.dash === 'dash' || line.dash === 'dot' || line.dash === 'dashDot' ? line.dash : undefined

// Thin lines stay thinner than the rest, down to what still shows on a screen.
const thickness = (weight: number): number => clamp(Math.round(weight * 100) / 100, 0.5, 24)

function stroking(line: VisioLine) {
  const stroke = hex(line.color)
  if (stroke === null) return { stroke: 'none' as const }
  const dash = dashOf(line)
  return {
    stroke,
    strokeWidth: thickness(line.weight),
    ...(dash ? { dash } : {}),
  }
}

function graded(gradient: VisioFill['gradient']): Gradient | undefined {
  if (!gradient) return
  const stops = gradient.stops.slice(0, 10).flatMap((stop) => {
    const color = hex(stop.color)
    return color && Number.isFinite(stop.offset)
      ? [{ offset: clamp(stop.offset, 0, 1), color }]
      : []
  })
  if (stops.length < 2) return
  if (gradient.kind === 'radial')
    return { kind: 'radial', cx: clamp(gradient.cx, 0, 1), cy: clamp(gradient.cy, 0, 1), stops }
  return { kind: 'linear', angle: clamp(((gradient.angle % 360) + 360) % 360, 0, 360), stops }
}

// How a fill differs from one flat colour: what shows through it and how it runs.
function filling(fill: VisioFill): { fillOpacity?: number; gradient?: Gradient } {
  const gradient = graded(fill.gradient)
  const opacity = fill.opacity
  return {
    ...(opacity !== undefined && opacity < 1
      ? { fillOpacity: clamp(Math.round(opacity * 100) / 100, 0, 1) }
      : {}),
    ...(gradient ? { gradient } : {}),
  }
}

// The colour a fill paints with: none when the shape has no fill or nothing of it shows.
const painted = (fill: VisioFill | undefined): string | null =>
  fill === undefined || fill.opacity === 0 ? null : hex(fill.color)

// A container's title bar: the painted part across its top, the one with the name on it if any.
function headingOf(shape: VisioShape, parts: VisioShape[], scale: number) {
  // boxes are compared as the page has them, which only holds for an upright container
  if (shape.rotation % 360 !== 0) return
  const bars = parts.filter(
    (part) =>
      painted(part.fill) !== null &&
      part.box.width >= shape.box.width * 0.8 &&
      part.box.height <= shape.box.height / 2 &&
      Math.abs(part.box.y - shape.box.y) <= part.box.height / 2,
  )
  const bar = bars.find((part) => part.text.trim() !== '') ?? bars[0]
  const color = painted(bar?.fill)
  if (!bar || !color) return
  return {
    height: Math.max(1, (bar.box.y + bar.box.height - shape.box.y) * scale),
    color,
    ...(bar.text.trim() ? { style: bar.textStyle } : {}),
  }
}

// The header of a lane is the part that carries its name.
function bandOf(parts: VisioShape[]): Placed['band'] {
  const head = parts.find((part) => part.text.trim() !== '' && painted(part.fill) !== null)
  const color = painted(head?.fill)
  if (!head || !color) return
  const [ink, stroke] = [hex(head.textStyle.color), hex(head.line.color)]
  return { color, ...(ink ? { textColor: ink } : {}), ...(stroke ? { stroke } : {}) }
}

const SHAPELESS = new Set<VisioShapeKind>(['image', 'container', 'swimlane', 'text'])
// kinds the reader took from a stencil name: the board's own shape stands in for their parts
const FLOWCHART = new Set<VisioShapeKind>(['terminator', 'document', 'cylinder', 'cloud'])

const NAMED = new Set<VisioShapeKind>(['group', 'unknown', 'rectangle'])

function nameShape(shape: VisioShape, kind: VisioShapeKind): ShapeName | undefined {
  const name = (shape.masterName ?? '').replace(/\.\d+$/, '').toLowerCase()
  if (!name || !NAMED.has(kind)) return
  return LIBRARY_NAME.find(([pattern]) => pattern.test(name))?.[1]
}

const tenths = (degrees: number) => (Math.round((((degrees % 360) + 360) % 360) * 10) / 10) % 360

// How far the lines of text are turned on the page, in degrees clockwise.
const textTurn = (shape: VisioShape) => tenths(shape.textRotation ?? shape.rotation)

// what becomes a frame stays upright on the board
const UPRIGHT = new Set<VisioShapeKind>(['container', 'swimlane'])

// Whether the board's own shape can stand the way this one does: as it is, lying on its side
// with its sides swapped, or turned by `turn` degrees.
function standing(
  shape: VisioShape,
  kind: VisioShapeKind,
): { kept: boolean; swap: boolean; turn: number } {
  // words alone stand the way they are turned, whatever box they came in
  if (kind === 'text') return { kept: true, swap: false, turn: 0 }
  let named = nameShape(shape, kind)
  if (named === 'connector') {
    kind = 'ellipse'
    named = undefined
  }
  const angle = ((shape.rotation % 360) + 360) % 360
  const quarter = Math.round(angle / 90) % 4
  const exact = Math.abs(angle - Math.round(angle / 90) * 90) < 0.5
  const round = kind === 'ellipse' && Math.abs(shape.box.width - shape.box.height) < 0.5
  const kept =
    round ||
    (exact &&
      (quarter === 0 ||
        (named
          ? quarter === 2 && named === 'predefined'
          : QUARTER_TURNS.has(kind) || (quarter === 2 && HALF_TURNS.has(kind)))))
  // a shape drawn from its stencil name is drawn upright, whatever its outline kind allows
  const mirrored = named
    ? named !== 'predefined' && (shape.flipX || shape.flipY)
    : (shape.flipX && MIRRORED_ACROSS.has(kind)) || (shape.flipY && MIRRORED_DOWN.has(kind))
  // words that turn with the shape are only read right on a shape that is turned itself
  const lettered = shape.text.trim() !== '' && textTurn(shape) === tenths(angle)
  const turn = mirrored || UPRIGHT.has(kind) || (kept && !lettered) ? 0 : tenths(angle)
  return {
    kept: (kept || turn !== 0) && !mirrored,
    swap: kept && !turn && !round && quarter % 2 === 1,
    turn,
  }
}

function boxOf(shape: VisioShape, swap: boolean, at: Point, ctx: Context): VisioBox {
  const width = Math.max(1, (swap ? shape.box.height : shape.box.width) * ctx.scale)
  const height = Math.max(1, (swap ? shape.box.width : shape.box.height) * ctx.scale)
  const cx = at.x + (shape.box.x + shape.box.width / 2) * ctx.scale
  const cy = at.y + (shape.box.y + shape.box.height / 2) * ctx.scale
  return { x: cx - width / 2, y: cy - height / 2, width, height }
}

function textWidth(line: string, size: number): number {
  let width = 0
  for (const character of line) width += character.codePointAt(0)! >= 0x2e80 ? size : size * 0.58
  return width
}

function wrapped(text: string, size: number, width: number): number {
  return text
    .split('\n')
    .reduce(
      (sum, line) => sum + Math.max(1, Math.ceil(textWidth(line, size) / Math.max(1, width))),
      0,
    )
}

// The shape's words as an object of their own, where its text block puts them.
function labelFor(
  placed: Placed,
  text: string,
  at: Point,
  group: string | undefined,
  ctx: Context,
  behind: string | null = null,
) {
  const { shape } = placed
  const style = shape.textStyle
  const look = lettering(style, behind)
  const longest =
    Math.max(...text.split('\n').map((line) => textWidth(line, look.fontSize))) *
    (style.bold ? 1.08 : 1)
  const block = shape.textBox
  const width = block.width > 4 ? block.width : longest + 4
  const tall = wrapped(text, look.fontSize, width) * look.fontSize * LINE
  let y = block.y
  let height = Math.max(block.height, 1)
  // Visio never clips: text set against an edge of its block runs past the other one
  if (style.vertical !== 'middle') {
    if (style.vertical === 'bottom') y += height - tall
    height = tall
  }
  const align = style.align === 'justify' ? 'left' : style.align
  const x = block.width > 4 ? block.x : block.x + block.width / 2 - width / 2
  const label: Shape = {
    id: ctx.nextId(),
    type: 'text',
    x: at.x + x * ctx.scale,
    y: at.y + y * ctx.scale,
    width: Math.max(1, width * ctx.scale),
    height: Math.max(1, height * ctx.scale),
    color: '#ffffff',
    text,
    align,
    ...look,
    ...(group ? { group } : {}),
  }
  return label
}

const LINE = 1.35

interface Stretch {
  text: string
  size: number
  bold: boolean
  italic: boolean
  underline?: boolean
  color: string
}

const isLine = (shape: Shape): boolean => shape.type === 'arrow' || shape.type === 'pen'

// Lines written one way after another, each line written as its largest piece is.
function stretches(shape: VisioShape, text: string): Stretch[] | undefined {
  const runs = shape.textRuns
  if (!runs) return
  const lines: Stretch[] = []
  let open = false
  for (const run of runs) {
    run.text.split('\n').forEach((piece, index) => {
      const line = index === 0 && open ? lines[lines.length - 1] : undefined
      if (!line) lines.push({ ...run, text: piece })
      else {
        if (piece.trim() && (run.size > line.size || !line.text.trim()))
          Object.assign(line, run, { text: line.text, underline: run.underline })
        line.text += piece
      }
      open = true
    })
  }
  while (lines.length > 0 && !lines[lines.length - 1].text.trim()) lines.pop()
  while (lines.length > 0 && !lines[0].text.trim()) lines.shift()
  // the words were cut or changed on the way here: they keep the one lettering
  if (
    lines
      .map((line) => line.text)
      .join('\n')
      .trim() !== text
  )
    return
  const out: Stretch[] = []
  for (const line of lines) {
    const last = out[out.length - 1]
    if (
      last &&
      last.size === line.size &&
      last.color === line.color &&
      last.bold === line.bold &&
      last.italic === line.italic &&
      !last.underline === !line.underline
    )
      last.text += '\n' + line.text
    else out.push({ ...line })
  }
  return out.length > 0 ? out : undefined
}

// The words are written more than one way, line by line or in sizes the shape's own text is not.
function mixed(shape: VisioShape, text: string): boolean {
  if (!shape.textRuns) return false
  const sizes = new Set(shape.textRuns.filter((run) => run.text.trim()).map((run) => run.size))
  return sizes.size > 1 || (stretches(shape, text)?.length ?? 0) > 1
}

// The shape's words where its text block puts them: one object for each way they are written.
// The words as text objects, standing the way they are turned on the page.
function labelsFor(
  placed: Placed,
  text: string,
  at: Point,
  group: string | undefined,
  ctx: Context,
  behind: string | null = null,
): Shape[] {
  const { shape } = placed
  const turn = textTurn(shape)
  if (!turn) return levelLabels(placed, text, at, group, ctx, behind)
  const block = shape.textBox
  const cx = block.x + block.width / 2
  const cy = block.y + block.height / 2
  // the reader stands the block of text turned a quarter on its side
  const lying = Math.abs(Math.round(-turn / 90)) % 2 === 1
  const textBox = lying
    ? {
        x: cx - block.height / 2,
        y: cy - block.width / 2,
        width: block.height,
        height: block.width,
      }
    : block
  const middle = { x: at.x + cx * ctx.scale, y: at.y + cy * ctx.scale }
  return levelLabels({ ...placed, shape: { ...shape, textBox } }, text, at, group, ctx, behind).map(
    (label) => {
      const centre = turnedPoint(
        { x: label.x + label.width / 2, y: label.y + label.height / 2 },
        middle,
        turn,
      )
      return {
        ...label,
        x: centre.x - label.width / 2,
        y: centre.y - label.height / 2,
        rotation: turn,
      } as Shape
    },
  )
}

function levelLabels(
  placed: Placed,
  text: string,
  at: Point,
  group: string | undefined,
  ctx: Context,
  behind: string | null = null,
): Shape[] {
  const { shape } = placed
  const parts = mixed(shape, text) ? stretches(shape, text) : undefined
  if (!parts) return [labelFor(placed, text, at, group, ctx, behind)]
  const block = shape.textBox
  const width = block.width > 4 ? block.width : undefined
  const heights = parts.map((part) => {
    const size = lettering({ ...shape.textStyle, size: part.size }, behind).fontSize
    const lines = width
      ? wrapped(part.text.trim() ? part.text : ' ', size, width)
      : part.text.split('\n').length
    return lines * size * LINE
  })
  const total = heights.reduce((sum, height) => sum + height, 0)
  // Visio never clips: taller text runs past the block below, above or evenly, as it is aligned
  const vertical = shape.textStyle.vertical
  let y =
    vertical === 'top'
      ? block.y
      : vertical === 'bottom'
        ? block.y + block.height - total
        : block.y + (block.height - total) / 2
  const together = group ?? ctx.nextId()
  return parts.map((part, index) => {
    const { size, bold, italic, underline, color } = part
    const piece: VisioShape = {
      ...shape,
      textRuns: undefined,
      textStyle: { ...shape.textStyle, size, bold, italic, underline, color, vertical: 'top' },
      textBox: { ...block, y, height: heights[index] },
    }
    y += heights[index]
    return labelFor({ ...placed, shape: piece }, part.text, at, together, ctx, behind)
  })
}

// The middle of the text block lies on the shape, so the shape's fill is what shows behind it.
function over(shape: VisioShape): boolean {
  return covers(shape, shape.textBox)
}

function covers({ box, rotation }: VisioShape, textBox: VisioBox): boolean {
  const turn = (-rotation * Math.PI) / 180
  const dx = textBox.x + textBox.width / 2 - (box.x + box.width / 2)
  const dy = textBox.y + textBox.height / 2 - (box.y + box.height / 2)
  const x = dx * Math.cos(turn) - dy * Math.sin(turn)
  const y = dx * Math.sin(turn) + dy * Math.cos(turn)
  return Math.abs(x) <= box.width / 2 && Math.abs(y) <= box.height / 2
}

// The text block sits in the middle of the shape, where the board writes a shape's text.
function centred(shape: VisioShape): boolean {
  const { box, textBox, textStyle } = shape
  const dx = textBox.x + textBox.width / 2 - (box.x + box.width / 2)
  const dy = textBox.y + textBox.height / 2 - (box.y + box.height / 2)
  return (
    textStyle.vertical === 'middle' &&
    textStyle.align === 'center' &&
    Math.abs(dx) <= Math.max(3, box.width * 0.15) &&
    Math.abs(dy) <= Math.max(3, box.height * 0.2)
  )
}

const unit = (value: number): string => {
  const text = value.toFixed(4).replace(/\.?0+$/, '')
  return text === '-0' ? '0' : text
}

interface Piece {
  path: Pick<VisioPath, 'segments'>
  fill: string | null
  stroke: string | null
  weight: number
  dash?: Dash
  filling: { fillOpacity?: number; gradient?: Gradient }
}

// A metafile inside a stencil shape, as pieces laid where the picture is on the page.
function metafilePieces(shape: VisioShape): Piece[] {
  const { image, box } = shape
  if (!image || !METAFILE_MIME.test(image.mime)) return []
  const turn = (shape.rotation * Math.PI) / 180
  const centre = { x: box.x + box.width / 2, y: box.y + box.height / 2 }
  // flips, then the turn about the middle of the box, as the reader reports them
  const place = (u: number, v: number): [number, number] => {
    const dx = ((shape.flipX ? 1 - u : u) - 0.5) * box.width
    const dy = ((shape.flipY ? 1 - v : v) - 0.5) * box.height
    const whole = (value: number) => Math.round(value * 1000) / 1000
    return [
      whole(centre.x + dx * Math.cos(turn) - dy * Math.sin(turn)),
      whole(centre.y + dx * Math.sin(turn) + dy * Math.cos(turn)),
    ]
  }
  return (metafileParts(image.bytes) ?? []).map((part) => ({
    path: {
      segments: (part.d.match(/[MLCZ][^MLCZ]*/g) ?? []).map((token): VisioSegment => {
        const values = (token.match(/-?[\d.]+/g) ?? []).map(Number)
        const placed = values.flatMap((value, index) =>
          index % 2 === 0 ? place(value, values[index + 1] ?? 0) : [],
        )
        return token[0] === 'Z' ? ['Z'] : ([token[0], ...placed] as VisioSegment)
      }),
    },
    fill: hex(part.fill),
    stroke: hex(part.stroke),
    weight: part.weight * box.width,
    filling: {},
  }))
}

function drawingOf(
  shapes: VisioShape[],
  at: Point,
  ctx: Context,
  pictures = true,
): Drawing | undefined {
  const pieces = shapes.flatMap((shape): Piece[] =>
    [
      ...shape.paths.map((path) => ({
        path,
        // a stroked outline keeps the colour of a fill nothing shows of
        fill: !path.filled
          ? null
          : (painted(shape.fill) ??
            (path.stroked && hex(shape.line.color) ? hex(shape.fill.color) : null)),
        stroke: path.stroked ? hex(shape.line.color) : null,
        weight: shape.line.weight,
        dash: dashOf(shape.line),
        filling: path.filled ? filling(shape.fill) : {},
      })),
      ...(pictures ? metafilePieces(shape) : []),
    ].filter((piece) => piece.fill !== null || piece.stroke !== null),
  )
  // pictures that would take the drawing past what one object holds are left out of it
  const retry = () =>
    pictures && shapes.some((shape) => shape.image) ? drawingOf(shapes, at, ctx, false) : undefined
  if (pieces.length === 0) return
  if (pieces.length > MAX_OUTLINE_PARTS) return retry()
  let left = Infinity
  let top = Infinity
  let right = -Infinity
  let bottom = -Infinity
  for (const { path } of pieces) {
    for (const segment of path.segments) {
      for (let i = 1; i + 1 < segment.length; i += 2) {
        const x = segment[i] as number
        const y = segment[i + 1] as number
        left = Math.min(left, x)
        right = Math.max(right, x)
        top = Math.min(top, y)
        bottom = Math.max(bottom, y)
      }
    }
  }
  if (!Number.isFinite(left + top + right + bottom)) return
  const width = Math.max(1, right - left)
  const height = Math.max(1, bottom - top)
  const fills = new Set(pieces.map((piece) => piece.fill).filter((fill) => fill !== null))
  const strokes = new Set(pieces.map((piece) => piece.stroke).filter((stroke) => stroke !== null))
  const fillings = new Set(
    pieces.filter((piece) => piece.fill !== null).map((piece) => JSON.stringify(piece.filling)),
  )
  const shared = fills.size <= 1 && fillings.size === 1
  const dashes = new Set(pieces.filter((piece) => piece.stroke !== null).map((piece) => piece.dash))
  let length = 0
  const parts = pieces.map((piece): Part => {
    const d = piece.path.segments
      .map((segment) => {
        const numbers: string[] = []
        for (let i = 1; i + 1 < segment.length; i += 2) {
          numbers.push(
            unit(((segment[i] as number) - left) / width),
            unit(((segment[i + 1] as number) - top) / height),
          )
        }
        return segment[0] + numbers.join(' ')
      })
      .join('')
    length += d.length
    return {
      d,
      // one fill or stroke for the whole drawing stays the object's own, so it can be recolored
      ...(piece.fill === null ? { fill: 'none' } : fills.size > 1 ? { fill: piece.fill } : {}),
      ...(piece.stroke === null
        ? { stroke: 'none' }
        : strokes.size > 1
          ? { stroke: piece.stroke }
          : {}),
      ...(shared || piece.filling.fillOpacity === undefined
        ? {}
        : { opacity: piece.filling.fillOpacity }),
      ...(shared || !piece.filling.gradient ? {} : { gradient: piece.filling.gradient }),
    }
  })
  if (length > MAX_OUTLINE_LENGTH) return retry()
  const [dash] = dashes.size === 1 ? [...dashes] : []
  return {
    box: {
      x: at.x + left * ctx.scale,
      y: at.y + top * ctx.scale,
      width: width * ctx.scale,
      height: height * ctx.scale,
    },
    parts,
    color: [...fills][0] ?? '#ffffff',
    ground:
      pieces.find((piece) => piece.fill !== null && piece.filling.fillOpacity !== 0)?.fill ??
      '#ffffff',
    stroke: [...strokes][0] ?? 'none',
    weight: Math.max(...pieces.map((piece) => (piece.stroke === null ? 0 : piece.weight))),
    ...(dash ? { dash } : {}),
    filling: shared ? pieces.find((piece) => piece.fill !== null)!.filling : {},
  }
}

// A bitmap is kept at twice the size it is shown at, in the format the board holds pictures in,
// and as the part of it the drawing shows.
function decoded(placed: Placed, ctx: Context): Picture | undefined {
  const image = placed.shape.image
  const bitmap = image?.mime === 'image/bmp'
  if (!image || (!bitmap && !image.crop && image.bytes.length <= LARGE_PICTURE))
    return image ?? undefined
  const { crop } = image
  const wide = placed.box.width * 2
  const high = placed.box.height * 2
  const key = [wide, high, crop?.left, crop?.top, crop?.width, crop?.height].join()
  let made = ctx.decoded.get(image.bytes)
  if (!made) ctx.decoded.set(image.bytes, (made = new Map()))
  if (!made.has(key)) made.set(key, read(image, wide, high, bitmap, ctx))
  return made.get(key)
}

function read(
  image: NonNullable<VisioShape['image']>,
  wide: number,
  high: number,
  bitmap: boolean,
  ctx: Context,
): Picture | undefined {
  // without a size it is no format that gets decoded, and comes through as it is
  const pixels = pixelCount(image.bytes)
  if (pixels !== undefined) {
    const cost = pixels * (bitmap ? BITMAP_COST : 1)
    if (pixels > MAX_PICTURE_PIXELS || cost > ctx.pixelsLeft) return
    ctx.pixelsLeft -= cost
  }
  const { crop } = image
  if (!bitmap) return ctx.fitPicture?.(image, wide, high, crop) ?? image
  // the part shown is what is kept at twice its size, so the whole is read that much larger
  const whole = bitmapPixels(image.bytes, wide / (crop?.width ?? 1), high / (crop?.height ?? 1))
  if (!whole) return
  const shown = crop ? cutPixels(whole, crop) : whole
  return ctx.encodePicture?.(shown) ?? { mime: 'image/png', bytes: pngOf(shown) }
}

function picture(placed: Placed, ctx: Context): string | undefined {
  if (ctx.imageBytes >= ctx.imageBudget) return
  const image = decoded(placed, ctx)
  const size = image?.bytes.length ?? 0
  if (!image || size === 0 || !IMAGE_MIME.test(image.mime) || size > ctx.maxImageBytes) return
  const length = Math.ceil(size / 3) * 4
  if (length > MAX_IMAGE_SRC || ctx.imageBytes + length > ctx.imageBudget) return
  ctx.imageBytes += length
  return `data:${image.mime};base64,${Buffer.from(image.bytes).toString('base64')}`
}

// A metafile's drawing as outlines, where it is one the board can hold as an object's outline.
function outlines(image: VisioShape['image']) {
  if (!image || !METAFILE_MIME.test(image.mime)) return
  const parts = metafileParts(image.bytes)
  if (!parts || parts.length > MAX_OUTLINE_PARTS) return
  if (parts.reduce((sum, part) => sum + part.d.length, 0) > MAX_OUTLINE_LENGTH) return
  return parts
}

/** A metafile picture the import can only leave an empty box for: it paints text or bitmaps. */
export interface UndrawnPicture {
  // where its page is in the drawing's pages or, for a background, in its backgrounds
  page: number
  background: boolean
  id: string
  mime: string
  bytes: Uint8Array
  // the size it is shown at, in px
  width: number
  height: number
}

/** The pictures of a drawing that have to be drawn as bitmaps before the board can show them. */
export function undrawnPictures(document: VisioDocument): UndrawnPicture[] {
  const of = (pages: VisioPage[], background: boolean) =>
    pages.flatMap((page, index) => {
      const byId = new Map(page.shapes.map((shape) => [shape.id, shape]))
      // a part of a stencil shape is drawn with the shape, as outlines only
      const folded = (shape: VisioShape): boolean => {
        const parent = shape.parentId === null ? undefined : byId.get(shape.parentId)
        return (
          parent !== undefined &&
          (parent.masterName !== null || parent.kind !== 'group' || folded(parent))
        )
      }
      return page.shapes.flatMap((shape) => {
        const { image, box } = shape
        if (shape.kind !== 'image' || !shape.visible || !image || folded(shape)) return []
        if (!/^image\/(x-)?(emf|wmf)$/.test(image.mime) || outlines(image)) return []
        // drawn whole, at the size that leaves the part the shape shows as large as the shape
        const width = box.width / (image.crop?.width || 1)
        const height = box.height / (image.crop?.height || 1)
        return [{ page: index, background, id: shape.id, ...image, width, height }]
      })
    })
  return [...of(document.pages, false), ...of(document.backgrounds, true)]
}

// A metafile's drawing as the outlines of one object; its commonest pen is the object's stroke.
function traced(placed: Placed) {
  const parts = outlines(placed.shape.image)
  if (!parts) return
  const pens = new Map<number, number>()
  for (const part of parts)
    if (part.stroke !== null) pens.set(part.weight, (pens.get(part.weight) ?? 0) + 1)
  const [weight] = [...pens].sort((a, b) => b[1] - a[1])[0] ?? []
  // the fill that covers the most is the one words on the picture are read against
  const reach = (d: string) => {
    const values = (d.match(/-?[\d.]+/g) ?? []).map(Number)
    const xs = values.filter((_, index) => index % 2 === 0)
    const ys = values.filter((_, index) => index % 2 === 1)
    return (Math.max(...xs) - Math.min(...xs)) * (Math.max(...ys) - Math.min(...ys))
  }
  const ground = parts
    .filter((part) => part.fill !== null)
    .sort((a, b) => reach(b.d) - reach(a.d))[0]
  return {
    color: ground?.fill ?? '#ffffff',
    ...(weight === undefined
      ? { stroke: 'none' as const }
      : {
          stroke: parts.find((part) => part.stroke !== null)?.stroke ?? INK,
          strokeWidth: clamp(Math.round(weight * placed.box.width * 100) / 100, 0.5, 24),
        }),
    outline: parts.map((part) => ({
      d: part.d,
      fill: part.fill ?? ('none' as const),
      stroke: part.stroke ?? ('none' as const),
    })),
  }
}

function objectsFor(placed: Placed, at: Point, ctx: Context): Shape[] {
  const { shape, box, kind } = placed
  const text = placed.text.slice(0, 20000)
  const group = placed.group
  if (kind === 'text') return text ? labelsFor(placed, text, at, group, ctx) : []
  const drawing = placed.drawing
  const drawn = drawing !== undefined || placed.fill !== null || hex(placed.line.color) !== null
  if (!drawn && (kind === 'unknown' || kind === 'group'))
    return text ? labelsFor(placed, text, at, group, ctx) : []
  const turn = placed.turn
  const base = {
    id: ctx.nextId(),
    ...box,
    ...(group ? { group } : {}),
    ...(turn ? { rotation: turn } : {}),
  }
  if (kind === 'image') {
    const src = picture(placed, ctx)
    if (src) return [{ ...base, type: 'image', color: '#ffffff', src }]
    const trace = traced(placed)
    if (trace) {
      const askew = textTurn(shape) !== (turn ?? 0)
      const apart = text !== '' && (askew || !centred(shape) || mixed(shape, text))
      const together = apart ? (group ?? ctx.nextId()) : group
      return [
        {
          ...base,
          ...(together ? { group: together } : {}),
          ...trace,
          type: 'rectangle',
          text: apart ? '' : text,
          ...(text && !apart ? lettering(shape.textStyle, trace.color) : {}),
        },
        ...(apart
          ? labelsFor(placed, text, at, together, ctx, over(shape) ? trace.color : null)
          : []),
      ]
    }
    ctx.count.pictures++
    return [
      {
        ...base,
        type: 'rectangle',
        color: '#ffffff',
        text,
        ...(text ? lettering(shape.textStyle, null) : {}),
      },
    ]
  }
  if (kind === 'container' || kind === 'swimlane') {
    const header = (shape.container?.header ?? '').trim() || text
    const bar = placed.heading
    return [
      {
        ...base,
        type: 'frame',
        color: '#ffffff',
        text: header.slice(0, 20000),
        ...(placed.fill || bar || hex(placed.line.color)
          ? {
              ...stroking(placed.line),
              container: {
                ...(placed.fill ? { fill: placed.fill } : {}),
                ...(bar ? { heading: { height: bar.height, color: bar.color } } : {}),
              },
            }
          : {}),
        ...(placed.fill && placed.opacity !== undefined ? { fillOpacity: placed.opacity } : {}),
        ...(bar ? lettering(bar.style ?? shape.textStyle, bar.color) : {}),
      },
    ]
  }
  const library = drawing ? undefined : (nameShape(shape, kind) ?? LIBRARY_KIND[kind])
  const def = libraryEntry(library)
  const glyph = def !== undefined && 'glyph' in def
  // words outside the middle of the shape become an object of their own, kept with it
  // words turned another way than the object is on the board are set beside it
  const askew = textTurn(shape) !== (turn ?? 0)
  const apart = text !== '' && (askew || (!glyph && (!centred(shape) || mixed(shape, text))))
  const together = apart ? (group ?? ctx.nextId()) : group
  // a fill nothing shows of keeps its colour, and is read as no fill at all
  const clear =
    !drawing && !glyph && placed.fill === null && shape.fill.opacity === 0
      ? hex(shape.fill.color)
      : null
  const fill = drawing ? drawing.color : (placed.fill ?? clear ?? (glyph ? def.color : '#ffffff'))
  const hollow = !drawing && placed.fill === null && !glyph
  const seen = drawing ? drawing.ground : fill
  const common = {
    ...base,
    ...(together ? { group: together } : {}),
    color: fill,
    text: apart ? '' : text,
    ...(drawing
      ? {
          stroke: drawing.stroke,
          ...(drawing.stroke === 'none'
            ? {}
            : {
                strokeWidth: thickness(drawing.weight),
                ...(drawing.dash ? { dash: drawing.dash } : {}),
              }),
          ...drawing.filling,
        }
      : {
          ...stroking(placed.line),
          // only the shape's own fill is known to be the one drawn
          ...((placed.fill !== null && placed.fill === hex(shape.fill.color)) || clear !== null
            ? filling(shape.fill)
            : {}),
        }),
    ...(hollow && clear === null ? { noFill: true } : {}),
    ...(text && !apart ? lettering(shape.textStyle, hollow ? null : seen) : {}),
  }
  const label = apart
    ? labelsFor(placed, text, at, together, ctx, hollow || !over(shape) ? null : seen)
    : []
  if (drawing) {
    return [{ ...common, ...drawing.box, type: 'rectangle', outline: drawing.parts }, ...label]
  }
  if (kind === 'ellipse' || kind === 'diamond') return [{ ...common, type: kind }, ...label]
  const native = def && 'type' in def ? def.type : undefined
  if (native && native !== 'rectangle') return [{ ...common, type: native }, ...label]
  if (!library && (kind === 'group' || kind === 'unknown')) ctx.count.boxes++
  return [{ ...common, type: 'rectangle', ...(library ? { shape: library } : {}) }, ...label]
}

interface Lane {
  placed: Placed
  box: VisioBox
}

interface Pool {
  lanes: Lane[]
  vertical: boolean
}

function pools(lanes: Lane[], tolerance: number): Pool[] {
  const near = (a: number, b: number) => Math.abs(a - b) <= tolerance
  const left = new Set(lanes)
  const found: Pool[] = []
  for (const vertical of [false, true]) {
    const start = (lane: Lane) => (vertical ? lane.box.x : lane.box.y)
    const thickness = (lane: Lane) => (vertical ? lane.box.width : lane.box.height)
    const aligned = (a: Lane, b: Lane) =>
      vertical
        ? near(a.box.y, b.box.y) && near(a.box.height, b.box.height)
        : near(a.box.x, b.box.x) && near(a.box.width, b.box.width)
    const sorted = [...left].sort((a, b) => start(a) - start(b))
    for (const first of sorted) {
      if (!left.has(first)) continue
      const run = [first]
      for (;;) {
        const last = run[run.length - 1]
        const next = sorted.find(
          (lane) =>
            left.has(lane) &&
            !run.includes(lane) &&
            aligned(last, lane) &&
            near(start(last) + thickness(last), start(lane)),
        )
        if (!next) break
        run.push(next)
      }
      if (run.length < 2) continue
      for (const lane of run) left.delete(lane)
      found.push({ lanes: run, vertical })
    }
  }
  for (const lane of left) found.push({ lanes: [lane], vertical: lane.box.height > lane.box.width })
  return found
}

function contains(outer: VisioBox, inner: VisioBox, tolerance: number): boolean {
  return (
    outer.x <= inner.x + tolerance &&
    outer.y <= inner.y + tolerance &&
    outer.x + outer.width >= inner.x + inner.width - tolerance &&
    outer.y + outer.height >= inner.y + inner.height - tolerance
  )
}

function union(boxes: VisioBox[]): VisioBox {
  const x = Math.min(...boxes.map((box) => box.x))
  const y = Math.min(...boxes.map((box) => box.y))
  return {
    x,
    y,
    width: Math.max(...boxes.map((box) => box.x + box.width)) - x,
    height: Math.max(...boxes.map((box) => box.y + box.height)) - y,
  }
}

function thin(points: Point[], most: number): Point[] {
  if (points.length <= most) return points
  return Array.from(
    { length: most },
    (_, index) => points[Math.round((index * (points.length - 1)) / (most - 1))],
  )
}

// The axis a line drawn straight runs along.
function level(points: Point[], scale: number): 'upright' | 'flat' | undefined {
  const spread = (pick: (point: Point) => number) => {
    const values = points.map(pick)
    return Math.max(...values) - Math.min(...values)
  }
  const wide = spread((point) => point.x)
  const tall = spread((point) => point.y)
  if (Math.min(wide, tall) > scale) return
  return wide < tall ? 'upright' : 'flat'
}

function lineFor(
  connector: VisioConnector,
  at: Point,
  ids: ReadonlyMap<string, Shape>,
  group: string | undefined,
  ctx: Context,
): Shape | undefined {
  const place = (point: Point) => ({
    x: at.x + point.x * ctx.scale,
    y: at.y + point.y * ctx.scale,
  })
  let points = (connector.points.length >= 2 ? connector.points : [connector.begin, connector.end])
    .map(place)
    .filter((point, index, all) => {
      const previous = all[index - 1]
      return !previous || Math.hypot(point.x - previous.x, point.y - previous.y) > 0.01
    })
  if (points.length < 2) return
  points = thin(points, 12000)
  const target = (id: string | null) => {
    const shape = id === null ? undefined : ids.get(id)
    return shape && connectable(shape) ? shape.id : undefined
  }
  let from = target(connector.beginShapeId)
  let to = target(connector.endShapeId)
  if (from && from === to) from = to = undefined
  // what each end shows; a line marked at its start alone runs the other way on the board
  let start: LineEnd = connector.beginArrow ? (connector.beginHead ?? 'open') : 'none'
  let end: LineEnd = connector.endArrow ? (connector.endHead ?? 'open') : 'none'
  if (start !== 'none' && end === 'none') {
    points = points.reverse()
    ;[from, to] = [to, from]
    ;[start, end] = [end, start]
  }
  const base = {
    id: ctx.nextId(),
    x: 0,
    y: 0,
    width: 1,
    height: 1,
    color: hex(connector.line.color) ?? INK,
    strokeWidth: thickness(connector.line.weight),
    ...(dashOf(connector.line) ? { dash: dashOf(connector.line) } : {}),
    ...(group ? { group } : {}),
  }
  const label = connector.text.trim().slice(0, 200)
  const first = points[1]
  let drawn = thin(points, 64)
  const lie = level(drawn, ctx.scale)
  // a curved connector drawn as a straight line, at whatever slant, stays one
  const bowed = drawn.some(
    (point) =>
      Math.abs(
        (drawn[drawn.length - 1].x - drawn[0].x) * (point.y - drawn[0].y) -
          (drawn[drawn.length - 1].y - drawn[0].y) * (point.x - drawn[0].x),
      ) >
      ctx.scale *
        Math.hypot(drawn[drawn.length - 1].x - drawn[0].x, drawn[drawn.length - 1].y - drawn[0].y),
  )
  // a path round the outside of both its objects is not one the board routes: it keeps its bends
  const round = (from?: string, to?: string): boolean => {
    const ends = [...new Set(ids.values())].filter((shape) => shape.id === from || shape.id === to)
    if (!from || !to || ends.length !== 2 || drawn.length < 4) return false
    const [xs, ys] = [drawn.map((p) => p.x), drawn.map((p) => p.y)]
    // a turned shape reaches past the box it is kept in
    const [a, b] = ends.map((shape) => {
      const turn = (('rotation' in shape ? (shape.rotation ?? 0) : 0) * Math.PI) / 180
      const [cos, sin] = [Math.abs(Math.cos(turn)), Math.abs(Math.sin(turn))]
      const width = cos * shape.width + sin * shape.height
      const height = sin * shape.width + cos * shape.height
      return {
        x: shape.x + (shape.width - width) / 2,
        y: shape.y + (shape.height - height) / 2,
        width,
        height,
      }
    })
    const out = Math.max(
      Math.min(a.x, b.x) - Math.min(...xs),
      Math.max(...xs) - Math.max(a.x + a.width, b.x + b.width),
      Math.min(a.y, b.y) - Math.min(...ys),
      Math.max(...ys) - Math.max(a.y + a.height, b.y + b.height),
    )
    return connector.routing === 'rightAngle' && out >= 2 * ctx.scale
  }
  const linked = (from?: string, to?: string) => {
    const attached = Boolean(from || to)
    const elbow = attached && connector.routing === 'rightAngle' && !round(from, to)
    const curved = attached && bowed && connector.routing === 'curved'
    return {
      ...(from ? { from } : {}),
      ...(to ? { to } : {}),
      ...(attached
        ? {
            route: elbow
              ? ('elbow' as const)
              : curved
                ? ('curved' as const)
                : ('straight' as const),
          }
        : {}),
      ...((elbow || curved) && from && to
        ? {
            axis:
              Math.abs(first.x - points[0].x) >= Math.abs(first.y - points[0].y)
                ? ('horizontal' as const)
                : ('vertical' as const),
          }
        : {}),
    }
  }
  // a line drawn straight stays straight: an end the board would bend it toward is let go,
  // and the free end moves the little it takes to face the one still attached
  if ((from || to) && lie) {
    const byId = new Map([...ids.values()].map((shape) => [shape.id, shape]))
    const routed = (line: Point[], from?: string, to?: string) => {
      const trial = { ...base, type: 'arrow' as const, points: [], ...linked(from, to) }
      return routePoints(arrowThrough(trial, held(trial, line)), byId)
    }
    if (routed(drawn, from, to).length > 2) {
      const upright = lie === 'upright'
      const one = ([from, to] as const)
        .map((kept, index) => {
          const ends: [string | undefined, string | undefined] =
            index === 0 ? [kept, undefined] : [undefined, kept]
          const path = routed(drawn, ...ends)
          const face = index === 0 ? path[0] : path[path.length - 1]
          const free = index === 0 ? drawn[drawn.length - 1] : drawn[0]
          const moved = upright ? { x: face.x, y: free.y } : { x: free.x, y: face.y }
          const line = index === 0 ? [drawn[0], moved] : [moved, drawn[drawn.length - 1]]
          const shift = Math.hypot(moved.x - free.x, moved.y - free.y)
          return { ends, line, shift }
        })
        .filter(
          ({ ends, line, shift }) =>
            (ends[0] || ends[1]) && shift <= 4 * ctx.scale && routed(line, ...ends).length === 2,
        )
        .sort((a, b) => a.shift - b.shift)[0]
      ;[from, to] = one?.ends ?? [undefined, undefined]
      if (one) drawn = one.line
      points = drawn
    }
  }
  if (!from && !to && !connector.beginArrow && !connector.endArrow && !label) {
    const left = Math.min(...points.map((p) => p.x))
    const top = Math.min(...points.map((p) => p.y))
    return {
      ...base,
      type: 'pen',
      x: left,
      y: top,
      width: Math.max(1, Math.max(...points.map((p) => p.x)) - left),
      height: Math.max(1, Math.max(...points.map((p) => p.y)) - top),
      points: points.map((p) => ({ x: p.x - left, y: p.y - top })),
    }
  }
  const arrow = withLineEnds(
    {
      ...base,
      type: 'arrow',
      points: [],
      ...linked(from, to),
      ...(label ? { label, ...lettering(connector.textStyle, null) } : {}),
      // its own line jumps, or its page's where they are not the board's
      ...(connector.jump || ctx.pageJump ? { jump: connector.jump ?? ctx.pageJump } : {}),
    },
    start,
    end,
  )
  return arrowThrough(arrow, round(from, to) ? drawn : held(arrow, drawn))
}

// A straight line held by its objects is drawn between them: the board would keep inner points
// as bends, and a Visio connector's drawn path is not one the board keeps.
function held(arrow: ArrowShape, line: Point[]): Point[] {
  const straight = (arrow.route ?? 'straight') === 'straight'
  return straight && (arrow.from || arrow.to) ? [line[0], line[line.length - 1]] : line
}

// What a page's connectors hop by on a board whose line jumps are `board`: nothing when the
// page's are the same, else the page's style, or never when the page has none.
function jumpsApart(
  page: VisioJump | undefined,
  board: VisioJump | undefined,
): NonNullable<ArrowShape['jump']> | undefined {
  if (page?.style === board?.style && page?.on === board?.on) return undefined
  return page?.style ?? 'never'
}

function pageObjects(page: VisioPage, at: Point, ctx: Context): Shape[] {
  const children = new Map<string, VisioShape[]>()
  for (const shape of page.shapes) {
    if (shape.parentId === null) continue
    children.set(shape.parentId, [...(children.get(shape.parentId) ?? []), shape])
  }
  const descendants = (id: string, seen = new Set<string>()): VisioShape[] => {
    if (seen.has(id)) return []
    seen.add(id)
    return (children.get(id) ?? []).flatMap((child) =>
      child.visible ? [child, ...descendants(child.id, seen)] : [],
    )
  }
  const hidden = new Set<string>()
  // the object a stencil shape's parts were folded into
  const owner = new Map<string, string>()
  const groups = new Map<string, string>()
  const placed: Placed[] = []
  // the corner picture of a container, with the container it belongs to
  const marked = new Map<Placed, Placed>()
  for (const shape of page.shapes) {
    const parent = shape.parentId
    if (!shape.visible || (parent !== null && hidden.has(parent))) {
      hidden.add(shape.id)
      continue
    }
    if (parent !== null && owner.has(parent)) {
      owner.set(shape.id, owner.get(parent)!)
      continue
    }
    const group = parent === null ? undefined : groups.get(parent)
    const parts = descendants(shape.id)
    const whole = parts.length > 0 && (shape.masterName !== null || shape.kind !== 'group')
    if (parts.length > 0 && !whole) {
      groups.set(shape.id, group ?? ctx.nextId())
      if (!shape.text.trim()) continue
    }
    if (whole) owner.set(shape.id, shape.id)
    let kind = shape.kind
    let text = shape.text.trim()
    let fill = painted(shape.fill)
    let paint = shape.fill
    let line = shape.line
    let several = shape.paths.length > 1
    let worded = shape
    let lettered: VisioShape[] = []
    // a container with no outline of its own is drawn by its parts alone
    if (kind === 'container' && shape.paths.length === 0) {
      fill = null
      line = { ...line, color: null }
    }
    if (whole) {
      const outlines = parts.filter(
        (part) =>
          part.kind !== 'text' &&
          part.kind !== 'group' &&
          (painted(part.fill) !== null || hex(part.line.color) !== null),
      )
      const area = (part: VisioShape) => part.box.width * part.box.height
      const largest = outlines.reduce<VisioShape | undefined>(
        (best, part) => (!best || area(part) > area(best) ? part : best),
        undefined,
      )
      if (kind === 'group' && largest && outlines.every((part) => part.kind === largest.kind))
        kind = largest.kind
      several ||= outlines.length > 1 || outlines.some((part) => part.paths.length > 1)
      if (kind !== 'container' && hex(line.color) === null && largest) line = largest.line
      if (!text) {
        const texts = parts.filter((part) => part.text.trim())
        // one part's words keep that part's text block and lettering
        if (texts.length === 1) {
          const [{ textBox, textStyle, textRuns, textRotation, rotation }] = texts
          worded = {
            ...shape,
            textBox,
            textStyle,
            textRuns,
            textRotation: textRotation ?? rotation,
          }
        }
        if (texts.length > 1 && kind !== 'container' && kind !== 'swimlane') lettered = texts
        else text = texts.map((part) => part.text.trim()).join('\n')
      }
      if (kind === 'container') {
        // only a part as large as the container is its ground; a smaller one is an icon or a tab
        const spans = (part: VisioShape) =>
          part.box.width >= shape.box.width * 0.9 && part.box.height >= shape.box.height * 0.9
        const ground = parts.filter(spans)
        const under = ground.find((part) => painted(part.fill))
        if (fill === null && under) {
          fill = painted(under.fill)
          paint = under.fill
        }
        if (hex(line.color) === null)
          line = ground.find((part) => hex(part.line.color))?.line ?? line
      } else {
        fill ??= painted(
          parts.filter((part) => painted(part.fill)).sort((a, b) => area(b) - area(a))[0]?.fill,
        )
      }
    } else if (parts.length > 0) {
      kind = 'text'
    }
    const stand = standing(shape, kind)
    // what the board has no shape for, or cannot turn, is drawn from its own outlines
    const own =
      !SHAPELESS.has(kind) &&
      ((several && !FLOWCHART.has(kind)) || kind === 'group' || kind === 'unknown' || !stand.kept)
    const drawing = own ? drawingOf(whole ? [shape, ...parts] : [shape], at, ctx) : undefined
    if (!drawing && !stand.kept) ctx.count.rotated++
    placed.push({
      shape: worded,
      kind,
      text,
      fill,
      line,
      drawing,
      ...(whole && kind === 'container' ? { heading: headingOf(shape, parts, ctx.scale) } : {}),
      ...(kind === 'swimlane' || kind === 'container' ? { band: bandOf(parts) } : {}),
      ...(kind === 'container' && fill !== null && (paint.opacity ?? 1) < 1
        ? { opacity: paint.opacity }
        : {}),
      ...(!drawing && stand.turn ? { turn: stand.turn } : {}),
      box: boxOf(shape, stand.swap, at, ctx),
      group:
        parts.length > 0 && !whole
          ? groups.get(shape.id)
          : lettered.length > 0
            ? (group ?? ctx.nextId())
            : group,
      ...(lettered.length > 0
        ? {
            labels: lettered.map((part) => {
              // what is painted under the words: the last filled piece of the drawing up to
              // the part, or the object's own box
              const under = drawing
                ? [shape, ...parts.slice(0, parts.indexOf(part) + 1)]
                    .filter(
                      (piece) =>
                        painted(piece.fill) !== null &&
                        piece.paths.some((path) => path.filled) &&
                        covers(piece, part.textBox),
                    )
                    .at(-1)?.fill.color
                : covers(shape, part.textBox)
                  ? fill
                  : null
              return { part, behind: hex(under) }
            }),
          }
        : {}),
    })
    // the picture a container carries in a corner is drawn as an object of its own, over it;
    // a part as long as the container is its title bar, not a picture
    const frame = placed.at(-1)!
    for (const mark of kind === 'container' ? (children.get(shape.id) ?? []) : []) {
      const pieces = descendants(mark.id)
      const small = mark.box.width <= shape.box.width / 2 && mark.box.height <= shape.box.height / 2
      if (mark.kind !== 'group' || !mark.visible || !small || mark.text.trim()) continue
      if (!pieces.some((piece) => painted(piece.fill)) || pieces.some((piece) => piece.text.trim()))
        continue
      const drawing = drawingOf([mark, ...pieces], at, ctx)
      if (!drawing) continue
      const made: Placed = {
        shape: mark,
        kind: 'group',
        text: '',
        fill: null,
        line: mark.line,
        drawing,
        box: boxOf(mark, false, at, ctx),
        // like everything else in a frame, it is not tied to it: a grouped frame is no frame
        // to the board's layout
        group: frame.group,
      }
      placed.push(made)
      marked.set(made, frame)
    }
  }

  const tolerance = 2 * ctx.scale
  const banded = placed.filter((item) => item.kind === 'swimlane')
  // the list Visio keeps its lanes in is drawn as a lane of its own, around them: not one here
  const lists = new Set(
    banded.filter(
      (item) =>
        /\blist\b/i.test(item.shape.masterName ?? '') &&
        banded.some((lane) => lane !== item && contains(item.box, lane.box, tolerance)),
    ),
  )
  const lanes = banded
    .filter((item) => !lists.has(item))
    .map((item) => ({ placed: item, box: item.box }))
  const poolOf = new Map<Placed, Pool>()
  const titleOf = new Map<Pool, Placed>()
  const titles = new Set<Placed>()
  for (const pool of pools(lanes, tolerance)) {
    for (const lane of pool.lanes) poolOf.set(lane.placed, pool)
    const around = union(pool.lanes.map((lane) => lane.box))
    const title = placed
      .filter(
        (item) =>
          item.kind === 'container' && !titles.has(item) && contains(item.box, around, tolerance),
      )
      .sort((a, b) => a.box.width * a.box.height - b.box.width * b.box.height)[0]
    if (title) {
      titles.add(title)
      titleOf.set(pool, title)
    }
  }

  // what each shape and line became, with its place in the page's drawing order
  const drawn: { order: number; made: Shape[] }[] = []
  const ids = new Map<string, Shape>()
  const marks = new Map<Shape, Shape[]>()
  const built = new Set<Pool>()
  let last = 0
  for (const item of placed) {
    const order = (last = item.shape.order ?? last)
    const objects = { push: (...made: Shape[]) => drawn.push({ order, made }) }
    // a container that became a pool's title takes its corner picture with it
    if (titles.has(item) || lists.has(item) || titles.has(marked.get(item)!)) continue
    const pool = poolOf.get(item)
    if (pool) {
      if (built.has(pool)) continue
      built.add(pool)
      const around = union(pool.lanes.map((lane) => lane.box))
      const title = titleOf.get(pool)
      const heading = (title?.shape.container?.header ?? title?.text ?? '').trim()
      // the title bar where the drawing has it: a row of phases may lie between it and the lanes
      const bar =
        title?.heading && title.box.y + title.heading.height <= around.y + tolerance
          ? { y: title.box.y, height: title.heading.height }
          : {}
      // a bar with no words of its own is lettered as the container that carries them
      const ink = hex((title?.heading?.style ?? title?.shape.textStyle)?.color)
      const edge = hex(title?.line.color)
      // a title the drawing sets down the side is still painted as the drawing paints it
      const titled = title?.heading
        ? {
            ...bar,
            color: title.heading.color,
            ...(ink ? { textColor: ink } : {}),
            ...(edge ? { stroke: edge } : {}),
          }
        : { ...(edge ? { stroke: edge } : {}), ...title?.band }
      const bands = pool.lanes.map((lane) => lane.placed.band)
      objects.push(
        ...swimlaneShapes(
          {
            title: heading.slice(0, 20000) || undefined,
            lanes: pool.lanes.map((lane) =>
              ((lane.placed.shape.container?.header ?? '').trim() || lane.placed.text).slice(
                0,
                20000,
              ),
            ),
            orientation: pool.vertical ? 'vertical' : 'horizontal',
            origin: { x: around.x, y: around.y - (heading ? POOL_TITLE : 0) },
            laneSize: {
              length: pool.vertical ? around.height : around.width,
              thickness: pool.lanes.map((lane) =>
                pool.vertical ? lane.box.width : lane.box.height,
              ),
            },
          },
          ctx.nextId,
        ).map((made, index, all) =>
          made.type === 'pool'
            ? { ...made, ...titled }
            : { ...made, ...bands[index - (all.length - bands.length)] },
        ),
      )
      continue
    }
    const made = objectsFor(item, at, ctx)
    for (const { part, behind } of item.labels ?? []) {
      made.push(
        ...labelsFor(
          { ...item, shape: part },
          part.text.trim().slice(0, 20000),
          at,
          item.group,
          ctx,
          behind,
        ),
      )
    }
    if (made.length === 0) continue
    objects.push(...made)
    // lines glued to words left on their own in several objects end where they were drawn
    const loose = made[0].type === 'text' && (made.length > 1 || item.labels !== undefined)
    if (!loose) ids.set(item.shape.id, made[0])
    const framed = ids.get(marked.get(item)?.shape.id ?? '')
    if (framed) marks.set(framed, [...(marks.get(framed) ?? []), ...made])
  }
  for (const [part, whole] of owner) {
    const object = ids.get(whole)
    if (object) ids.set(part, object)
  }
  for (const connector of page.connectors) {
    const parent = connector.parentId
    if (!connector.visible || (parent !== null && hidden.has(parent))) continue
    // a line that is a part of a stencil shape stays where the stencil drew it, in one group
    // with the object the shape became: an end glued inside the stencil is not attached to it
    const whole = parent === null ? undefined : ids.get(owner.get(parent) ?? '')
    const inside = (id: string | null) => (id !== null && ids.get(id) === whole ? null : id)
    const part = whole
      ? {
          ...connector,
          beginShapeId: inside(connector.beginShapeId),
          endShapeId: inside(connector.endShapeId),
        }
      : connector
    if (whole && !whole.group) {
      whole.group = ctx.nextId()
      for (const mark of marks.get(whole) ?? []) mark.group = whole.group
    }
    const group = whole ? whole.group : parent === null ? undefined : groups.get(parent)
    const line = lineFor(part, at, ids, group, ctx)
    // a line the reader gave no place lies over everything
    if (line) drawn.push({ order: connector.order ?? Infinity, made: [line] })
  }
  // a line drawn before a shape stays under it, as the page has it
  return drawn.sort((a, b) => a.order - b.order).flatMap((entry) => entry.made)
}

// Where the letters of a text object are, as near as their size tells.
function inked(label: Shape, text: string): VisioBox {
  const size = label.fontSize ?? 24
  const lines = text.split('\n')
  const width = Math.min(label.width, Math.max(...lines.map((line) => textWidth(line, size))))
  const height = wrapped(text, size, label.width) * size * LINE
  const x =
    label.align === 'right'
      ? label.x + label.width - width
      : label.align === 'center'
        ? label.x + (label.width - width) / 2
        : label.x
  const y = label.align ? label.y + (label.height - height) / 2 : label.y
  return { x, y: y + size * 0.2, width, height: height - size * 0.3 }
}

// The corners of the box as `label`, which it is measured on, stands on the board.
function cornersOf(box: VisioBox, label: Shape): Point[] {
  const about = centerOf(label)
  return [box.x, box.x + box.width].flatMap((x) =>
    [box.y, box.y + box.height].map((y) => turnedPoint({ x, y }, about, turnOf(label))),
  )
}

// `box` is measured on `label` standing upright, so the line is turned back the same way.
function crosses(line: Shape, box: VisioBox, label: Shape): boolean {
  if (line.type !== 'arrow' && line.type !== 'pen') return false
  const right = box.x + box.width
  const bottom = box.y + box.height
  const about = centerOf(label)
  const points = line.points.map((point) =>
    turnedPoint({ x: line.x + point.x, y: line.y + point.y }, about, -turnOf(label)),
  )
  return points.some((point, index) => {
    const next = points[index + 1]
    if (!next) return false
    // Liang-Barsky: the part of the stretch inside the box
    let from = 0
    let to = 1
    const ax = point.x
    const ay = point.y
    const dx = next.x - point.x
    const dy = next.y - point.y
    for (const [p, q] of [
      [-dx, ax - box.x],
      [dx, right - ax],
      [-dy, ay - box.y],
      [dy, bottom - ay],
    ]) {
      if (p === 0) {
        if (q < 0) return false
      } else if (p < 0) from = Math.max(from, q / p)
      else to = Math.min(to, q / p)
    }
    return from < to
  })
}

type Worded = Extract<Shape, { text: string }>

// The words a shape writes as the text object they would be on their own, and the shape
// without them.
function wordsOf(shape: Shape): { label: Worded; bare: Shape } | undefined {
  if (shape.type !== 'rectangle' && shape.type !== 'ellipse' && shape.type !== 'diamond') return
  if (!shape.text.trim() || shape.fontSize === undefined) return
  const { id, text, textColor, group, bold, italic } = shape
  // the block the shape lays its words out in, so they break where they did
  const { area, inset, glyph } = layoutOf(shape)
  const width = area.width - inset * 2
  // a glyph's name is written under it in the board's own size
  const fontSize = glyph ? 14 : shape.fontSize
  const height = glyph ? wrapped(text, fontSize, Math.max(1, width)) * fontSize * LINE : area.height
  if (!(width > 0 && height > 0)) return
  // the words stand the way the shape does, about its middle
  const turn = turnOf(shape)
  const middle = turnedPoint(
    { x: shape.x + area.x + inset + width / 2, y: shape.y + area.y + height / 2 },
    centerOf(shape),
    turn,
  )
  return {
    label: {
      id,
      type: 'text',
      x: middle.x - width / 2,
      y: middle.y - height / 2,
      ...(turn ? { rotation: turn } : {}),
      width,
      height,
      color: '#ffffff',
      text,
      align: 'center',
      fontSize,
      ...(textColor ? { textColor } : {}),
      ...(bold ? { bold } : {}),
      ...(italic ? { italic } : {}),
      ...(group ? { group } : {}),
    },
    bare: { ...shape, text: '' },
  }
}

// The object has no fill, or one nothing shows of.
const unseen = (shape: Shape): boolean =>
  ('noFill' in shape && shape.noFill === true) ||
  ('fillOpacity' in shape && shape.fillOpacity === 0)

// The part of an object's box its fill is known to paint all over; none where that depends on
// an outline of its own.
function filled(shape: Shape): VisioBox | undefined {
  if (isLine(shape) || shape.type === 'text' || shape.type === 'frame' || unseen(shape)) return
  if (shape.type === 'rectangle' && (shape.outline || shapeDef(shape))) return
  const { x, y, width, height } = shape
  if (shape.type !== 'lane') return { x, y, width, height }
  return shape.vertical
    ? { x, y, width, height: Math.min(LANE_HEADER, height) }
    : { x, y, width: Math.min(LANE_HEADER, width), height }
}

// The object's fill is painted over every one of the points on the board.
function fills(shape: Shape, points: Point[]): boolean {
  const area = filled(shape)
  if (!area) return false
  const rx = area.width / 2
  const ry = area.height / 2
  const about = centerOf(shape)
  return points.every((point) => {
    const { x, y } = turnedPoint(point, about, -turnOf(shape))
    const dx = Math.abs(x - area.x - rx) / rx
    const dy = Math.abs(y - area.y - ry) / ry
    if (shape.type === 'ellipse') return dx * dx + dy * dy <= 1
    if (shape.type === 'diamond') return dx + dy <= 1
    return dx <= 1 && dy <= 1
  })
}

// What shows behind a point of the object, where it shows anything.
function groundAt(shape: Shape, x: number, y: number): string | undefined {
  const point = [{ x, y }]
  if (fills(shape, point)) return shape.type === 'image' ? undefined : shape.color
  if (shape.type !== 'rectangle' || shape.noFill) return
  // an outline of its own is taken to be filled where the words are; a glyph is not
  const def = shapeDef(shape)
  const drawn = shape.outline !== undefined || (def !== undefined && !('glyph' in def))
  if (!drawn) return
  // the colours of the parts that show: the object's own where one has it, else the first
  const shown = shape.outline
    ?.filter((part) => part.fill !== 'none' && (part.opacity ?? shape.fillOpacity) !== 0)
    .map((part) => part.fill ?? shape.color)
  const color = !shown || shown.includes(shape.color) ? shape.color : shown[0]
  if (color === undefined || (!shape.outline && shape.fillOpacity === 0)) return
  const whole = { ...shape, outline: undefined, shape: undefined, fillOpacity: undefined }
  return fills(whole, point) ? color : undefined
}

// Words a line runs across come to lie over it, on a ground of what is behind them; `room` is
// how many more objects the board can take for words that have to leave their shape.
function clear(objects: Shape[], nextId: () => string, room: number): Shape[] {
  const out = [...objects]
  for (const object of objects) {
    const inside = object.type === 'text' ? undefined : wordsOf(object)
    const label = object.type === 'text' ? object : inside?.label
    if (!label || !label.text.trim()) continue
    const box = inked(label, label.text)
    const corners = cornersOf(box, label)
    const at = out.indexOf(object)
    const within =
      inside &&
      corners.every((corner) => {
        const { x, y } = turnedPoint(corner, centerOf(object), -turnOf(object))
        return (
          x >= object.x &&
          y >= object.y &&
          x <= object.x + object.width &&
          y <= object.y + object.height
        )
      })
    let last = -1
    out.forEach((line, index) => {
      // a line that ends on the shape stops at its edge, short of the words inside
      const ends = within && line.type === 'arrow' && [line.from, line.to].includes(object.id)
      if (!ends && crosses(line, box, label)) last = index
    })
    if (last < 0) continue
    // the shape's own fill hides the lines drawn before it from its words
    if (inside && last < at && fills(object, corners)) continue
    // words a later shape was drawn over stay hidden under it
    if (out.slice(at + 1, last + 1).some((over) => fills(over, corners))) continue
    const { x, y } = turnedPoint(centerOf(box), centerOf(label), turnOf(label))
    const halo =
      out
        .slice(0, inside ? at + 1 : at)
        .map((under) => groundAt(under, x, y))
        .filter((color) => color !== undefined)
        .at(-1) ?? '#ffffff'
    if (last < at) out[at] = { ...object, halo }
    else if (!inside) {
      out.splice(last + 1, 0, { ...label, halo })
      out.splice(at, 1)
    } else if (room > 0) {
      const group = object.group ?? nextId()
      out.splice(last + 1, 0, { ...inside.label, id: nextId(), group, halo })
      out[at] = { ...inside.bare, group }
      room--
    }
  }
  return out
}

const valid = (shape: Shape): boolean => shapeSchema.safeParse(shape).success

// The longest run of objects that fits together with the lines between them; spare room goes
// to further objects, then to lines left with a loose end.
function take(objects: Shape[], room: number): Shape[] {
  if (objects.length <= room) return objects
  const nodes = objects.filter((object) => !isLine(object))
  const lines = objects.filter(isLine)
  const index = new Map(nodes.map((node, at) => [node.id, at]))
  const needs = lines.map((line) =>
    line.type === 'arrow'
      ? Math.max(index.get(line.from ?? '') ?? -1, index.get(line.to ?? '') ?? -1)
      : -1,
  )
  const whole = (count: number) => needs.filter((need) => need < count).length
  let count = Math.min(nodes.length, room)
  while (count > 0 && count + whole(count) > room) count--
  const kept = new Set<Shape>(nodes.slice(0, count))
  const add = (candidates: Shape[]) => {
    for (const candidate of candidates) {
      if (kept.size >= room) return
      kept.add(candidate)
    }
  }
  add(lines.filter((_, at) => needs[at] < count))
  add(nodes)
  add(lines)
  return objects.filter((object) => kept.has(object))
}

/** The drawing as a board, page for page, each Visio shape as the closest board object. */
export function visioToBoard(
  document: VisioDocument,
  options: VisioToBoardOptions,
): { board: Board; notes: VisioNote[] } {
  let serial = 0
  const maxImageBytes = options.maxImageBytes ?? 8 * 1024 * 1024
  const ctx: Context = {
    scale: 1,
    nextId: () => `v${++serial}`,
    count: { rotated: 0, pictures: 0, boxes: 0, truncated: 0, pages: 0 },
    imageBytes: 0,
    imageBudget: options.maxTotalImageBytes ?? 20 * 1024 * 1024,
    maxImageBytes,
    pixelsLeft: MAX_DECODED_PIXELS,
    decoded: new WeakMap(),
    encodePicture: options.encodePicture,
    fitPicture: options.fitPicture,
  }
  for (const warning of document.warnings) {
    if (warning.code === 'page-unreadable') ctx.count.pages++
    else if (warning.code === 'master-unreadable') ctx.count.boxes++
    else if (warning.code.endsWith('-truncated')) ctx.count.truncated++
  }
  const most = Math.min(options.maxShapes ?? MAX_PAGE_OBJECTS, MAX_PAGE_OBJECTS)
  const pages: Page[] = []
  for (const page of document.pages) {
    const width = Math.max(1, page.width * ctx.scale)
    const height = Math.max(1, page.height * ctx.scale)
    if (pages.length >= MAX_PAGES || !(width <= LIMIT && height <= LIMIT)) {
      ctx.count.truncated += page.shapes.length + page.connectors.length
      continue
    }
    const at = { x: 0, y: 0 }
    const backgrounds: VisioPage[] = []
    for (
      let id = page.backgroundPageId;
      id !== null && backgrounds.length < 8 && !backgrounds.some((seen) => seen.id === id);
    ) {
      const background = document.backgrounds.find((candidate) => candidate.id === id)
      if (!background) break
      backgrounds.push(background)
      id = background.backgroundPageId
    }
    const sound = (objects: Shape[]) => {
      const kept = objects.filter(valid)
      ctx.count.truncated += objects.length - kept.length
      return kept
    }
    let room = most
    const fit = (objects: Shape[]) => {
      const kept = take(objects, room)
      ctx.count.truncated += objects.length - kept.length
      room -= kept.length
      return kept
    }
    // the page before its backgrounds, so its own content gets the picture budget and the room first
    const own = fit(sound(pageObjects(page, at, ctx)))
    const under = backgrounds.map((background) => {
      // a background's connectors keep their own line jumps where they are not the page's
      ctx.pageJump = jumpsApart(background.lineJumps, page.lineJumps)
      return fit(sound(pageObjects(background, at, ctx)))
    })
    ctx.pageJump = undefined
    // nearest background on top, the page's own content over them all
    const layers = [...[...under].reverse(), own]
    const followed = followConnectors(layers.flat())
    // words are kept clear of the lines as they are routed, layer by layer
    let start = 0
    const cleared = layers.flatMap((layer) => {
      const lifted = clear(followed.slice(start, start + layer.length), ctx.nextId, room)
      start += layer.length
      room -= lifted.length - layer.length
      return lifted
    })
    // routing can carry an attached end past the board coordinates
    const routed = cleared.filter(valid)
    ctx.count.truncated += cleared.length - routed.length
    const name = page.name.trim().slice(0, 100)
    pages.push({
      id: ctx.nextId(),
      ...(name ? { name } : {}),
      ...(page.lineJumps ? { lineJumps: page.lineJumps } : {}),
      size: { width, height },
      shapes: routed,
    })
  }
  const board = boardSchema.parse({
    format: 'genoffice-whiteboard',
    version: 2,
    title: options.title.slice(0, 200),
    pages: pages.length ? pages : [{ id: ctx.nextId(), shapes: [] }],
  })
  const notes = (Object.keys(ctx.count) as VisioNoteKind[])
    .filter((kind) => ctx.count[kind] > 0)
    .map((kind) => ({ kind, count: ctx.count[kind] }))
  return { board, notes }
}
