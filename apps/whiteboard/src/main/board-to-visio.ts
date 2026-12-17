import type {
  VisioBox,
  VisioPath,
  VsdxDrawConnector,
  VsdxDrawLine,
  VsdxDrawPage,
  VsdxDrawShape,
  VsdxDrawText,
} from '@genoffice/vsdx-reader'
import { turnOf, type ArrowShape, type Board, type Shape } from '../shared/board'
import { connectable, midpoint } from '../renderer/connectors'
import { bounds } from '../renderer/geometry'
import { layoutOf } from '../renderer/shape-layout'
import { glyphBox } from '../renderer/shape-library'
import { LANE_HEADER } from '../renderer/swimlanes'
import { svgPath, type PathSegment } from './svg-path'

const INK = '#253247'
const STROKE = '#334155'
const MARGIN = 32
const LINE = 1.35
const LABEL_WIDTH = 160
const IMAGE_SRC = /^data:(image\/(?:png|jpeg|gif));base64,(.*)$/

export interface BoardToVisio {
  pages: VsdxDrawPage[]
  /** pictures in a format Visio does not take, left as empty boxes */
  skippedPictures: number
}

type Part = { segments: PathSegment[]; filled: boolean; stroked: boolean }

const moved = (segments: PathSegment[], sx: number, sy: number, dx: number, dy: number) =>
  segments.map((segment): PathSegment => {
    if (segment[0] === 'Z') return segment
    const values = segment.slice(1) as number[]
    return [
      segment[0],
      ...values.map((value, i) => (i % 2 ? value * sy + dy : value * sx + dx)),
    ] as PathSegment
  })

const rect = (w: number, h: number): PathSegment[] => [
  ['M', 0, 0],
  ['L', w, 0],
  ['L', w, h],
  ['L', 0, h],
  ['Z'],
]

const rounded = (w: number, h: number, radius: number): PathSegment[] => {
  const r = Math.min(radius, w / 2, h / 2)
  if (!(r > 0)) return rect(w, h)
  return svgPath(
    `M${r} 0H${w - r}A${r} ${r} 0 0 1 ${w} ${r}V${h - r}A${r} ${r} 0 0 1 ${w - r} ${h}` +
      `H${r}A${r} ${r} 0 0 1 0 ${h - r}V${r}A${r} ${r} 0 0 1 ${r} 0Z`,
  )
}

const ellipse = (w: number, h: number): PathSegment[] =>
  svgPath(`M0 ${h / 2}A${w / 2} ${h / 2} 0 0 1 ${w} ${h / 2}A${w / 2} ${h / 2} 0 0 1 0 ${h / 2}Z`)

function charWidth(character: string, size: number): number {
  return character.codePointAt(0)! >= 0x2e80 ? size : size * 0.58
}

// The lines a label breaks into; the editor measures real glyphs, this only has to be close.
function wrap(text: string, width: number, size: number): string[] {
  return text.split('\n').flatMap((paragraph) => {
    const lines: string[] = []
    let line = ''
    let used = 0
    for (const word of paragraph.match(/[^\s\u3000-\u9fff]+|[\u3000-\u9fff]|\s+/gu) ?? []) {
      const wide = [...word].reduce((sum, character) => sum + charWidth(character, size), 0)
      if (used + wide > width && line.trim()) {
        lines.push(line.trimEnd())
        line = ''
        used = 0
        if (!word.trim()) continue
      }
      line += word
      used += wide
    }
    lines.push(line)
    return lines
  })
}

const lineWidth = (text: string, size: number): number =>
  [...text].reduce((sum, character) => sum + charWidth(character, size), 0)

function paths(parts: Part[], at: { x: number; y: number }): VisioPath[] {
  return parts
    .filter((part) => part.segments.length > 1)
    .map((part) => ({
      segments: moved(part.segments, 1, 1, at.x, at.y),
      filled: part.filled,
      stroked: part.stroked,
    }))
}

function textOf(shape: Shape, at: { x: number; y: number }): VsdxDrawText | undefined {
  if (!('text' in shape) || !shape.text) return
  const layout = layoutOf(shape)
  const { area, centered, glyph, lane } = layout
  const turned = lane && shape.type === 'lane' && !shape.vertical
  const bold = lane || shape.type === 'pool'
  const common = {
    value: shape.text,
    color: shape.textColor ?? INK,
    bold: bold || shape.bold === true,
    ...(shape.italic ? { italic: true } : {}),
  }
  if (turned) {
    return {
      ...common,
      size: 14,
      align: 'center',
      vertical: 'middle',
      turned: true,
      box: { x: at.x, y: at.y + 8, width: LANE_HEADER, height: Math.max(1, shape.height - 16) },
    }
  }
  const side = centered && !layout.def && !lane ? layout.inset : 0
  return {
    ...common,
    size: glyph || lane ? 14 : layout.size,
    align: shape.align ?? (centered ? 'center' : 'left'),
    vertical: centered && area.height > 0 ? 'middle' : 'top',
    box: {
      x: at.x + area.x + side,
      y: at.y + area.y,
      width: Math.max(1, area.width - side * 2),
      height: Math.max(1, area.height),
    },
  }
}

type Filling = Pick<VsdxDrawShape, 'fillOpacity' | 'gradient'>

// Outline parts that share a paint, in drawing order.
function runs(
  shape: Extract<Shape, { type: 'rectangle' }>,
  fill: string | null,
  line: VsdxDrawLine,
  whole: Filling,
) {
  const found: {
    fill: string | null
    stroke: string | null
    filling: Filling
    look: string
    parts: Part[]
  }[] = []
  for (const part of shape.outline ?? []) {
    const filling: Filling = {
      ...whole,
      ...(part.opacity !== undefined ? { fillOpacity: part.opacity } : {}),
      ...(part.gradient ? { gradient: part.gradient } : {}),
    }
    const look = JSON.stringify(filling)
    const partFill = part.fill === undefined ? fill : part.fill === 'none' ? null : part.fill
    const partStroke =
      part.stroke === undefined ? line.color : part.stroke === 'none' ? null : part.stroke
    const segments = moved(svgPath(part.d), shape.width, shape.height, 0, 0)
    const last = found[found.length - 1]
    // within one Visio shape a part can only switch its fill or line off, not repaint it
    const fits =
      last &&
      (partFill === null || last.fill === null || (last.fill === partFill && last.look === look)) &&
      (partStroke === null || last.stroke === null || last.stroke === partStroke)
    const target = fits ? last : { fill: partFill, stroke: partStroke, filling, look, parts: [] }
    if (!fits) found.push(target)
    if (target.fill === null && partFill !== null) Object.assign(target, { filling, look })
    target.fill ??= partFill
    target.stroke ??= partStroke
    target.parts.push({ segments, filled: partFill !== null, stroked: partStroke !== null })
  }
  return found
}

function shapeFor(shape: Exclude<Shape, { points: unknown }>, skipped: () => void): VsdxDrawShape {
  const at = { x: shape.x, y: shape.y }
  const { width, height, type } = shape
  const box: VisioBox = { x: at.x, y: at.y, width, height }
  const turn = turnOf(shape)
  const base = { key: shape.id, box, ...(turn ? { rotation: turn } : {}) }
  if (type === 'image') {
    const match = IMAGE_SRC.exec(shape.src)
    if (match) {
      return { ...base, image: { mime: match[1], bytes: Buffer.from(match[2], 'base64') } }
    }
    skipped()
    return {
      ...base,
      paths: paths([{ segments: rect(width, height), filled: false, stroked: true }], at),
      line: { color: STROKE, weight: 1, dash: 'dash' },
    }
  }
  const layout = layoutOf(shape)
  const stroke = shape.stroke === 'none' ? null : (shape.stroke ?? STROKE)
  const fill = shape.noFill ? null : shape.color
  const dashed = shape.dash ? { dash: shape.dash } : {}
  const line: VsdxDrawLine = { color: stroke, weight: shape.strokeWidth ?? 1, ...dashed }
  const filling = {
    ...(shape.fillOpacity !== undefined ? { fillOpacity: shape.fillOpacity } : {}),
    ...(shape.gradient ? { gradient: shape.gradient } : {}),
  }
  const text = textOf(shape, at)
  const one = (
    parts: Part[],
    paint: { fill?: string | null; line?: VsdxDrawLine; filling?: Filling } = {},
  ) => ({
    ...base,
    paths: paths(parts, at),
    fill: 'fill' in paint ? paint.fill : fill,
    ...filling,
    ...paint.filling,
    line: paint.line ?? line,
    ...(text ? { text } : {}),
  })
  const whole = (segments: PathSegment[]): Part => ({ segments, filled: true, stroked: true })

  if (type === 'ellipse') return one([whole(ellipse(width, height))])
  if (type === 'diamond') {
    return one([
      whole([
        ['M', width / 2, 0],
        ['L', width, height / 2],
        ['L', width / 2, height],
        ['L', 0, height / 2],
        ['Z'],
      ]),
    ])
  }
  if (type === 'text') return { ...base, ...(text ? { text } : {}) }
  if (type === 'note' || type === 'comment') {
    return one([whole(rounded(width, height, 4))], { line: { color: null, weight: 0 } })
  }
  if (type === 'frame') {
    return one([{ segments: rect(width, height), filled: false, stroked: true }], {
      fill: null,
      line: { color: stroke, weight: 1, dash: 'dash' },
    })
  }
  if (type === 'pool') return one([whole(rect(width, height))])
  if (type === 'lane') {
    const header = shape.vertical
      ? rect(width, Math.min(LANE_HEADER, height))
      : rect(Math.min(LANE_HEADER, width), height)
    return one([{ segments: rect(width, height), filled: false, stroked: true }, whole(header)], {
      line: { color: stroke, weight: 1 },
    })
  }
  if (shape.type === 'rectangle' && shape.outline) {
    const drawnLine = { color: stroke, weight: shape.strokeWidth ?? 1, ...dashed }
    const found = runs(shape, fill, drawnLine, filling)
    if (found.length === 1) {
      const [run] = found
      return one(run.parts, {
        fill: run.fill,
        filling: run.filling,
        line: { ...drawnLine, color: run.stroke },
      })
    }
    return {
      ...base,
      ...(text ? { text } : {}),
      children: found.map((run) => {
        const made = paths(run.parts, at)
        return {
          box: bounds(
            made.flatMap((path) =>
              path.segments.flatMap((segment) => {
                const values = segment.slice(1) as number[]
                const points = []
                for (let i = 0; i + 1 < values.length; i += 2)
                  points.push({ x: values[i], y: values[i + 1], width: 0, height: 0 })
                return points
              }),
            ),
          ),
          paths: made,
          fill: run.fill,
          ...run.filling,
          line: { ...drawnLine, color: run.stroke },
        }
      }),
    }
  }
  if (layout.glyph) {
    const mark = glyphBox(width, height)
    const sized = (d: string) => moved(svgPath(d), mark.scale, mark.scale, mark.x, mark.y)
    return one(
      [
        whole(sized(layout.glyph.fill)),
        ...(layout.glyph.lines
          ? [{ segments: sized(layout.glyph.lines), filled: false, stroked: true }]
          : []),
      ],
      { line: { color: stroke, weight: 1.6 } },
    )
  }
  if (layout.outline) {
    return one([
      whole(svgPath(layout.outline.path(width, height))),
      ...(layout.outline.detail
        ? [
            {
              segments: svgPath(layout.outline.detail(width, height)),
              filled: false,
              stroked: true,
            },
          ]
        : []),
    ])
  }
  return one([whole(layout.sized ? rect(width, height) : rounded(width, height, 3))])
}

function connectorFor(
  shape: Extract<Shape, { points: unknown }>,
  byId: ReadonlyMap<string, Shape>,
  jumpsHidden = false,
): VsdxDrawConnector | undefined {
  const points = shape.points.map((point) => ({ x: shape.x + point.x, y: shape.y + point.y }))
  if (points.length < 2) return
  const line: VsdxDrawLine = {
    color: shape.color,
    weight: shape.strokeWidth ?? 3,
    ...(shape.dash ? { dash: shape.dash } : {}),
  }
  if (shape.type === 'pen') {
    return { points, routing: 'straight', beginArrow: false, endArrow: false, line }
  }
  const arrow: ArrowShape = shape
  const end = (id: string | undefined) =>
    id !== undefined && byId.has(id) && connectable(byId.get(id)!) ? id : undefined
  const label = arrow.label?.trim()
  let text: VsdxDrawText | undefined
  if (label) {
    const size = arrow.fontSize ?? 14
    const lines = wrap(label, arrow.nowrap ? Infinity : LABEL_WIDTH, size)
    const width = Math.max(...lines.map((item) => lineWidth(item, size))) + 12
    const height = lines.length * size * LINE + 6
    const middle = midpoint(points, arrow.labelAt)
    text = {
      value: lines.join('\n'),
      size,
      color: arrow.textColor ?? INK,
      ...(arrow.bold ? { bold: true } : {}),
      ...(arrow.italic ? { italic: true } : {}),
      align: 'center',
      vertical: 'middle',
      background: '#ffffff',
      box: { x: middle.x - width / 2, y: middle.y - height / 2, width, height },
    }
  }
  return {
    points,
    from: end(arrow.from),
    to: end(arrow.to),
    routing:
      arrow.route === 'elbow' ? 'rightAngle' : arrow.route === 'curved' ? 'curved' : 'straight',
    // a line's own jumps are hidden with the board's, as the app draws none of them then
    ...(arrow.jump && !jumpsHidden ? { jump: arrow.jump } : {}),
    beginArrow: arrow.ends === 'both',
    endArrow: arrow.ends !== 'none',
    ...(arrow.head && arrow.ends === 'both' ? { beginHead: arrow.head } : {}),
    ...(arrow.head && arrow.ends !== 'none' ? { endHead: arrow.head } : {}),
    line,
    ...(text ? { text } : {}),
  }
}

/** The board as one Visio page sized around its objects, each drawn the way the editor draws it. */
export function boardToVisio(board: Board): BoardToVisio {
  let skippedPictures = 0
  const byId = new Map(board.shapes.map((shape) => [shape.id, shape]))
  const around =
    board.shapes.length > 0 ? bounds(board.shapes) : { x: 0, y: 0, width: 0, height: 0 }
  // a frame's name is written above it
  const top = board.shapes.some((shape) => shape.type === 'frame' && shape.text) ? 28 : 0
  const dx = MARGIN - around.x
  const dy = MARGIN + top - around.y
  const items = board.shapes.flatMap((shape): (VsdxDrawShape | VsdxDrawConnector)[] => {
    const placed = { ...shape, x: shape.x + dx, y: shape.y + dy } as Shape
    const item =
      'points' in placed
        ? connectorFor(placed, byId, board.lineJumps?.hidden === true)
        : shapeFor(placed, () => skippedPictures++)
    return item ? [item] : []
  })
  return {
    pages: [
      {
        name: board.title.trim() || 'Page-1',
        width: Math.max(320, around.width + MARGIN * 2),
        height: Math.max(200, around.height + MARGIN * 2 + top),
        items,
        // the board's line jumps are the page's; hidden ones are not drawn there either
        ...(board.lineJumps && !board.lineJumps.hidden
          ? {
              lineJumps: {
                style: board.lineJumps.style,
                ...(board.lineJumps.on ? { on: board.lineJumps.on } : {}),
              },
            }
          : {}),
      },
    ],
    skippedPictures,
  }
}
