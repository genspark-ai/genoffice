import type {
  VisioArrowHead,
  VisioBox,
  VisioPath,
  VsdxDrawConnector,
  VsdxDrawLine,
  VsdxDrawPage,
  VsdxDrawShape,
  VsdxDrawText,
} from '@genoffice/vsdx-reader'
import {
  lineEnds,
  turnOf,
  type ArrowShape,
  type Board,
  type LineEnd,
  type Shape,
} from '../shared/board'
import { markedWords } from '../shared/mind-markers'
import { connectable, midpoint } from '../renderer/connectors'
import { bounds } from '../renderer/geometry'
import {
  SECTION_SIDE,
  bracePath,
  layoutOf,
  overhang,
  rulesPath,
  sectionsOf,
} from '../renderer/shape-layout'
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
  if (!('text' in shape)) return
  // a drawing has no markers or labels: they are signs before the words and a line under them
  const words = markedWords(shape.text, shape.marks, shape.labels)
  if (!words) return
  const layout = layoutOf({ ...shape, marks: undefined })
  const { area, centered, glyph, lane } = layout
  const turned = lane && shape.type === 'lane' && !shape.vertical
  const bold = lane || shape.type === 'pool'
  const common = {
    value: words,
    ...(shape.font && !bold ? { font: shape.font } : {}),
    color: shape.textColor ?? INK,
    bold: bold || shape.bold === true,
    ...(shape.italic ? { italic: true } : {}),
    ...(shape.underline ? { underline: true } : {}),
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
    align: shape.align ?? layout.nameSide ?? (centered ? 'center' : 'left'),
    vertical: area.height > 0 ? layout.vertical : 'top',
    box: {
      x: at.x + area.x + side,
      y: at.y + area.y,
      width: Math.max(1, area.width - side * 2),
      height: Math.max(1, area.height),
    },
  }
}

// A class's or table's name and each section under it, as text blocks of their own: the name
// is set apart from the rest and every section starts under its rule.
function sectionTexts(
  shape: Extract<Shape, { type: 'rectangle' }>,
  split: NonNullable<ReturnType<typeof sectionsOf>>,
  at: { x: number; y: number },
): VsdxDrawShape[] {
  const sections: (typeof split.rows)[] = []
  for (const line of split.rows) {
    if (line.y >= shape.height) continue
    const index = split.rules.filter((rule) => rule <= line.y).length
    ;(sections[index] ??= []).push(line)
  }
  return sections
    .filter((lines) => lines.some((line) => line.text.trim()))
    .map((lines) => {
      const [{ title, y }] = lines
      const box = {
        x: at.x + SECTION_SIDE,
        y: at.y + y,
        width: Math.max(1, shape.width - SECTION_SIDE * 2),
        height: lines.length * split.size * LINE,
      }
      return {
        box,
        text: {
          value: lines.map((line) => line.text).join('\n'),
          ...(shape.font ? { font: shape.font } : {}),
          color: shape.textColor ?? INK,
          bold: title || shape.bold === true,
          ...(shape.italic ? { italic: true } : {}),
          ...(shape.underline ? { underline: true } : {}),
          size: split.size,
          lineHeight: LINE,
          align: title ? 'center' : (shape.align ?? 'left'),
          vertical: 'top',
          box,
        },
      }
    })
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

// A painted frame's title bar is a shape of its own in Visio, as a container's is.
function headingFor(shape: Extract<Shape, { type: 'frame' }>): VsdxDrawShape | undefined {
  const bar = shape.container?.heading
  if (!bar) return
  const at = { x: shape.x, y: shape.y }
  const height = Math.min(bar.height, shape.height)
  const stroke = shape.stroke === 'none' ? null : (shape.stroke ?? STROKE)
  const text = textOf(shape, at)
  return {
    key: `${shape.id}/heading`,
    box: { ...at, width: shape.width, height },
    paths: paths([{ segments: rect(shape.width, height), filled: true, stroked: true }], at),
    fill: bar.color,
    line: { color: stroke, weight: shape.strokeWidth ?? 1 },
    ...(text ? { text } : {}),
  }
}

// the picture of a topic, a picture of its own over the topic's box
function pictureFor(shape: Shape, skipped: () => void): VsdxDrawShape | undefined {
  const box = shape.picture && !('points' in shape) ? layoutOf(shape).picture : undefined
  if (!box) return
  const match = IMAGE_SRC.exec(shape.picture!.src)
  if (!match) return void skipped()
  return {
    key: `${shape.id}/picture`,
    box: { ...box, x: shape.x + box.x, y: shape.y + box.y },
    image: { mime: match[1], bytes: Buffer.from(match[2], 'base64') },
  }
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
  if (type === 'frame' && shape.container) {
    const ground = shape.container.fill
    const body = one(
      [{ segments: rect(width, height), filled: ground !== undefined, stroked: true }],
      {
        fill: ground ?? null,
      },
    )
    if (!shape.container.heading) return body
    const { text: _, ...box } = body
    return box
  }
  if (shape.type === 'frame' && shape.summary) {
    const brace = svgPath(bracePath(shape.summary, width, height))
    return one([{ segments: brace, filled: false, stroked: true }], {
      fill: null,
      line: { color: stroke, weight: shape.strokeWidth ?? 2 },
    })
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
    const split = sectionsOf(shape)
    const rules = split?.rules.filter((rule) => rule < height)
    const detail = rules ? rulesPath(rules, width) : layout.outline.detail?.(width, height)
    const drawn = one([
      whole(svgPath(layout.outline.path(width, height))),
      ...(detail
        ? [
            {
              segments: svgPath(detail),
              filled: false,
              stroked: true,
            },
          ]
        : []),
    ])
    if (!split || shape.type !== 'rectangle') return drawn
    // lines stay glued to the outline, which is what the group is read back as
    const { rotation: _, text: __, ...body } = drawn
    const { key: ___, ...group } = base
    return { ...group, children: [body, ...sectionTexts(shape, split, at)] }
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
      ...(arrow.font ? { font: arrow.font } : {}),
      color: arrow.textColor ?? INK,
      ...(arrow.bold ? { bold: true } : {}),
      ...(arrow.italic ? { italic: true } : {}),
      ...(arrow.underline ? { underline: true } : {}),
      align: 'center',
      vertical: 'middle',
      background: '#ffffff',
      box: { x: middle.x - width / 2, y: middle.y - height / 2, width, height },
    }
  }
  const marks = lineEnds(arrow)
  const begin = visioHead(marks.start)
  const finish = visioHead(marks.end)
  return {
    points,
    from: end(arrow.from),
    to: end(arrow.to),
    routing:
      arrow.route === 'elbow' ? 'rightAngle' : arrow.route === 'curved' ? 'curved' : 'straight',
    // a line's own jumps are hidden with the board's, as the app draws none of them then
    ...(arrow.jump && !jumpsHidden ? { jump: arrow.jump } : {}),
    beginArrow: begin !== undefined,
    endArrow: finish !== undefined,
    ...(begin && begin !== 'open' ? { beginHead: begin } : {}),
    ...(finish && finish !== 'open' ? { endHead: finish } : {}),
    line,
    ...(text ? { text } : {}),
  }
}

// Visio's nearest for the marks it is not written with
const VISIO_NEAREST = { hollowOval: 'oval', bar: 'one', cross: 'open' } as const
const visioHead = (mark: LineEnd): VisioArrowHead | undefined =>
  mark === 'none'
    ? undefined
    : mark in VISIO_NEAREST
      ? VISIO_NEAREST[mark as keyof typeof VISIO_NEAREST]
      : (mark as VisioArrowHead)

/** The board as a Visio drawing, page for page, each object drawn the way the editor draws it: a page the size it came with, or sized around its objects. */
export function boardToVisio(board: Board): BoardToVisio {
  let skippedPictures = 0
  const names = new Set<string>()
  const named = (wanted: string) => {
    let name = wanted
    for (let n = 2; names.has(name); n++) name = `${wanted} (${n})`
    names.add(name)
    return name
  }
  const pages = board.pages.map((page, index) => {
    const { shapes, lineJumps, size } = page
    const byId = new Map(shapes.map((shape) => [shape.id, shape]))
    const itemsAt = (dx: number, dy: number) =>
      shapes.flatMap((shape): (VsdxDrawShape | VsdxDrawConnector)[] => {
        const placed = { ...shape, x: shape.x + dx, y: shape.y + dy } as Shape
        const item =
          'points' in placed
            ? connectorFor(placed, byId, lineJumps?.hidden === true)
            : shapeFor(placed, () => skippedPictures++)
        const bar = placed.type === 'frame' ? headingFor(placed) : undefined
        const picture = pictureFor(placed, () => skippedPictures++)
        return item ? [item, ...(bar ? [bar] : []), ...(picture ? [picture] : [])] : []
      })
    // hidden line jumps are not drawn in Visio either
    const jumps =
      lineJumps && !lineJumps.hidden
        ? { lineJumps: { style: lineJumps.style, ...(lineJumps.on ? { on: lineJumps.on } : {}) } }
        : {}
    // the only page of a board without a name for it is named after the board
    const name = named(
      page.name?.trim() || (board.pages.length === 1 && board.title.trim()) || `Page-${index + 1}`,
    )
    if (size) return { name, ...size, items: itemsAt(0, 0), ...jumps }
    // with what stands outside an object: the labels under a topic, the brace of a summary
    const around =
      shapes.length > 0
        ? bounds([...shapes, ...shapes.flatMap(overhang)])
        : { x: 0, y: 0, width: 0, height: 0 }
    // a frame's name is written above it, unless it has a title bar for it
    const top = shapes.some(
      (shape) =>
        shape.type === 'frame' && shape.text && !shape.container?.heading && !shape.summary,
    )
      ? 28
      : 0
    return {
      name,
      width: Math.max(320, around.width + MARGIN * 2),
      height: Math.max(200, around.height + MARGIN * 2 + top),
      items: itemsAt(MARGIN - around.x, MARGIN + top - around.y),
      ...jumps,
    }
  })
  return { pages, skippedPictures }
}
