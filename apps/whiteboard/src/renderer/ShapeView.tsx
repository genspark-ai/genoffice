import { darkPageColor } from '@genoffice/ui/dark-page-color'
import { memo, useId, type CSSProperties } from 'react'
import { lineEnds, turnOf, type Gradient, type Shape } from '../shared/board'
import { midpoint } from './connectors'
import { endMark, trimmedHops, trimmedLine } from './line-ends'
import { jumpedPath, jumpSize, type Hops } from './line-jumps'
import { MARK, MARK_GAP } from '../shared/mind-markers'
import { MarkerGlyph } from './markers'
import {
  LABELS,
  labelRows,
  LINE,
  bracePath,
  SECTION_SIDE,
  layoutOf,
  rulesPath,
  sectionsHeight,
  sectionsOf,
} from './shape-layout'
import { glyphBox } from './shape-library'
import { LANE_HEADER } from './swimlanes'

export const fontFamily = 'Noto Sans, system-ui, sans-serif'
/** The families text is set in: the one the object names, then the board's own. */
export const fontOf = (font?: string) => (font ? `"${font}", ${fontFamily}` : fontFamily)
const INK = '#253247'
let measure: CanvasRenderingContext2D | null | undefined

const BOLD = 600

// A paint's twin for the dark board: the authored colour stays the attribute, which is what an
// export copies, and the screen-only .board-dark rules paint the twin over it.
function dk(fill?: string, stroke?: string) {
  const f = fill?.startsWith('#') ? darkPageColor(fill) : undefined
  const s = stroke?.startsWith('#') ? darkPageColor(stroke) : undefined
  if (!f && !s) return {}
  return {
    'data-dk': `${f ? 'f' : ''}${s ? 's' : ''}`,
    style: { '--dk-f': f, '--dk-s': s } as CSSProperties,
  }
}

function linesFor(
  text: string,
  width: number,
  size: number,
  bold = false,
  font?: string,
): string[] {
  if (measure === undefined) measure = document.createElement('canvas').getContext('2d')
  if (measure) measure.font = `${bold ? `${BOLD} ` : ''}${size}px ${fontOf(font)}`
  const fits = (line: string) => (measure?.measureText(line).width ?? line.length * size) <= width
  return text.split('\n').flatMap((paragraph) => {
    const lines: string[] = []
    let line = ''
    const words = paragraph.match(/[^\s\u3000-\u9fff]+|[\u3000-\u9fff]|\s+/gu) ?? []
    for (let word of words) {
      if (!fits(line + word) && line) {
        lines.push(line.trimEnd())
        line = ''
        word = word.trimStart()
      }
      if (fits(word)) {
        line += word
        continue
      }
      for (const character of word) {
        if (!fits(line + character) && line) {
          lines.push(line)
          line = ''
        }
        line += character
      }
    }
    lines.push(line)
    return lines
  })
}

function lineWidth(
  line: string,
  size: number,
  bold = false,
  italic = false,
  font?: string,
): number {
  if (measure === undefined) measure = document.createElement('canvas').getContext('2d')
  if (measure)
    measure.font = `${italic ? 'italic ' : ''}${bold ? `${BOLD} ` : ''}${size}px ${fontOf(font)}`
  return measure?.measureText(line).width ?? line.length * size
}

/** A parted shape grown, where it must, to hold its longest row and its last one. */
export function fitSections(shape: Shape): Shape {
  const split = sectionsOf(shape)
  if (!split) return shape
  const widest = Math.max(
    ...split.rows.map((row) =>
      lineWidth(row.text, split.size, row.title || shape.bold, shape.italic, shape.font),
    ),
  )
  const width = Math.max(shape.width, Math.ceil(widest + SECTION_SIDE * 2))
  const height = sectionsHeight(shape) ?? shape.height
  return width === shape.width && height === shape.height ? shape : { ...shape, width, height }
}

// An outline is stored on a unit box; sizing its points keeps the stroke the board's own width.
function sizedPath(d: string, width: number, height: number): string {
  let across = true
  return d.replace(/[MLCZ]|-?[\d.]+/g, (token) => {
    if (/[MLCZ]/.test(token)) {
      across = true
      return token
    }
    const value = Number(token) * (across ? width : height)
    across = !across
    return `${Math.round(value * 100) / 100} `
  })
}

function dashes(dash: Shape['dash'], width: number): string | undefined {
  const unit = Math.max(1, width)
  if (dash === 'dash') return `${unit * 4} ${unit * 3}`
  if (dash === 'dot') return `${unit} ${unit * 2}`
  if (dash === 'dashDot') return `${unit * 4} ${unit * 2} ${unit} ${unit * 2}`
}

// `aspect` is the width over the height of what is filled, so an angle is the one seen.
function GradientDef({ id, gradient, aspect }: { id: string; gradient: Gradient; aspect: number }) {
  const stops = gradient.stops.map((stop, index) => (
    <stop key={index} offset={stop.offset} stopColor={stop.color} {...dk(stop.color)} />
  ))
  if (gradient.kind === 'radial') {
    const { cx, cy } = gradient
    const reach = Math.hypot(Math.max(cx, 1 - cx), Math.max(cy, 1 - cy))
    return (
      <radialGradient id={id} cx={cx} cy={cy} r={reach}>
        {stops}
      </radialGradient>
    )
  }
  const turn = (gradient.angle * Math.PI) / 180
  const wide = Number.isFinite(aspect) && aspect > 0 ? aspect : 1
  // from edge to edge of the box along the angle, in widths of the box
  const half = (Math.abs(Math.cos(turn)) + Math.abs(Math.sin(turn)) / wide) / 2
  return (
    <linearGradient
      id={id}
      x1={-half}
      y1={0}
      x2={half}
      y2={0}
      gradientTransform={`translate(0.5 0.5) scale(1 ${wide}) rotate(${gradient.angle})`}
    >
      {stops}
    </linearGradient>
  )
}

function aspectOf(d: string, width: number, height: number): number {
  const values = (d.match(/-?[\d.]+/g) ?? []).map(Number)
  const span = (odd: number) => {
    const side = values.filter((_, index) => index % 2 === odd)
    return side.length > 0 ? Math.max(...side) - Math.min(...side) : 0
  }
  return (span(0) * width) / (span(1) * height)
}

// how much of the room over and under its lines is over them
const VERTICAL_SHARE = { top: 0, middle: 1, bottom: 2 }

function TextLines({
  text,
  width,
  height,
  size,
  centered,
  vertical,
  spill,
  bold,
  italic,
  underline,
  font,
  color,
  halo,
  align,
}: {
  text: string
  width: number
  height: number
  size: number
  centered: boolean
  vertical: 'top' | 'middle' | 'bottom'
  // text taller than its block runs past it above and below alike
  spill?: boolean
  bold?: boolean
  italic?: boolean
  underline?: boolean
  font?: string
  color?: string
  halo?: string
  align?: 'left' | 'center' | 'right'
}) {
  const lines = linesFor(text, Math.max(1, width), size, bold, font)
  const lineHeight = size * LINE
  const free = (height - lines.length * lineHeight) / 2
  const top = (spill ? free : Math.max(0, free)) * VERTICAL_SHARE[vertical]
  const side = align ?? (centered ? 'center' : 'left')
  const x = side === 'center' ? '50%' : side === 'right' ? '100%' : 0
  return (
    <text
      x={x}
      y={top + size}
      textAnchor={side === 'center' ? 'middle' : side === 'right' ? 'end' : undefined}
      fontFamily={fontOf(font)}
      fontSize={size}
      fontWeight={bold ? BOLD : undefined}
      fontStyle={italic ? 'italic' : undefined}
      textDecoration={underline ? 'underline' : undefined}
      fill={color ?? INK}
      {...dk(color ?? INK, halo)}
      {...(halo
        ? { stroke: halo, strokeWidth: size * 0.3, strokeLinejoin: 'round', paintOrder: 'stroke' }
        : {})}
    >
      {lines.map((line, index) => (
        <tspan key={index} x={x} dy={index ? lineHeight : 0}>
          {line || '\u00a0'}
        </tspan>
      ))}
    </text>
  )
}

// A class's or table's lines, one to a row and cut where the box ends.
function SectionRows({ shape }: { shape: Extract<Shape, { type: 'rectangle' }> }) {
  const split = sectionsOf(shape)
  if (!split) return null
  const { size } = split
  const color = shape.textColor ?? INK
  const side = shape.align ?? 'left'
  const at = (where: 'left' | 'center' | 'right') =>
    where === 'center'
      ? { x: shape.width / 2, textAnchor: 'middle' as const }
      : where === 'right'
        ? { x: shape.width - SECTION_SIDE, textAnchor: 'end' as const }
        : { x: SECTION_SIDE }
  return (
    <svg width={shape.width} height={shape.height} pointerEvents="none">
      {split.rows.map(
        (row, index) =>
          row.text && (
            <text
              key={index}
              {...at(row.title ? 'center' : side)}
              y={row.y + size}
              fontFamily={fontOf(shape.font)}
              fontSize={size}
              fontWeight={row.title || shape.bold ? BOLD : undefined}
              fontStyle={shape.italic ? 'italic' : undefined}
              textDecoration={shape.underline ? 'underline' : undefined}
              fill={color}
              {...dk(color)}
            >
              {row.text}
            </text>
          ),
      )}
    </svg>
  )
}

// the width an arrow label wraps at, unless it keeps its own lines
const LABEL_WIDTH = 160

export function arrowLabelLines(
  label: string,
  size: number,
  bold = false,
  nowrap = false,
  font?: string,
): number {
  return linesFor(label, nowrap ? Infinity : LABEL_WIDTH, size, bold, font).length
}

function ArrowLabel({ shape }: { shape: Extract<Shape, { type: 'arrow' }> }) {
  const size = shape.fontSize ?? 14
  const lines = linesFor(
    shape.label ?? '',
    shape.nowrap ? Infinity : LABEL_WIDTH,
    size,
    shape.bold,
    shape.font,
  )
  const at = midpoint(shape.points, shape.labelAt)
  if (measure)
    measure.font = `${shape.italic ? 'italic ' : ''}${shape.bold ? `${BOLD} ` : ''}${size}px ${fontOf(shape.font)}`
  const width =
    Math.max(...lines.map((line) => measure?.measureText(line).width ?? line.length * size)) + 12
  const height = lines.length * size * 1.35 + 6
  return (
    <g transform={`translate(${at.x} ${at.y})`}>
      <rect
        x={-width / 2}
        y={-height / 2}
        width={width}
        height={height}
        rx={4}
        fill="#ffffff"
        {...dk('#ffffff')}
      />
      <text
        textAnchor="middle"
        fontFamily={fontOf(shape.font)}
        fontSize={size}
        fontWeight={shape.bold ? BOLD : undefined}
        fontStyle={shape.italic ? 'italic' : undefined}
        textDecoration={shape.underline ? 'underline' : undefined}
        fill={shape.textColor ?? INK}
        {...dk(shape.textColor ?? INK)}
      >
        {lines.map((line, index) => (
          <tspan key={index} x={0} y={-height / 2 + 3 + size + index * size * 1.35}>
            {line}
          </tspan>
        ))}
      </text>
    </g>
  )
}

// A row lane's name, read bottom to top in the header on its left.
function LaneLabel({
  text,
  height,
  color = INK,
}: {
  text: string
  height: number
  color?: string
}) {
  const size = 14
  const lines = linesFor(text, Math.max(1, height - 16), size).slice(0, 2)
  const lineHeight = size * 1.35
  const first = LANE_HEADER / 2 - ((lines.length - 1) * lineHeight) / 2 + size * 0.35
  return (
    <text
      transform={`translate(0 ${height / 2}) rotate(-90)`}
      textAnchor="middle"
      fontFamily={fontFamily}
      fontSize={size}
      fontWeight={600}
      fill={color}
      {...dk(color)}
      pointerEvents="none"
    >
      {lines.map((line, index) => (
        <tspan key={index} x={0} y={first + index * lineHeight}>
          {line}
        </tspan>
      ))}
    </text>
  )
}

export interface EditorBox {
  x: number
  y: number
  width: number
  height: number
  left: number
  right: number
  top: number
  size: number
  align: 'left' | 'center' | 'right'
  color: string
  bold: boolean
  italic: boolean
  underline: boolean
  font?: string
  // each line stays one row, as a parted shape draws it
  nowrap?: boolean
}

/** Where the text sits while it is edited, in board units: the same block the shape draws it in. */
export function editorBox(shape: Shape, text: string): EditorBox {
  const { type, width, height } = shape
  const { area, size, centered, inset, def, lane, glyph, sized, vertical, nameSide } =
    layoutOf(shape)
  const split = sectionsOf(shape, text)
  if (split) {
    const bottom = text.split('\n').length * split.size * LINE
    const top = Math.max(0, (split.rows[0]?.y ?? 0) - split.size * 0.06)
    // a line wider than the box is typed past its edge, so no line is scrolled out of place;
    // the box grows away from the side its lines are set from, so the others stay put
    const widest = Math.max(
      ...text
        .split('\n')
        .map((line) => lineWidth(line, split.size, shape.bold, shape.italic, shape.font)),
    )
    const align = shape.align ?? 'left'
    const more = Math.max(0, widest + SECTION_SIDE * 2 + split.size / 2 - width)
    return {
      x: align === 'right' ? -more : align === 'center' ? -more / 2 : 0,
      y: 0,
      width: width + more,
      height: Math.max(height, top + bottom),
      left: SECTION_SIDE,
      right: SECTION_SIDE,
      top,
      size: split.size,
      align,
      color: shape.textColor ?? INK,
      bold: shape.bold === true,
      italic: shape.italic === true,
      underline: shape.underline === true,
      ...(shape.font ? { font: shape.font } : {}),
      nowrap: true,
    }
  }
  const side = centered && !def && !lane ? inset : 0
  const bold = lane || type === 'pool' || shape.bold === true
  // a lane and a pool title are set in the board's own heading
  const font = lane || type === 'pool' ? undefined : shape.font
  const lines =
    linesFor(text, Math.max(1, area.width - side * 2), size, bold, font).length * size * LINE
  const room = (area.height - lines) / 2
  const free = glyph ? 0 : (sized || nameSide ? room : Math.max(0, room)) * VERTICAL_SHARE[vertical]
  const within =
    area.height > 0 &&
    area.y >= 0 &&
    area.y + area.height <= height &&
    area.x >= 0 &&
    area.x + area.width <= width
  // text past its place makes the box taller below, only as far as its lines reach
  const block = within ? { x: 0, y: 0, width, height } : area
  // a line box sets its baseline a little lower than the drawn text does
  const start = area.y - block.y + free - size * 0.06
  // text that starts above its shape takes the box up with it
  const at = start < 0 ? { ...block, y: block.y + start, height: block.height - start } : block
  const top = Math.max(0, start)
  return {
    ...at,
    // text taller than its shape is shown past it, as the shape shows it
    height: Math.max(at.height, top + lines),
    left: area.x - at.x + side,
    right: at.x + at.width - area.x - area.width + side,
    top,
    size,
    align: ('align' in shape && shape.align) || nameSide || (centered ? 'center' : 'left'),
    color: ('textColor' in shape && shape.textColor) || INK,
    bold,
    italic: shape.italic === true,
    underline: shape.underline === true,
    ...(font ? { font } : {}),
  }
}

// The markers of a topic, right before its words where they are set, level with their first line.
function TopicMarks({
  shape,
  area,
  room,
  size,
  centered,
  vertical,
  inset,
}: {
  shape: Shape & { text: string }
  area: { x: number; y: number; width: number; height: number }
  room: number
  size: number
  centered: boolean
  vertical: 'top' | 'middle' | 'bottom'
  inset: number
}) {
  const width = Math.max(1, area.width - inset * 2)
  const lines = shape.text ? linesFor(shape.text, width, size, shape.bold, shape.font) : []
  const widest = Math.max(
    0,
    ...lines.map((line) => lineWidth(line, size, shape.bold, shape.italic, shape.font)),
  )
  const side = shape.align ?? (centered ? 'center' : 'left')
  const from =
    side === 'center'
      ? area.x + (area.width - widest) / 2
      : side === 'right'
        ? area.x + area.width - widest
        : area.x
  const row = size * LINE
  const free = Math.max(0, (area.height - Math.max(1, lines.length) * row) / 2)
  const top = area.y + free * VERTICAL_SHARE[vertical] + (row - MARK) / 2
  return (
    <g pointerEvents="none">
      {shape.marks!.map((name, index) => (
        <MarkerGlyph
          key={index}
          name={name}
          x={Math.max(area.x - room, from - room) + index * (MARK + MARK_GAP)}
          y={top}
        />
      ))}
    </g>
  )
}

// The labels of a topic, in a row under it.
function TopicLabels({ shape }: { shape: Shape }) {
  return (
    <g pointerEvents="none" data-labels="">
      {labelRows(shape).map(({ text, x, y, width }, index) => {
        const room = width - LABELS.pad * 2
        return (
          <g key={index} transform={`translate(${x} ${y})`}>
            <rect
              width={width}
              height={LABELS.height}
              rx={LABELS.height / 2}
              fill="#e2e8f0"
              {...dk('#e2e8f0')}
            />
            <text
              x={LABELS.pad}
              y={LABELS.height / 2 + LABELS.size * 0.36}
              fontFamily={fontFamily}
              fontSize={LABELS.size}
              fill={INK}
              {...dk(INK)}
              {...(lineWidth(text, LABELS.size) > room
                ? { textLength: room, lengthAdjust: 'spacingAndGlyphs' }
                : {})}
            >
              {text}
            </text>
          </g>
        )
      })}
    </g>
  )
}

// an object is drawn again only when it changes: the board keeps an unchanged object as the
// same value, so a drag redraws the few it moves instead of every object on the board
export const ShapeView = memo(function ShapeView({
  shape,
  editing = false,
  jumps,
}: {
  shape: Shape
  editing?: boolean
  // the crossings a line hops and the style it hops them in (lineJumps)
  jumps?: Hops
}) {
  const { type, x, y, width, height, id } = shape
  const stroke = shape.stroke ?? '#334155'
  const strokeWidth = shape.strokeWidth
  const paintId = useId().replace(/[^\w-]/g, '')
  const color = shape.noFill ? 'transparent' : shape.gradient ? `url(#wbg${paintId})` : shape.color
  const fillOpacity = shape.noFill ? undefined : shape.fillOpacity
  // a part with no colour of its own is filled as the object is
  const partGradient = (part: { fill?: string; gradient?: Gradient }) =>
    part.gradient ?? (part.fill || shape.noFill ? undefined : shape.gradient)
  const dash = dashes(shape.dash, strokeWidth ?? 1)
  const box = { x: 0, y: 0, width, height }
  const lineWidth = strokeWidth ?? 3
  const head = 4 + lineWidth * 3
  const {
    frame,
    textOnly,
    filled,
    sized,
    size,

    drawn,
    def,
    glyph,
    outline,
    centered,
    vertical,
    inset,
    area,
    marks: marksRoom,
    picture,
    summary,
    nameSide,
  } = layoutOf(shape)
  const lane = type === 'lane'
  const split = sectionsOf(shape)
  const container = shape.type === 'frame' ? shape.container : undefined
  const painted = container !== undefined
  const ground = container?.fill ?? 'transparent'
  const mark = glyph && glyphBox(width, height)
  const turn = turnOf(shape)
  // each marked end of a line, and the line as it is drawn short of a hollow one
  const tips = shape.type === 'arrow' ? lineEnds(shape) : undefined
  const marks = (['start', 'end'] as const).flatMap((which) => {
    if (shape.type !== 'arrow' || !tips || tips[which] === 'none') return []
    const run = which === 'start' ? [...shape.points].reverse() : shape.points
    return [{ which, ...endMark(tips[which], run[run.length - 1], run[run.length - 2], head) }]
  })
  const endInset = (which: 'start' | 'end') =>
    marks.find((mark) => mark.which === which)?.inset ?? 0
  const lineDrawn =
    'points' in shape ? trimmedLine(shape.points, endInset('start'), endInset('end')) : []
  const spots = (points: readonly { x: number; y: number }[]) =>
    points.map((point) => `${point.x},${point.y}`).join(' ')
  return (
    <g
      data-shape={id}
      transform={`translate(${x} ${y})${turn ? ` rotate(${turn} ${width / 2} ${height / 2})` : ''}`}
    >
      {shape.gradient && !shape.noFill && (
        <defs>
          <GradientDef id={`wbg${paintId}`} gradient={shape.gradient} aspect={width / height} />
        </defs>
      )}
      {type === 'image' && <image {...box} href={shape.src} preserveAspectRatio="none" />}
      {'points' in shape && (
        <>
          {type === 'arrow' && (
            <polyline
              points={shape.points.map((point) => `${point.x},${point.y}`).join(' ')}
              fill="none"
              stroke="transparent"
              strokeWidth={14}
            />
          )}
          {type === 'arrow' && jumps?.at.length ? (
            <path
              d={jumpedPath(
                lineDrawn,
                trimmedHops(shape.points, lineDrawn, jumps.at, jumpSize(lineWidth)),
                jumps.style,
                jumpSize(lineWidth),
              )}
              fill="none"
              stroke={shape.color}
              {...dk(undefined, shape.color)}
              strokeWidth={lineWidth}
              strokeLinecap={shape.dash ? 'butt' : 'round'}
              strokeLinejoin="round"
              strokeDasharray={dashes(shape.dash, lineWidth)}
            />
          ) : (
            <polyline
              points={spots(lineDrawn)}
              fill="none"
              stroke={shape.color}
              {...dk(undefined, shape.color)}
              strokeWidth={lineWidth}
              strokeLinecap={shape.dash ? 'butt' : 'round'}
              strokeLinejoin="round"
              strokeDasharray={dashes(shape.dash, lineWidth)}
            />
          )}
          {marks.map((mark) => (
            <g
              key={mark.which}
              fill="none"
              stroke={shape.color}
              {...dk(undefined, shape.color)}
              strokeLinecap="round"
              strokeLinejoin="round"
            >
              {mark.strokes.map((stroke, index) => (
                <polyline key={index} points={spots(stroke)} strokeWidth={lineWidth} />
              ))}
              {mark.polygon &&
                (mark.polygon.hollow ? (
                  <polygon
                    points={spots(mark.polygon.points)}
                    strokeWidth={Math.min(lineWidth, 2)}
                  />
                ) : (
                  <polygon
                    points={spots(mark.polygon.points)}
                    fill={shape.color}
                    {...dk(shape.color, shape.color)}
                  />
                ))}
              {mark.circle &&
                (mark.circle.hollow ? (
                  <circle
                    cx={mark.circle.x}
                    cy={mark.circle.y}
                    r={mark.circle.r}
                    strokeWidth={Math.min(lineWidth, 2)}
                  />
                ) : (
                  <circle
                    cx={mark.circle.x}
                    cy={mark.circle.y}
                    r={mark.circle.r}
                    fill={shape.color}
                    {...dk(shape.color, shape.color)}
                  />
                ))}
            </g>
          ))}
          {type === 'arrow' && !editing && shape.label && <ArrowLabel shape={shape} />}
        </>
      )}
      {type === 'ellipse' && (
        <ellipse
          cx={width / 2}
          cy={height / 2}
          rx={width / 2}
          ry={height / 2}
          fill={color}
          fillOpacity={fillOpacity}
          stroke={stroke}
          {...dk(color, stroke)}
          strokeWidth={strokeWidth}
          strokeDasharray={dash}
        />
      )}
      {type === 'diamond' && (
        <polygon
          points={`${width / 2},0 ${width},${height / 2} ${width / 2},${height} 0,${height / 2}`}
          fill={color}
          fillOpacity={fillOpacity}
          stroke={stroke}
          {...dk(color, stroke)}
          strokeWidth={strokeWidth}
          strokeDasharray={dash}
        />
      )}
      {outline && (
        <>
          <path
            d={outline.path(width, height)}
            fill={color}
            fillOpacity={fillOpacity}
            stroke={stroke}
            {...dk(color, stroke)}
            strokeWidth={strokeWidth}
            strokeDasharray={dash}
          />
          {/* while its text is typed the dashes stand for the rules */}
          {(split ? !editing : outline.detail) && (
            <path
              d={
                split
                  ? rulesPath(
                      split.rules.filter((rule) => rule < height),
                      width,
                    )
                  : outline.detail!(width, height)
              }
              fill="none"
              stroke={stroke}
              {...dk(undefined, stroke)}
              strokeWidth={strokeWidth}
            />
          )}
        </>
      )}
      {drawn && (
        <>
          <rect {...box} fill="transparent" />
          {drawn.map((part, index) => {
            // each part is filled over its own extent, so a gradient is sized to that
            const run = partGradient(part)
            return (
              run && (
                <defs key={index}>
                  <GradientDef
                    id={`wbg${paintId}-${index}`}
                    gradient={run}
                    aspect={aspectOf(part.d, width, height)}
                  />
                </defs>
              )
            )
          })}
          {drawn.map((part, index) => {
            const fill =
              part.fill === 'none'
                ? 'none'
                : partGradient(part)
                  ? `url(#wbg${paintId}-${index})`
                  : (part.fill ?? color)
            return (
              <path
                key={index}
                d={sizedPath(part.d, width, height)}
                fill={fill}
                // a hollow object still shows the parts with a colour of their own
                fillOpacity={part.fill === 'none' ? undefined : (part.opacity ?? shape.fillOpacity)}
                stroke={part.stroke ?? stroke}
                {...dk(fill, part.stroke ?? stroke)}
                strokeWidth={strokeWidth ?? 1}
                strokeLinejoin="round"
                strokeDasharray={dash}
              />
            )
          })}
        </>
      )}
      {glyph && mark && (
        <>
          <rect {...box} fill="transparent" />
          <g
            transform={`translate(${mark.x} ${mark.y}) scale(${mark.scale})`}
            stroke={stroke}
            {...dk(undefined, stroke)}
            strokeWidth={1.6 / mark.scale}
            strokeLinecap="round"
            strokeLinejoin="round"
          >
            <path
              d={glyph.fill}
              fill={color}
              {...dk(color)}
              fillOpacity={fillOpacity}
              fillRule="evenodd"
              strokeDasharray={dashes(shape.dash, 1.6 / mark.scale)}
            />
            {glyph.lines && <path d={glyph.lines} fill="none" />}
          </g>
        </>
      )}
      {lane && (
        <>
          <rect
            {...box}
            fill="none"
            stroke={stroke}
            {...dk(undefined, stroke)}
            strokeDasharray={dash}
          />
          <rect
            width={shape.vertical ? width : Math.min(LANE_HEADER, width)}
            height={shape.vertical ? Math.min(LANE_HEADER, height) : height}
            fill={color}
            fillOpacity={fillOpacity}
            stroke={stroke}
            {...dk(color, stroke)}
            strokeDasharray={dash}
          />
        </>
      )}
      {summary && (
        <>
          <path
            d={bracePath(summary, width, height)}
            fill="none"
            stroke="transparent"
            strokeWidth={14}
            strokeLinejoin="round"
          />
          <path
            d={bracePath(summary, width, height)}
            fill="none"
            stroke={stroke}
            {...dk(undefined, stroke)}
            strokeWidth={strokeWidth ?? 2}
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </>
      )}
      {(filled ||
        (type === 'rectangle' && !def && !drawn) ||
        type === 'pool' ||
        (frame && !summary) ||
        textOnly) && (
        <rect
          {...box}
          rx={filled ? 4 : type === 'rectangle' ? (sized ? 0 : 3) : 0}
          fill={textOnly ? 'transparent' : frame ? ground : color}
          fillOpacity={textOnly || (frame && !painted) ? undefined : fillOpacity}
          stroke={frame || type === 'rectangle' || type === 'pool' ? stroke : 'none'}
          {...dk(
            textOnly ? undefined : frame ? ground : color,
            frame || type === 'rectangle' || type === 'pool' ? stroke : undefined,
          )}
          strokeWidth={frame && !painted ? undefined : strokeWidth}
          strokeDasharray={frame && !painted ? '6 4' : dash}
          pointerEvents={frame ? 'stroke' : undefined}
        />
      )}
      {/* the edge is easier to grab than its thin line, at any zoom */}
      {frame && !summary && (
        <rect
          {...box}
          fill="none"
          stroke="transparent"
          strokeWidth={14}
          vectorEffect="non-scaling-stroke"
          pointerEvents="stroke"
        />
      )}
      {container?.heading && (
        <rect
          width={width}
          height={Math.min(container.heading.height, height)}
          fill={container.heading.color}
          stroke={stroke}
          strokeWidth={strokeWidth}
          {...dk(container.heading.color, stroke)}
        />
      )}
      {lane && !shape.vertical && !editing && shape.text && (
        <LaneLabel text={shape.text} height={height} color={shape.textColor} />
      )}
      {split && !editing && type === 'rectangle' && <SectionRows shape={shape} />}
      {marksRoom > 0 && 'text' in shape && (
        <TopicMarks
          shape={shape}
          area={area}
          room={marksRoom}
          size={size}
          centered={centered}
          vertical={vertical}
          inset={centered && !def ? inset : 0}
        />
      )}
      {picture && (
        <image
          data-topic-picture=""
          href={shape.picture!.src}
          {...picture}
          preserveAspectRatio="none"
          pointerEvents="none"
        />
      )}
      {shape.labels?.length ? <TopicLabels shape={shape} /> : null}
      {'text' in shape && !editing && shape.text && !split && !(lane && !shape.vertical) && (
        <svg
          x={area.x}
          y={area.y}
          width={Math.max(1, area.width)}
          height={Math.max(1, area.height)}
          overflow={glyph || sized || summary ? 'visible' : undefined}
          // a frame is picked, dragged and renamed by its name
          pointerEvents={frame && !summary ? undefined : 'none'}
        >
          <TextLines
            text={shape.text}
            width={area.width - (centered && !def && !lane ? inset * 2 : 0)}
            height={area.height}
            size={glyph || lane ? 14 : size}
            centered={centered}
            vertical={vertical}
            spill={(sized && !glyph) || Boolean(summary)}
            bold={lane || type === 'pool' || shape.bold}
            italic={shape.italic}
            underline={shape.underline}
            font={lane || type === 'pool' ? undefined : shape.font}
            color={shape.textColor}
            halo={shape.halo}
            align={shape.align ?? nameSide}
          />
        </svg>
      )}
    </g>
  )
})
