import { darkPageColor } from '@genoffice/ui/dark-page-color'
import { memo, useId, type CSSProperties } from 'react'
import { turnOf, type Gradient, type Shape } from '../shared/board'
import { midpoint } from './connectors'
import { jumpedPath, jumpSize, type Hops } from './line-jumps'
import { layoutOf } from './shape-layout'
import { glyphBox } from './shape-library'
import { LANE_HEADER } from './swimlanes'

export const fontFamily = 'Noto Sans, system-ui, sans-serif'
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

function linesFor(text: string, width: number, size: number, bold = false): string[] {
  if (measure === undefined) measure = document.createElement('canvas').getContext('2d')
  if (measure) measure.font = `${bold ? `${BOLD} ` : ''}${size}px ${fontFamily}`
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

function TextLines({
  text,
  width,
  height,
  size,
  centered,
  spill,
  bold,
  italic,
  color,
  halo,
  align,
}: {
  text: string
  width: number
  height: number
  size: number
  centered: boolean
  // text taller than its block runs past it above and below alike
  spill?: boolean
  bold?: boolean
  italic?: boolean
  color?: string
  halo?: string
  align?: 'left' | 'center' | 'right'
}) {
  const lines = linesFor(text, Math.max(1, width), size, bold)
  const lineHeight = size * LINE
  const free = (height - lines.length * lineHeight) / 2
  const top = centered ? (spill ? free : Math.max(0, free)) : 0
  const side = align ?? (centered ? 'center' : 'left')
  const x = side === 'center' ? '50%' : side === 'right' ? '100%' : 0
  return (
    <text
      x={x}
      y={top + size}
      textAnchor={side === 'center' ? 'middle' : side === 'right' ? 'end' : undefined}
      fontFamily={fontFamily}
      fontSize={size}
      fontWeight={bold ? BOLD : undefined}
      fontStyle={italic ? 'italic' : undefined}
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

// the width an arrow label wraps at, unless it keeps its own lines
const LABEL_WIDTH = 160

export function arrowLabelLines(label: string, size: number, bold = false, nowrap = false): number {
  return linesFor(label, nowrap ? Infinity : LABEL_WIDTH, size, bold).length
}

function ArrowLabel({ shape }: { shape: Extract<Shape, { type: 'arrow' }> }) {
  const size = shape.fontSize ?? 14
  const lines = linesFor(shape.label ?? '', shape.nowrap ? Infinity : LABEL_WIDTH, size, shape.bold)
  const at = midpoint(shape.points, shape.labelAt)
  if (measure)
    measure.font = `${shape.italic ? 'italic ' : ''}${shape.bold ? `${BOLD} ` : ''}${size}px ${fontFamily}`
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
        fontFamily={fontFamily}
        fontSize={size}
        fontWeight={shape.bold ? BOLD : undefined}
        fontStyle={shape.italic ? 'italic' : undefined}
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
function LaneLabel({ text, height }: { text: string; height: number }) {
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
      fill={INK}
      {...dk(INK)}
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

const LINE = 1.35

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
}

/** Where the text sits while it is edited, in board units: the same block the shape draws it in. */
export function editorBox(shape: Shape, text: string): EditorBox {
  const { type, width, height } = shape
  const { area, size, centered, inset, def, lane, glyph, sized } = layoutOf(shape)
  const side = centered && !def && !lane ? inset : 0
  const bold = lane || type === 'pool' || shape.bold === true
  const lines = linesFor(text, Math.max(1, area.width - side * 2), size, bold).length * size * LINE
  const room = (area.height - lines) / 2
  const free = centered && !glyph ? (sized ? room : Math.max(0, room)) : 0
  const within = area.height > 0 && area.y >= 0 && area.y + area.height <= height
  const block = within
    ? { x: 0, y: 0, width, height }
    : { ...area, height: Math.max(area.height, lines) }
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
    align: ('align' in shape && shape.align) || (centered ? 'center' : 'left'),
    color: ('textColor' in shape && shape.textColor) || INK,
    bold,
    italic: shape.italic === true,
  }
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
    inset,
    area,
  } = layoutOf(shape)
  const lane = type === 'lane'
  const mark = glyph && glyphBox(width, height)
  const turn = turnOf(shape)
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
              d={jumpedPath(shape.points, jumps.at, jumps.style, jumpSize(lineWidth))}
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
              points={shape.points.map((point) => `${point.x},${point.y}`).join(' ')}
              fill="none"
              stroke={shape.color}
              {...dk(undefined, shape.color)}
              strokeWidth={lineWidth}
              strokeLinecap={shape.dash ? 'butt' : 'round'}
              strokeLinejoin="round"
              strokeDasharray={dashes(shape.dash, lineWidth)}
            />
          )}
          {type === 'arrow' &&
            shape.ends !== 'none' &&
            (shape.ends === 'both' ? [false, true] : [false]).map((first) => {
              const points = first ? [...shape.points].reverse() : shape.points
              const end = points[points.length - 1]
              const start = points[points.length - 2]
              const angle = Math.atan2(end.y - start.y, end.x - start.x)
              const arm = (offset: number, length = head) =>
                `${end.x - length * Math.cos(angle + offset)},${end.y - length * Math.sin(angle + offset)}`
              const solid = {
                fill: shape.color,
                stroke: shape.color,
                strokeLinejoin: 'round' as const,
                ...dk(shape.color, shape.color),
              }
              if (shape.head === 'oval') {
                const radius = head * 0.4
                return (
                  <circle
                    key={String(first)}
                    cx={end.x - radius * Math.cos(angle)}
                    cy={end.y - radius * Math.sin(angle)}
                    r={radius}
                    {...solid}
                  />
                )
              }
              if (shape.head) {
                const points =
                  shape.head === 'diamond'
                    ? `${end.x},${end.y} ${arm(-0.5, head * 0.8)} ${arm(0, head * 1.4)} ${arm(0.5, head * 0.8)}`
                    : `${end.x},${end.y} ${arm(-0.38, head * 1.25)} ${arm(0.38, head * 1.25)}`
                return <polygon key={String(first)} points={points} {...solid} />
              }
              return (
                <polyline
                  key={String(first)}
                  points={`${arm(-0.52)} ${end.x},${end.y} ${arm(0.52)}`}
                  fill="none"
                  stroke={shape.color}
                  {...dk(undefined, shape.color)}
                  strokeWidth={lineWidth}
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              )
            })}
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
          {outline.detail && (
            <path
              d={outline.detail(width, height)}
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
      {(filled ||
        (type === 'rectangle' && !def && !drawn) ||
        type === 'pool' ||
        frame ||
        textOnly) && (
        <rect
          {...box}
          rx={filled ? 4 : type === 'rectangle' ? (sized ? 0 : 3) : 0}
          fill={textOnly || frame ? 'transparent' : color}
          fillOpacity={textOnly || frame ? undefined : fillOpacity}
          stroke={frame || type === 'rectangle' || type === 'pool' ? stroke : 'none'}
          {...dk(
            textOnly || frame ? undefined : color,
            frame || type === 'rectangle' || type === 'pool' ? stroke : undefined,
          )}
          strokeWidth={frame ? undefined : strokeWidth}
          strokeDasharray={frame ? '6 4' : dash}
          pointerEvents={frame ? 'stroke' : undefined}
        />
      )}
      {lane && !shape.vertical && !editing && shape.text && (
        <LaneLabel text={shape.text} height={height} />
      )}
      {'text' in shape && !editing && shape.text && !(lane && !shape.vertical) && (
        <svg
          x={area.x}
          y={area.y}
          width={Math.max(1, area.width)}
          height={Math.max(1, area.height)}
          overflow={glyph || sized ? 'visible' : undefined}
          pointerEvents="none"
        >
          <TextLines
            text={shape.text}
            width={area.width - (centered && !def && !lane ? inset * 2 : 0)}
            height={area.height}
            size={glyph || lane ? 14 : size}
            centered={centered}
            spill={sized && !glyph}
            bold={lane || type === 'pool' || shape.bold}
            italic={shape.italic}
            color={shape.textColor}
            halo={shape.halo}
            align={shape.align}
          />
        </svg>
      )}
    </g>
  )
})
