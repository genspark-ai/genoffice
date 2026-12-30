import type { ReactElement } from 'react'
import { WordGlyph, type Glyph } from '@genoffice/ui/word-glyph'
import {
  CELL_STYLE_PRESETS,
  CHART_PALETTES,
  SPARKLINE_COLOR,
  SPARKLINE_NEGATIVE_COLOR,
  type ChartLayoutPreset,
} from './app-constants'
import { builtinTablePalette } from './table-styles'
import type { ThemeColorScheme, ThemeFontScheme, ThemePreset } from './themes'

/**
 * Pictures of what a menu row applies, drawn from the same data the command
 * uses. Their colours are document data: the same in the light and dark UI.
 */

const PAPER = '#FFFFFF'
const INK = '#000000'

/** A table style: its header and banded rows. */
export function TableStylePreview({ name }: { readonly name: string }): ReactElement {
  const palette = builtinTablePalette(name, undefined)
  const ink = palette.bodyFontColor ?? INK
  const outline = palette.borderColor ?? palette.wholeTableBorderColor
  const fillOf = (line: number): string =>
    (line === 0
      ? palette.headerFill
      : line % 2 === 1
        ? palette.stripeFill
        : palette.secondRowStripeFill) ??
    palette.wholeTableFill ??
    PAPER
  return (
    <svg className="menu-preview" viewBox="0 0 65 50" width="65" height="50" aria-hidden="true">
      {[0, 1, 2, 3, 4].map((line) => (
        <g key={line}>
          <rect x="0" y={line * 10} width="65" height="10" fill={fillOf(line)} />
          {[6, 27.5, 49].map((x) => (
            <rect
              key={x}
              x={x}
              y={line * 10 + 4.5}
              width="10"
              height="1"
              fill={line === 0 ? (palette.headerFontColor ?? ink) : ink}
            />
          ))}
        </g>
      ))}
      {palette.innerHorizontalBorderColor && (
        <path
          d="M0 10h65M0 20h65M0 30h65M0 40h65M21.5 0v50M43.5 0v50"
          stroke={palette.innerHorizontalBorderColor}
          strokeWidth=".5"
        />
      )}
      {outline && (
        <path
          d={palette.wholeTableBorderColor ? 'M.5.5h64v49h-64z' : 'M0 .5h65M0 10h65M0 49.5h65'}
          fill="none"
          stroke={outline}
        />
      )}
    </svg>
  )
}

/** the largest text a sample cell holds uncut; the style itself applies its own size */
const SAMPLE_TEXT_MAX = 16

/** A cell style: its own name in one cell wearing its fill, text and borders. */
export function CellStylePreview({
  name,
  label,
}: {
  readonly name: string
  readonly label: string
}): ReactElement {
  const style = Object.assign({}, ...(CELL_STYLE_PRESETS[name] ?? [])) as {
    fillColor?: string
    fontColor?: string
    bold?: boolean
    fontSize?: number
    border?: { type: string; color?: string }
  }
  const line = `1px solid ${style.border?.color ?? INK}`
  const edges = {
    all: { border: line },
    top: { borderTop: line },
    bottom: { borderBottom: line },
  }[style.border?.type ?? '']
  return (
    <span
      className="menu-preview cell-style-sample"
      style={{
        background: style.fillColor ?? PAPER,
        color: style.fontColor ?? INK,
        fontSize: Math.min(style.fontSize ?? 12, SAMPLE_TEXT_MAX),
        fontWeight: style.bold ? 700 : 400,
        ...edges,
      }}
    >
      {label}
    </span>
  )
}

/** A row of colour squares. */
export function ColorStrip({ colors }: { readonly colors: readonly string[] }): ReactElement {
  const width = colors.length * 10
  return (
    <svg
      className="menu-preview"
      viewBox={`0 0 ${width} 14`}
      width={width}
      height="14"
      preserveAspectRatio="none"
      aria-hidden="true"
    >
      {colors.map((color, index) => (
        <rect key={index} x={index * 10} width="10" height="14" fill={color} />
      ))}
    </svg>
  )
}

/** theme index order: lt1, dk1, lt2, dk2, then the six accents */
export const schemeSwatches = (scheme: ThemeColorScheme): readonly string[] =>
  scheme.values.slice(2, 10)

/** A theme: its heading face on its background, over its accents. */
export function ThemePreview({ theme }: { readonly theme: ThemePreset }): ReactElement {
  const [background = PAPER, ink = INK] = theme.colors.values
  return (
    <svg className="menu-preview" viewBox="0 0 48 30" width="48" height="30" aria-hidden="true">
      <rect width="48" height="30" fill={background} />
      <text x="5" y="18" fontSize="15" fontFamily={theme.fonts.major} fill={ink}>
        Aa
      </text>
      {theme.colors.values.slice(4, 10).map((color, index) => (
        <rect key={index} x={index * 8} y="24" width="8" height="6" fill={color} />
      ))}
    </svg>
  )
}

/** A font pair: the heading face beside the body face. */
export function FontPairPreview({ fonts }: { readonly fonts: ThemeFontScheme }): ReactElement {
  return (
    <svg className="menu-preview" viewBox="0 0 48 24" width="48" height="24" aria-hidden="true">
      <rect width="48" height="24" fill={PAPER} />
      <text x="5" y="17" fontSize="16" fontFamily={fonts.major} fill={INK}>
        Aa
      </text>
      <text x="30" y="17" fontSize="11" fontFamily={fonts.minor} fill={INK}>
        Aa
      </text>
    </svg>
  )
}

const SPARK_VALUES = [2, 5, 3, 7, 4, 6]
const SPARK_RESULTS = [1, -1, 1, 1, -1, 1]

/** A sparkline of a short sample, in the colours new sparklines are given. */
export function SparklinePreview({
  type,
}: {
  readonly type: 'line' | 'column' | 'stacked'
}): ReactElement {
  return (
    <svg className="menu-preview" viewBox="0 0 48 16" width="48" height="16" aria-hidden="true">
      <rect width="48" height="16" fill={PAPER} />
      {type === 'line' && (
        <polyline
          points={SPARK_VALUES.map((value, index) => `${4 + index * 8},${15 - value * 1.8}`).join(
            ' ',
          )}
          fill="none"
          stroke={SPARKLINE_COLOR}
          strokeWidth="1.5"
        />
      )}
      {type === 'column' &&
        SPARK_VALUES.map((value, index) => (
          <rect
            key={index}
            x={2 + index * 7.5}
            y={15 - value * 1.8}
            width="5.5"
            height={value * 1.8}
            fill={SPARKLINE_COLOR}
          />
        ))}
      {type === 'stacked' &&
        SPARK_RESULTS.map((value, index) => (
          <rect
            key={index}
            x={2 + index * 7.5}
            y={value > 0 ? 2 : 8}
            width="5.5"
            height="6"
            fill={value > 0 ? SPARKLINE_COLOR : SPARKLINE_NEGATIVE_COLOR}
          />
        ))}
    </svg>
  )
}

/** plot area left free by the legend: [x, base] of the first column */
const PLOT: Record<ChartLayoutPreset['legend'], [number, number]> = {
  right: [5, 25],
  top: [8, 26],
  bottom: [8, 22],
  none: [8, 26],
}
const KEYS: Record<ChartLayoutPreset['legend'], [number, number][]> = {
  right: [
    [25, 12],
    [25, 17],
  ],
  top: [
    [11, 5],
    [18, 5],
  ],
  bottom: [
    [11, 25],
    [18, 25],
  ],
  none: [],
}

const layoutGlyph = ({ legend, dataLabels }: ChartLayoutPreset): Glyph => {
  const [x, base] = PLOT[legend]
  const columns = [8, 13, 10].map((height, index) => ({
    x: x + index * 6,
    y: base - height,
    height,
  }))
  return {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="2.5" width="29" height="27" />
        <g className="wd-f-shade" style={{ stroke: 'none' }}>
          {columns.map((column) => (
            <rect key={column.x} x={column.x} y={column.y} width="4" height={column.height} />
          ))}
        </g>
        {dataLabels !== 'none' && (
          <path d={columns.map((column) => `M${column.x} ${column.y - 1.5}h4`).join('')} />
        )}
        <g className="wd-f-blue-mark" style={{ stroke: 'none' }}>
          {KEYS[legend].map(([kx, ky]) => (
            <rect key={`${kx}-${ky}`} x={kx} y={ky} width="3" height="3" />
          ))}
        </g>
      </>
    ),
  }
}

/** A quick layout: where the legend stands and whether columns are labelled. */
export function LayoutPreview({ preset }: { readonly preset: ChartLayoutPreset }): ReactElement {
  return (
    <span className="menu-preview-glyph">
      <WordGlyph glyph={layoutGlyph(preset)} />
    </span>
  )
}

const [FIRST, SECOND, THIRD, FOURTH] = CHART_PALETTES.office ?? []
const AXIS = CHART_PALETTES.gray?.[3]
const GROUPS = [
  [30, 42],
  [50, 36],
  [62, 48],
] as const
const SLICES = [
  { from: 0, share: 40, color: FIRST },
  { from: 40, share: 28, color: SECOND },
  { from: 68, share: 20, color: THIRD },
  { from: 88, share: 12, color: FOURTH },
]

/** shares of a circle, each a dash of a ring `thick` wide */
const ring = (radius: number, thick: number): ReactElement => (
  <g transform="rotate(-90 48 48)" fill="none" strokeWidth={thick}>
    {SLICES.map(({ from, share, color }) => (
      <circle
        key={from}
        cx="48"
        cy="48"
        r={radius}
        pathLength="100"
        stroke={color}
        strokeDasharray={`${share} ${100 - share}`}
        strokeDashoffset={-from}
      />
    ))}
  </g>
)

/** a share of the pie: filled wedges meet cleanly at the centre, thick dashes do not */
const wedge = (from: number, share: number): string => {
  const at = (percent: number): string => {
    const angle = (percent * Math.PI) / 50 - Math.PI / 2
    return `${(48 + 36 * Math.cos(angle)).toFixed(2)} ${(48 + 36 * Math.sin(angle)).toFixed(2)}`
  }
  return `M48 48L${at(from)}A36 36 0 ${share > 50 ? 1 : 0} 1 ${at(from + share)}z`
}

/** the corners of a five-sided web, one distance from the centre per axis */
const web = (reach: readonly number[]): string =>
  reach
    .map((distance, index) => {
      const angle = (index * 2 * Math.PI) / 5 - Math.PI / 2
      const x = 48 + distance * Math.cos(angle)
      const y = 50 + distance * Math.sin(angle)
      return `${x.toFixed(1)},${y.toFixed(1)}`
    })
    .join(' ')

const CHART_PICTURES: Record<string, ReactElement> = {
  column: (
    <>
      {GROUPS.map(([a, b], index) => (
        <g key={index}>
          <rect x={14 + index * 25} y={82 - a} width="9" height={a} fill={FIRST} />
          <rect x={24 + index * 25} y={82 - b} width="9" height={b} fill={SECOND} />
        </g>
      ))}
      <path d="M10 82.5h76" stroke={AXIS} />
    </>
  ),
  bar: (
    <>
      {GROUPS.map(([a, b], index) => (
        <g key={index}>
          <rect x="14" y={14 + index * 25} width={a} height="9" fill={FIRST} />
          <rect x="14" y={24 + index * 25} width={b} height="9" fill={SECOND} />
        </g>
      ))}
      <path d="M13.5 10v76" stroke={AXIS} />
    </>
  ),
  line: (
    <>
      <path d="M10 82.5h76" stroke={AXIS} />
      <g fill="none" strokeWidth="2.5" strokeLinejoin="round" strokeLinecap="round">
        <path d="M14 62 31 40 48 50 65 26 82 32" stroke={FIRST} />
        <path d="M14 72 31 64 48 68 65 52 82 56" stroke={SECOND} />
      </g>
    </>
  ),
  area: (
    <>
      <path d="M12 82V52L31 34l17 10 17-22 19 12v48z" fill={FIRST} />
      <path d="M12 82V68l19-10 17 8 17-14 19 8v22z" fill={SECOND} />
      <path d="M10 82.5h76" stroke={AXIS} />
    </>
  ),
  pie: (
    <>
      {SLICES.map(({ from, share, color }) => (
        <path key={from} d={wedge(from, share)} fill={color} />
      ))}
    </>
  ),
  doughnut: ring(27, 18),
  radar: (
    <g fill="none" strokeLinejoin="round">
      {[12, 24, 36].map((distance) => (
        <polygon key={distance} points={web(Array(5).fill(distance))} stroke={AXIS} />
      ))}
      <polygon points={web([32, 24, 28, 18, 30])} stroke={FIRST} strokeWidth="2.5" />
      <polygon points={web([18, 30, 14, 28, 16])} stroke={SECOND} strokeWidth="2.5" />
    </g>
  ),
}

/** A chart type: a sample of it in the colours a new chart is given. */
export function ChartPreview({ type }: { readonly type: string }): ReactElement {
  return (
    <svg className="menu-preview" viewBox="0 0 96 96" width="96" height="96" aria-hidden="true">
      <rect width="96" height="96" fill={PAPER} />
      {CHART_PICTURES[type]}
    </svg>
  )
}
