/**
 * Chart insertion — writes the chart part (ppt/charts/chartN.xml) + Content_Types
 * Override + slide rels + graphicFrame fragment, going through appendRawElements to
 * reuse the existing chart parsing/rendering.
 *
 * The chartSpace template mirrors docx-engine's buildChartPartXml: the data goes through
 * strCache/numCache caches, and the embedded workbook (chart-workbook.ts) holds the same
 * data for PowerPoint's "Edit Data".
 */
import type { EmuRect, Slide } from './types'
import type { ChartBarShape } from './chart'
import {
  creationIdXml,
  escapeXmlAttr,
  escapeXmlText,
  hasContentTypeOverride,
  maxRelationshipIdNumber,
} from './xml-utils'
import { relsPathFor, resolveTarget, type PackageArchive } from './zip'
import { appendRawElements, type OpenedPptx } from './index'
import { nextCNvPrId } from './insert'
import { collectPart, importSlideParts } from './slide-transfer'
import { relTarget } from './dgm-write'
import {
  CHART_WORKBOOK_REL_TYPE,
  XLSX_CONTENT_TYPE,
  chartWorkbookXlsx,
  colLetter,
} from './chart-workbook'
import {
  buildChartColorStylePartXml,
  buildChartStylePartXml,
  buildChartexPartXml,
  CHARTEX_CONTENT_TYPE,
  CHARTEX_GRAPHIC_URI,
  CHARTEX_MC_NS,
  CHARTEX_REL_TYPE,
  CHART_COLOR_STYLE_CONTENT_TYPE,
  CHART_COLOR_STYLE_REL_TYPE,
  CHART_STYLE_CONTENT_TYPE,
  CHART_STYLE_REL_TYPE,
  type ChartexLayout,
} from './chartex-build'
import { ensureDefaultContentType } from './media-insert'
import { appendRelationship } from './notes'
import { removeRelationshipAndCollectOwnedTarget } from './resource-cleanup'

export type NewChartKind =
  | 'bar'
  | 'barStacked'
  /** Percent-stacked column (no insert entry point; used to preserve the type subdivision when rebuilding an externally created chart during edits) */
  | 'barPercentStacked'
  /** Line charts that mark their points (PowerPoint's "with Markers" entries) */
  | 'line'
  | 'lineStacked'
  | 'linePercentStacked'
  /** PowerPoint's Line, Stacked Line and 100% Stacked Line: no markers */
  | 'lineNoMarkers'
  | 'lineStackedNoMarkers'
  | 'linePercentStackedNoMarkers'
  /** PowerPoint's three "with Markers" entries, written as it writes them */
  | 'lineMarkers'
  | 'lineStackedMarkers'
  | 'linePercentStackedMarkers'
  | 'area'
  | 'areaStacked'
  | 'areaPercentStacked'
  | 'pie'
  | 'doughnut'
  /** Straight lines between marked points (PowerPoint's Scatter with Straight Lines and Markers) */
  | 'scatter'
  /** PowerPoint's Scatter: markers and no line */
  | 'scatterMarkers'
  | 'scatterSmoothMarkers'
  | 'scatterSmooth'
  | 'scatterStraightMarkers'
  | 'scatterStraight'
  /** Series come in pairs: the Y values of a bubble series, then its sizes; categories are the X values */
  | 'bubble'
  /** PowerPoint's 3-D Bubble: the same chart with c:bubble3D on, drawn as spheres */
  | 'bubble3D'
  /** High-Low-Close: three series in that order */
  | 'stockHLC'
  /** Open-High-Low-Close: four series in that order, with up/down bars from open to close */
  | 'stockOHLC'
  | 'radar'
  /** c:surface3DChart, filled or as a wireframe */
  | 'surface3D'
  | 'surfaceWireframe3D'
  /** c:surfaceChart seen from above, filled or as a wireframe */
  | 'contour'
  | 'contourWireframe'
  /** Combo chart: first N-1 series as clustered columns, last series as a line (on the right secondary value axis) */
  | 'comboBarLine'
  /** PowerPoint's Clustered Column - Line, and the same on a secondary axis, as it writes them */
  | 'comboBarLinePrimary'
  | 'comboBarLineSecondary'
  /** PowerPoint's Stacked Area - Clustered Column: the last series as columns over the stacked areas */
  | 'comboAreaColumn'
  /** 3-D pie (c:pie3DChart + c:view3D) */
  | 'pie3D'
  /** 3-D clustered column (c:bar3DChart + c:view3D) */
  | 'bar3D'
  /** PowerPoint's other 3-D columns: stacked, 100% stacked, and one row per series ("3-D Column");
   *  with `barDir: 'bar'` its 3-D bars */
  | 'bar3DStacked'
  | 'bar3DPercentStacked'
  | 'bar3DStandard'
  /** c:line3DChart: a ribbon per series along the depth axis */
  | 'line3D'
  /** c:area3DChart in its three groupings */
  | 'area3D'
  | 'area3DStacked'
  | 'area3DPercentStacked'
  /** Kinds of the 2014 chart extension: written as a chartEx part, not a c:chartSpace */
  | ChartexLayout

const CHARTEX_KINDS: ReadonlySet<string> = new Set<ChartexLayout>([
  'waterfall',
  'funnel',
  'treemap',
  'sunburst',
  'boxWhisker',
  'histogram',
  'pareto',
])

export function isChartexKind(kind: string | undefined): kind is ChartexLayout {
  return kind != null && CHARTEX_KINDS.has(kind)
}

export interface ChartLabelSpec {
  /** Every point, every point of the last series, or the last point of every series */
  on: 'all' | 'lastSeries' | 'lastPoint'
  value?: boolean
  seriesName?: boolean
  categoryName?: boolean
  percent?: boolean
  /** Inside the end of a bar, centred on the mark, or right of a line's point */
  pos?: 'inEnd' | 'ctr' | 'r'
}

/** Chart element/style toggles (unset = current defaults: legend at bottom, no gridlines, no data labels). */
export interface ChartStyleOptions {
  /** Color of the chart's text (title, axis labels, legend, data labels): the chart space's default run color */
  textColor?: string
  /** Legend position; 'none' = do not write c:legend */
  legendPos?: 'b' | 't' | 'r' | 'l' | 'none'
  /** Data labels (plot-level c:dLbls showVal) */
  dataLabels?: boolean
  /** Major gridlines on the value axis */
  gridlines?: boolean
  /** Minor gridlines on the value axis */
  minorGridlines?: boolean
  /** Gridlines that stand on the category axis: the X axis of an X Y chart */
  catGridlines?: boolean
  catMinorGridlines?: boolean
  /** Which marks the labels are on, what they say and where they sit; without it the
   *  labels are the values of every series */
  dataLabelSpec?: ChartLabelSpec
  /** Major tick marks standing out from the value / category axis */
  valAxisTickOut?: boolean
  catAxisTickOut?: boolean
  /** The category axis is deleted, or only its line is not drawn */
  catAxisHidden?: boolean
  catAxisLineHidden?: boolean
  /** Line charts: a line from each category's highest point down to the axis, or from its
   *  highest to its lowest point */
  dropLines?: boolean
  hiLowLines?: boolean
  /** The data table under the category axis, with its borders and legend keys */
  dataTable?: boolean
  catAxisTitle?: string
  valAxisTitle?: string
  /** Gap between bars (% of bar width, c:gapWidth, PowerPoint default 150) */
  gapWidthPct?: number
  /** How far the bars of a clustered category overlap (c:overlap; negative sets them apart) */
  overlapPct?: number
  /** The value axis is deleted: its scale applies, nothing of it is drawn */
  valAxisHidden?: boolean
  /** Size of the chart's text (pt): the chart space's default run size */
  textSizePt?: number
  /** Format code of the value axis's ticks and of the data labels (c:numFmt, e.g. 0%) */
  numberFormat?: string
  /** Line series: stroke width (pt) and the diameter of the point markers (pt) */
  lineWidthPt?: number
  markerSizePt?: number
}

/** One chart type of a plot area that holds several: the next `count` series are its own */
export interface ChartPlotSpec {
  kind: 'bar' | 'area' | 'line'
  grouping: 'clustered' | 'stacked' | 'percentStacked' | 'standard'
  count: number
  /** On the secondary pair of axes (flat lines and areas) */
  secondary?: boolean
  /** Written as the 3-D element of its type */
  threeD?: boolean
  /** A line's points are marked */
  markers?: boolean
}

export interface NewChartOptions extends ChartStyleOptions {
  kind: NewChartKind
  title?: string
  categories: string[]
  series: Array<{ name: string; values: number[] }>
  offset: EmuRect
  /** Bar direction (bar = horizontal bar chart; no insert entry point, used to preserve the direction when rebuilding an externally created chart during edits) */
  barDir?: 'col' | 'bar'
  /** Per-point fills, [seriesIdx][pointIdx] (sparse; written as <c:dPt>, wins over the series color) */
  pointColors?: Array<Array<string | undefined> | undefined>
  /** Per-series solid colors (#RRGGBB, cycled); line-like series color the stroke, others the
   *  fill. A series whose entry is undefined keeps the automatic color */
  colorScheme?: Array<string | undefined>
  /** Doughnut hole size (percent, c:holeSize, default 50) */
  holeSizePct?: number
  /** 3-D columns and bars: the solid each series is drawn as (c:ser/c:shape); a series
   *  without an entry is a box */
  seriesShapes?: Array<ChartBarShape | undefined>
  /** Several chart types over one set of categories, as a file had them: a rebuild keeps
   *  each series in its type. Takes the place of what `kind` would write */
  plots?: ChartPlotSpec[]
}

const CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
export const CHART_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart'
const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

function strCacheXml(values: string[], f: string): string {
  return (
    `<c:strRef><c:f>${escapeXmlText(f)}</c:f><c:strCache><c:ptCount val="${values.length}"/>` +
    values
      .map((v, i) => (v === '' ? '' : `<c:pt idx="${i}"><c:v>${escapeXmlText(v)}</c:v></c:pt>`))
      .join('') +
    '</c:strCache></c:strRef>'
  )
}

function numCacheXml(values: (number | null | undefined)[], f: string): string {
  return (
    `<c:numRef><c:f>${escapeXmlText(f)}</c:f><c:numCache><c:formatCode>General</c:formatCode>` +
    `<c:ptCount val="${values.length}"/>` +
    values
      .map((v, i) =>
        v == null || !Number.isFinite(v) ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`,
      )
      .join('') +
    '</c:numCache></c:numRef>'
  )
}

/** Data label fragment (dLbls follows ser in the schema; shared by all chart types). */
/** Axis title fragment (value axis vertical, rot=-5400000). */
function axTitleXml(text: string, vertical: boolean): string {
  return (
    '<c:title><c:tx><c:rich>' +
    `<a:bodyPr${vertical ? ' rot="-5400000" vert="horz"' : ''}/><a:lstStyle/>` +
    `<a:p><a:r><a:t>${escapeXmlText(text)}</a:t></a:r></a:p>` +
    '</c:rich></c:tx><c:overlay val="0"/></c:title>'
  )
}

const isLineKind = (kind: NewChartKind): boolean => kind.startsWith('line') && kind !== 'line3D'
/** The grouping each c:bar3DChart kind is written with */
const BAR3D_GROUPING = {
  bar3D: 'clustered',
  bar3DStacked: 'stacked',
  bar3DPercentStacked: 'percentStacked',
  bar3DStandard: 'standard',
} as const
type Bar3DKind = keyof typeof BAR3D_GROUPING
export const isBar3DKind = (kind: NewChartKind | undefined): kind is Bar3DKind =>
  kind != null && kind in BAR3D_GROUPING
const AREA3D_GROUPING = {
  area3D: 'standard',
  area3DStacked: 'stacked',
  area3DPercentStacked: 'percentStacked',
} as const
type Area3DKind = keyof typeof AREA3D_GROUPING
export const isArea3DKind = (kind: NewChartKind | undefined): kind is Area3DKind =>
  kind != null && kind in AREA3D_GROUPING
const isStage3DKind = (kind: NewChartKind): boolean =>
  isBar3DKind(kind) || kind === 'line3D' || isArea3DKind(kind)
export const isBubbleKind = (kind: NewChartKind | undefined): boolean =>
  kind === 'bubble' || kind === 'bubble3D'
/** The line kinds written as PowerPoint writes a new one; `line` and its stacked kinds are older */
const capturedLine = (kind: NewChartKind): { markers: boolean } | null =>
  /^line.*NoMarkers$/.test(kind)
    ? { markers: false }
    : /^line.*Markers$/.test(kind)
      ? { markers: true }
      : null
// what PowerPoint writes for each scatter entry: the plain one keeps its line, switched off
const SCATTER_KINDS = {
  scatterMarkers: { style: 'lineMarker', line: false, markers: true, smooth: false },
  scatterSmoothMarkers: { style: 'smoothMarker', line: true, markers: true, smooth: true },
  scatterSmooth: { style: 'smoothMarker', line: true, markers: false, smooth: true },
  scatterStraightMarkers: { style: 'lineMarker', line: true, markers: true, smooth: false },
  scatterStraight: { style: 'lineMarker', line: true, markers: false, smooth: false },
} as const
type CapturedScatter = keyof typeof SCATTER_KINDS
const capturedScatter = (kind: NewChartKind): kind is CapturedScatter => kind in SCATTER_KINDS
export const isScatterKind = (kind: NewChartKind): boolean =>
  kind === 'scatter' || capturedScatter(kind)
const isCapturedCombo = (kind: NewChartKind): boolean =>
  kind === 'comboBarLinePrimary' || kind === 'comboBarLineSecondary' || kind === 'comboAreaColumn'
const isCapturedKind = (kind: NewChartKind): boolean =>
  !!capturedLine(kind) || capturedScatter(kind) || isCapturedCombo(kind) || isStage3DKind(kind)
const NO_DLBLS_XML =
  '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/>' +
  '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
const NO_MARKER_XML = '<c:marker><c:symbol val="none"/></c:marker>'
const isAreaKind = (kind: NewChartKind): boolean =>
  kind === 'area' || kind === 'areaStacked' || kind === 'areaPercentStacked'
const isSurface3DKind = (kind: NewChartKind): boolean =>
  kind === 'surface3D' || kind === 'surfaceWireframe3D'
const isContourKind = (kind: NewChartKind): boolean =>
  kind === 'contour' || kind === 'contourWireframe'
const familyGrouping = (kind: NewChartKind): string => {
  const family = kind.replace(/(No)?Markers$/, '')
  return family.endsWith('PercentStacked')
    ? 'percentStacked'
    : family.endsWith('Stacked')
      ? 'stacked'
      : 'standard'
}

const SURFACE_WALL_SPPR =
  '<c:thickness val="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/><a:sp3d/></c:spPr>'
/** c:view3D as PowerPoint writes it for a new chart: no perspective, and a depth only where
 *  the kind has bars or areas */
const view3DXml = (rotX: number, rotY: number, depthPct: number | undefined, rAngAx: 0 | 1) =>
  `<c:view3D><c:rotX val="${rotX}"/><c:rotY val="${rotY}"/>` +
  (depthPct != null ? `<c:depthPercent val="${depthPct}"/>` : '') +
  `<c:rAngAx val="${rAngAx}"/></c:view3D>`

/** The floor and walls PowerPoint writes after a 3-D chart's c:view3D: no thickness, nothing drawn */
const SURFACE_WALLS_XML =
  `<c:floor>${SURFACE_WALL_SPPR}</c:floor><c:sideWall>${SURFACE_WALL_SPPR}</c:sideWall>` +
  `<c:backWall>${SURFACE_WALL_SPPR}</c:backWall>`

/** How PowerPoint colours a surface series or band: filled, or on a hairline for a wireframe */
const surfaceSpPrXml = (clr: string, wireframe: boolean): string =>
  wireframe
    ? `<a:ln w="9525" cap="rnd"><a:solidFill>${clr}</a:solidFill><a:round/></a:ln><a:effectLst/>`
    : `<a:solidFill>${clr}</a:solidFill><a:ln/><a:effectLst/><a:sp3d/>`

/**
 * The fifteen value bands PowerPoint writes for a surface chart: the six accents, the six
 * again darker, then the first three lighter. A wireframe carries the colour on the line.
 */
function surfaceBandFmtsXml(wireframe: boolean): string {
  let out = ''
  for (let i = 0; i < 15; i++) {
    const mod =
      i < 6
        ? ''
        : i < 12
          ? '<a:lumMod val="60000"/>'
          : '<a:lumMod val="80000"/><a:lumOff val="20000"/>'
    const clr = mod
      ? `<a:schemeClr val="accent${(i % 6) + 1}">${mod}</a:schemeClr>`
      : `<a:schemeClr val="accent${(i % 6) + 1}"/>`
    out += `<c:bandFmt><c:idx val="${i}"/><c:spPr>${surfaceSpPrXml(clr, wireframe)}</c:spPr></c:bandFmt>`
  }
  return out
}

function scatterXValues(categories: string[]): number[] {
  return categories.map((c, i) => {
    const v = Number(c)
    return c.trim() !== '' && Number.isFinite(v) ? v : i + 1
  })
}

/**
 * Full c:chartSpace part XML. `externalDataRId` names the chart's relationship to its
 * embedded workbook, which PowerPoint opens for "Edit Data".
 */
export function buildChartSpaceXml(opts: NewChartOptions, externalDataRId?: string): string {
  const rows = opts.categories.length
  const spec: ChartLabelSpec | null = opts.dataLabels
    ? (opts.dataLabelSpec ?? { on: 'all', value: true })
    : null
  // a position is written only where the kind has it: inside the end for bars, right for lines
  const bars =
    opts.kind === 'bar' || opts.kind === 'barStacked' || opts.kind === 'barPercentStacked'
  const posOk =
    spec?.pos === 'ctr'
      ? bars || isLineKind(opts.kind)
      : spec?.pos === 'inEnd'
        ? bars
        : spec?.pos === 'r' &&
          (isLineKind(opts.kind) ||
            isScatterKind(opts.kind) ||
            isBubbleKind(opts.kind) ||
            opts.kind.startsWith('stock'))
  const isPie = opts.kind === 'pie' || opts.kind === 'pie3D' || opts.kind === 'doughnut'
  const numFmt = opts.numberFormat
    ? `<c:numFmt formatCode="${escapeXmlAttr(opts.numberFormat)}" sourceLinked="0"/>`
    : ''
  const labelFlags = (s: ChartLabelSpec | null): string =>
    (s ? numFmt : '') +
    (s && posOk ? `<c:dLblPos val="${s.pos}"/>` : '') +
    `<c:showLegendKey val="0"/><c:showVal val="${s?.value ? 1 : 0}"/>` +
    `<c:showCatName val="${s?.categoryName ? 1 : 0}"/><c:showSerName val="${s?.seriesName ? 1 : 0}"/>` +
    `<c:showPercent val="${s?.percent ? 1 : 0}"/><c:showBubbleSize val="0"/>` +
    // the plain values of an older pie are written as they were, without leader lines
    (s && isPie && opts.dataLabelSpec ? '<c:showLeaderLines val="1"/>' : '')
  // PowerPoint spells out that a new chart shows no labels
  const dLbls = !spec
    ? isCapturedKind(opts.kind)
      ? NO_DLBLS_XML
      : ''
    : spec.on === 'all'
      ? `<c:dLbls>${labelFlags(spec)}</c:dLbls>`
      : NO_DLBLS_XML
  // labels on part of the chart are the series' own: its last point, or the last series whole
  // every branch that writes a series calls this, so labels on part of a chart are never
  // left to a plot that says none
  const serLbls = (i: number, last = i === opts.series.length - 1): string => {
    if (!spec || spec.on === 'all') return ''
    if (spec.on === 'lastSeries') return last ? `<c:dLbls>${labelFlags(spec)}</c:dLbls>` : ''
    if (rows < 1) return ''
    return (
      `<c:dLbls><c:dLbl><c:idx val="${rows - 1}"/>${labelFlags(spec)}</c:dLbl>` +
      `${labelFlags(null)}</c:dLbls>`
    )
  }
  const grid =
    (opts.gridlines ? '<c:majorGridlines/>' : '') +
    (opts.minorGridlines ? '<c:minorGridlines/>' : '')
  // the axis parts every branch with a category and a value axis writes alike
  const catGrid =
    (opts.catGridlines ? '<c:majorGridlines/>' : '') +
    (opts.catMinorGridlines ? '<c:minorGridlines/>' : '')
  const tickOut = '<c:majorTickMark val="out"/>'
  const catEnd =
    (opts.catAxisTickOut ? tickOut : '') +
    (opts.catAxisLineHidden ? '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>' : '')
  const valEnd = opts.valAxisTickOut ? tickOut : ''
  const catDelete = `<c:delete val="${opts.catAxisHidden ? 1 : 0}"/>`
  const valDelete = `<c:delete val="${opts.valAxisHidden ? 1 : 0}"/>`
  const dataTable = opts.dataTable
    ? '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/>' +
      '<c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>'
    : ''
  const overlapOf = (pct: number | undefined) =>
    pct ? `<c:overlap val="${Math.round(pct)}"/>` : ''
  const catTitle = opts.catAxisTitle ? axTitleXml(opts.catAxisTitle, false) : ''
  // c:numFmt follows c:title in an axis
  const valTitle = (opts.valAxisTitle ? axTitleXml(opts.valAxisTitle, true) : '') + numFmt
  const gapWidth =
    opts.gapWidthPct != null ? `<c:gapWidth val="${Math.round(opts.gapWidthPct)}"/>` : ''
  // Empty names stay empty: no <c:tx> for an unnamed series, no <c:cat> when every category name is empty
  const txXml = (name: string, i: number) =>
    name === '' ? '' : `<c:tx>${strCacheXml([name], `Sheet1!$${colLetter(i)}$1`)}</c:tx>`
  const catXml = opts.categories.some((c) => c !== '')
    ? `<c:cat>${strCacheXml(opts.categories, `Sheet1!$A$2:$A$${rows + 1}`)}</c:cat>`
    : ''
  // Per-point <c:dPt> fills (schema position: after tx/spPr, before dLbls/cat/val)
  const dPtXml = (i: number): string => {
    const colors = opts.pointColors?.[i]
    if (!colors) return ''
    let out = ''
    colors.forEach((c, pi) => {
      if (!c) return
      const hex = c.replace('#', '').toUpperCase()
      out +=
        `<c:dPt><c:idx val="${pi}"/><c:bubble3D val="0"/>` +
        `<c:spPr><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></c:spPr></c:dPt>`
    })
    return out
  }
  // Single-series fragment (idx/order use global ordinals so colors stay in order when a combo chart splits into two plots)
  // `before` is the series format (spPr, marker…) and `after` what follows the values
  const serXml = (
    ser: { name: string; values: number[] },
    i: number,
    before = '',
    after = '',
  ): string => {
    const col = colLetter(i)
    return (
      `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>` +
      txXml(ser.name, i) +
      before +
      dPtXml(i) +
      serLbls(i) +
      catXml +
      `<c:val>${numCacheXml(ser.values.slice(0, rows), `Sheet1!$${col}$2:$${col}$${rows + 1}`)}</c:val>` +
      after +
      '</c:ser>'
    )
  }
  // The series formats PowerPoint gives a new chart: the series' accent, or its scheme colour
  const clr = (i: number): string => {
    const c = opts.colorScheme?.length ? opts.colorScheme[i % opts.colorScheme.length] : undefined
    return c
      ? `<a:srgbClr val="${c.replace('#', '').slice(0, 6).toUpperCase()}"/>`
      : `<a:schemeClr val="accent${(i % 6) + 1}"/>`
  }
  const lineSpPr = (i: number, w: number, drawn = true): string =>
    `<c:spPr><a:ln w="${w}" cap="rnd">${drawn ? `<a:solidFill>${clr(i)}</a:solidFill>` : '<a:noFill/>'}` +
    '<a:round/></a:ln><a:effectLst/></c:spPr>'
  const lineW = (w: number): number => (opts.lineWidthPt ? Math.round(opts.lineWidthPt * 12700) : w)
  const markerSize = opts.markerSizePt
    ? Math.min(Math.max(Math.round(opts.markerSizePt), 2), 72)
    : 5
  const circleMarker = (i: number): string =>
    `<c:marker><c:symbol val="circle"/><c:size val="${markerSize}"/><c:spPr><a:solidFill>${clr(i)}</a:solidFill>` +
    `<a:ln w="9525"><a:solidFill>${clr(i)}</a:solidFill></a:ln><a:effectLst/></c:spPr></c:marker>`
  const fillSpPr = (i: number): string =>
    `<c:spPr><a:solidFill>${clr(i)}</a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr>`
  const lineSer = (ser: { name: string; values: number[] }, i: number, markers: boolean) =>
    serXml(
      ser,
      i,
      lineSpPr(i, lineW(28575)) + (markers ? circleMarker(i) : NO_MARKER_XML),
      '<c:smooth val="0"/>',
    )
  const lineShape = capturedLine(opts.kind)
  // a 3-D series as PowerPoint writes it: its accent as a fill, no line, an empty a:sp3d
  const solidSer = (ser: { name: string; values: number[] }, i: number) =>
    serXml(
      ser,
      i,
      `<c:spPr><a:solidFill>${clr(i)}</a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst/><a:sp3d/></c:spPr>` +
        (isBar3DKind(opts.kind) ? '<c:invertIfNegative val="0"/>' : ''),
      opts.kind === 'line3D'
        ? '<c:smooth val="0"/>'
        : isBar3DKind(opts.kind) && opts.seriesShapes?.[i] && opts.seriesShapes[i] !== 'box'
          ? `<c:shape val="${opts.seriesShapes[i]}"/>`
          : '',
    )
  const sers = opts.series
    .map((ser, i) =>
      lineShape
        ? lineSer(ser, i, lineShape.markers)
        : isStage3DKind(opts.kind)
          ? solidSer(ser, i)
          : serXml(ser, i),
    )
    .join('')

  let plot: string
  const mixed = opts.plots && opts.plots.length > 1 ? opts.plots : null
  if (mixed) {
    const horizontal = opts.barDir === 'bar'
    const secondary = mixed.some((p) => p.secondary) && mixed.some((p) => !p.secondary)
    const solid = (ser: { name: string; values: number[] }, i: number, p: ChartPlotSpec) =>
      serXml(
        ser,
        i,
        `<c:spPr><a:solidFill>${clr(i)}</a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst/><a:sp3d/></c:spPr>` +
          (p.kind === 'bar' ? '<c:invertIfNegative val="0"/>' : ''),
        p.kind === 'line'
          ? '<c:smooth val="0"/>'
          : p.kind === 'bar' && opts.seriesShapes?.[i] && opts.seriesShapes[i] !== 'box'
            ? `<c:shape val="${opts.seriesShapes[i]}"/>`
            : '',
      )
    let from = 0
    let hasSerAx = false
    const groups = mixed
      .map((p) => {
        const list = opts.series.slice(from, from + p.count)
        const start = from
        from += p.count
        if (!list.length) return ''
        const onSecond = secondary && !!p.secondary && !p.threeD
        const serAx = !!p.threeD && (p.kind === 'line' || p.grouping === 'standard')
        hasSerAx ||= serAx
        const ids =
          (onSecond
            ? '<c:axId val="333333333"/><c:axId val="444444444"/>'
            : '<c:axId val="111111111"/><c:axId val="222222222"/>') +
          (p.threeD ? `<c:axId val="${serAx ? '555555555' : '0'}"/>` : '')
        const sers = list
          .map((ser, k) =>
            p.threeD
              ? solid(ser, start + k, p)
              : p.kind === 'line'
                ? lineSer(ser, start + k, !!p.markers)
                : serXml(
                    ser,
                    start + k,
                    fillSpPr(start + k) + (p.kind === 'bar' ? '<c:invertIfNegative val="0"/>' : ''),
                  ),
          )
          .join('')
        const grouping = `<c:grouping val="${p.kind === 'line' && p.grouping === 'clustered' ? 'standard' : p.grouping}"/><c:varyColors val="0"/>`
        if (p.kind === 'bar') {
          const tag = p.threeD ? 'bar3DChart' : 'barChart'
          const overlap = p.threeD
            ? ''
            : p.grouping === 'stacked' || p.grouping === 'percentStacked'
              ? '<c:overlap val="100"/>'
              : overlapOf(opts.overlapPct)
          return (
            `<c:${tag}><c:barDir val="${horizontal ? 'bar' : 'col'}"/>${grouping}${sers}${dLbls}` +
            `<c:gapWidth val="${Math.round(opts.gapWidthPct ?? 150)}"/>${overlap}` +
            `${p.threeD ? '<c:shape val="box"/>' : ''}${ids}</c:${tag}>`
          )
        }
        if (p.kind === 'area') {
          const tag = p.threeD ? 'area3DChart' : 'areaChart'
          return `<c:${tag}>${grouping}${sers}${dLbls}${ids}</c:${tag}>`
        }
        return p.threeD
          ? `<c:line3DChart>${grouping}${sers}${dLbls}${ids}</c:line3DChart>`
          : `<c:lineChart>${grouping}${sers}${dLbls}<c:marker val="1"/><c:smooth val="0"/>${ids}</c:lineChart>`
      })
      .join('')
    plot =
      groups +
      '<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${catDelete}<c:axPos val="${horizontal ? 'l' : 'b'}"/>${catTitle}${catEnd}<c:crossAx val="222222222"/></c:catAx>` +
      '<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${valDelete}<c:axPos val="${horizontal ? 'b' : 'l'}"/>${grid}${valTitle}${valEnd}<c:crossAx val="111111111"/></c:valAx>` +
      (secondary
        ? '<c:valAx><c:axId val="444444444"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
          '<c:delete val="0"/><c:axPos val="r"/><c:crossAx val="333333333"/><c:crosses val="max"/></c:valAx>' +
          '<c:catAx><c:axId val="333333333"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
          '<c:delete val="1"/><c:axPos val="b"/><c:crossAx val="444444444"/></c:catAx>'
        : '') +
      (hasSerAx
        ? '<c:serAx><c:axId val="555555555"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
          '<c:delete val="0"/><c:axPos val="b"/><c:crossAx val="222222222"/></c:serAx>'
        : '') +
      dataTable
  } else if (isCapturedCombo(opts.kind)) {
    // Two chart types over one set of categories, as PowerPoint writes its Combo entries:
    // with two or more series the last one is the second type
    const split = opts.series.length >= 2 ? opts.series.length - 1 : opts.series.length
    const first = opts.series.slice(0, split)
    const second = opts.series.slice(split)
    const primaryIds = '<c:axId val="111111111"/><c:axId val="222222222"/>'
    const primaryAxes =
      '<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${catDelete}<c:axPos val="b"/>${catTitle}${catEnd}<c:crossAx val="222222222"/></c:catAx>` +
      '<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${valDelete}<c:axPos val="l"/>${grid}${valTitle}${valEnd}<c:crossAx val="111111111"/></c:valAx>`
    const columns = (list: typeof first, from: number) =>
      '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
      list
        .map((ser, k) =>
          serXml(ser, from + k, `${fillSpPr(from + k)}<c:invertIfNegative val="0"/>`),
        )
        .join('') +
      `${dLbls}<c:gapWidth val="${Math.round(opts.gapWidthPct ?? 150)}"/>` +
      `${overlapOf(opts.overlapPct)}${primaryIds}</c:barChart>`
    const secondary = opts.kind === 'comboBarLineSecondary' && second.length > 0
    const areas =
      '<c:areaChart><c:grouping val="stacked"/><c:varyColors val="0"/>' +
      first.map((ser, k) => serXml(ser, k, fillSpPr(k))).join('') +
      `${dLbls}${primaryIds}</c:areaChart>`
    const lineCombo =
      columns(first, 0) +
      (second.length
        ? '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' +
          second.map((ser, k) => lineSer(ser, split + k, false)).join('') +
          `${dLbls}<c:marker val="1"/><c:smooth val="0"/>` +
          (secondary ? '<c:axId val="333333333"/><c:axId val="444444444"/>' : primaryIds) +
          '</c:lineChart>'
        : '') +
      primaryAxes +
      (secondary
        ? '<c:valAx><c:axId val="444444444"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
          '<c:delete val="0"/><c:axPos val="r"/><c:crossAx val="333333333"/><c:crosses val="max"/></c:valAx>' +
          '<c:catAx><c:axId val="333333333"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
          '<c:delete val="1"/><c:axPos val="b"/><c:crossAx val="444444444"/></c:catAx>'
        : '')
    plot =
      (opts.kind === 'comboAreaColumn'
        ? areas + (second.length ? columns(second, split) : '') + primaryAxes
        : lineCombo) + dataTable
  } else if (opts.kind === 'comboBarLine') {
    // Combo chart (columns + line): with ≥2 series the last is a line, the rest are
    // clustered columns; a single series degrades to plain columns.
    // Columns use the primary axes (category axis 1111… + left value axis 2222…), the line
    // uses the secondary axes (hidden category axis 3333… + right secondary value axis 4444…),
    // matching how PowerPoint writes "combo chart + secondary axis".
    const lineCount = opts.series.length >= 2 ? 1 : 0
    const barEnd = opts.series.length - lineCount
    const barSers = opts.series
      .slice(0, barEnd)
      .map((ser, k) => serXml(ser, k))
      .join('')
    const lineSers = opts.series
      .slice(barEnd)
      .map((ser, k) => serXml(ser, barEnd + k))
      .join('')
    plot =
      '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
      `${barSers}${dLbls}${gapWidth}${overlapOf(opts.overlapPct)}<c:axId val="111111111"/><c:axId val="222222222"/></c:barChart>` +
      (lineSers
        ? '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' +
          `${lineSers}${dLbls}<c:marker val="1"/><c:axId val="333333333"/><c:axId val="444444444"/></c:lineChart>`
        : '') +
      '<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${catDelete}<c:axPos val="b"/>${catTitle}${catEnd}<c:crossAx val="222222222"/></c:catAx>` +
      '<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${valDelete}<c:axPos val="l"/>${grid}${valTitle}${valEnd}<c:crossAx val="111111111"/></c:valAx>` +
      (lineSers
        ? '<c:valAx><c:axId val="444444444"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
          '<c:delete val="0"/><c:axPos val="r"/><c:crossAx val="333333333"/><c:crosses val="max"/></c:valAx>' +
          '<c:catAx><c:axId val="333333333"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
          '<c:delete val="1"/><c:axPos val="b"/><c:crossAx val="444444444"/></c:catAx>'
        : '') +
      dataTable
  } else if (opts.kind === 'pie') {
    plot = `<c:pieChart><c:varyColors val="1"/>${sers}${dLbls}<c:firstSliceAng val="0"/></c:pieChart>`
  } else if (opts.kind === 'pie3D') {
    plot = `<c:pie3DChart><c:varyColors val="1"/>${sers}${dLbls}</c:pie3DChart>`
  } else if (isStage3DKind(opts.kind)) {
    // a 3-D chart with axes, as PowerPoint writes it: a series axis only where the series
    // stand behind one another, else a third axis id of 0
    const horizontal = isBar3DKind(opts.kind) && opts.barDir === 'bar'
    const grouping = isBar3DKind(opts.kind)
      ? BAR3D_GROUPING[opts.kind]
      : isArea3DKind(opts.kind)
        ? AREA3D_GROUPING[opts.kind]
        : 'standard'
    const serAx = grouping === 'standard'
    const axIds =
      '<c:axId val="111111111"/><c:axId val="222222222"/>' +
      `<c:axId val="${serAx ? '333333333' : '0'}"/>`
    const inner = isBar3DKind(opts.kind)
      ? `<c:bar3DChart><c:barDir val="${horizontal ? 'bar' : 'col'}"/><c:grouping val="${grouping}"/><c:varyColors val="0"/>` +
        `${sers}${dLbls}<c:gapWidth val="${Math.round(opts.gapWidthPct ?? 150)}"/><c:shape val="box"/>${axIds}</c:bar3DChart>`
      : opts.kind === 'line3D'
        ? `<c:line3DChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}${dLbls}${axIds}</c:line3DChart>`
        : `<c:area3DChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>${sers}${dLbls}${axIds}</c:area3DChart>`
    plot =
      inner +
      '<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${catDelete}<c:axPos val="${horizontal ? 'l' : 'b'}"/>${catTitle}${catEnd}<c:crossAx val="222222222"/></c:catAx>` +
      '<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${valDelete}<c:axPos val="${horizontal ? 'b' : 'l'}"/>${grid}${valTitle}${valEnd}<c:crossAx val="111111111"/></c:valAx>` +
      (serAx
        ? '<c:serAx><c:axId val="333333333"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
          '<c:delete val="0"/><c:axPos val="b"/><c:crossAx val="222222222"/></c:serAx>'
        : '') +
      dataTable
  } else if (opts.kind === 'doughnut') {
    plot =
      `<c:doughnutChart><c:varyColors val="1"/>${sers}${dLbls}` +
      `<c:firstSliceAng val="0"/><c:holeSize val="${Math.min(90, Math.max(1, Math.round(opts.holeSizePct ?? 50)))}"/></c:doughnutChart>`
  } else if (isBubbleKind(opts.kind)) {
    const xs = scatterXValues(opts.categories)
    const pairs = Math.max(1, Math.floor(opts.series.length / 2))
    let bubbleSers = ''
    for (let k = 0; k < pairs; k++) {
      const y = opts.series[2 * k]
      const size = opts.series[2 * k + 1]
      if (!y) break
      const yCol = colLetter(2 * k)
      const sizeCol = colLetter(2 * k + 1)
      const range = (col: string) => `Sheet1!$${col}$2:$${col}$${rows + 1}`
      bubbleSers +=
        `<c:ser><c:idx val="${k}"/><c:order val="${k}"/>` +
        txXml(y.name, 2 * k) +
        '<c:invertIfNegative val="0"/>' +
        dPtXml(2 * k) +
        serLbls(2 * k, k === pairs - 1) +
        `<c:xVal>${numCacheXml(xs, `Sheet1!$A$2:$A$${rows + 1}`)}</c:xVal>` +
        `<c:yVal>${numCacheXml(y.values.slice(0, rows), range(yCol))}</c:yVal>` +
        `<c:bubbleSize>${numCacheXml((size?.values ?? y.values.map(() => 1)).slice(0, rows), range(sizeCol))}</c:bubbleSize>` +
        `<c:bubble3D val="${opts.kind === 'bubble3D' ? 1 : 0}"/></c:ser>`
    }
    plot =
      `<c:bubbleChart><c:varyColors val="0"/>${bubbleSers}${dLbls}` +
      '<c:bubbleScale val="100"/><c:showNegBubbles val="0"/>' +
      '<c:axId val="111111111"/><c:axId val="222222222"/></c:bubbleChart>' +
      '<c:valAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${catDelete}<c:axPos val="b"/>${catGrid}${catTitle}${catEnd}<c:crossAx val="222222222"/></c:valAx>` +
      '<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${valDelete}<c:axPos val="l"/>${grid}${valTitle}${valEnd}<c:crossAx val="111111111"/></c:valAx>`
  } else if (opts.kind === 'stockHLC' || opts.kind === 'stockOHLC') {
    // No line along a series and a line from the highest to the lowest value of each
    // category. High-Low-Close marks the close; Open-High-Low-Close draws bars from open to close
    const bars = opts.kind === 'stockOHLC'
    const last = opts.series.length - 1
    const stockSers = opts.series
      .map((ser, i) => {
        const col = colLetter(i)
        const marked = !bars && i === last
        // the close mark takes its series' accent, as PowerPoint writes it
        const accent = `<a:solidFill><a:schemeClr val="accent${(i % 6) + 1}"/></a:solidFill>`
        return (
          `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>` +
          txXml(ser.name, i) +
          '<c:spPr><a:ln w="28575" cap="rnd"><a:noFill/><a:round/></a:ln><a:effectLst/></c:spPr>' +
          (marked
            ? '<c:marker><c:symbol val="dot"/><c:size val="3"/>' +
              `<c:spPr>${accent}<a:ln w="9525">${accent}</a:ln><a:effectLst/></c:spPr></c:marker>`
            : '<c:marker><c:symbol val="none"/></c:marker>') +
          serLbls(i) +
          catXml +
          `<c:val>${numCacheXml(ser.values.slice(0, rows), `Sheet1!$${col}$2:$${col}$${rows + 1}`)}</c:val>` +
          '<c:smooth val="0"/></c:ser>'
        )
      })
      .join('')
    // PowerPoint's lines for a new stock chart: 0.75 pt, the text colour lightened
    const stockLn = (lumMod: number) =>
      '<a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="tx1">' +
      `<a:lumMod val="${lumMod}"/><a:lumOff val="${100000 - lumMod}"/></a:schemeClr></a:solidFill>` +
      '<a:round/></a:ln><a:effectLst/>'
    const upDownBars =
      '<c:upDownBars><c:gapWidth val="150"/>' +
      `<c:upBars><c:spPr><a:solidFill><a:schemeClr val="lt1"/></a:solidFill>${stockLn(65000)}</c:spPr></c:upBars>` +
      '<c:downBars><c:spPr><a:solidFill><a:schemeClr val="dk1"><a:lumMod val="75000"/>' +
      `<a:lumOff val="25000"/></a:schemeClr></a:solidFill>${stockLn(65000)}</c:spPr></c:downBars>` +
      '</c:upDownBars>'
    plot =
      `<c:stockChart>${stockSers}${dLbls}<c:hiLowLines><c:spPr>${stockLn(75000)}</c:spPr></c:hiLowLines>` +
      (bars ? upDownBars : '') +
      '<c:axId val="111111111"/><c:axId val="222222222"/></c:stockChart>' +
      '<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${catDelete}<c:axPos val="b"/>${catTitle}${catEnd}<c:crossAx val="222222222"/></c:catAx>` +
      '<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${valDelete}<c:axPos val="l"/>${grid}${valTitle}${valEnd}<c:crossAx val="111111111"/></c:valAx>` +
      dataTable
  } else if (isSurface3DKind(opts.kind) || isContourKind(opts.kind)) {
    // CT_SurfaceSer takes neither data points nor data labels
    const wireframe = opts.kind === 'surfaceWireframe3D' || opts.kind === 'contourWireframe'
    const surfaceSers = opts.series
      .map((ser, i) => {
        const col = colLetter(i)
        return (
          `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>` +
          txXml(ser.name, i) +
          `<c:spPr>${surfaceSpPrXml(`<a:schemeClr val="accent${(i % 6) + 1}"/>`, wireframe)}</c:spPr>` +
          catXml +
          `<c:val>${numCacheXml(ser.values.slice(0, rows), `Sheet1!$${col}$2:$${col}$${rows + 1}`)}</c:val>` +
          '</c:ser>'
        )
      })
      .join('')
    const tag = isSurface3DKind(opts.kind) ? 'surface3DChart' : 'surfaceChart'
    plot =
      `<c:${tag}><c:wireframe val="${wireframe ? 1 : 0}"/>${surfaceSers}` +
      `<c:bandFmts>${surfaceBandFmtsXml(wireframe)}</c:bandFmts>` +
      `<c:axId val="111111111"/><c:axId val="222222222"/><c:axId val="333333333"/></c:${tag}>` +
      '<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `<c:delete val="0"/><c:axPos val="b"/>${catTitle}<c:crossAx val="222222222"/></c:catAx>` +
      '<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `<c:delete val="0"/><c:axPos val="l"/>${grid}${valTitle}<c:crossAx val="111111111"/></c:valAx>` +
      '<c:serAx><c:axId val="333333333"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      '<c:delete val="0"/><c:axPos val="b"/><c:crossAx val="222222222"/></c:serAx>'
  } else if (isScatterKind(opts.kind)) {
    const shape = capturedScatter(opts.kind) ? SCATTER_KINDS[opts.kind] : null
    // Scatter (XY): x values come from categories (numeric strings use their value,
    // otherwise ordinals 1..n), y values from the series values;
    // series data uses c:xVal/c:yVal, with dual value axes (x axis axPos=b, y axis axPos=l)
    const xs = scatterXValues(opts.categories)
    const scatterSers = opts.series
      .map((ser, i) => {
        const col = colLetter(i)
        return (
          `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>` +
          txXml(ser.name, i) +
          (shape
            ? lineSpPr(i, shape.line ? lineW(19050) : 28575, shape.line) +
              (shape.markers ? circleMarker(i) : NO_MARKER_XML)
            : '') +
          serLbls(i) +
          `<c:xVal>${numCacheXml(xs, `Sheet1!$A$2:$A$${rows + 1}`)}</c:xVal>` +
          `<c:yVal>${numCacheXml(ser.values.slice(0, rows), `Sheet1!$${col}$2:$${col}$${rows + 1}`)}</c:yVal>` +
          `<c:smooth val="${shape?.smooth ? 1 : 0}"/></c:ser>`
        )
      })
      .join('')
    plot =
      `<c:scatterChart><c:scatterStyle val="${shape?.style ?? 'lineMarker'}"/><c:varyColors val="0"/>` +
      `${scatterSers}${dLbls}<c:axId val="111111111"/><c:axId val="222222222"/></c:scatterChart>` +
      '<c:valAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${catDelete}<c:axPos val="b"/>${catGrid}${catTitle}${catEnd}<c:crossAx val="222222222"/></c:valAx>` +
      '<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${valDelete}<c:axPos val="l"/>${grid}${valTitle}${valEnd}<c:crossAx val="111111111"/></c:valAx>`
  } else {
    // Horizontal bar chart (barDir=bar): category axis on the left, value axis at the bottom (matches how PowerPoint writes it)
    const isBarKind =
      opts.kind === 'bar' || opts.kind === 'barStacked' || opts.kind === 'barPercentStacked'
    const horizontal = isBarKind && opts.barDir === 'bar'
    const axes =
      `<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
      `${catDelete}<c:axPos val="${horizontal ? 'l' : 'b'}"/>${catTitle}${catEnd}` +
      '<c:crossAx val="222222222"/></c:catAx>' +
      '<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      `${valDelete}<c:axPos val="${horizontal ? 'b' : 'l'}"/>${grid}${valTitle}${valEnd}` +
      '<c:crossAx val="111111111"/></c:valAx>'
    const axIds = '<c:axId val="111111111"/><c:axId val="222222222"/>'
    let inner: string
    if (opts.kind === 'radar') {
      // Radar: categories are vertices (clockwise from 12 o'clock), standard style (unfilled lines)
      inner = `<c:radarChart><c:radarStyle val="standard"/><c:varyColors val="0"/>${sers}${dLbls}${axIds}</c:radarChart>`
    } else if (isLineKind(opts.kind)) {
      inner =
        `<c:lineChart><c:grouping val="${familyGrouping(opts.kind)}"/><c:varyColors val="0"/>${sers}${dLbls}` +
        (opts.dropLines ? '<c:dropLines/>' : '') +
        (opts.hiLowLines ? '<c:hiLowLines/>' : '') +
        (lineShape
          ? `${lineShape.markers ? '<c:marker val="1"/>' : ''}<c:smooth val="0"/>`
          : '<c:marker val="1"/>') +
        `${axIds}</c:lineChart>`
    } else if (isAreaKind(opts.kind)) {
      inner =
        `<c:areaChart><c:grouping val="${familyGrouping(opts.kind)}"/><c:varyColors val="0"/>${sers}${dLbls}` +
        `${opts.dropLines ? '<c:dropLines/>' : ''}${axIds}</c:areaChart>`
    } else {
      const grouping =
        opts.kind === 'barPercentStacked'
          ? 'percentStacked'
          : opts.kind === 'barStacked'
            ? 'stacked'
            : 'clustered'
      const overlap =
        grouping !== 'clustered'
          ? '<c:overlap val="100"/>'
          : opts.overlapPct
            ? `<c:overlap val="${Math.round(opts.overlapPct)}"/>`
            : ''
      inner =
        `<c:barChart><c:barDir val="${horizontal ? 'bar' : 'col'}"/><c:grouping val="${grouping}"/><c:varyColors val="0"/>` +
        `${sers}${dLbls}${gapWidth}${overlap}${axIds}</c:barChart>`
    }
    // PowerPoint draws a data table under a category axis: not on a radar's spokes
    plot = inner + axes + (opts.kind === 'radar' ? '' : dataTable)
  }

  // The title is rich text of its own, so it is given the color and not left to inherit it.
  const titleColor = opts.textColor
    ? '<a:pPr><a:defRPr><a:solidFill>' +
      `<a:srgbClr val="${opts.textColor.replace('#', '').slice(0, 6).toUpperCase()}"/>` +
      '</a:solidFill></a:defRPr></a:pPr>'
    : ''
  const title = opts.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>${titleColor}<a:r>` +
      `<a:t>${escapeXmlText(opts.title)}</a:t></a:r></a:p></c:rich></c:tx>` +
      '<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>'
    : '<c:autoTitleDeleted val="1"/>'

  // 3-D view settings (schema position: after the title block, before plotArea);
  // rotX/rotY follow PowerPoint's defaults for each type
  const view3D =
    opts.kind === 'pie3D'
      ? `${view3DXml(30, 0, 100, 0)}${SURFACE_WALLS_XML}`
      : mixed
        ? mixed.some((p) => p.threeD)
          ? `${view3DXml(15, 20, 100, mixed.some((p) => p.threeD && p.kind === 'bar') ? 1 : 0)}${SURFACE_WALLS_XML}`
          : ''
        : isBar3DKind(opts.kind)
          ? `${view3DXml(15, 20, 100, 1)}${SURFACE_WALLS_XML}`
          : isArea3DKind(opts.kind)
            ? `${view3DXml(15, 20, 100, 0)}${SURFACE_WALLS_XML}`
            : opts.kind === 'line3D' || isSurface3DKind(opts.kind)
              ? `${view3DXml(15, 20, undefined, 0)}${SURFACE_WALLS_XML}`
              : isContourKind(opts.kind)
                ? `<c:view3D><c:rotX val="90"/><c:rotY val="0"/><c:rAngAx val="0"/><c:perspective val="0"/></c:view3D>${SURFACE_WALLS_XML}`
                : ''

  // PowerPoint gives a new scatter chart no legend
  const legendPos = opts.legendPos ?? (capturedScatter(opts.kind) ? 'none' : 'b')
  const legend =
    legendPos === 'none'
      ? ''
      : `<c:legend><c:legendPos val="${legendPos}"/><c:overlay val="0"/></c:legend>`
  const xml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<c:chartSpace xmlns:c="${C_NS}" xmlns:a="${A_NS}" xmlns:r="${R_NS}">` +
    `<c:chart>${title}${view3D}<c:plotArea><c:layout/>${plot}</c:plotArea>` +
    legend +
    '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>' +
    (opts.textColor || opts.textSizePt
      ? `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr${opts.textSizePt ? ` sz="${Math.round(opts.textSizePt * 100)}"` : ''}>` +
        (opts.textColor
          ? `<a:solidFill><a:srgbClr val="${opts.textColor.replace('#', '').slice(0, 6).toUpperCase()}"/></a:solidFill>`
          : '') +
        '</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>'
      : '') +
    (externalDataRId
      ? `<c:externalData r:id="${externalDataRId}"><c:autoUpdate val="0"/></c:externalData>`
      : '') +
    '</c:chartSpace>'
  return injectSeriesColors(xml, opts)
}

/**
 * Per-series <c:spPr> solid colors, inserted at the CT_*Ser schema position
 * (after c:tx, before c:dPt/c:cat). The last series of a combo chart is the
 * line: its color goes on an <a:ln> stroke (lines use stroke, bars/pies fill).
 */
function injectSeriesColors(xml: string, opts: NewChartOptions): string {
  const scheme = opts.colorScheme ?? []
  const lineSet = opts.lineWidthPt != null || opts.markerSizePt != null
  if (!scheme.length && !lineSet) return xml
  // a stock series keeps the invisible line it is written with
  if (opts.kind === 'stockHLC' || opts.kind === 'stockOHLC') return xml
  // a surface is coloured by value band, not by series
  if (isSurface3DKind(opts.kind) || isContourKind(opts.kind)) return xml
  // the kinds written as PowerPoint writes them carry the colour in their own series format
  if (isCapturedKind(opts.kind) || (opts.plots?.length ?? 0) > 1) return xml
  const lineFamily = isLineKind(opts.kind) || opts.kind === 'scatter' || opts.kind === 'radar'
  const comboLineIdx =
    opts.kind === 'comboBarLine' && opts.series.length >= 2 ? opts.series.length - 1 : -1
  return xml.replace(
    /<c:ser><c:idx val="(\d+)"\/><c:order val="\d+"\/>(?:<c:tx>.*?<\/c:tx>)?/gs,
    (head, idx: string) => {
      const i = Number(idx)
      const entry = scheme.length ? scheme[i % scheme.length] : undefined
      const line = lineFamily || i === comboLineIdx
      if (!entry && !(line && lineSet)) return head
      const fill = entry
        ? `<a:solidFill><a:srgbClr val="${entry.replace('#', '').slice(0, 6).toUpperCase()}"/></a:solidFill>`
        : `<a:solidFill><a:schemeClr val="accent${(i % 6) + 1}"/></a:solidFill>`
      if (!line) return `${head}<c:spPr>${fill}</c:spPr>`
      const w = opts.lineWidthPt ? Math.round(opts.lineWidthPt * 12700) : 28575
      const marker =
        opts.markerSizePt && opts.kind !== 'radar'
          ? `<c:marker><c:symbol val="circle"/><c:size val="${Math.min(Math.max(Math.round(opts.markerSizePt), 2), 72)}"/>` +
            `<c:spPr>${fill}<a:ln><a:noFill/></a:ln></c:spPr></c:marker>`
          : ''
      return `${head}<c:spPr><a:ln w="${w}">${fill}</a:ln></c:spPr>${marker}`
    },
  )
}

/**
 * Writes the chart's embedded workbook from the data in `opts` and returns the relationship
 * id c:externalData names. The workbook the chart part already points at is overwritten in
 * place; another data source (a linked file, an OLE object) is dropped, since the chart is
 * rebuilt from this data.
 */
export function writeChartWorkbook(
  opened: OpenedPptx,
  chartPath: string,
  opts: Pick<NewChartOptions, 'kind' | 'categories' | 'series'>,
): string {
  const { archive } = opened
  const bytes = chartWorkbookXlsx({
    categories: opts.categories,
    series: opts.series,
    ...(isScatterKind(opts.kind) || isBubbleKind(opts.kind)
      ? { xValues: scatterXValues(opts.categories) }
      : {}),
  })
  const current = archive.readText(chartPath) ?? ''
  const linkedId = /<cx?:externalData\b[^>]*\br:id="([^"]+)"/.exec(current)?.[1]
  const linked = linkedId ? archive.readRels(chartPath).get(linkedId) : undefined
  if (linked?.type === CHART_WORKBOOK_REL_TYPE && linked.targetMode !== 'External') {
    archive.entries.set(resolveTarget(chartPath, linked.target), bytes)
    return linked.id
  }
  if (linkedId) removeRelationshipAndCollectOwnedTarget(archive, chartPath, linkedId)

  let n = 1
  while (archive.entries.has(`ppt/embeddings/Microsoft_Excel_Worksheet${n}.xlsx`)) n++
  archive.entries.set(`ppt/embeddings/Microsoft_Excel_Worksheet${n}.xlsx`, bytes)
  ensureDefaultContentType(opened, 'xlsx', XLSX_CONTENT_TYPE)
  return appendRelationship(
    archive,
    chartPath,
    CHART_WORKBOOK_REL_TYPE,
    `../embeddings/Microsoft_Excel_Worksheet${n}.xlsx`,
  )
}

/**
 * Insert a chart: part surgery + graphicFrame fragment append + reparse.
 * Returns the new slide and element id (all ids on the slide refreshed).
 */
export function addChart(
  opened: OpenedPptx,
  slideIndex: number,
  opts: NewChartOptions,
): { slide: Slide; elementId: string } | null {
  const { archive } = opened
  const slide = opened.deck.slides[slideIndex]
  if (!slide || !opts.categories.length || !opts.series.length) return null
  if (isChartexKind(opts.kind)) return addChartEx(opened, slideIndex, opts, opts.kind)

  // 1) chart part: number = current max + 1
  let maxNum = 0
  for (const path of archive.entries.keys()) {
    const m = /^ppt\/charts\/chart(\d+)\.xml$/.exec(path)
    if (m) maxNum = Math.max(maxNum, Number(m[1]))
  }
  const chartPath = `ppt/charts/chart${maxNum + 1}.xml`
  const workbookRId = writeChartWorkbook(opened, chartPath, opts)
  archive.entries.set(chartPath, Buffer.from(buildChartSpaceXml(opts, workbookRId), 'utf8'))

  // 2) [Content_Types].xml Override
  const ctPath = '[Content_Types].xml'
  const ct = archive.readText(ctPath)
  if (ct && !hasContentTypeOverride(ct, chartPath)) {
    const override = `<Override PartName="/${chartPath}" ContentType="${CHART_CONTENT_TYPE}"/>`
    archive.entries.set(
      ctPath,
      Buffer.from(
        ct.replace('</Types>', () => `${override}</Types>`),
        'utf8',
      ),
    )
  }

  // 3) slide rels
  const relsPath = relsPathFor(slide.path)
  const rels =
    archive.readText(relsPath) ??
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  const maxRid = maxRelationshipIdNumber(rels)
  const rid = `rId${maxRid + 1}`
  const relXml = `<Relationship Id="${rid}" Type="${CHART_REL_TYPE}" Target="../charts/chart${maxNum + 1}.xml"/>`
  archive.entries.set(
    relsPath,
    Buffer.from(
      rels.replace('</Relationships>', () => `${relXml}</Relationships>`),
      'utf8',
    ),
  )

  // 4) graphicFrame fragment + append reparse
  const id = nextCNvPrId(slide)
  const o = opts.offset
  const name = opts.title ? `Chart ${id} - ${opts.title}` : `Chart ${id}`
  // descr="aislides-chart" marks charts created by this app (like the ink marker); recognized as editable charts on reopen
  const frameXml =
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${escapeXmlAttr(name)}" descr="aislides-chart">${creationIdXml()}</p:cNvPr>` +
    '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
    `<p:xfrm><a:off x="${o.x}" y="${o.y}"/><a:ext cx="${o.cx}" cy="${o.cy}"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="${C_NS}">` +
    `<c:chart xmlns:c="${C_NS}" xmlns:r="${R_NS}" r:id="${rid}"/>` +
    '</a:graphicData></a:graphic></p:graphicFrame>'

  const r = appendRawElements(opened, slideIndex, [frameXml])
  return r ? { slide: r.slide, elementId: r.elementIds[r.elementIds.length - 1]! } : null
}

function addOverride(opened: OpenedPptx, partPath: string, contentType: string): void {
  const ct = opened.archive.readText('[Content_Types].xml')
  if (!ct || hasContentTypeOverride(ct, partPath)) return
  const override = `<Override PartName="/${partPath}" ContentType="${contentType}"/>`
  opened.archive.entries.set(
    '[Content_Types].xml',
    Buffer.from(
      ct.replace('</Types>', () => `${override}</Types>`),
      'utf8',
    ),
  )
}

/**
 * Insert a chart of the 2014 extension: the chartEx part with its workbook, the
 * chart style and colour style beside it (Office refuses the part without
 * them), and a graphic frame only a reader that knows the extension takes.
 */
function addChartEx(
  opened: OpenedPptx,
  slideIndex: number,
  opts: NewChartOptions,
  layout: ChartexLayout,
): { slide: Slide; elementId: string } | null {
  const { archive } = opened
  const slide = opened.deck.slides[slideIndex]!
  let n = 1
  while (archive.entries.has(`ppt/charts/chartEx${n}.xml`)) n++
  const chartPath = `ppt/charts/chartEx${n}.xml`
  const workbookRId = writeChartWorkbook(opened, chartPath, opts)
  appendRelationship(archive, chartPath, CHART_STYLE_REL_TYPE, `styleEx${n}.xml`)
  appendRelationship(archive, chartPath, CHART_COLOR_STYLE_REL_TYPE, `colorsEx${n}.xml`)
  archive.entries.set(`ppt/charts/styleEx${n}.xml`, Buffer.from(buildChartStylePartXml(), 'utf8'))
  archive.entries.set(
    `ppt/charts/colorsEx${n}.xml`,
    Buffer.from(buildChartColorStylePartXml(), 'utf8'),
  )
  archive.entries.set(
    chartPath,
    Buffer.from(buildChartexPartXml(opts, layout, workbookRId), 'utf8'),
  )
  addOverride(opened, chartPath, CHARTEX_CONTENT_TYPE)
  addOverride(opened, `ppt/charts/styleEx${n}.xml`, CHART_STYLE_CONTENT_TYPE)
  addOverride(opened, `ppt/charts/colorsEx${n}.xml`, CHART_COLOR_STYLE_CONTENT_TYPE)
  const rid = appendRelationship(archive, slide.path, CHARTEX_REL_TYPE, `../charts/chartEx${n}.xml`)

  const id = nextCNvPrId(slide)
  const o = opts.offset
  const name = opts.title ? `Chart ${id} - ${opts.title}` : `Chart ${id}`
  const frameXml =
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
    `<mc:Choice xmlns:cx1="${CHARTEX_MC_NS}" Requires="cx1">` +
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${escapeXmlAttr(name)}" descr="aislides-chart">${creationIdXml()}</p:cNvPr>` +
    '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
    `<p:xfrm><a:off x="${o.x}" y="${o.y}"/><a:ext cx="${o.cx}" cy="${o.cy}"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="${CHARTEX_GRAPHIC_URI}">` +
    `<cx:chart xmlns:cx="${CHARTEX_GRAPHIC_URI}" xmlns:r="${R_NS}" r:id="${rid}"/>` +
    '</a:graphicData></a:graphic></p:graphicFrame>' +
    '</mc:Choice><mc:Fallback/></mc:AlternateContent>'
  const r = appendRawElements(opened, slideIndex, [frameXml])
  return r ? { slide: r.slide, elementId: r.elementIds[r.elementIds.length - 1]! } : null
}

/** Whether a slide relationship targets a classic chart or ChartEx part. */
export function isChartRelType(relType: string): boolean {
  return relType === CHART_REL_TYPE || relType === CHARTEX_REL_TYPE
}

/**
 * Clones a chart part and its dependent parts (embedded workbook, chartEx styles/colors,
 * userShapes, overrides) under fresh archive names and rewrites internal rels targets.
 */
export function cloneChartPart(archive: PackageArchive, chartPath: string): string | null {
  if (!archive.entries.has(chartPath)) return null
  const parts: Record<string, string> = {}
  const contentTypes: Record<string, string> = {}
  collectPart(archive, chartPath, parts, contentTypes)
  const pathMap = importSlideParts(archive, parts, contentTypes)
  return pathMap.get(chartPath) ?? null
}

/** Retargets an existing relationship on `slidePath` to `targetPartPath`. */
export function retargetRelationshipTarget(
  archive: PackageArchive,
  slidePath: string,
  relId: string,
  targetPartPath: string,
): boolean {
  const relsPath = relsPathFor(slidePath)
  const relsXml = archive.readText(relsPath)
  if (!relsXml) return false
  const escapedId = relId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  const tag: string | undefined = new RegExp(
    `<Relationship\\b[^>]*\\bId\\s*=\\s*(["'])${escapedId}\\1[^>]*>`,
  ).exec(relsXml)?.[0]
  if (!tag) return false
  const retargeted = tag.replace(
    /\bTarget\s*=\s*(["'])(.*?)\1/,
    () => `Target="${escapeXmlAttr(relTarget(slidePath, targetPartPath))}"`,
  )
  archive.entries.set(
    relsPath,
    Buffer.from(
      relsXml.replace(tag, () => retargeted),
      'utf8',
    ),
  )
  return true
}

/**
 * Clones every chart part referenced by `slidePath` so a duplicated slide edits its
 * own chart XML and embedded workbook independently of the source slide.
 */
export function cloneSlideChartParts(archive: PackageArchive, slidePath: string): void {
  for (const rel of archive.readRels(slidePath).values()) {
    if (!isChartRelType(rel.type) || rel.targetMode === 'External') continue
    const source = resolveTarget(slidePath, rel.target)
    const copy = cloneChartPart(archive, source)
    if (copy) retargetRelationshipTarget(archive, slidePath, rel.id, copy)
  }
}
