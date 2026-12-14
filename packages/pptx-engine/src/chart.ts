/**
 * Chart parsing (ppt/charts/chartN.xml → ChartModel).
 *
 * Read-only semantic parsing: on a slide a chart is a separate part referenced by
 * a <p:graphicFrame>; byte fidelity is guaranteed by passing the graphicFrame's
 * anchor bytes through verbatim, and the chart part is never rewritten.
 *
 * Supports data + explicit styling (series colors, axis label styles, gridlines)
 * for lineChart / barChart (incl. horizontal bars) / pieChart (incl. doughnut) /
 * areaChart / scatterChart / radarChart; missing styles fall back to the theme
 * palette. bar/area/line can be combined in one plotArea (column+line combo);
 * combined series carry plotKind and the primary type is picked bar > area > line;
 * series on the secondary value axis (axPos=r, not deleted, matched by the plot's
 * c:axId) carry secondaryAxis, with the secondary axis style/range parsed into
 * valAxis2.
 */
import { XMLParser } from 'fast-xml-parser'
import { resolveFontRef, type Theme } from './theme'
import { applyColorMods, resolveColorNode, scaleLuminance } from './color'
import type { Fill } from './types'

const chartParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
  isArray: (name) => ['c:ser', 'c:pt', 'c:lvl', 'c:dPt'].includes(name),
})

export type ChartKind =
  | 'line'
  | 'bar'
  | 'pie'
  | 'area'
  | 'scatter'
  | 'radar'
  | 'funnel'
  | 'sunburst'
  | 'treemap'
  | 'waterfall'
  | 'histogram'
  | 'pareto'
  | 'boxWhisker'
  | 'surface'
  | 'unknown'

export interface ChartSeries {
  name?: string
  /** Bar series with <c:spPr><a:noFill/>: an invisible spacer (waterfall base), never painted */
  noFill?: boolean
  /** Series main color #RRGGBB (explicit spPr color; render layer fills in from the theme palette otherwise) */
  color?: string
  values: Array<number | null>
  /** Combo chart (e.g. bar+line): the plot type this series belongs to; default = ChartModel.kind */
  plotKind?: 'line' | 'bar' | 'area'
  /** Scatter: x values (c:xVal numeric cache; y values in values). Empty → render layer uses ordinals 1..n */
  xValues?: Array<number | null>
  /** Bubble: per-point sizes (c:bubbleSize); marker radius ∝ √size (area represents value) */
  bubbleSizes?: Array<number | null>
  /** Value-from-cells data labels (c15:datalabelsRange cache), shown when the c15
   *  showDataLabelsRange flag is on */
  pointLabels?: string[]
  /** Line: smoothed curve */
  smooth?: boolean
  /** c:idx: automatic palette colors key off this, not document order */
  paletteIdx?: number
  /** Per-series data-label visibility (own c:dLbls, else the plot-level c:dLbls); undefined = fall back to the chart-level flag */
  dataLabels?: boolean
  /** Per-point <c:dLbl> overrides: a point's own show flags replace the series-level set
   *  (PowerPoint writes the complete flag set on each dLbl); `hidden` = <c:delete val="1"/> */
  dLblOverrides?: Array<{
    idx: number
    hidden?: boolean
    val?: boolean
    cat?: boolean
    ser?: boolean
    pct?: boolean
    sizePt?: number
    color?: string
    /** <c:tx><c:rich> literal label text (replaces the composed series/category/value text) */
    text?: string
    /** The point's own c:dLblPos, of the positions this app places */
    pos?: 'inEnd' | 'ctr' | 'r'
    bold?: boolean
    /** Point dLbl spPr box colors; null = explicit a:noFill (clears the series box) */
    fill?: string | null
    border?: string | null
  }>
  /** The series block shows nothing and only point-level dLbls turned labels on: points without their own dLbl stay unlabeled */
  dLblOnlyPoints?: boolean
  /** Series-level c:dLbls/c:numFmt (wins over the chart-level format) */
  dataLabelFmt?: string
  /** Series-level c:dLbls/c:spPr: label box fill / outline color */
  dataLabelFill?: string
  dataLabelBorder?: string
  /** Line/scatter series stroke dash (c:spPr a:prstDash, non-solid only) */
  dash?: string
  /** Line/scatter series stroke width (pt, c:spPr a:ln @w) */
  lineWidthPt?: number
  /** Whether to draw data point markers (line defaults to false; scatter/radar default
   *  comes from the style; only set when <c:marker><c:symbol> is explicit) */
  marker?: boolean
  /** A line series marked only because its plot switches markers on, naming no symbol itself */
  markerAuto?: boolean
  /** A stock series' c:marker symbol when it is the dash PowerPoint marks a close with */
  markerDash?: boolean
  /** A stock series marked with `dot`, which PowerPoint draws as a tick right of the high-low line; size in points */
  markerDot?: { size: number }
  /** A stock or scatter series whose own line is switched off: nothing but its marker stands for it */
  noLine?: boolean
  /** Explicit per-point colors <c:dPt> (common for pies; render layer palette otherwise) */
  pointColors?: Array<string | undefined>
  /** Per-point picture/gradient/pattern fills <c:dPt><c:spPr> (bars painted with a bitmap) */
  pointFills?: Array<Fill | undefined>
  /** Pie: <c:dPt><c:spPr><a:noFill/> — the wedge is outline-only */
  pointNoFill?: Array<boolean | undefined>
  /** Pie: per-point outline <c:dPt><c:spPr><a:ln> (color null = explicit no line) */
  pointLines?: Array<{ color: string | null; widthPt?: number } | undefined>
  /** Pie: slice offset from center as percent of diameter (series-level c:explosion → all slices) */
  explosionPct?: number
  /** Pie: per-point explosion overrides (c:dPt/c:explosion) */
  pointExplosionPct?: Array<number | undefined>
  /** Combo dual axes: this series is on the secondary value axis (independent right-side range; decided by the plot's c:axId) */
  secondaryAxis?: boolean
  /** Source cell number format of the values (c:numCache/c:formatCode, omitted for "General"); data-table cells use it */
  valFmt?: string
  /** Series belongs to c:stockChart: no connecting lines, participates in whisker/up-down-bar roles */
  fromStock?: boolean
  /** Bubble: c:bubble3D, the bubbles are drawn as spheres */
  bubble3D?: boolean
  /** A 3-D bar series' own c:shape, where it differs from a box */
  shape?: ChartBarShape
  /** The series' own gradient fill (c:spPr/a:gradFill); the 3-D stage paints its faces with it */
  gradFill?: Extract<Fill, { type: 'gradient' }>
}

/** c:shape of a 3-D bar: the solid a bar is drawn as */
export type ChartBarShape = 'box' | 'cylinder' | 'cone' | 'coneToMax' | 'pyramid' | 'pyramidToMax'

const BAR_SHAPES: ReadonlySet<string> = new Set<ChartBarShape>([
  'box',
  'cylinder',
  'cone',
  'coneToMax',
  'pyramid',
  'pyramidToMax',
])
const barShapeOf = (node: any): ChartBarShape | undefined => {
  const v = node?.['@_val']
  return typeof v === 'string' && BAR_SHAPES.has(v) ? (v as ChartBarShape) : undefined
}

export interface ChartAxisStyle {
  /** Explicit min/max (render layer computes a nice range from the data otherwise) */
  min?: number
  max?: number
  labelColor?: string
  labelSizePt?: number
  labelBold?: boolean
  /** Axis-title run styling (first rich run, else title txPr default run) */
  titleSizePt?: number
  titleBold?: boolean
  titleItalic?: boolean
  titleColor?: string

  /** Explicit tick-label rotation from txPr bodyPr rot (degrees, e.g. -45) */
  labelRotDeg?: number
  /** txPr defRPr cap="all" / spc (letter spacing, pt) on the tick labels */
  labelCaps?: boolean
  labelSpcPt?: number
  /** <c:delete val="1"/>: axis hidden (no tick labels or axis line) but its scale still applies */
  hidden?: boolean
  /** Tick labels off (<c:tickLblPos val="none"/>): no labels, no reserved space */
  tickLblHidden?: boolean
  /** <c:tickLblPos val="low"/"high">: labels pinned to the plot edge instead of next to the axis line */
  tickLblPos?: 'low' | 'high'
  /** Labels not rendered but their space still reserved (invalid txPr baseline sentinel) */
  tickLblGarbage?: boolean
  /** <c:numFmt formatCode>: source-linked data labels format numbers with this (omitted for "General") */
  numFmt?: string
  lineColor?: string
  /** <c:spPr><a:ln><a:noFill/>: the axis line is not drawn (labels/ticks unaffected) */
  lineHidden?: boolean
  /** Major tick marks stand out from the axis line (c:majorTickMark out or cross) */
  majorTickOut?: boolean
  gridColor?: string
  /** gridColor is the fallback (no explicit spPr color); the render layer picks the real default by hasStylePart */
  gridColorAuto?: boolean
  gridDash?: boolean
  /** prstDash value (dash/dashDot/sysDash/...) for a finer dash pattern */
  gridDashVal?: string
  /** Explicit major gridline width (EMU) */
  gridWidthEmu?: number
  /** Minor gridlines: only drawn with an explicit color (PowerPoint hides them by default) */
  minorGridColor?: string
  minorGridWidthEmu?: number
  /** <c:minorGridlines/> present without an explicit color */
  minorGridAuto?: boolean
  /** Explicit tick units (c:majorUnit / c:minorUnit) */
  majorUnit?: number
  minorUnit?: number
  /** Category-axis explicit skips: label every Nth category / tick+gridline every Nth slot */
  tickLblSkip?: number
  tickMarkSkip?: number
  title?: string
  /** <c:title><c:overlay val="1"/>: the axis title floats over the plot, reserving no space */
  titleOverlay?: boolean
  /** <c:orientation val="maxMin"/>: categories/values reversed (common for bar charts with the first category on top) */
  reversed?: boolean
  /** <c:logBase>: logarithmic value axis (ticks at powers of the base) */
  logBase?: number
  /** <c:crosses>: where this axis crosses the other one (max = at the far end) */
  crosses?: 'autoZero' | 'min' | 'max'
  /** The category axis is a c:dateAx (PowerPoint rotates its labels as soon as they collide) */
  isDate?: boolean
}

/** <c:dTable>: the data table PowerPoint draws under the category axis */
export interface ChartDataTable {
  showKeys: boolean
  horzBorder: boolean
  vertBorder: boolean
  outline: boolean
  sizePt?: number
  textColor?: string
  lineColor?: string
}

export interface StockLine {
  color: string
  widthPt?: number
}

export interface ChartModel {
  kind: ChartKind
  /** bar only: col = vertical columns, bar = horizontal bars */
  barDir?: 'col' | 'bar'
  grouping?: 'clustered' | 'stacked' | 'percentStacked' | 'standard'
  /** Combo with an area group that is not the leading type: that group's own grouping */
  areaGrouping?: 'stacked' | 'percentStacked' | 'standard'
  /** Combo: the area group comes before the bars in the file, so it is drawn under them */
  areaUnderBars?: boolean
  /** Gap between bars (% of bar width, c:gapWidth, default 150) */
  gapWidthPct?: number
  /** Series overlap within a category (% of bar width, c:overlap; negative spreads bars apart) */
  overlapPct?: number
  categories: string[]
  series: ChartSeries[]
  /** Legend position (undefined when there is no c:legend) */
  legendPos?: 't' | 'b' | 'l' | 'r' | 'tr'
  /** Legend text size (pt) from c:legend/c:txPr default run properties */
  legendPt?: number
  legendBold?: boolean
  /** Legend txPr defRPr solid fill (legend text color; absent = axis label color) */
  legendColor?: string
  /** <c:legend><c:overlay val="1"/>: the legend floats over the plot, reserving no space */
  legendOverlay?: boolean
  /** Series indices in PowerPoint's legend display order with c:legendEntry deletions applied
   *  (absent = document order, nothing deleted) */
  legendOrder?: number[]
  /** c:legend manual layout: factor = offset from the auto position, edge = absolute, fractions of the frame */
  legendLayout?: {
    x?: number
    y?: number
    w?: number
    h?: number
    xMode?: 'edge' | 'factor'
    yMode?: 'edge' | 'factor'
  }
  /** Legend paragraphs are RTL (<c:legend><c:txPr>…<a:pPr rtl="1">): entries mirror (swatch right of the text, right-aligned rows) */
  legendRtl?: boolean
  /** Chart part has a Microsoft chartStyle companion (style1.xml); without one PowerPoint uses black label text */
  hasStylePart?: boolean
  /** Plot-area inner rectangle (c:plotArea/c:layout/c:manualLayout layoutTarget=inner), fractions of the chart frame */
  plotLayout?: { x: number; y: number; w: number; h: number }
  valAxis?: ChartAxisStyle
  /** Data table under the plot (c:plotArea/c:dTable) */
  dataTable?: ChartDataTable
  /** Secondary value axis (right side, combo column+line dual axes; undefined without a right value axis or style info) */
  valAxis2?: ChartAxisStyle
  catAxis?: ChartAxisStyle
  /** Doughnut hole (% of radius, c:holeSize; pie = 0) */
  holePct?: number
  /** First slice start angle (degrees, 12 o'clock = 0, clockwise; c:firstSliceAng) */
  firstSliceAngDeg?: number
  /** Scatter style (c:scatterStyle: line/lineMarker/marker/smooth/smoothMarker/none) */
  scatterStyle?: string
  /** Radar style (c:radarStyle) */
  radarStyle?: 'standard' | 'marker' | 'filled'
  /** Multi-level category axis: outer-level group labels with their starting leaf index */
  categoryGroups?: Array<{ label: string; start: number }>
  /** Data labels (showVal or showPercent on plot/ser-level c:dLbls) */
  dataLabels?: boolean
  /** Data labels show percentages only (showPercent only, common for pies) */
  dataLabelsPct?: boolean
  /** Data labels show both the value and the percentage ("0.28, 11%") */
  dataLabelsValPct?: boolean
  /** c:ofPieChart: the last splitPos points break out into a secondary pie (secondPieSize %
   *  of the main pie, gapWidth % of its diameter apart) */
  ofPie?: { splitPos: number; secondPieSize: number; gapWidth: number }
  /** Percent data labels divide by this instead of the series sum (pie-of-pie secondary pie) */
  pctBase?: number
  /** Data labels include the series name / category name (c:showSerName / c:showCatName) */
  dataLabelSerName?: boolean
  dataLabelCatName?: boolean
  /** Data labels omit the value itself (name-only labels) */
  dataLabelNoValue?: boolean
  /** Where the data labels sit when the file says so (c:dLblPos): inside the end of a bar,
   *  centred on the point, to its right */
  dataLabelPos?: 'inEnd' | 'ctr' | 'r'
  /** A line or area chart drops a line from each category's highest point to the category axis (c:dropLines) */
  dropLines?: boolean
  /** A line chart joins each category's highest and lowest point (c:hiLowLines outside a stock chart) */
  hiLowLines?: boolean
  /** Data-label number format (c:dLbls/c:numFmt formatCode, else the value axis's; omitted for "General") */
  dataLabelFmt?: string
  /** Data-label text size (pt) / bold from c:dLbls/c:txPr */
  dataLabelPt?: number
  dataLabelBold?: boolean
  /** c:dLbls/c:txPr bodyPr rot (degrees; -90 = reads bottom-to-top) */
  dataLabelRotDeg?: number
  dataLabelCaps?: boolean
  dataLabelSpcPt?: number
  /** Chart title (concatenated rich text of c:chart/c:title) */
  title?: string
  /** Title font size (pt) from c:title/c:txPr default run properties */
  titlePt?: number
  /** <c:title><c:overlay val="1"/>: the title floats over the plot, reserving no space */
  titleOverlay?: boolean
  /** Explicit c:title run styling (txPr default run, else the first rich run) */
  titleBold?: boolean
  titleItalic?: boolean
  titleColor?: string
  titleFontFamily?: string
  /** Title run cap="all" / spc (letter spacing, pt) */
  titleCaps?: boolean
  titleSpcPt?: number
  /** chartSpace-level <c:spPr> fill (whole-chart background, e.g. picture fill) */
  bgFill?: Fill
  /** Plot-area fill (c:plotArea's own spPr) */
  plotFill?: Fill
  /** Plot-area border (c:plotArea spPr ln) */
  plotBorder?: { color: string; widthEmu: number }
  /** chartSpace-level <c:spPr><a:ln> frame border around the whole chart */
  border?: { color: string; widthEmu: number }
  /** Theme accent1..6 resolved to #RRGGBB (default series/wedge colors, PowerPoint varyColors order) */
  themePalette?: string[]
  /** Pie: explicit <c:varyColors val="0"/> — every wedge uses the series color */
  varyColors?: boolean
  /** Bubble: <c:bubbleScale> % (default 100), scales the largest bubble's diameter */
  bubbleScale?: number
  /** Bubble: <c:sizeRepresents val="w"/> — size maps to diameter instead of area */
  bubbleSizeIsWidth?: boolean
  /** Stock chart: series are (open,)high,low,close roles in document order */
  stock?: {
    hiLowLines: boolean
    upDownBars: boolean
    gapWidthPct?: number
    /** The line and bar formats the file gives; absent ones take the renderer's defaults */
    hiLowLine?: StockLine
    upBar?: { fill?: string; line?: StockLine }
    downBar?: { fill?: string; line?: StockLine }
    /** Written by this app: a dash marker is drawn as the close tick and a legend key is the series' own mark */
    appWritten?: boolean
  }
  /** c:surfaceChart (the view from above: a contour) or c:surface3DChart; angles in degrees */
  surface?: { threeD: boolean; wireframe: boolean; rotX: number; rotY: number }
  /** Sunburst (chartEx): levels leaf-first as stored (levels[0][i] = leaf label of point i,
   *  later levels = ancestors); '' = the point ends at a shallower depth. sizes align by point. */
  sunburst?: {
    levels: string[][]
    sizes: Array<number | null>
    pointColors?: Array<string | undefined>
  }
  /** Waterfall (chartEx): point indices drawn as totals from zero instead of as a change */
  waterfall?: { subtotals: number[] }
  /** Histogram (chartEx cx:binning): a fixed bin width or count; neither = Excel's automatic bins.
   *  closedRight: a bin holds (lo, hi] and the first also its low end */
  histogram?: { binWidth?: number; binCount?: number; closedRight: boolean }
  /** Box and whisker (chartEx cx:statistics / cx:visibility) */
  boxWhisker?: { exclusive: boolean; meanMarker: boolean; meanLine: boolean; outliers: boolean }
  /** chartUserShapes straight-line overlays; coordinates are fractions of the chart frame */
  userLines?: Array<{
    x1: number
    y1: number
    x2: number
    y2: number
    color: string
    widthEmu: number
  }>
  /** chartSpace-level <c:txPr> default text size (pt); chart text without its own txPr uses this */
  defaultTextPt?: number
  /** Chart text typeface (chartSpace txPr, else the first axis / legend / label / title txPr); render layer defaults to Calibri */
  fontFamily?: string
  /** chartSpace-level <c:txPr> default text color, or the legacy <c:style> row default (41-48 → lt1) */
  defaultTextColor?: string
  /** 3D chart type (pie3D/bar3D/…): render layer draws a pseudo-3D look on the 2D pipeline */
  pseudo3D?: boolean
  /** c:view3D rotX (degrees) — controls the pie tilt / bar extrusion feel */
  rotXDeg?: number
  /** c:bar3DChart: full 3D stage (series spread along a depth axis); angles in degrees */
  bar3D?: {
    rotX: number
    rotY: number
    /** c:depthPercent: bar depth as % of bar width */
    depthPct: number
    /** c:rAngAx: right-angle axes (parallel skew projection; PowerPoint's default) */
    rAngAx: boolean
    /** c:gapDepth: gap between depth rows as % of bar depth */
    gapDepthPct: number
    /** c:serAx present and visible: PowerPoint labels series names along the depth axis */
    serAxLabels: boolean
  }
  /** c:area3DChart: full 3D stage (standard grouping spreads series along the depth axis) */
  area3D?: {
    rotX: number
    rotY: number
    /** c:gapDepth: gap between depth rows as % of ribbon depth */
    gapDepthPct: number
    serAxLabels: boolean
  }
  /** c:line3DChart: each series is a ribbon in its own row along the depth axis */
  line3D?: { gapDepthPct: number; serAxLabels: boolean }
  /** More than one 3-D chart type in the plot area: each with its own grouping, its run of
   *  `series`, and whether it stands on the series axis the file has */
  plots3D?: Array<{
    kind: 'bar' | 'area' | 'line'
    grouping?: string
    count: number
    onSerAx: boolean
  }>
  /** c:serAx, when it carries a title */
  serAxis?: ChartAxisStyle
  /** c:view3D as the file has it; a child the file leaves out is absent here */
  view3D?: {
    rotX?: number
    rotY?: number
    rAngAx?: boolean
    perspective?: number
    depthPct?: number
    hPct?: number
  }
  /** c:bar3DChart/c:shape: the solid every bar of the chart is drawn as */
  barShape?: ChartBarShape
  /** c:floor, c:sideWall and c:backWall of a 3-D chart, where one has a fill, a line or a thickness */
  walls?: { floor?: ChartWall; side?: ChartWall; back?: ChartWall }
}

/** A wall of a 3-D chart: its solid fill, its outline and c:thickness (percent) */
export interface ChartWall {
  fill?: string
  line?: string
  thicknessPct?: number
}

function parseView3D(node: any): ChartModel['view3D'] {
  if (node == null || typeof node !== 'object') return undefined
  const int = (key: string): number | undefined => {
    const v = parseInt(node[key]?.['@_val'], 10)
    return Number.isFinite(v) ? v : undefined
  }
  const rAng = node['c:rAngAx']
  const out: NonNullable<ChartModel['view3D']> = {}
  const set = <K extends keyof typeof out>(key: K, value: (typeof out)[K] | undefined) => {
    if (value !== undefined) out[key] = value
  }
  set('rotX', int('c:rotX'))
  set('rotY', int('c:rotY'))
  set('perspective', int('c:perspective'))
  set('depthPct', int('c:depthPercent'))
  set('hPct', int('c:hPercent'))
  // CT_Boolean: an element without val is true
  if (rAng !== undefined) {
    const v = typeof rAng === 'object' && rAng !== null ? rAng['@_val'] : undefined
    out.rAngAx = v !== '0' && v !== 'false'
  }
  return out
}

/** Parse one chartN.xml. Returns null for unrecognized plot types (caller falls back to a placeholder chip). */
export function parseChartXml(
  xml: string,
  theme?: Theme,
  /** DrawingML fill resolver (injected by parse.ts so chart-part blip rIds resolve correctly) */
  resolveFill?: (spPr: unknown) => Fill | undefined,
): ChartModel | null {
  let doc: any
  try {
    doc = chartParser.parse(xml)
  } catch {
    return null
  }
  tailPaddingLeft = MAX_TAIL_PADDING
  const date1904Node = doc['c:chartSpace']?.['c:date1904']
  const date1904Raw =
    typeof date1904Node === 'object' && date1904Node !== null
      ? String(date1904Node['@_val'] ?? '')
          .trim()
          .toLowerCase()
      : ''
  const date1904 =
    date1904Node != null &&
    (date1904Raw === '' || date1904Raw === '1' || date1904Raw === 'true' || date1904Raw === 'on')
  const chart = doc['c:chartSpace']?.['c:chart']
  const plotArea = chart?.['c:plotArea']
  if (!plotArea) return null

  // Cartesian types (bar/area/line) may coexist combined (e.g. column+line combo); pie/scatter/radar stand alone.
  // 3D variants map onto the 2D pipelines (same data/palette/legend); the render layer adds a
  // pseudo-3D look (elliptical pie with a rim, extruded bars) driven by pseudo3D + c:view3D rotX.
  // The same plot type may appear twice in one plotArea (primary + secondary-axis group:
  // two c:lineChart nodes) — fast-xml-parser then yields an array; flatten each node into
  // its own combo entry so the secondary group's series and axId still parse.
  const plots = (n: any): any[] => (Array.isArray(n) ? n : n ? [n] : [])
  const cartesian: Array<{ kind: 'bar' | 'area' | 'line'; plot: any; stock?: boolean }> = []
  // Stock (open-)high-low-close rides the line pipeline: category axis + one value series
  // per role; whiskers/up-down bars come from the stock flags, connecting lines stay off
  const stockPlot = plotArea['c:stockChart']
  for (const p of plots(plotArea['c:barChart'] ?? plotArea['c:bar3DChart']))
    cartesian.push({ kind: 'bar', plot: p })
  for (const p of plots(plotArea['c:areaChart'] ?? plotArea['c:area3DChart']))
    cartesian.push({ kind: 'area', plot: p })
  for (const p of plots(plotArea['c:lineChart'] ?? plotArea['c:line3DChart']))
    cartesian.push({ kind: 'line', plot: p })
  for (const p of plots(stockPlot)) cartesian.push({ kind: 'line', plot: p, stock: true })
  // Areas written ahead of the columns (PowerPoint's Stacked Area - Clustered Column) keep
  // that place: their series come first and they are drawn under the columns
  const plotAt = (...names: string[]) =>
    Object.keys(plotArea).findIndex((name) => names.includes(name))
  const areaLeads =
    cartesian.some((c) => c.kind === 'area') &&
    cartesian[0]?.kind === 'bar' &&
    plotAt('c:areaChart', 'c:area3DChart') < plotAt('c:barChart', 'c:bar3DChart')
  const seriesPlots = areaLeads
    ? [...cartesian.filter((c) => c.kind === 'area'), ...cartesian.filter((c) => c.kind !== 'area')]
    : cartesian

  // Pie-of-pie / bar-of-pie draw their primary pie only (the secondary breakout is not modelled)
  const piePlot =
    plotArea['c:pieChart'] ??
    plotArea['c:pie3DChart'] ??
    plotArea['c:doughnutChart'] ??
    plotArea['c:ofPieChart']

  const surfacePlot = plots(plotArea['c:surfaceChart'] ?? plotArea['c:surface3DChart'])[0]

  const is3D = !!(
    plotArea['c:bar3DChart'] ||
    plotArea['c:area3DChart'] ||
    plotArea['c:line3DChart'] ||
    plotArea['c:pie3DChart']
  )

  let kind: ChartKind
  let plot: any
  let ofPie: ChartModel['ofPie']
  if (cartesian.length) {
    // Primary type is the first (bar > area > line): axis/bar params read from it; other combo series carry plotKind
    kind = cartesian[0]!.kind
    plot = cartesian[0]!.plot
  } else if (piePlot) {
    kind = 'pie'
    plot = piePlot
    if (plotArea['c:ofPieChart']) {
      const num = (k: string, dflt: number) => {
        const v = parseInt(piePlot[k]?.['@_val'], 10)
        return Number.isFinite(v) && v > 0 ? v : dflt
      }
      ofPie = {
        splitPos: num('c:splitPos', 2),
        secondPieSize: num('c:secondPieSize', 75),
        gapWidth: num('c:gapWidth', 150),
      }
    }
  } else if (plotArea['c:scatterChart'] || plotArea['c:bubbleChart']) {
    // Bubble rides the scatter pipeline: same x/y value model, sized markers via bubbleSizes
    kind = 'scatter'
    plot = plotArea['c:scatterChart'] ?? plotArea['c:bubbleChart']
  } else if (plotArea['c:radarChart']) {
    kind = 'radar'
    plot = plotArea['c:radarChart']
  } else if (surfacePlot) {
    kind = 'surface'
    plot = surfacePlot
  } else {
    return null
  }

  // Extract value axis nodes up front: combo dual axes need the secondary value
  // axis's axId (axPos=r and not deleted) first, so series parsing can decide
  // "primary or secondary axis" by the owning plot's c:axId
  const valAxRaw = plotArea['c:valAx']
  const valAxes: any[] = Array.isArray(valAxRaw) ? valAxRaw : valAxRaw ? [valAxRaw] : []
  const secValAxNode =
    kind !== 'scatter' && cartesian.length > 1
      ? valAxes.find((a) => a?.['c:axPos']?.['@_val'] === 'r' && a?.['c:delete']?.['@_val'] !== '1')
      : undefined
  const secAxId: string | undefined = secValAxNode?.['c:axId']?.['@_val']
  // Axes attached to a plot node (two c:axIds: category axis + value axis)
  const plotAxIds = (plotNode: any): string[] => {
    const raw = plotNode?.['c:axId']
    const arr: any[] = Array.isArray(raw) ? raw : raw ? [raw] : []
    return arr.map((a) => a?.['@_val']).filter((v): v is string => v != null)
  }

  const series: ChartSeries[] = []
  const plotGroups: Array<{ start: number; end: number; stacked: boolean; hbar: boolean }> = []
  let categories: string[] = []
  let catSerials: number[] | undefined
  let categoryGroups: Array<{ label: string; start: number }> | undefined
  const parsePlotSeries = (
    plotNode: any,
    plotKind: ChartKind,
    tagPlotKind: boolean,
    secondary = false,
    fromStock = false,
  ) => {
    const groupStart = series.length
    const sersRaw = plotNode['c:ser']
    const sers: any[] = Array.isArray(sersRaw) ? sersRaw : sersRaw ? [sersRaw] : []
    const plotMarkerNode = plotNode['c:marker']
    const plotMarker = plotMarkerNode != null && plotMarkerNode?.['@_val'] !== '0'
    for (const ser of sers) {
      if (series.length >= MAX_CHART_SERIES) break
      // Scatter: y values in c:yVal, x values in c:xVal; other types use c:val
      const s: ChartSeries = {
        values: readNumPoints(plotKind === 'scatter' ? ser['c:yVal'] : ser['c:val']),
      }
      // A numRef with no numCache has no renderable data: PowerPoint plots nothing and
      // omits the series from the legend (external workbook data is never re-fetched)
      if (!s.values.length) continue
      const valFmt = cacheFormatCode(plotKind === 'scatter' ? ser['c:yVal'] : ser['c:val'])
      if (valFmt) s.valFmt = valFmt
      if (tagPlotKind) s.plotKind = plotKind as 'line' | 'bar' | 'area'
      // Excel/PowerPoint pick automatic series colors by c:idx, not document order
      const palIdx = parseInt(ser['c:idx']?.['@_val'], 10)
      if (Number.isFinite(palIdx)) s.paletteIdx = palIdx
      if (secondary) s.secondaryAxis = true
      if (plotKind === 'bar' && ser['c:spPr'] && 'a:noFill' in ser['c:spPr']) s.noFill = true
      if (fromStock) s.fromStock = true
      if (plotKind === 'scatter') {
        const xs = readNumPoints(ser['c:xVal'])
        if (xs.length) s.xValues = xs
        const sizes = readNumPoints(ser['c:bubbleSize'])
        if (sizes.length) s.bubbleSizes = sizes
        const b3d = ser['c:bubble3D']
        if (
          sizes.length &&
          b3d !== undefined &&
          b3d?.['@_val'] !== '0' &&
          b3d?.['@_val'] !== 'false'
        )
          s.bubble3D = true
      }
      const name = readStrPoints(ser['c:tx'])[0]
      if (name != null) s.name = name
      // Bubble color is the fill (the line is only the outline), unlike line/scatter/radar
      const color = serColor(
        ser,
        theme,
        !s.bubbleSizes && (plotKind === 'line' || plotKind === 'scatter' || plotKind === 'radar'),
      )
      if (color) s.color = color
      if (ser['c:smooth']?.['@_val'] === '1') s.smooth = true
      // Value-from-cells data labels (2012 c15 extension): strings live in the range cache,
      // gated by c15:showDataLabelsRange on the series dLbls
      const serExtRaw = ser['c:extLst']?.['c:ext']
      const serExts: any[] = Array.isArray(serExtRaw) ? serExtRaw : serExtRaw ? [serExtRaw] : []
      const rangeCache = serExts
        .map((e) => e?.['c15:datalabelsRange']?.['c15:dlblRangeCache'])
        .find(Boolean)
      const dLblExtRaw = ser['c:dLbls']?.['c:extLst']?.['c:ext']
      const dLblExts: any[] = Array.isArray(dLblExtRaw)
        ? dLblExtRaw
        : dLblExtRaw
          ? [dLblExtRaw]
          : []
      const showRange = dLblExts.some((e) => e?.['c15:showDataLabelsRange']?.['@_val'] === '1')
      if (rangeCache && showRange) {
        const labs = readPoints(rangeCache).map((v) => v ?? '')
        if (labs.some((v) => v)) s.pointLabels = labs
      }
      const serLn = ser['c:spPr']?.['a:ln']
      const serDash = serLn?.['a:prstDash']?.['@_val']
      if (typeof serDash === 'string' && serDash !== 'solid') s.dash = serDash
      const serLnW = parseInt(serLn?.['@_w'], 10)
      if (Number.isFinite(serLnW) && serLnW > 0) s.lineWidthPt = serLnW / 12700
      // Data-label visibility is per series: a combo chart shows labels only on the
      // series that carry c:dLbls (acsa: bar series labeled, the index line not)
      const dlOn = (d: any) =>
        !!d &&
        typeof d === 'object' &&
        d['c:delete']?.['@_val'] !== '1' &&
        (d['c:showVal']?.['@_val'] === '1' ||
          d['c:showPercent']?.['@_val'] === '1' ||
          // a pie slice is often labelled by its category name alone
          (plotKind === 'pie' && d['c:showCatName']?.['@_val'] === '1'))
      const serDl = ser['c:dLbls']
      s.dataLabels = serDl && typeof serDl === 'object' ? dlOn(serDl) : dlOn(plotNode['c:dLbls'])
      if (serDl && typeof serDl === 'object') {
        const fmt = serDl['c:numFmt']?.['@_formatCode']
        if (typeof fmt === 'string' && fmt && fmt !== 'General') s.dataLabelFmt = fmt
        const box = labelBox(serDl['c:spPr'], theme)
        if (box.fill) s.dataLabelFill = box.fill
        if (box.border) s.dataLabelBorder = box.border
      }
      const dLblRaw = serDl?.['c:dLbl']
      const overrides = (Array.isArray(dLblRaw) ? dLblRaw : dLblRaw ? [dLblRaw] : [])
        .map((d: any): NonNullable<ChartSeries['dLblOverrides']>[number] | null => {
          const idx = parseInt(d?.['c:idx']?.['@_val'], 10)
          if (!Number.isFinite(idx)) return null
          if (d['c:delete']?.['@_val'] === '1') return { idx, hidden: true }
          const flag = (k: string) => d[k]?.['@_val'] === '1'
          // A rich-text label is authored text: PowerPoint shows it verbatim, styled by its first run
          const rich = d['c:tx']?.['c:rich']
          const richText = rich ? collectText(rich) : undefined
          if (
            richText == null &&
            !['c:showVal', 'c:showCatName', 'c:showSerName', 'c:showPercent'].some((k) => k in d)
          )
            return null
          const dP = d['c:txPr']?.['a:p']
          const rP = rich?.['a:p']
          const rP0 = Array.isArray(rP) ? rP[0] : rP
          const rR0 = Array.isArray(rP0?.['a:r']) ? rP0['a:r'][0] : rP0?.['a:r']
          const rPr =
            rR0?.['a:rPr'] ??
            rP0?.['a:pPr']?.['a:defRPr'] ??
            (Array.isArray(dP) ? dP[0] : dP)?.['a:pPr']?.['a:defRPr']
          const sz = parseInt(rPr?.['@_sz'], 10)
          const color = resolveColorNode(rPr?.['a:solidFill'], theme)
          const box = labelBox(d['c:spPr'], theme)
          const pos = labelPos(d)
          return {
            idx,
            ...(pos ? { pos } : {}),
            val: flag('c:showVal'),
            cat: flag('c:showCatName'),
            ser: flag('c:showSerName'),
            pct: flag('c:showPercent'),
            ...(richText != null ? { text: richText, bold: rPr?.['@_b'] === '1' } : {}),
            ...(Number.isFinite(sz) && sz > 0 ? { sizePt: sz / 100 } : {}),
            ...(color ? { color } : {}),
            ...box,
          }
        })
        .filter((o) => o != null)
      if (overrides.length) {
        s.dLblOverrides = overrides
        const serShowsAny =
          !!serDl &&
          typeof serDl === 'object' &&
          serDl['c:delete']?.['@_val'] !== '1' &&
          ['c:showVal', 'c:showPercent', 'c:showCatName', 'c:showSerName'].some(
            (k) => serDl[k]?.['@_val'] === '1',
          )
        if (
          overrides.some((o) => !o.hidden && (o.val || o.cat || o.ser || o.pct || o.text != null))
        ) {
          s.dataLabels = true
          if (!serShowsAny) s.dLblOnlyPoints = true
        }
      }
      const markerSym = ser['c:marker']?.['c:symbol']?.['@_val']
      if (plotKind === 'line') {
        // Stock OHLC series show markers by default (PowerPoint draws marker-only lines);
        // otherwise a series without an explicit c:symbol takes the automatic marker when the
        // plot-level <c:marker val="1"/> is on (PowerPoint's "Line" preset writes symbol=none)
        s.marker = fromStock
          ? markerSym !== 'none'
          : markerSym != null
            ? markerSym !== 'none'
            : plotMarker
        if (!fromStock && markerSym == null && plotMarker) s.markerAuto = true
        // PowerPoint marks a close with `dot`; files this app wrote earlier carry `dash`
        if (fromStock && (markerSym === 'dash' || markerSym === 'dot')) s.markerDash = true
        if (fromStock && markerSym === 'dot') {
          const size = parseInt(ser['c:marker']?.['c:size']?.['@_val'], 10)
          s.markerDot = { size: Number.isFinite(size) && size > 0 ? size : 5 }
        }
        const serLn = ser['c:spPr']?.['a:ln']
        if (fromStock && serLn && typeof serLn === 'object' && 'a:noFill' in serLn) s.noLine = true
      }
      // scatter/radar: default marker decided by style; only set for explicit symbol (none → false)
      else if ((plotKind === 'scatter' || plotKind === 'radar') && markerSym != null)
        s.marker = markerSym !== 'none'
      // a scatter series with its line switched off is markers alone (PowerPoint's Scatter)
      if (plotKind === 'scatter') {
        const serLn = ser['c:spPr']?.['a:ln']
        if (serLn && typeof serLn === 'object' && 'a:noFill' in serLn) s.noLine = true
        if (!s.color) {
          const markerColor = resolveColorNode(ser['c:marker']?.['c:spPr']?.['a:solidFill'], theme)
          if (markerColor) s.color = markerColor
        }
      }
      const serShape = barShapeOf(ser['c:shape'])
      if (serShape) s.shape = serShape
      const serSpPr = ser['c:spPr']
      if (serSpPr && typeof serSpPr === 'object' && 'a:gradFill' in serSpPr) {
        const grad = resolveFill?.(serSpPr)
        if (grad?.type === 'gradient') s.gradFill = grad
      }
      const expl = parseInt(ser['c:explosion']?.['@_val'], 10)
      if (Number.isFinite(expl) && expl > 0) s.explosionPct = expl
      // Per-data-point colors (one color per pie slice)
      const dPts: any[] = ser['c:dPt'] ?? []
      if (dPts.length) {
        const pointColors: Array<string | undefined> = []
        const pointFills: Array<Fill | undefined> = []
        const pointNoFill: Array<boolean | undefined> = []
        const pointLines: Array<{ color: string | null; widthPt?: number } | undefined> = []
        const pointExpl: Array<number | undefined> = []
        for (const dPt of dPts) {
          const idx = parseInt(dPt['c:idx']?.['@_val'], 10)
          if (!Number.isFinite(idx) || idx < 0 || idx >= s.values.length) continue
          const dSp = dPt['c:spPr']
          const c = resolveColorNode(dSp?.['a:solidFill'], theme)
          if (c != null) pointColors[idx] = c
          if (dSp && 'a:noFill' in dSp) pointNoFill[idx] = true
          else if (dSp && c == null) {
            const f = resolveFill?.(dSp)
            if (f && f.type !== 'none') pointFills[idx] = f
          }
          const dLn = dSp?.['a:ln']
          if (dLn && typeof dLn === 'object') {
            const lnColor = 'a:noFill' in dLn ? null : resolveColorNode(dLn['a:solidFill'], theme)
            const lnW = parseInt(dLn['@_w'], 10)
            if (lnColor !== undefined)
              pointLines[idx] = {
                color: lnColor,
                ...(Number.isFinite(lnW) && lnW > 0 ? { widthPt: lnW / 12700 } : {}),
              }
          }
          const pe = parseInt(dPt['c:explosion']?.['@_val'], 10)
          if (Number.isFinite(pe)) pointExpl[idx] = pe
        }
        if (pointColors.length) s.pointColors = pointColors
        if (pointFills.length) s.pointFills = pointFills
        if (pointNoFill.length) s.pointNoFill = pointNoFill
        if (pointLines.length) s.pointLines = pointLines
        if (pointExpl.length) s.pointExplosionPct = pointExpl
      }
      series.push(s)
      // Categories: take the first non-empty series' cat
      if (!categories.length) {
        categories = readStrPoints(ser['c:cat'], date1904)
        catSerials = readDateSerials(ser['c:cat'])
      }
      // Multi-level category axis: the outer level groups leaf categories (CA | SF, LA)
      if (!categoryGroups) {
        const multi = ser['c:cat']?.['c:multiLvlStrRef']?.['c:multiLvlStrCache']
        const lvlsRaw = multi?.['c:lvl']
        const lvls: any[] = Array.isArray(lvlsRaw) ? lvlsRaw : lvlsRaw ? [lvlsRaw] : []
        if (lvls.length > 1) {
          const ptsRaw = lvls[1]?.['c:pt']
          const pts: any[] = Array.isArray(ptsRaw) ? ptsRaw : ptsRaw ? [ptsRaw] : []
          const groups = pts
            .map((pt) => {
              const v = pt?.['c:v']
              return {
                label: typeof v === 'string' ? v : v != null ? String(v['#text'] ?? '') : '',
                start: parseInt(pt?.['@_idx'], 10) || 0,
              }
            })
            .sort((a, b) => a.start - b.start)
          if (groups.length) categoryGroups = groups
        }
      }
    }
    const grouping = plotNode['c:grouping']?.['@_val']
    plotGroups.push({
      start: groupStart,
      end: series.length,
      stacked:
        (plotKind === 'bar' || plotKind === 'area') &&
        (grouping === 'stacked' || grouping === 'percentStacked'),
      hbar: plotKind === 'bar' && plotNode['c:barDir']?.['@_val'] === 'bar',
    })
  }
  if (cartesian.length > 1) {
    for (const c of seriesPlots)
      parsePlotSeries(
        c.plot,
        c.kind,
        true,
        secAxId != null && plotAxIds(c.plot).includes(secAxId),
        !!c.stock,
      )
  } else parsePlotSeries(plot, kind, false, false, !!cartesian[0]?.stock)
  // A plot with no series is still a chart (PowerPoint draws the frame, blank plot)
  if (!categories.length) {
    // With no category cache, keep names empty (length from the longest series); never inject placeholders
    let n = 0
    for (const s of series) if (s.values.length > n) n = s.values.length
    categories = Array.from({ length: n }, () => '')
  }

  const model: ChartModel = { kind, categories, series }
  if (ofPie) model.ofPie = ofPie
  if (categoryGroups) model.categoryGroups = categoryGroups

  if (is3D) {
    model.pseudo3D = true
    const rotX = parseInt(chart['c:view3D']?.['c:rotX']?.['@_val'], 10)
    if (Number.isFinite(rotX)) model.rotXDeg = rotX
    const b3 = plotArea['c:bar3DChart']
    const a3 = plotArea['c:area3DChart']
    const v3 = chart['c:view3D']
    const num = (node: any, dflt: number) => {
      const v = parseInt(node?.['@_val'], 10)
      return Number.isFinite(v) ? v : dflt
    }
    const serAx = plotArea['c:serAx']
    const serAxLabels =
      serAx != null &&
      serAx['c:delete']?.['@_val'] !== '1' &&
      serAx['c:tickLblPos']?.['@_val'] !== 'none'
    if (b3) {
      model.bar3D = {
        rotX: num(v3?.['c:rotX'], 15),
        rotY: num(v3?.['c:rotY'], 20),
        depthPct: num(v3?.['c:depthPercent'], 100),
        rAngAx: v3?.['c:rAngAx']?.['@_val'] !== '0',
        gapDepthPct: num(b3['c:gapDepth'], 150),
        serAxLabels,
      }
    }
    if (a3) {
      model.area3D = {
        rotX: num(v3?.['c:rotX'], 15),
        rotY: num(v3?.['c:rotY'], 20),
        gapDepthPct: num(a3['c:gapDepth'], 150),
        serAxLabels,
      }
    }
    const l3 = plots(plotArea['c:line3DChart'])[0]
    if (l3) model.line3D = { gapDepthPct: num(l3['c:gapDepth'], 150), serAxLabels }
    const serAxId = serAx?.['c:axId']?.['@_val']
    const staged = new Set([...plots(b3), ...plots(a3), ...plots(plotArea['c:line3DChart'])])
    if (cartesian.length > 1 && seriesPlots.every((c) => staged.has(c.plot)))
      model.plots3D = seriesPlots.map((c, k) => {
        const grouping = c.plot['c:grouping']?.['@_val']
        return {
          kind: c.kind,
          ...(grouping ? { grouping } : {}),
          count: plotGroups[k]!.end - plotGroups[k]!.start,
          onSerAx: serAxId != null && plotAxIds(c.plot).includes(serAxId),
        }
      })
    const serAxStyle = parseAxis(Array.isArray(serAx) ? serAx[0] : serAx, theme)
    if (serAxStyle?.title) model.serAxis = serAxStyle
    const shape = barShapeOf(plots(b3)[0]?.['c:shape'])
    if (shape) model.barShape = shape
  }
  const view3D = parseView3D(chart['c:view3D'])
  if (view3D && (is3D || surfacePlot)) model.view3D = view3D
  if (is3D) {
    const wallOf = (node: any): ChartWall | undefined => {
      const spPr = node?.['c:spPr']
      const fill = spPr?.['a:solidFill'] ? resolveColorNode(spPr['a:solidFill'], theme) : null
      const ln = spPr?.['a:ln']
      const line =
        ln && typeof ln === 'object' && ln['a:solidFill']
          ? resolveColorNode(ln['a:solidFill'], theme)
          : null
      const thick = parseInt(node?.['c:thickness']?.['@_val'], 10)
      const wall: ChartWall = {
        ...(fill ? { fill } : {}),
        ...(line ? { line } : {}),
        ...(Number.isFinite(thick) && thick > 0 ? { thicknessPct: thick } : {}),
      }
      return Object.keys(wall).length ? wall : undefined
    }
    const floor = wallOf(chart['c:floor'])
    const side = wallOf(chart['c:sideWall'])
    const back = wallOf(chart['c:backWall'])
    if (floor || side || back)
      model.walls = {
        ...(floor ? { floor } : {}),
        ...(side ? { side } : {}),
        ...(back ? { back } : {}),
      }
  }

  if (kind === 'bar' || kind === 'area' || kind === 'line') {
    const grouping = plot['c:grouping']?.['@_val']
    if (grouping) model.grouping = grouping
    // a second chart type keeps its own grouping: stacked areas beside clustered columns
    const area = kind === 'area' ? undefined : cartesian.find((c) => c.kind === 'area')
    const areaGrouping = area?.plot['c:grouping']?.['@_val']
    if (
      areaGrouping === 'stacked' ||
      areaGrouping === 'percentStacked' ||
      areaGrouping === 'standard'
    )
      model.areaGrouping = areaGrouping
    if (areaLeads) model.areaUnderBars = true
  }
  if (kind === 'bar') {
    const dir = plot['c:barDir']?.['@_val']
    model.barDir = dir === 'bar' ? 'bar' : 'col'
    // A malformed c:gapWidth (val="abc", an empty element, ...) parses to NaN, which
    // would flow into the chart geometry and into Math.round on write-back and make
    // every bar disappear. Guard it like the up/down-bar and chartEx gapWidths do.
    const gap = parseInt(plot['c:gapWidth']?.['@_val'], 10)
    model.gapWidthPct = Number.isFinite(gap) ? gap : 150
    const ov = plot['c:overlap']?.['@_val']
    if (ov != null) model.overlapPct = parseInt(ov, 10) || 0
  }

  if (kind === 'pie') {
    const hole = plot['c:holeSize']?.['@_val']
    model.holePct = hole != null ? parseInt(hole, 10) || 0 : plotArea['c:doughnutChart'] ? 50 : 0
    const first = plot['c:firstSliceAng']?.['@_val']
    if (first != null) model.firstSliceAngDeg = parseInt(first, 10) || 0
    const vary = plot['c:varyColors']?.['@_val']
    if (vary === '0' || vary === 'false') model.varyColors = false
  }

  if (kind === 'scatter') {
    const st = plot['c:scatterStyle']?.['@_val']
    if (st) model.scatterStyle = String(st)
    const bScale = parseInt(plot['c:bubbleScale']?.['@_val'], 10)
    if (Number.isFinite(bScale) && bScale > 0) model.bubbleScale = bScale
    if (plot['c:sizeRepresents']?.['@_val'] === 'w') model.bubbleSizeIsWidth = true
  }

  if (kind === 'radar') {
    const st = plot['c:radarStyle']?.['@_val']
    model.radarStyle = st === 'filled' ? 'filled' : st === 'marker' ? 'marker' : 'standard'
  }

  if (kind === 'surface') {
    const v3 = chart['c:view3D']
    const deg = (node: any, dflt: number) => {
      const v = parseInt(node?.['@_val'], 10)
      return Number.isFinite(v) ? v : dflt
    }
    const wire = plot['c:wireframe']
    model.surface = {
      threeD: !!plotArea['c:surface3DChart'],
      // CT_Boolean: an element without val is true
      wireframe: wire !== undefined && wire?.['@_val'] !== '0' && wire?.['@_val'] !== 'false',
      rotX: deg(v3?.['c:rotX'], 15),
      rotY: deg(v3?.['c:rotY'], 20),
    }
  }

  if ((kind === 'line' || kind === 'area') && !stockPlot) {
    if (plot['c:dropLines'] !== undefined) model.dropLines = true
    if (kind === 'line' && plot['c:hiLowLines'] !== undefined) model.hiLowLines = true
  }
  if (stockPlot) {
    // Empty elements (<c:hiLowLines/>) parse to "" — presence check must not be truthiness
    const udb = stockPlot['c:upDownBars']
    const gw = parseInt(udb?.['c:gapWidth']?.['@_val'], 10)
    const lineOf = (spPr: any): StockLine | undefined => {
      const ln = spPr?.['a:ln']
      const color = ln && typeof ln === 'object' ? resolveColorNode(ln['a:solidFill'], theme) : null
      const w = parseInt(ln?.['@_w'], 10)
      return color
        ? { color, ...(Number.isFinite(w) && w > 0 ? { widthPt: w / 12700 } : {}) }
        : undefined
    }
    const barOf = (node: any) => {
      const fill = resolveColorNode(node?.['c:spPr']?.['a:solidFill'], theme)
      const line = lineOf(node?.['c:spPr'])
      return fill || line ? { ...(fill ? { fill } : {}), ...(line ? { line } : {}) } : undefined
    }
    const hiLowLine = lineOf(stockPlot['c:hiLowLines']?.['c:spPr'])
    const upBar = barOf(udb?.['c:upBars'])
    const downBar = barOf(udb?.['c:downBars'])
    model.stock = {
      hiLowLines: stockPlot['c:hiLowLines'] !== undefined,
      upDownBars: udb !== undefined,
      ...(Number.isFinite(gw) && gw >= 0 ? { gapWidthPct: gw } : {}),
      ...(hiLowLine ? { hiLowLine } : {}),
      ...(upBar ? { upBar } : {}),
      ...(downBar ? { downBar } : {}),
    }
  }

  const legendNode = chart['c:legend']
  const legendPos = legendNode?.['c:legendPos']?.['@_val']
  if (legendNode) {
    model.legendPos = (legendPos as ChartModel['legendPos']) ?? 'r'
    // Measured PowerPoint behavior: explicit <c:overlay val="1"/> floats the legend, and so does
    // a legend with no <c:legendPos> at all (unless overlay is explicitly 0)
    const overlay = legendNode['c:overlay']?.['@_val']
    if (overlay === '1' || (overlay === undefined && legendPos === undefined)) {
      model.legendOverlay = true
    }
    const man = legendNode['c:layout']?.['c:manualLayout']
    if (man) {
      const frac = (k: string) => {
        const v = Number(man[k]?.['@_val'])
        return Number.isFinite(v) ? v : undefined
      }
      const mode = (k: string): 'edge' | 'factor' =>
        man[k]?.['@_val'] === 'edge' ? 'edge' : 'factor'
      const [lx, ly, lw, lh] = [frac('c:x'), frac('c:y'), frac('c:w'), frac('c:h')]
      if (lx !== undefined || ly !== undefined) {
        model.legendLayout = {
          ...(lx !== undefined ? { x: lx, xMode: mode('c:xMode') } : {}),
          ...(ly !== undefined ? { y: ly, yMode: mode('c:yMode') } : {}),
          ...(lw !== undefined && lw > 0 ? { w: lw } : {}),
          ...(lh !== undefined && lh > 0 ? { h: lh } : {}),
        }
      }
    }
    const legP = chart['c:legend']?.['c:txPr']?.['a:p']
    const legRPr = (Array.isArray(legP) ? legP[0] : legP)?.['a:pPr']?.['a:defRPr']
    // INT_MIN baseline sentinel: PowerPoint renders no legend at all
    if (legRPr?.['@_baseline'] === '-2147483648') delete model.legendPos
    const legSz = parseInt(legRPr?.['@_sz'], 10)
    if (Number.isFinite(legSz) && legSz > 0) model.legendPt = legSz / 100
    if (legRPr?.['@_b'] === '1') model.legendBold = true
    const legColor = resolveColorNode(legRPr?.['a:solidFill'], theme)
    if (legColor) model.legendColor = legColor
    const legPPr = (Array.isArray(legP) ? legP[0] : legP)?.['a:pPr']
    if (legPPr?.['@_rtl'] === '1') model.legendRtl = true
    // PowerPoint lists entries per plot group; a stacked group next to a side legend runs
    // top-of-stack first (reversed). c:legendEntry idx counts positions in that display
    // order (probe: idx 0/1/2 hid the 1st/2nd/3rd displayed entry of a stacked+line combo)
    const sideLegend =
      model.legendPos === 'r' || model.legendPos === 'l' || model.legendPos === 'tr'
    // A maxMin category axis puts series 1 on top of each bar group, so the bottom-up
    // listing flips back to document order (probe: horizontal bars, first category on top)
    const catAxes = [plotArea['c:catAx'], plotArea['c:dateAx']].flatMap((raw: any) =>
      Array.isArray(raw) ? raw : raw ? [raw] : [],
    )
    const catReversed = catAxes.some(
      (ax: any) =>
        ax?.['c:delete']?.['@_val'] !== '1' &&
        ax?.['c:scaling']?.['c:orientation']?.['@_val'] === 'maxMin',
    )
    const order = plotGroups.flatMap((g) => {
      const idx: number[] = []
      for (let i = g.start; i < g.end; i++) idx.push(i)
      // horizontal bars list bottom-up (Series N first), like the renderer stacks them
      return (g.hbar && !catReversed) || (g.stacked && sideLegend) ? idx.reverse() : idx
    })
    const entriesRaw = legendNode['c:legendEntry']
    const entries: any[] = Array.isArray(entriesRaw) ? entriesRaw : entriesRaw ? [entriesRaw] : []
    const deleted = new Set(
      entries
        .filter((e) => e?.['c:delete']?.['@_val'] === '1')
        .map((e) => parseInt(e?.['c:idx']?.['@_val'], 10)),
    )
    const shown = order.filter((_, pos) => !deleted.has(pos))
    if (shown.length !== series.length || shown.some((si, k) => si !== k)) model.legendOrder = shown
  }

  // Plot-area inner rectangle (edge-mode fractions of the chart frame); PowerPoint positions
  // gridlines/bars exactly here, with axis labels outside it
  const mLay = plotArea['c:layout']?.['c:manualLayout']
  if (mLay?.['c:layoutTarget']?.['@_val'] === 'inner') {
    const frac = (k: string) => Number(mLay[k]?.['@_val'])
    const edgeMode = (k: string) => {
      const m = mLay[k]?.['@_val']
      return m == null || m === 'edge'
    }
    const [lx, ly, lw, lh] = [frac('c:x'), frac('c:y'), frac('c:w'), frac('c:h')]
    if (
      edgeMode('c:xMode') &&
      edgeMode('c:yMode') &&
      [lx, ly, lw, lh].every(Number.isFinite) &&
      lw > 0 &&
      lh > 0
    ) {
      model.plotLayout = { x: lx, y: ly, w: lw, h: lh }
    }
  }

  // Plot-area fill/border (c:plotArea's own spPr)
  const paSpPr = plotArea['c:spPr']
  const paFill =
    resolveFill?.(paSpPr) ??
    (() => {
      const c = resolveColorNode(paSpPr?.['a:solidFill'], theme)
      return c ? ({ type: 'solid', color: c } as Fill) : undefined
    })()
  if (paFill && paFill.type !== 'none') model.plotFill = paFill
  const paLn = paSpPr?.['a:ln']
  const paBorderColor = paLn && !paLn['a:noFill'] && resolveColorNode(paLn['a:solidFill'], theme)
  if (paBorderColor) {
    const w = parseInt(paLn['@_w'], 10)
    model.plotBorder = { color: paBorderColor, widthEmu: Number.isFinite(w) && w > 0 ? w : 9525 }
  }

  // Whole-chart background (chartSpace-level spPr), e.g. picture fill; no spPr →
  // transparent (PowerPoint-verified: overlapping frames show through, aspose Chart2)
  const bgFill = resolveFill?.(doc['c:chartSpace']?.['c:spPr'])
  if (bgFill && bgFill.type !== 'none') model.bgFill = bgFill
  // Whole-chart frame border (chartSpace-level ln)
  const spLn = doc['c:chartSpace']?.['c:spPr']?.['a:ln']
  const borderColor = spLn && !spLn['a:noFill'] && resolveColorNode(spLn['a:solidFill'], theme)
  if (borderColor) {
    const w = parseInt(spLn['@_w'], 10)
    model.border = { color: borderColor, widthEmu: Number.isFinite(w) && w > 0 ? w : 9525 }
  }

  // Theme accents: default series/wedge colors follow the file's theme, not a fixed palette
  if (theme) {
    const accents = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6']
      .map((k) => theme.colors?.[k])
      .filter((c): c is string => !!c)
    if (accents.length === 6) model.themePalette = accents
  }
  // Legacy 2007 <c:style>: styles arrange in 8 columns; columns 3-8 color every series
  // with a monochrome luminance ramp of accent1-6 (dark→light in plot order). Ramp
  // anchors measured against PowerPoint for Mac (style 12, 4 series).
  const styleVal = parseInt(doc['c:chartSpace']?.['c:style']?.['@_val'], 10)
  const styleCol = Number.isFinite(styleVal) ? (styleVal - 1) % 8 : -1
  if (styleCol >= 2 && model.themePalette && series.length && series.every((s) => !s.color)) {
    const base = model.themePalette[styleCol - 2]
    if (base) {
      const anchors = [0.77, 0.93, 1.44, 1.92]
      const lumAt = (p: number): number => {
        const x = p * (anchors.length - 1)
        const i = Math.min(Math.floor(x), anchors.length - 2)
        return anchors[i]! + (anchors[i + 1]! - anchors[i]!) * (x - i)
      }
      series.forEach((s, i) => {
        s.color = scaleLuminance(base, series.length === 1 ? 1 : lumAt(i / (series.length - 1)))
      })
    }
  }
  // chartSpace-level default text size (hundredths of a pt) and color
  const txP = doc['c:chartSpace']?.['c:txPr']?.['a:p']
  const txDefRPr = (Array.isArray(txP) ? txP[0] : txP)?.['a:pPr']?.['a:defRPr']
  const defSz = parseInt(txDefRPr?.['@_sz'], 10)
  if (Number.isFinite(defSz) && defSz > 0) model.defaultTextPt = defSz / 100
  const defColor = resolveColorNode(txDefRPr?.['a:solidFill'], theme)
  if (defColor) model.defaultTextColor = defColor
  // Office 2007 style table, bottom row (41-48): black chart area with white text
  // unless the part spells out its own chartSpace fill / text color
  if (styleVal >= 41 && styleVal <= 48) {
    const csSpPr = doc['c:chartSpace']?.['c:spPr']
    const explicitFill =
      csSpPr &&
      ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill'].some((k) => k in csSpPr)
    const dk1 = theme?.colors?.dk1 ?? '#000000'
    if (!explicitFill) model.bgFill = { type: 'solid', color: dk1 }
    // Plot area: dk1 lumMod 75% lumOff 25% (PowerPoint-measured #3F3F3F on a black chart area)
    if (!paFill && !paSpPr?.['a:noFill']) {
      const mods = { 'a:lumMod': { '@_val': '75000' }, 'a:lumOff': { '@_val': '25000' } }
      model.plotFill = { type: 'solid', color: applyColorMods(dk1, mods) }
    }
    if (!model.defaultTextColor) model.defaultTextColor = theme?.colors?.lt1 ?? '#FFFFFF'
  }

  // Title text: rich text, or the cached cell-linked string (c:tx/c:strRef)
  // each title paragraph is its own line (PowerPoint never reflows across them)
  const chartTitle =
    collectText(chart['c:title']?.['c:tx']?.['c:rich'], '\n') ||
    readStrPoints(chart['c:title']?.['c:tx'])[0]
  if (chart['c:title']?.['c:overlay']?.['@_val'] === '1') model.titleOverlay = true
  if (chartTitle) model.title = chartTitle
  // Auto title: a <c:title> with no c:tx at all (and autoTitleDeleted != 1) takes the
  // sole series name; with several series PowerPoint shows the literal "Chart Title"
  else if (
    chart['c:title'] &&
    !chart['c:title']?.['c:tx'] &&
    chart['c:autoTitleDeleted']?.['@_val'] !== '1'
  ) {
    model.title = (series.length === 1 && series[0]!.name) || 'Chart Title'
  }
  if (model.title) {
    const titP = chart['c:title']?.['c:txPr']?.['a:p']
    const titleSz = parseInt(
      (Array.isArray(titP) ? titP[0] : titP)?.['a:pPr']?.['a:defRPr']?.['@_sz'],
      10,
    )
    if (Number.isFinite(titleSz) && titleSz > 0) model.titlePt = titleSz / 100
    // Rich-text titles usually carry the styling on the first run, not on txPr
    const rich = chart['c:title']?.['c:tx']?.['c:rich']
    const p0 = Array.isArray(rich?.['a:p']) ? rich['a:p'][0] : rich?.['a:p']
    const r0 = Array.isArray(p0?.['a:r']) ? p0['a:r'][0] : p0?.['a:r']
    const titleRPr = r0?.['a:rPr'] ?? p0?.['a:pPr']?.['a:defRPr']
    if (!model.titlePt) {
      const runSz = parseInt(titleRPr?.['@_sz'] ?? p0?.['a:pPr']?.['a:defRPr']?.['@_sz'], 10)
      if (Number.isFinite(runSz) && runSz > 0) model.titlePt = runSz / 100
    }
    // Run rPr → paragraph defRPr → txPr defRPr, attribute by attribute: Office writes
    // `<a:rPr lang=…/>` on the runs and the weight/color on the paragraph default, and an
    // explicit b="0" there must reach the render layer (its default for titles is bold)
    const styleLayers = [
      r0?.['a:rPr'],
      p0?.['a:pPr']?.['a:defRPr'],
      (Array.isArray(titP) ? titP[0] : titP)?.['a:pPr']?.['a:defRPr'],
    ].filter(Boolean)
    const styleAttr = (k: string) => styleLayers.map((l) => l[k]).find((v) => v != null)
    const b = styleAttr('@_b')
    if (b != null) model.titleBold = b === '1'
    // A typed title whose paragraph has no a:pPr takes none of the chart's title defaults:
    // PowerPoint draws it regular, in Arial
    else if (p0 && typeof p0 === 'object' && p0['a:pPr'] == null) {
      model.titleBold = false
      if (!r0?.['a:rPr']?.['a:latin']) model.titleFontFamily = 'Arial'
    }
    if (styleAttr('@_i') === '1') model.titleItalic = true
    const c = resolveColorNode(styleAttr('a:solidFill'), theme)
    if (c) model.titleColor = c
    if (styleAttr('@_cap') === 'all') model.titleCaps = true
    const spc = letterSpacingPt(styleAttr('@_spc'))
    if (spc) model.titleSpcPt = spc
  }

  // Data labels: plot-level or any series-level c:dLbls (delete=1 counts as none)
  const dLblsInfo = (
    owner: any,
  ): {
    on: boolean
    pct: boolean
    valPct?: boolean
    ser?: boolean
    cat?: boolean
    val?: boolean
    pos?: 'inEnd' | 'ctr' | 'r'
    fmt?: string
    sizePt?: number
    bold?: boolean
    rotDeg?: number
    caps?: boolean
    spcPt?: number
  } => {
    const d = owner?.['c:dLbls']
    if (!d || typeof d !== 'object' || d['c:delete']?.['@_val'] === '1')
      return { on: false, pct: false }
    const showVal = d['c:showVal']?.['@_val'] === '1'
    const showPct = d['c:showPercent']?.['@_val'] === '1'
    const showSer = d['c:showSerName']?.['@_val'] === '1'
    const showCat = d['c:showCatName']?.['@_val'] === '1'
    const fmt = d['c:numFmt']?.['@_formatCode']
    const pos = labelPos(d)
    const dP = d['c:txPr']?.['a:p']
    const dRPr = (Array.isArray(dP) ? dP[0] : dP)?.['a:pPr']?.['a:defRPr']
    const dSz = parseInt(dRPr?.['@_sz'], 10)
    const dRot = parseInt(d['c:txPr']?.['a:bodyPr']?.['@_rot'], 10)
    const dSpc = letterSpacingPt(dRPr?.['@_spc'])
    return {
      on: showVal || showPct || showSer || showCat,
      pct: showPct && !showVal,
      valPct: showPct && showVal,
      ser: showSer,
      cat: showCat,
      val: showVal || showPct,
      ...(pos ? { pos } : {}),
      ...(typeof fmt === 'string' && fmt && fmt !== 'General' ? { fmt } : {}),
      ...(Number.isFinite(dSz) && dSz > 0 ? { sizePt: dSz / 100 } : {}),
      ...(dRPr?.['@_b'] === '1' ? { bold: true } : {}),
      ...(Number.isFinite(dRot) && dRot !== 0 && Math.abs(dRot) <= 5400000
        ? { rotDeg: dRot / 60000 }
        : {}),
      ...(dRPr?.['@_cap'] === 'all' ? { caps: true } : {}),
      ...(dSpc ? { spcPt: dSpc } : {}),
    }
  }
  // Series-level c:dLbls override the plot-level block (PowerPoint reads the series first)
  const dLblOwners: any[] = (
    cartesian.length > 1 ? seriesPlots.map((c) => c.plot) : [plot]
  ).flatMap((p) => [
    ...((Array.isArray(p['c:ser']) ? p['c:ser'] : p['c:ser'] ? [p['c:ser']] : []) as any[]),
    p,
  ])
  const dLblResults = dLblOwners.map(dLblsInfo)
  const latinOf = (txPr: any): string | undefined => {
    const p = txPr?.['a:p']
    const p0 = Array.isArray(p) ? p[0] : p
    const r = p0?.['a:r']
    const rPr = (Array.isArray(r) ? r[0] : r)?.['a:rPr']
    const face =
      rPr?.['a:latin']?.['@_typeface'] ?? p0?.['a:pPr']?.['a:defRPr']?.['a:latin']?.['@_typeface']
    return typeof face === 'string' && face ? resolveFontRef(face, theme) : undefined
  }
  const axisNodes = ['c:catAx', 'c:valAx', 'c:dateAx', 'c:serAx'].flatMap((k) => {
    const raw = plotArea[k]
    return Array.isArray(raw) ? raw : raw ? [raw] : []
  })
  // Tick labels size the plot, so the axis face outranks the title's when chartSpace names none
  const fontFamily =
    latinOf(doc['c:chartSpace']?.['c:txPr']) ??
    axisNodes.map((a) => latinOf(a?.['c:txPr'])).find(Boolean) ??
    latinOf(chart['c:legend']?.['c:txPr']) ??
    dLblOwners.map((o) => latinOf(o?.['c:dLbls']?.['c:txPr'])).find(Boolean) ??
    latinOf(chart['c:title']?.['c:tx']?.['c:rich']) ??
    latinOf(chart['c:title']?.['c:txPr'])
  if (fontFamily) model.fontFamily = fontFamily
  const found = dLblResults.find((r) => r.on)
  if (found) {
    model.dataLabels = true
    if (found.pct) model.dataLabelsPct = true
    if (found.valPct) model.dataLabelsValPct = true
    if (found.ser) model.dataLabelSerName = true
    if (found.cat) model.dataLabelCatName = true
    if (found.on && !found.val) model.dataLabelNoValue = true
    if (found.pos) model.dataLabelPos = found.pos
    const fmt = found.fmt ?? dLblResults.find((r) => r.fmt)?.fmt
    if (fmt) model.dataLabelFmt = fmt
    const sizePt = found.sizePt ?? dLblResults.find((r) => r.sizePt)?.sizePt
    if (sizePt) model.dataLabelPt = sizePt
    if (found.bold ?? dLblResults.some((r) => r.bold)) model.dataLabelBold = true
    const rotDeg = found.rotDeg ?? dLblResults.find((r) => r.rotDeg)?.rotDeg
    if (rotDeg) model.dataLabelRotDeg = rotDeg
    if (found.caps ?? dLblResults.some((r) => r.caps)) model.dataLabelCaps = true
    const spcPt = found.spcPt ?? dLblResults.find((r) => r.spcPt)?.spcPt
    if (spcPt) model.dataLabelSpcPt = spcPt
  }

  // Axes: scatter charts have dual value axes (x at the bottom axPos=b, y on the left); the x axis goes in the catAxis slot
  if (kind === 'scatter' && valAxes.length >= 2) {
    const xAxNode = valAxes.find((a) => a?.['c:axPos']?.['@_val'] === 'b') ?? valAxes[0]
    const yAxNode = valAxes.find((a) => a !== xAxNode) ?? valAxes[1]
    const xAx = parseAxis(xAxNode, theme)
    if (xAx) model.catAxis = xAx
    const yAx = parseAxis(yAxNode, theme)
    if (yAx) model.valAxis = yAx
  } else {
    // A combo chart (column + line secondary axis) has two axis pairs in plotArea:
    // the value axis is the left primary (axPos=l), the category axis is the
    // non-deleted one (c:delete≠1); the secondary system's hidden category axis is skipped
    const valAxNode = valAxes.find((a) => a?.['c:axPos']?.['@_val'] === 'l') ?? valAxes[0]
    const valAx = parseAxis(valAxNode, theme)
    if (valAx) model.valAxis = valAx
    // Secondary value axis (combo dual axes): min/max/style handed to the render layer to draw the right-side ticks
    if (secValAxNode) {
      const valAx2 = parseAxis(secValAxNode, theme)
      if (valAx2) model.valAxis2 = valAx2
    }
    // A date axis is a category axis with time semantics — same label/gridline model.
    // Both kinds may coexist (a deleted secondary catAx next to the primary dateAx):
    // pick the first non-deleted candidate across the two lists
    const toArr = (raw: any): any[] => (Array.isArray(raw) ? raw : raw ? [raw] : [])
    const catCands = [
      ...toArr(plotArea['c:catAx']).map((n) => ({ n, date: false })),
      ...toArr(plotArea['c:dateAx']).map((n) => ({ n, date: true })),
    ]
    const pick = catCands.find((c) => c.n?.['c:delete']?.['@_val'] !== '1') ?? catCands[0]
    const catAx = parseAxis(pick?.n, theme)
    if (catAx || pick?.date)
      model.catAxis = { ...(catAx ?? {}), ...(pick?.date ? { isDate: true } : {}) }
    // A date axis plots chronologically whatever the sheet order (PowerPoint: Jun..Jan
    // data on a maxMin date axis still reads Jun..Jan left to right, i.e. sorted then flipped)
    if (pick?.date && catSerials && !categoryGroups) sortByDate(model, catSerials)
  }
  // Source-linked data labels inherit the value axis's number format
  if (model.dataLabels && !model.dataLabelFmt && model.valAxis?.numFmt)
    model.dataLabelFmt = model.valAxis.numFmt

  const dTable = plotArea['c:dTable']
  if (dTable !== undefined && model.kind !== 'pie') model.dataTable = parseDataTable(dTable, theme)

  return model
}

/** c:dLblPos of a c:dLbls or c:dLbl, when it is one of the positions this app places */
function labelPos(node: any): 'inEnd' | 'ctr' | 'r' | undefined {
  const v = node?.['c:dLblPos']?.['@_val']
  return v === 'inEnd' || v === 'ctr' || v === 'r' ? v : undefined
}

function parseDataTable(node: any, theme?: Theme): ChartDataTable {
  const on = (k: string) => node?.[k]?.['@_val'] !== '0'
  const out: ChartDataTable = {
    showKeys: on('c:showKeys'),
    horzBorder: on('c:showHorzBorder'),
    vertBorder: on('c:showVertBorder'),
    outline: on('c:showOutline'),
  }
  const p = node?.['c:txPr']?.['a:p']
  const rPr = (Array.isArray(p) ? p[0] : p)?.['a:pPr']?.['a:defRPr']
  const sz = parseInt(rPr?.['@_sz'], 10)
  if (Number.isFinite(sz) && sz > 0) out.sizePt = sz / 100
  const tc = resolveColorNode(rPr?.['a:solidFill'], theme)
  if (tc) out.textColor = tc
  const lc = resolveColorNode(node?.['c:spPr']?.['a:ln']?.['a:solidFill'], theme)
  if (lc) out.lineColor = lc
  return out
}

/** a:rPr spc (1/100 pt) as pt; 0/absent → undefined */
function letterSpacingPt(raw: unknown): number | undefined {
  const v = parseInt(String(raw ?? ''), 10)
  return Number.isFinite(v) && v !== 0 ? v / 100 : undefined
}

/** Non-General c:formatCode of a value cache. */
function cacheFormatCode(node: any): string | undefined {
  const fmt = (node?.['c:numRef']?.['c:numCache'] ?? node?.['c:numLit'])?.['c:formatCode']
  const str = typeof fmt === 'string' ? fmt : fmt?.['#text'] != null ? String(fmt['#text']) : ''
  return str && str !== 'General' ? str : undefined
}

/** Numeric cache inside <c:val>/<c:cat>/<c:tx> → number[] (idx order kept, empty points null). */
function readNumPoints(node: any): Array<number | null> {
  const cache = node?.['c:numRef']?.['c:numCache'] ?? node?.['c:numLit']
  if (!cache) return []
  return readPoints(cache).map((v) => {
    if (v == null || v === '') return null
    const n = Number(v)
    return Number.isFinite(n) ? n : null
  })
}

/** String cache (strRef/strCache or the innermost lvl of multiLvlStrRef) → string[]. */
function readStrPoints(node: any, date1904 = false): string[] {
  const strCache = node?.['c:strRef']?.['c:strCache'] ?? node?.['c:strLit']
  if (strCache) return readPoints(strCache).map((v) => v ?? '')
  const lit = node?.['c:v']
  if (lit != null) return [typeof lit === 'string' ? lit : String(lit['#text'] ?? lit)]
  const multi = node?.['c:multiLvlStrRef']?.['c:multiLvlStrCache']
  if (multi) {
    const lvls: any[] = Array.isArray(multi['c:lvl'])
      ? multi['c:lvl']
      : multi['c:lvl']
        ? [multi['c:lvl']]
        : []
    // The innermost (first lvl) holds the leaf categories
    if (lvls.length) return readPoints(lvls[0]).map((v) => v ?? '')
  }
  const numCache = node?.['c:numRef']?.['c:numCache']
  if (numCache) {
    // Date categories: numeric serials + a date formatCode in the cache (PowerPoint
    // displays the formatted date, e.g. 37261 + m/d/yyyy → 1/5/2002)
    const fmt = numCache['c:formatCode']
    const fmtStr = typeof fmt === 'string' ? fmt : String(fmt?.['#text'] ?? '')
    const isDate = /[ymd]/i.test(fmtStr) && !/[#0?]/.test(fmtStr)
    return readPoints(numCache).map((v) => {
      if (v == null) return ''
      if (!isDate) return v
      const serial = parseFloat(v)
      return Number.isFinite(serial) ? formatDateSerial(serial, fmtStr, date1904) : v
    })
  }
  return []
}

/** Numeric date serials of a category cache (undefined unless every point is a dated number). */
function readDateSerials(node: any): number[] | undefined {
  const numCache = node?.['c:numRef']?.['c:numCache']
  if (!numCache) return undefined
  const fmt = numCache['c:formatCode']
  const fmtStr = typeof fmt === 'string' ? fmt : String(fmt?.['#text'] ?? '')
  if (!/[ymd]/i.test(fmtStr) || /[#0?]/.test(fmtStr)) return undefined
  const serials = readPoints(numCache).map((v) => (v == null ? NaN : parseFloat(v)))
  return serials.every((v) => Number.isFinite(v)) ? serials : undefined
}

/** Reorder categories and every per-point series array chronologically. */
function sortByDate(model: ChartModel, serials: number[]): void {
  const n = model.categories.length
  if (serials.length !== n) return
  const order = serials.map((_, i) => i).sort((a, b) => serials[a]! - serials[b]!)
  if (order.every((i, k) => i === k)) return
  // Indexed arrays follow the sheet point index; points beyond the categories keep their
  // slot. Per-point arrays are sparse, so trailing gaps are trimmed again.
  const permute = <T>(arr: T[]): T[] => [...order.map((i) => arr[i] as T), ...arr.slice(n)]
  const pick = <T>(arr: T[] | undefined): T[] | undefined => {
    if (!arr) return arr
    const out = permute(arr)
    let end = out.length
    while (end > 0 && out[end - 1] === undefined) end--
    return end ? out.slice(0, end) : undefined
  }
  model.categories = order.map((i) => model.categories[i]!)
  const newIdx = new Map(order.map((i, k) => [i, k]))
  for (const s of model.series) {
    s.values = permute(s.values).map((v) => v ?? null)
    if (s.pointLabels) s.pointLabels = permute(s.pointLabels)
    s.pointColors = pick(s.pointColors)
    s.pointFills = pick(s.pointFills)
    s.pointNoFill = pick(s.pointNoFill)
    s.pointLines = pick(s.pointLines)
    s.pointExplosionPct = pick(s.pointExplosionPct)
    if (s.dLblOverrides)
      s.dLblOverrides = s.dLblOverrides.map((d) => ({ ...d, idx: newIdx.get(d.idx) ?? d.idx }))
  }
}

function formatDateSerial(serial: number, fmt: string, date1904: boolean): string {
  const ms = (serial - (date1904 ? 24107 : 25569)) * 86400000
  const d = new Date(ms)
  const yyyy = d.getUTCFullYear()
  const mNum = d.getUTCMonth() + 1
  const dayNum = d.getUTCDate()
  const month = MONTH_NAMES[d.getUTCMonth()]!
  const weekday = WEEKDAY_NAMES[d.getUTCDay()]!
  // One pass over whole m / d runs, so the letters of an inserted name ("May",
  // "Monday") are never read again as tokens
  return fmt
    .replace(/\\/g, '')
    .replace(/yyyy/gi, String(yyyy))
    .replace(/yy/gi, String(yyyy % 100).padStart(2, '0'))
    .replace(/m+|d+/gi, (run: string, at: number, src: string) => {
      const n = run.length
      // a lone m / d inside a word (the M of AM/PM) is literal text
      const word = /[a-ce-ln-z]/i
      if (n === 1 && (word.test(src[at - 1] ?? '') || word.test(src[at + 1] ?? ''))) return run
      if (/^m/i.test(run)) {
        if (n === 1) return String(mNum)
        if (n === 2) return String(mNum).padStart(2, '0')
        if (n === 3) return month.slice(0, 3)
        return n === 5 ? month[0]! : month
      }
      if (n === 1) return String(dayNum)
      if (n === 2) return String(dayNum).padStart(2, '0')
      return n === 3 ? weekday.slice(0, 3) : weekday
    })
}

const MONTH_NAMES = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
]
const WEEKDAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']

/** c:pt list → value array ordered by idx. */
/** Largest point count honored: a hostile ptCount must not allocate the array. */
const MAX_CHART_POINTS = 1_048_576
/** Empty slots a chart's declared counts may add past their real points, in total.
 *  One series may still be padded to MAX_CHART_POINTS (a chart over a mostly empty
 *  range); 256 hostile series declaring a million each share this one budget. */
const MAX_TAIL_PADDING = MAX_CHART_POINTS
let tailPaddingLeft = MAX_TAIL_PADDING
/** Largest series count honored: bounds the series spreads and per-series work. */
const MAX_CHART_SERIES = 256

function readPoints(cache: any): Array<string | null> {
  const ptsRaw = cache?.['c:pt']
  const pts: any[] = Array.isArray(ptsRaw) ? ptsRaw : ptsRaw ? [ptsRaw] : []
  const count = cache?.['c:ptCount']?.['@_val']
  // Allocation follows the data, not the declaration alone: the declared count
  // may only pad past the real points while the chart-wide budget lasts.
  const declaredRaw = count != null ? parseInt(count, 10) : pts.length
  const declared = Number.isFinite(declaredRaw) ? Math.max(0, declaredRaw) : pts.length
  const maxIdx = pts.reduce(
    (m: number, pt: any) => Math.max(m, parseInt(pt?.['@_idx'], 10) || 0),
    -1,
  )
  const n = Math.min(Math.max(declared, maxIdx + 1), maxIdx + 1 + tailPaddingLeft, MAX_CHART_POINTS)
  tailPaddingLeft -= Math.max(0, n - (maxIdx + 1))
  const out: Array<string | null> = new Array(n).fill(null)
  for (const pt of pts) {
    const idx = parseInt(pt['@_idx'], 10) || 0
    // A sparse hostile idx would grow the array without bound: ignore
    // out-of-range entries instead.
    if (idx < 0 || idx >= n) continue
    const v = pt['c:v']
    out[idx] = typeof v === 'string' ? v : v != null ? String(v['#text'] ?? v) : null
  }
  return out
}

/** Series main color: line-family series read the ln stroke first; bars/pies read the
 *  solidFill first (their ln is a segment outline, e.g. black borders around bars). */
function serColor(ser: any, theme: Theme | undefined, preferLine: boolean): string | undefined {
  const spPr = ser['c:spPr']
  if (!spPr) return undefined
  const lnColor = resolveColorNode(spPr['a:ln']?.['a:solidFill'], theme)
  const fillColor = resolveColorNode(spPr['a:solidFill'], theme)
  return preferLine ? (lnColor ?? fillColor) : (fillColor ?? lnColor)
}

/** c:dLbls / c:dLbl spPr: solid label-box fill and outline colors; an explicit a:noFill
 *  is null (a point clearing the series box), absent = inherit. */
function labelBox(spPr: any, theme?: Theme): { fill?: string | null; border?: string | null } {
  if (!spPr || typeof spPr !== 'object') return {}
  const out: { fill?: string | null; border?: string | null } = {}
  // empty elements parse as '' — test for presence, not truthiness
  if ('a:noFill' in spPr) out.fill = null
  else {
    const fill = resolveColorNode(spPr['a:solidFill'], theme)
    if (fill) out.fill = fill
  }
  const ln = spPr['a:ln']
  if (ln && typeof ln === 'object') {
    if ('a:noFill' in ln) out.border = null
    else {
      const border = resolveColorNode(ln['a:solidFill'], theme)
      if (border) out.border = border
    }
  }
  return out
}

function parseAxis(ax: any, theme?: Theme): ChartAxisStyle | undefined {
  if (!ax || typeof ax !== 'object') return undefined
  const out: ChartAxisStyle = {}
  if (ax['c:delete']?.['@_val'] === '1') out.hidden = true
  const scaling = ax['c:scaling']
  // Corrupt axis bounds (c:min val="Infinity") would poison chart scale math:
  // assign only finite values, else the axis auto-scales.
  const min = Number(scaling?.['c:min']?.['@_val'])
  if (scaling?.['c:min']?.['@_val'] != null && Number.isFinite(min)) out.min = min
  const max = Number(scaling?.['c:max']?.['@_val'])
  if (scaling?.['c:max']?.['@_val'] != null && Number.isFinite(max)) out.max = max
  if (scaling?.['c:orientation']?.['@_val'] === 'maxMin') out.reversed = true
  const logBase = Number(scaling?.['c:logBase']?.['@_val'])
  if (Number.isFinite(logBase) && logBase >= 2 && logBase <= 1000) out.logBase = logBase
  const crosses = ax['c:crosses']?.['@_val']
  if (crosses === 'autoZero' || crosses === 'min' || crosses === 'max') out.crosses = crosses
  const tickLblPos = ax['c:tickLblPos']?.['@_val']
  if (tickLblPos === 'none') out.tickLblHidden = true
  else if (tickLblPos === 'low' || tickLblPos === 'high') out.tickLblPos = tickLblPos
  const defRPr =
    ax['c:txPr']?.['a:p']?.[0]?.['a:pPr']?.['a:defRPr'] ??
    ax['c:txPr']?.['a:p']?.['a:pPr']?.['a:defRPr']
  if (defRPr) {
    const c = resolveColorNode(defRPr['a:solidFill'], theme)
    if (c) out.labelColor = c
    // sz="auto" parses to NaN, and a NaN labelSizePt beats the render default
    const axSz = parseInt(defRPr['@_sz'], 10)
    if (Number.isFinite(axSz) && axSz > 0) out.labelSizePt = axSz / 100
    if (defRPr['@_b'] === '1') out.labelBold = true
    if (defRPr['@_cap'] === 'all') out.labelCaps = true
    const spc = letterSpacingPt(defRPr['@_spc'])
    if (spc) out.labelSpcPt = spc
    // INT_MIN baseline sentinel (Aspose-written): PowerPoint reserves the label space
    // but renders nothing there
    if (defRPr['@_baseline'] === '-2147483648') out.tickLblGarbage = true
  }
  // rot outside +-90 deg (e.g. Office's auto marker -60000000) is not an explicit rotation
  const rot = parseInt(ax['c:txPr']?.['a:bodyPr']?.['@_rot'], 10)
  if (Number.isFinite(rot) && rot !== 0 && Math.abs(rot) <= 5400000) out.labelRotDeg = rot / 60000
  const numFmt = ax['c:numFmt']?.['@_formatCode']
  if (typeof numFmt === 'string' && numFmt && numFmt !== 'General') out.numFmt = numFmt
  const lineColor = resolveColorNode(ax['c:spPr']?.['a:ln']?.['a:solidFill'], theme)
  if (lineColor) out.lineColor = lineColor
  const axLn = ax['c:spPr']?.['a:ln']
  if (axLn && typeof axLn === 'object' && 'a:noFill' in axLn) out.lineHidden = true
  const tick = ax['c:majorTickMark']?.['@_val']
  if (tick === 'out' || tick === 'cross') out.majorTickOut = true
  // A self-closing <c:majorGridlines/> (no spPr) parses to an empty string; still counts as having gridlines
  const grid = ax['c:majorGridlines']
  if (grid !== undefined) {
    const ln = typeof grid === 'object' ? grid['c:spPr']?.['a:ln'] : undefined
    const gc = resolveColorNode(ln?.['a:solidFill'], theme)
    out.gridColor = gc ?? '#E6E6E6'
    if (!gc) out.gridColorAuto = true
    const dash = ln?.['a:prstDash']?.['@_val']
    if (dash && dash !== 'solid') {
      out.gridDash = true
      out.gridDashVal = String(dash)
    }
    const w = parseInt(ln?.['@_w'], 10)
    if (Number.isFinite(w) && w > 0) out.gridWidthEmu = w
  }
  const minor = ax['c:minorGridlines']
  if (minor !== undefined) {
    const ln = typeof minor === 'object' ? minor['c:spPr']?.['a:ln'] : undefined
    const gc = resolveColorNode(ln?.['a:solidFill'], theme)
    if (gc) {
      out.minorGridColor = gc
      const w = parseInt(ln?.['@_w'], 10)
      if (Number.isFinite(w) && w > 0) out.minorGridWidthEmu = w
    } else {
      out.minorGridAuto = true
    }
  }
  const majorUnit = Number(ax['c:majorUnit']?.['@_val'])
  if (Number.isFinite(majorUnit) && majorUnit > 0) out.majorUnit = majorUnit
  const minorUnit = Number(ax['c:minorUnit']?.['@_val'])
  if (Number.isFinite(minorUnit) && minorUnit > 0) out.minorUnit = minorUnit
  const lblSkip = parseInt(ax['c:tickLblSkip']?.['@_val'], 10)
  if (Number.isFinite(lblSkip) && lblSkip > 1) out.tickLblSkip = lblSkip
  const markSkip = parseInt(ax['c:tickMarkSkip']?.['@_val'], 10)
  if (Number.isFinite(markSkip) && markSkip > 1) out.tickMarkSkip = markSkip
  // Axis title (all a:t inside c:title/c:tx/c:rich concatenated)
  // rich text, else a cell-linked strRef cache; a <c:title> with no c:tx at all shows
  // PowerPoint's "Axis Title" placeholder
  const titleNode = ax['c:title']
  const title =
    collectText(titleNode?.['c:tx']?.['c:rich']) ??
    readStrPoints(titleNode?.['c:tx'])[0] ??
    (titleNode && !titleNode['c:tx'] ? 'Axis Title' : undefined)
  if (title) {
    out.title = title
    if (titleNode?.['c:overlay']?.['@_val'] === '1') out.titleOverlay = true
    const tp0raw = titleNode?.['c:tx']?.['c:rich']?.['a:p']
    const tp0 = Array.isArray(tp0raw) ? tp0raw[0] : tp0raw
    const tr0 = Array.isArray(tp0?.['a:r']) ? tp0['a:r'][0] : tp0?.['a:r']
    const txp = titleNode?.['c:txPr']?.['a:p']
    const rPr =
      tr0?.['a:rPr'] ??
      tp0?.['a:pPr']?.['a:defRPr'] ??
      (Array.isArray(txp) ? txp[0] : txp)?.['a:pPr']?.['a:defRPr']
    if (rPr) {
      const sz = parseInt(rPr['@_sz'], 10)
      if (Number.isFinite(sz) && sz > 0) out.titleSizePt = sz / 100
      if (rPr['@_b'] === '1') out.titleBold = true
      if (rPr['@_i'] === '1') out.titleItalic = true
      const c = resolveColorNode(rPr['a:solidFill'], theme)
      if (c) out.titleColor = c
    }
  }
  return Object.keys(out).length ? out : undefined
}

/** Collect all a:t inside a rich text node. */
function collectText(rich: any, paraSep = ''): string | undefined {
  if (!rich) return undefined
  const paras: any[] = Array.isArray(rich['a:p']) ? rich['a:p'] : rich['a:p'] ? [rich['a:p']] : []
  const paraTexts: string[] = []
  for (const p of paras) {
    const runs: any[] = Array.isArray(p['a:r']) ? p['a:r'] : p['a:r'] ? [p['a:r']] : []
    const parts: string[] = []
    for (const r of runs) {
      const t = r['a:t']
      parts.push(typeof t === 'string' ? t : String(t?.['#text'] ?? ''))
    }
    paraTexts.push(parts.join(''))
  }
  const s = paraTexts.join(paraSep)
  return s.trim() ? s : undefined
}
