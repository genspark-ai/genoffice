import * as numfmt from 'numfmt'

import { columnLabel, parseAddress, parseRange, type RangeBounds } from './cell-address'

/// Chart visual built from a data range. Structurally a subset of the shared
/// WorkbookVisualObject so both the demo snapshot and the lazy edit journal
/// can hold it (arrays stay mutable for that assignability).
export interface SheetVisualAnchor {
  fromRow: number
  fromColumn: number
  fromRowOffset: number
  fromColumnOffset: number
  toRow: number
  toColumn: number
  toRowOffset: number
  toColumnOffset: number
}

export type ChartSeriesState = ChartSeriesVisualState

export interface SheetVisual {
  id: string
  sheetId: string
  kind: 'chart'
  anchor: SheetVisualAnchor
  chart: ChartVisualState
}

export type ChartGridValue = string | number | boolean | null | undefined

/// Full chart shape shared by the demo snapshot, the lazy journal, and the
/// renderer's WorkbookVisualObject.chart (structurally identical).
export interface ChartSeriesVisualState {
  name: string
  /// `c:tx` cell reference when the name carries no cached text.
  nameRef?: string | undefined
  categories: string[]
  values: number[]
  /// Blank value-cache slots (`values` holds 0 there); the chart-level
  /// dispBlanksAs decides whether they plot as gaps, zeros, or bridges.
  blanks?: number[] | undefined
  numberFormat?: string | undefined
  /// numCache formatCode of the category (or scatter X) data.
  categoryFormat?: string | undefined
  color?: string | undefined
  trendline?: string | undefined
  valuesRef?: string | undefined
  categoriesRef?: string | undefined
  pointColors?: { index: number; color: string }[] | undefined
  /// Pie: `c:ser/c:explosion`, % of radius every slice moves outward.
  explosionPct?: number | undefined
  /// Pie: per-slice `c:dPt/c:explosion` overrides.
  pointExplosions?: { index: number; pct: number }[] | undefined
  /// spPr/a:ln color; "none" = explicit no line.
  lineColor?: string | undefined
  /// spPr/a:ln/@w in CSS px (EMU / 12700 pt · 96/72).
  lineWidth?: number | undefined
  smooth?: boolean | undefined
  /// c:marker symbol; "none" hides scatter/line markers.
  marker?: string | undefined
  /// First outer multiLvlStrCache level; start/end index the compacted
  /// `categories` (end exclusive).
  categoryGroups?: { label: string; start: number; end: number }[] | undefined
  /// Parent plot group (barChart, lineChart, ...); combo charts draw each
  /// series with its own group's type.
  plot?: string | undefined
  /// Combo Select Data: this series rides the secondary axis pair. Only the
  /// edit pipeline sets it; a reloaded file infers the axis from the group.
  secondaryAxis?: boolean | undefined
}

/// One plot axis keyed by its side (b/t → x, l/r → y).
export interface ChartAxisInfoState {
  title?: string | undefined
  min?: number | undefined
  max?: number | undefined
  majorUnit?: number | undefined
  numFmt?: string | undefined
  majorGridlines: boolean
  /// c:delete — scales its series but is not drawn.
  hidden: boolean
  /// c:scaling/c:orientation val="maxMin".
  reversed: boolean
  /// c:axPos side the axis is drawn on.
  position?: 'l' | 'r' | 't' | 'b' | undefined
  /// Tick label / axis title font sizes in points (c:txPr defRPr sz).
  labelSize?: number | undefined
  labelColor?: string | undefined
  titleSize?: number | undefined
  titleColor?: string | undefined
  /// c:dispUnits divisor; ticks display divided by it.
  displayUnit?: number | undefined
  /// c:dispUnitsLbl text, only when the file draws the label.
  displayUnitLabel?: string | undefined
}

export interface ChartVisualState {
  chartTypes: string[]
  barDirection?: string | undefined
  title: string
  series: ChartSeriesVisualState[]
  legend?: 'none' | 'right' | 'bottom' | 'top' | 'left' | undefined
  axisTitles?:
    { category?: string | null | undefined; value?: string | null | undefined } | undefined
  /// 'category-value-percent' is read-only (all three show* flags on).
  dataLabels?:
    'none' | 'value' | 'percent' | 'category-percent' | 'category-value-percent' | undefined
  dataLabelPosition?: 'center' | 'inside-end' | 'outside-end' | undefined
  dataLabelFormat?: string | undefined
  grouping?: 'clustered' | 'stacked' | 'percentStacked' | 'standard' | undefined
  /// Value-axis major gridlines; absent on pie/doughnut.
  gridlines?: boolean | undefined
  /// Explicit value-axis bounds (`c:scaling`); absent keys mean auto.
  valueAxis?: { min?: number | undefined; max?: number | undefined } | undefined
  /// `c:numFmt` on the category/date axis.
  categoryAxisFormat?: string | undefined
  /// Bar family `c:gapWidth` (percent of one bar width between categories).
  gapWidthPct?: number | undefined
  /// Doughnut `c:holeSize`.
  holeSizePct?: number | undefined
  xAxis?: ChartAxisInfoState | undefined
  yAxis?: ChartAxisInfoState | undefined
  /// Second left/right value axis (combo charts).
  secondaryYAxis?: ChartAxisInfoState | undefined
  /// c:scatterStyle — whether scatter points connect with lines.
  scatterStyle?: string | undefined
  /// Plot-level c:lineChart/c:marker flag; per-series symbols refine it.
  lineMarkers?: boolean | undefined
  /// `c:dispBlanksAs` — how blank cells plot (OOXML defaults to zero).
  dispBlanksAs?: 'gap' | 'zero' | 'span' | undefined
  /// c:title/c:txPr//a:defRPr shorthand.
  titleStyle?: ChartTextStyleState | undefined
  /// c:dLbls/c:txPr//a:defRPr shorthand.
  dataLabelStyle?: ChartTextStyleState | undefined
  /// c:chartSpace/c:spPr fill behind the whole chart (flat color).
  chartAreaFill?: string | undefined
  /// c:plotArea/c:spPr fill behind the plot rectangle (flat color).
  plotAreaFill?: string | undefined
}

export interface ChartTextStyleState {
  size?: number | undefined
  bold?: boolean | undefined
  color?: string | undefined
}

/// Numeric category labels (date serials, percents) render through their
/// source number format instead of the raw number.
export function formatCategoryLabel(raw: string, format: string | undefined): string {
  if (format === undefined || format === 'General' || raw.trim() === '') return raw
  const value = Number(raw)
  if (!Number.isFinite(value)) return raw
  try {
    return numfmt.format(format, value, { throws: false })
  } catch {
    return raw
  }
}

/// The axis-level `c:numFmt` wins over the first series' numCache formatCode
/// (Excel applies sourceLinked="0" axis formats over the cached ones).
export function chartCategoryFormat(
  chart: Pick<ChartVisualState, 'categoryAxisFormat' | 'series'>,
): string | undefined {
  const axis = chart.categoryAxisFormat
  if (axis !== undefined && axis !== 'General') return axis
  const series = chart.series[0]?.categoryFormat
  return series !== undefined && series !== 'General' ? series : undefined
}

export interface ScatterAxis {
  min: number
  max: number
  ticks: number[]
}

/// Excel-like auto scale for a scatter axis: explicit `c:scaling`
/// bounds win; otherwise 0 (below-zero data pushes further down) up to a
/// nice-step ceiling. Ticks are 5 evenly spaced values.
export function scatterAxisBounds(
  values: readonly number[],
  explicit?: { min?: number | undefined; max?: number | undefined; majorUnit?: number | undefined },
): ScatterAxis {
  const finite = values.filter((value) => Number.isFinite(value))
  const dataMin = finite.length > 0 ? finite.reduce((min, value) => (value < min ? value : min)) : 0
  const dataMax = finite.length > 0 ? finite.reduce((max, value) => (value > max ? value : max)) : 1
  const min = explicit?.min ?? (dataMin >= 0 ? 0 : -niceCeiling(-dataMin))
  let max = explicit?.max ?? (dataMax <= 0 ? 0 : niceCeiling(dataMax))
  if (!(max > min)) max = min + 1
  const ticks = explicit?.majorUnit
    ? unitTicks(min, max, explicit.majorUnit)
    : [0, 0.25, 0.5, 0.75, 1].map((fraction) => min + fraction * (max - min))
  return { min, max, ticks }
}

/// Excel-like value-axis scale. Explicit bounds/unit win. Excel's auto max
/// leaves ~5% headroom above the data: with bumped = span · 1.05, the unit
/// is the smallest 1/2/5×10^n giving at most 10 intervals of bumped, and
/// max = min + unit · ceil(bumped / unit). Calibrated on Excel-rendered
/// refs: 18 → 20 step 2, 148 → 160 step 20, 877 → 1000 step 100, 1000 →
/// 1200 step 200, 289753.76 → 350000 step 50000 (real-run1 + prod corpora).
///
/// `dataMin` is the series minimum, and it is the LAST parameter on purpose:
/// `explicit` already sits in second position at every call site, so
/// inserting a second positional would reinterpret the `c:scaling` object
/// as a minimum. Non-negative data (the default 0) takes the original
/// 0-based scale untouched.
export function valueAxisScale(
  dataMax: number,
  explicit?: { min?: number | undefined; max?: number | undefined; majorUnit?: number | undefined },
  dataMin = 0,
): { min: number; max: number; ticks: number[] } {
  // A caller with no values at all passes Infinity/NaN; treat it as the
  // non-negative default rather than scaling to -Infinity. Folding dataMax in
  // keeps the invariant that the axis always contains the data it was given:
  // a bare valueAxisScale(-100) can only be scaled by a negative floor.
  const finiteMax = Number.isFinite(dataMax) ? dataMax : 0
  const floor = Math.min(Number.isFinite(dataMin) ? dataMin : 0, finiteMax)
  // Below-zero data gets the same 5% headroom under its floor that the
  // maximum gets above (Excel: -100 -> -120, -500 -> -600).
  const autoMin =
    floor >= 0
      ? 0
      : explicit?.majorUnit
        ? -Math.ceil((-floor * 1.05) / explicit.majorUnit) * explicit.majorUnit
        : -niceCeiling(-floor * 1.05)
  const min = explicit?.min ?? autoMin
  // Data that never rises above zero tops out AT zero, not above it: Excel
  // shows no headroom over a zero baseline, and a bar/column needs that
  // baseline inside the plot to have something to stand on.
  const zeroTop = explicit?.max === undefined && finiteMax <= 0
  const target = explicit?.max ?? (zeroTop ? 0 : Math.max(finiteMax, min))
  const span = target - min
  // Flat data (all zeros, or one repeated negative value): Excel scales
  // 0..1 in 0.2 steps.
  if (!(span > 0)) {
    return { min, max: min + 1, ticks: unitTicks(min, min + 1, 0.2) }
  }
  const bumped = explicit?.max === undefined && !zeroTop ? span * 1.05 : span
  const unit = explicit?.majorUnit ?? autoAxisUnit(bumped)
  const max = explicit?.max ?? min + Math.ceil(bumped / unit - 1e-9) * unit
  return { min, max: max > min ? max : min + unit, ticks: unitTicks(min, max, unit) }
}

function autoAxisUnit(span: number): number {
  let exponent = Math.floor(Math.log10(span)) - 1
  for (let guard = 0; guard < 6; guard += 1) {
    for (const base of [1, 2, 5]) {
      const unit = base * 10 ** exponent
      // Excel allows up to 10 intervals (877 bumps to 920.85 → unit 100 /
      // max 1000; 1000 bumps to 1050 → 11 intervals reject 100, unit 200).
      if (span / unit <= 10 + 1e-9) return unit
    }
    exponent += 1
  }
  return 10 ** Math.ceil(Math.log10(span))
}

/// Ceiling for `unitTicks`; far above any axis a reader can draw, and only
/// reachable when a c:majorUnit is finer than float noise.
const MAX_AXIS_TICKS = 10_000

function unitTicks(min: number, max: number, unit: number): number[] {
  // A zero or non-finite unit has no tick count at all: min + index · 0
  // never advances, so fall back to the bounds pair instead of looping.
  if (!Number.isFinite(unit) || !(unit > 0)) return [min, max]
  const ticks: number[] = []
  // Walk exactly the ticks min..max imply, rather than a fixed number of
  // iterations: a fine c:majorUnit (0.1 over 0..10) needs 101 of them, and a
  // fixed cap left the axis short of its own data. MAX_AXIS_TICKS only stops
  // a unit so fine that the implied count is effectively unbounded.
  const count = Math.min(Math.floor((max - min) / unit + 1e-6) + 1, MAX_AXIS_TICKS)
  for (let index = 0; index < count; index += 1) {
    const tick = min + index * unit
    if (tick > max + unit * 1e-6) break
    ticks.push(Number(tick.toPrecision(12)))
  }
  return ticks.length >= 2 ? ticks : [min, max]
}

/// Smallest 1/2/2.5/5×10^n step whose multiple covers `value` within 9
/// intervals — Excel-ish: 0.152 → 0.16, 0.449 → 0.45, 7 → 7, 130 → 140.
function niceCeiling(value: number): number {
  let exponent = Math.floor(Math.log10(value)) - 1
  for (let guard = 0; guard < 8; guard += 1) {
    for (const base of [1, 2, 2.5, 5]) {
      const step = base * 10 ** exponent
      const intervals = Math.ceil(value / step - 1e-9)
      if (intervals <= 9) return intervals * step
    }
    exponent += 1
  }
  return value
}

/// Excel inserts charts with value labels off; opened single-series
/// bar/column charts upgrade to labelled by default (product decision —
/// diverges from source-file fidelity until the user removes the labels).
export function withDefaultBarLabels(chart: ChartVisualState): ChartVisualState {
  const upgradable =
    chart.chartTypes.length === 1 &&
    chart.chartTypes[0] === 'barChart' &&
    chart.series.length === 1 &&
    chart.grouping !== 'stacked' &&
    chart.grouping !== 'percentStacked' &&
    // Only when the file carries no dLbls at all — an explicit
    // showVal="0" must stay off (fidelity beats the product default).
    chart.dataLabels === undefined
  return upgradable ? { ...chart, dataLabels: 'value' } : chart
}

/// Mirrors WorkbookChartEdit sans chartPath, so charts that only live in
/// memory (demo snapshot, session adds) take the same edits as file charts.
export interface ChartStateEdit {
  title?: string | undefined
  chartType?: 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | undefined
  seriesColors?: Record<string, string> | undefined
  pointColors?: Record<string, Record<string, string>> | undefined
  legend?: ChartVisualState['legend']
  dataLabels?: ChartVisualState['dataLabels']
  dataLabelPosition?: ChartVisualState['dataLabelPosition']
  dataLabelFormat?: ChartVisualState['dataLabelFormat']
  axisTitles?: ChartVisualState['axisTitles']
  /// Bar/line/area stacking; 'clustered' means side-by-side.
  grouping?: 'clustered' | 'stacked' | 'percentStacked' | undefined
  gridlines?: boolean | undefined
  /// null resets that bound to auto.
  valueAxis?: { min?: number | null | undefined; max?: number | null | undefined } | undefined
  gapWidthPct?: number | undefined
  holeSizePct?: number | undefined
  /// Pie whole-ring explosion (series 0).
  explosionPct?: number | undefined
  /// Pie per-slice explosion overrides (series 0), point index → %.
  pointExplosions?: Record<string, number> | undefined
  series?:
    | {
        index: number
        name?: string | undefined
        values?: number[] | undefined
        categories?: string[] | undefined
        valuesRef?: string | undefined
        categoriesRef?: string | undefined
      }[]
    | undefined
  /// Full series replacement (Select Data dialog / switch row-column):
  /// every existing series drops, these become the chart's series.
  seriesSet?:
    | {
        name: string
        values: number[]
        categories?: string[] | undefined
        valuesRef?: string | undefined
        categoriesRef?: string | undefined
        color?: string | undefined
        /// Combo Select Data: plot group the series joins. A fully-tagged
        /// set re-derives the chart's plot groups (a single family collapses
        /// the combo into a plain chart).
        plot?: ComboPlotFamily | undefined
        /// Combo Select Data: the series rides the secondary axis pair.
        secondaryAxis?: boolean | undefined
      }[]
    | undefined
}

/// Plot families a combo series replacement can group into (the suite's
/// combo model is bars + lines, mirroring Insert Chart).
export type ComboPlotFamily = 'barChart' | 'lineChart'

/// Document order the save pipeline writes combo plot groups in.
const COMBO_PLOT_ORDER: readonly ComboPlotFamily[] = ['barChart', 'lineChart']

/// Cap a chart series/category label at Excel's 255 UTF-16 units without
/// splitting a trailing surrogate pair (an emoji would otherwise become U+FFFD).
function cutLabelUnits(text: string, end: number): number {
  if (end <= 0 || end >= text.length) return end
  const high = text.charCodeAt(end - 1)
  const low = text.charCodeAt(end)
  if (high < 0xd800 || high > 0xdbff || low < 0xdc00 || low > 0xdfff) return end
  return end - 1
}

/// Switch Row/Column: cache-based transpose — old series names become the
/// categories, each old category becomes a series (cell references cannot
/// survive a transpose). Null when there are no categories to pivot on.
export function transposeChartSeries(
  series: readonly ChartSeriesVisualState[],
  seriesLabel: (n: number) => string,
): NonNullable<ChartStateEdit['seriesSet']> | null {
  const seriesNames = series.map((entry, index) => entry.name || seriesLabel(index + 1))
  const categories = series[0]?.categories ?? []
  if (categories.length === 0) return null
  return categories.slice(0, 24).map((category, index) => {
    const label = category || seriesLabel(index + 1)
    return {
      name: label.slice(0, cutLabelUnits(label, 255)),
      values: series.map((entry) => entry.values[index] ?? 0),
      categories: seriesNames,
    }
  })
}

/// Combo tagging for a full series replacement that carries no plot tags
/// (Switch Row/Column): clustered columns on the primary axes, the last
/// series a line on the secondary axis — Insert Chart's combo shape, so a
/// transposed combo stays a combo instead of degrading to all-bars.
export function comboSeriesSetDefaults(
  entries: NonNullable<ChartStateEdit['seriesSet']>,
): NonNullable<ChartStateEdit['seriesSet']> {
  return entries.map((entry, index) => {
    const line = entries.length >= 2 && index === entries.length - 1
    return {
      ...entry,
      plot: (line ? 'lineChart' : 'barChart') as ComboPlotFamily,
      secondaryAxis: line,
    }
  })
}

/// Chart families whose plot-level data labels the save pipeline can write
/// (mirrors xlsx-chart setDataLabels).
const LABELABLE_PLOTS = new Set(['barChart', 'lineChart', 'areaChart', 'pieChart', 'doughnutChart'])

export function chartSupportsDataLabels(chartTypes: readonly string[]): boolean {
  return chartTypes.some((type) => LABELABLE_PLOTS.has(type))
}

/// Single-plot families whose series set the save pipeline can replace
/// (mirrors xlsx-chart replaceSeries).
const SERIES_REPLACEABLE_PLOTS = new Set([
  'barChart',
  'lineChart',
  'areaChart',
  'pieChart',
  'doughnutChart',
  'radarChart',
  'scatterChart',
])

/// The multi-group combos the save pipeline can rebuild: exactly a bar and a
/// line group, the suite's Insert Chart combo shape. Richer Excel combos
/// (three families, scatter groups, 3D) fail closed.
export function isComboChartTypes(chartTypes: readonly string[]): boolean {
  return (
    chartTypes.length === 2 && chartTypes.includes('barChart') && chartTypes.includes('lineChart')
  )
}

export function chartSupportsSeriesReplace(chartTypes: readonly string[]): boolean {
  if (chartTypes.length === 1) return SERIES_REPLACEABLE_PLOTS.has(chartTypes[0] ?? '')
  return isComboChartTypes(chartTypes)
}

export const CHART_EDIT_TYPES: Record<
  string,
  Pick<ChartVisualState, 'chartTypes' | 'barDirection'>
> = {
  column: { chartTypes: ['barChart'], barDirection: 'col' },
  bar: { chartTypes: ['barChart'], barDirection: 'bar' },
  line: { chartTypes: ['lineChart'] },
  area: { chartTypes: ['areaChart'] },
  pie: { chartTypes: ['pieChart'] },
  doughnut: { chartTypes: ['doughnutChart'] },
}

function mergePointColors(
  existing: { index: number; color: string }[] | undefined,
  patch: Record<string, string> | undefined,
): { index: number; color: string }[] | undefined {
  if (!patch) return existing
  const byIndex = new Map((existing ?? []).map((point) => [point.index, point.color]))
  for (const [key, color] of Object.entries(patch)) byIndex.set(Number(key), color)
  return [...byIndex].map(([index, color]) => ({ index, color })).sort((a, b) => a.index - b.index)
}

function mergePointExplosions(
  existing: { index: number; pct: number }[] | undefined,
  patch: Record<string, number> | undefined,
): { index: number; pct: number }[] | undefined {
  if (!patch) return existing
  const byIndex = new Map((existing ?? []).map((point) => [point.index, point.pct]))
  for (const [key, pct] of Object.entries(patch)) byIndex.set(Number(key), pct)
  return [...byIndex].map(([index, pct]) => ({ index, pct })).sort((a, b) => a.index - b.index)
}

/// min/max: number sets the bound, null resets to auto, absent keeps.
function mergeValueAxis(
  existing: ChartVisualState['valueAxis'],
  patch: ChartStateEdit['valueAxis'],
): ChartVisualState['valueAxis'] {
  if (!patch) return existing
  const merged: { min?: number; max?: number } = {}
  const min = patch.min === undefined ? existing?.min : patch.min
  const max = patch.max === undefined ? existing?.max : patch.max
  if (typeof min === 'number') merged.min = min
  if (typeof max === 'number') merged.max = max
  return Object.keys(merged).length === 0 ? undefined : merged
}

/// Applies an edit over a chart state (immutably). Both the on-screen
/// preview of pending file-chart edits and the baked edits of in-memory
/// charts run through here, so they cannot drift apart.
export function applyChartStateEdit(
  chart: ChartVisualState,
  edit: ChartStateEdit | undefined,
): ChartVisualState {
  if (!edit) return chart
  const typeOverride: Partial<Pick<ChartVisualState, 'chartTypes' | 'barDirection'>> =
    edit.chartType === undefined ? {} : (CHART_EDIT_TYPES[edit.chartType] ?? {})
  // 'clustered' is a bar-only token; line/area spell it 'standard'.
  const effectiveTypes = typeOverride.chartTypes ?? chart.chartTypes
  const grouping =
    edit.grouping === 'clustered' && !effectiveTypes.includes('barChart')
      ? 'standard'
      : edit.grouping
  const fallbackCategories = chart.series[0]?.categories ?? []
  // A fully-tagged series set re-derives the plot groups: mixed families
  // stay a combo, a single family collapses it into a plain chart.
  const taggedPlots = edit.seriesSet?.map((entry) => entry.plot)
  const derivedTypes =
    taggedPlots !== undefined && taggedPlots.every((plot) => plot !== undefined)
      ? COMBO_PLOT_ORDER.filter((family) => taggedPlots.includes(family))
      : undefined
  // A full replacement drops every existing series (and their per-point
  // styling — matching the save-side rewrite).
  const baseSeries: ChartSeriesVisualState[] = edit.seriesSet
    ? edit.seriesSet.map((entry) => ({
        name: entry.name,
        categories: entry.categories ?? fallbackCategories.slice(0, entry.values.length),
        values: entry.values,
        ...(entry.valuesRef === undefined ? {} : { valuesRef: entry.valuesRef }),
        ...(entry.categoriesRef === undefined ? {} : { categoriesRef: entry.categoriesRef }),
        ...(entry.color === undefined ? {} : { color: entry.color }),
        ...(entry.plot === undefined ? {} : { plot: entry.plot }),
        ...(entry.secondaryAxis === undefined ? {} : { secondaryAxis: entry.secondaryAxis }),
      }))
    : chart.series
  const valueAxis = mergeValueAxis(chart.valueAxis, edit.valueAxis)
  return {
    ...chart,
    ...(derivedTypes === undefined ? {} : { chartTypes: derivedTypes }),
    ...(edit.title === undefined ? {} : { title: edit.title }),
    ...(edit.legend === undefined ? {} : { legend: edit.legend }),
    ...(edit.dataLabels === undefined ? {} : { dataLabels: edit.dataLabels }),
    ...(edit.dataLabelPosition === undefined ? {} : { dataLabelPosition: edit.dataLabelPosition }),
    ...(edit.dataLabelFormat === undefined ? {} : { dataLabelFormat: edit.dataLabelFormat }),
    ...(edit.axisTitles === undefined
      ? {}
      : { axisTitles: { ...chart.axisTitles, ...edit.axisTitles } }),
    ...(grouping === undefined ? {} : { grouping }),
    ...(edit.gridlines === undefined ? {} : { gridlines: edit.gridlines }),
    ...(edit.valueAxis === undefined ? {} : { valueAxis }),
    ...(edit.gapWidthPct === undefined ? {} : { gapWidthPct: edit.gapWidthPct }),
    ...(edit.holeSizePct === undefined ? {} : { holeSizePct: edit.holeSizePct }),
    ...typeOverride,
    series: baseSeries.map((series, index) => {
      const color = edit.seriesColors?.[String(index)]
      const pointColors = mergePointColors(series.pointColors, edit.pointColors?.[String(index)])
      const pointExplosions =
        index === 0
          ? mergePointExplosions(series.pointExplosions, edit.pointExplosions)
          : series.pointExplosions
      const data = edit.series?.find((entry) => entry.index === index)
      return {
        ...series,
        // A type conversion lands on one plot group — stale combo tags
        // (which group the series used to ride) must not survive it.
        ...(typeOverride.chartTypes === undefined
          ? {}
          : { plot: undefined, secondaryAxis: undefined }),
        ...(color === undefined ? {} : { color }),
        ...(pointColors === undefined ? {} : { pointColors }),
        ...(pointExplosions === undefined ? {} : { pointExplosions }),
        ...(index === 0 && edit.explosionPct !== undefined
          ? { explosionPct: edit.explosionPct }
          : {}),
        ...(data?.name === undefined ? {} : { name: data.name }),
        // New values are dense numbers — stale blank markers must not
        // survive them.
        ...(data?.values === undefined ? {} : { values: data.values, blanks: undefined }),
        // Replacing the categories orphans the parsed outer-level spans.
        ...(data?.categories === undefined
          ? {}
          : { categories: data.categories, categoryGroups: undefined }),
        ...(data?.valuesRef === undefined ? {} : { valuesRef: data.valuesRef }),
        ...(data?.categoriesRef === undefined ? {} : { categoriesRef: data.categoriesRef }),
      }
    }),
  }
}

export interface ParsedChartData {
  /// Series run along rows (selection at least as wide as tall, Excel's
  /// default). In that orientation hasHeaderRow refers to the first
  /// COLUMN (series names), hasCategoryColumn to the first ROW, and each
  /// series' `column` is its row offset within the selection.
  readonly byRow: boolean
  readonly hasHeaderRow: boolean
  readonly hasCategoryColumn: boolean
  readonly categories: string[]
  /// Offset within the selection along the series axis (for range refs).
  readonly series: { name: string; values: number[]; column: number }[]
  /// The label column's own offset within the selection, when named columns
  /// placed it somewhere other than the conventional first column. Unset for
  /// detected layouts, which always label the first column.
  readonly categoryColumnOffset?: number
}

const MAX_CHART_ROWS = 500
const MAX_CHART_SERIES = 12

/// First row with non-numeric labels → header row; first column mostly
/// non-numeric → category column; every other column becomes a series.
/// Excel's default orientation puts the series along the shorter dimension:
/// a selection at least as wide as it is tall charts each ROW as a series.
/// Transposing up front lets the column-wise logic serve both.
export function chartDataFromValues(
  source: readonly (readonly ChartGridValue[])[],
  options?: {
    /// Scatter: the first data vector is the X axis even when numeric,
    /// so it must become the category vector instead of a Y series.
    numericCategoryColumn?: boolean
  },
): ParsedChartData | null {
  const sourceFirstRow = source[0]
  if (!sourceFirstRow || sourceFirstRow.length === 0) return null
  const byRow = sourceFirstRow.length > 1 && source.length <= sourceFirstRow.length
  const grid = byRow
    ? sourceFirstRow.map((_, column) => source.map((row) => row[column] ?? null))
    : source
  const firstRow = grid[0]
  if (!firstRow || firstRow.length === 0) return null
  const isBlank = (v: unknown): boolean => v === null || v === undefined || v === ''
  const isNumeric = (v: unknown): boolean =>
    typeof v === 'number' ||
    (typeof v === 'string' && v.trim() !== '' && Number.isFinite(Number(v)))
  const toNumber = (v: unknown): number =>
    typeof v === 'number' ? v : isNumeric(v) ? Number(String(v).trim()) : 0
  const width = firstRow.length
  // A header row is signalled by non-numeric labels, or by the cross-tab
  // fingerprint Excel also uses: blank corner cell with filled cells across
  // the rest of the first row (numeric headers — years, months — are data
  // otherwise).
  const hasLabelHeader =
    grid.length > 1 &&
    firstRow.some((v, i) => (width === 1 || i > 0) && !isBlank(v) && !isNumeric(v))
  const hasCrossTabHeader =
    grid.length > 1 &&
    width > 1 &&
    isBlank(firstRow[0]) &&
    firstRow.every((v, i) => i === 0 || !isBlank(v))
  const hasHeaderRow = hasLabelHeader || hasCrossTabHeader
  const body = (hasHeaderRow ? grid.slice(1) : grid).slice(0, MAX_CHART_ROWS)
  if (body.length === 0) return null
  // The blank-corner fingerprint marks the first column as the category axis
  // even when its labels are numeric (years down the side).
  const hasCategoryColumn =
    width > 1 &&
    (hasCrossTabHeader ||
      body.some((row) => !isBlank(row[0]) && !isNumeric(row[0])) ||
      (options?.numericCategoryColumn === true && body.some((row) => isNumeric(row[0]))))
  const categories = body.map((row, i) =>
    hasCategoryColumn ? String(row[0] ?? '') : String(i + 1),
  )
  const series: ParsedChartData['series'] = []
  for (let column = hasCategoryColumn ? 1 : 0; column < width; column++) {
    if (!body.some((row) => isNumeric(row[column]))) continue
    const header = hasHeaderRow ? firstRow[column] : null
    series.push({
      name: isBlank(header) ? `Series ${series.length + 1}` : String(header),
      values: body.map((row) => toNumber(row[column])),
      column,
    })
    if (series.length >= MAX_CHART_SERIES) break
  }
  // A mixed first column (labels plus numbers) gets claimed as the category
  // axis; when every other column is text that claim starves the chart even
  // though Excel still plots the numbers — chart it as the value series.
  if (series.length === 0 && hasCategoryColumn && body.some((row) => isNumeric(row[0]))) {
    const header = hasHeaderRow ? firstRow[0] : null
    return {
      byRow,
      hasHeaderRow,
      hasCategoryColumn: false,
      categories: body.map((_, i) => String(i + 1)),
      series: [
        {
          name: isBlank(header) ? 'Series 1' : String(header),
          values: body.map((row) => toNumber(row[0])),
          column: 0,
        },
      ],
    }
  }
  return series.length > 0 ? { byRow, hasHeaderRow, hasCategoryColumn, categories, series } : null
}

/// The 2000-cell gate shared by the visual builder, the demo workbook and the
/// sheets plan. With `columns` only those columns are charted — first the labels,
/// then the series — so the cells between them are never read. Counting the whole
/// rectangle refused a wide table whose first and last columns are charted even
/// when far fewer than 2000 cells are used; count the named columns over the
/// range's rows instead, and keep the rectangle count for the detected layout.
export function chartCellLimitError(
  bounds: RangeBounds,
  columns?: readonly string[] | undefined,
): string | null {
  const rows = bounds.endRow - bounds.startRow + 1
  const cells = columns ? columns.length * rows : rows * (bounds.endColumn - bounds.startColumn + 1)
  return cells > 2000
    ? columns
      ? 'add_chart columns cover more than 2000 cells.'
      : 'add_chart dataRange covers more than 2000 cells.'
    : null
}

/// Named-columns chart data (genoffice#2528): the caller knows the table's shape and
/// names the columns of the dataRange to chart — first the labels, then one
/// series each. Nothing is detected: the first row is the header, every named
/// column after the first is one series (so a table no taller than it is wide
/// still charts per column), and a named column with no numbers is refused
/// rather than silently skipped (with none left the detected layout would
/// chart the labels as the values, the exact guess naming columns avoids).
export function chartDataFromColumns(
  source: readonly (readonly ChartGridValue[])[],
  columns: readonly string[],
  bounds: { startColumn: number; endColumn: number },
): ParsedChartData {
  if (columns.length < 2) {
    throw new Error('add_chart columns needs a label column and at least one series column.')
  }
  const offsets = columns.map((letter) => {
    const address = parseAddress(`${letter.toUpperCase()}1`)
    const offset = address.column - bounds.startColumn
    if (offset < 0 || bounds.startColumn + offset > bounds.endColumn) {
      throw new Error(`add_chart column ${letter.toUpperCase()} lies outside the dataRange.`)
    }
    return offset
  })
  const label = offsets[0]!
  if (new Set(offsets).size !== offsets.length) {
    throw new Error('add_chart columns must name distinct columns of the dataRange.')
  }
  const firstRow = source[0]
  if (!firstRow || firstRow.length === 0) {
    throw new Error('The chart dataRange needs at least one numeric column.')
  }
  const isNumeric = (v: ChartGridValue): boolean =>
    typeof v === 'number' ||
    (typeof v === 'string' && v.trim() !== '' && Number.isFinite(Number(v)))
  const toNumber = (v: ChartGridValue): number =>
    typeof v === 'number' ? v : isNumeric(v) ? Number(String(v).trim()) : 0
  const body = source.slice(1, MAX_CHART_ROWS + 1)
  if (body.length === 0) {
    throw new Error('The chart dataRange needs at least one numeric column.')
  }
  const series: ParsedChartData['series'] = []
  for (let at = 1; at < offsets.length; at++) {
    const offset = offsets[at]!
    if (!body.some((row) => isNumeric(row[offset]))) {
      throw new Error(`add_chart column ${columns[at]!.toUpperCase()} has no numbers to chart.`)
    }
    const header = firstRow[offset]
    series.push({
      name:
        header === null || header === undefined || header === ''
          ? `Series ${series.length + 1}`
          : String(header),
      values: body.map((row) => toNumber(row[offset])),
      column: offset,
    })
    if (series.length >= MAX_CHART_SERIES) break
  }
  return {
    byRow: false,
    hasHeaderRow: true,
    hasCategoryColumn: true,
    categoryColumnOffset: label,
    categories: body.map((row) => String(row[label] ?? '')),
    series,
  }
}

/// `'Sheet Name'!$B$2:$B$13` (chart `c:f` style) → sheet name + plain range.
/// A range is a cell, a cell range, a whole-column range (`$A:$A`) or a
/// whole-row range (`$1:$1`), the shapes Excel writes into `c:f`. Case
/// is accepted because parseAddress downstream is case-strict, so the range is
/// normalised here. A defined name names no sheet and stays null: rewriting
/// one would need the defined-names table, not a sheet rename.
export function splitSheetRef(ref: string): { sheetName: string; range: string } | null {
  const match =
    /^'?((?:[^'!]|'')+?)'?!(\$?[A-Z]{1,3}\$?[0-9]+(?::\$?[A-Z]{1,3}\$?[0-9]+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[0-9]+:\$?[0-9]+)$/i.exec(
      ref.trim(),
    )
  if (!match?.[1] || !match[2]) return null
  return {
    sheetName: match[1].replace(/''/g, "'"),
    range: match[2].toUpperCase().replace(/\$/g, ''),
  }
}

/// Rewrites the sheet-name qualifier of a chart `c:f` reference, keeping the
/// raw range text (with its $ anchors) untouched.
export function renameRefSheet(ref: string, oldName: string, newName: string): string {
  const split = splitSheetRef(ref)
  if (!split || split.sheetName !== oldName) return ref
  return `'${newName.replace(/'/g, "''")}'!${ref.slice(ref.indexOf('!') + 1)}`
}

export interface CellBounds {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/// Does a chart series reference overlap an edited area on that sheet?
/// Drives the live chart↔data sync.
export function refIntersects(ref: string, sheetName: string, bounds: CellBounds): boolean {
  const split = splitSheetRef(ref)
  if (!split || split.sheetName !== sheetName) return false
  try {
    const area = parseRange(split.range)
    return (
      area.startRow <= bounds.endRow &&
      bounds.startRow <= area.endRow &&
      area.startColumn <= bounds.endColumn &&
      bounds.startColumn <= area.endColumn
    )
  } catch {
    return false
  }
}

/// Absolute A1 ref over one column, rows in 0-based coordinates.
function a1RangeRef(sheetName: string, column: number, fromRow: number, toRow: number): string {
  const col = columnLabel(column)
  const name = sheetName.replace(/'/g, "''")
  return `'${name}'!$${col}$${fromRow + 1}:$${col}$${toRow + 1}`
}

/// Absolute A1 ref over one row, columns in 0-based coordinates.
function a1RowRangeRef(
  sheetName: string,
  row: number,
  fromColumn: number,
  toColumn: number,
): string {
  const name = sheetName.replace(/'/g, "''")
  return `'${name}'!$${columnLabel(fromColumn)}$${row + 1}:$${columnLabel(toColumn)}$${row + 1}`
}

export interface BuildChartVisualInput {
  readonly id: string
  readonly sheetId: string
  readonly sheetName: string
  readonly chartType:
    'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'radar' | 'combo'
  readonly dataRange: string
  readonly title?: string | undefined
  readonly anchorCell?: string | undefined
  /// Columns of the dataRange to chart, first the labels then one series each
  /// (genoffice#2528). With them nothing is detected: the first row is the header and
  /// each named column is one series. Unset keeps the detected layout.
  readonly columns?: readonly string[] | undefined
  readonly values: readonly (readonly ChartGridValue[])[]
}

const CHART_KIND_TO_TYPES: Record<BuildChartVisualInput['chartType'], string[]> = {
  column: ['barChart'],
  bar: ['barChart'],
  line: ['lineChart'],
  area: ['areaChart'],
  pie: ['pieChart'],
  doughnut: ['doughnutChart'],
  scatter: ['scatterChart'],
  radar: ['radarChart'],
  // Bar+line combo: series carry no plot tag here, so the renderer draws the
  // last series as a line (degrades to pure bars with a single series).
  combo: ['barChart', 'lineChart'],
}

/// Shared AI add_chart assembly (demo adapter + lazy visual pipeline): header
/// and category column are detected from the data, matching the ribbon's
/// Insert Chart. The default anchor sits two columns right of the data.
export function buildChartVisual(input: BuildChartVisualInput): SheetVisual {
  const bounds = parseRange(input.dataRange)
  const limit = chartCellLimitError(bounds, input.columns)
  if (limit) throw new Error(limit)
  const parsed = input.columns
    ? chartDataFromColumns(input.values, input.columns, bounds)
    : chartDataFromValues(input.values)
  if (!parsed) throw new Error('The chart dataRange needs at least one numeric column.')
  const anchorBase = input.anchorCell === undefined ? null : parseAddress(input.anchorCell)
  const anchor: SheetVisualAnchor =
    anchorBase === null
      ? {
          fromRow: bounds.startRow,
          fromColumn: bounds.endColumn + 2,
          fromRowOffset: 0,
          fromColumnOffset: 0,
          toRow: bounds.startRow + 15,
          toColumn: bounds.endColumn + 9,
          toRowOffset: 0,
          toColumnOffset: 0,
        }
      : {
          fromRow: anchorBase.row,
          fromColumn: anchorBase.column,
          fromRowOffset: 0,
          fromColumnOffset: 0,
          toRow: anchorBase.row + 15,
          toColumn: anchorBase.column + 7,
          toRowOffset: 0,
          toColumnOffset: 0,
        }
  const dataStartRow = bounds.startRow + (parsed.hasHeaderRow && !parsed.byRow ? 1 : 0)
  // by-row orientation: series names come from the first column, categories
  // from the first row
  const dataStartColumn = bounds.startColumn + (parsed.hasHeaderRow && parsed.byRow ? 1 : 0)
  return {
    id: input.id,
    sheetId: input.sheetId,
    kind: 'chart',
    anchor,
    chart: {
      chartTypes: [...CHART_KIND_TO_TYPES[input.chartType]],
      ...(input.chartType === 'column' || input.chartType === 'bar' || input.chartType === 'combo'
        ? {
            barDirection: input.chartType === 'bar' ? 'bar' : 'col',
            // Newly created bar/column charts label every bar by default
            // (file charts keep whatever the source workbook configured).
            ...(input.chartType === 'combo' ? {} : { dataLabels: 'value' as const }),
          }
        : {}),
      title:
        input.title ??
        (parsed.series.length === 1 && parsed.series[0] ? parsed.series[0].name : 'Chart Title'),
      series: parsed.series.map((series) => ({
        name: series.name,
        categories: parsed.categories,
        values: series.values,
        ...(parsed.byRow
          ? {
              valuesRef: a1RowRangeRef(
                input.sheetName,
                bounds.startRow + series.column,
                dataStartColumn,
                bounds.endColumn,
              ),
              ...(parsed.hasCategoryColumn
                ? {
                    categoriesRef: a1RowRangeRef(
                      input.sheetName,
                      bounds.startRow,
                      dataStartColumn,
                      bounds.endColumn,
                    ),
                  }
                : {}),
            }
          : {
              valuesRef: a1RangeRef(
                input.sheetName,
                series.column + bounds.startColumn,
                dataStartRow,
                bounds.endRow,
              ),
              ...(parsed.hasCategoryColumn
                ? {
                    categoriesRef: a1RangeRef(
                      input.sheetName,
                      (parsed.categoryColumnOffset ?? 0) + bounds.startColumn,
                      dataStartRow,
                      bounds.endRow,
                    ),
                  }
                : {}),
            }),
      })),
    },
  }
}
