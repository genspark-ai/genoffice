import type { ChartModel } from './chart'
import type { ChartLabelSpec } from './chart-insert'

type LineSubKind = '' | 'Markers' | 'NoMarkers'
export type ScatterSubKind =
  | 'scatter'
  | 'scatterMarkers'
  | 'scatterSmoothMarkers'
  | 'scatterSmooth'
  | 'scatterStraightMarkers'
  | 'scatterStraight'
export type ComboSubKind = 'comboBarLine' | 'comboBarLinePrimary' | 'comboBarLineSecondary'

/** stacked areas with clustered columns over them and no other type: PowerPoint's Stacked Area - Clustered Column */
export const isAreaColumnCombo = (model: ChartModel): boolean =>
  model.kind === 'bar' &&
  model.barDir !== 'bar' &&
  (model.grouping ?? 'clustered') === 'clustered' &&
  model.areaGrouping === 'stacked' &&
  model.series.some((s) => s.plotKind === 'area') &&
  model.series.every((s) => !s.plotKind || s.plotKind === 'area' || s.plotKind === 'bar')

/**
 * A line chart none of whose series marks its points is one of PowerPoint's plain Line
 * kinds; one whose series name their marker is a "with Markers" kind. Markers that only
 * the plot switches on are the older `line`, which a rebuild keeps as it is.
 */
export const lineSubKind = (model: ChartModel): LineSubKind => {
  const marked = model.series.filter((s) => s.marker)
  if (!marked.length) return 'NoMarkers'
  return marked.some((s) => s.markerAuto) ? '' : 'Markers'
}

/**
 * Which of PowerPoint's scatter entries a model is, from what its series draw: a line or
 * not, markers or not, smoothed or not. Markers alone with a smoothed line switched off
 * is still the plain Scatter.
 */
export function scatterSubKind(model: ChartModel): ScatterSubKind {
  const style = model.scatterStyle ?? 'lineMarker'
  const styleLine = style.startsWith('line') || style.startsWith('smooth')
  const styleMarker = style !== 'line' && style !== 'smooth' && style !== 'none'
  const line = styleLine && model.series.some((s) => !s.noLine)
  const markers = model.series.some((s) => s.marker ?? styleMarker)
  const smooth = style.startsWith('smooth') || model.series.some((s) => s.smooth)
  if (!line) return 'scatterMarkers'
  if (smooth) return markers ? 'scatterSmoothMarkers' : 'scatterSmooth'
  if (!markers) return 'scatterStraight'
  // the older `scatter` leaves its markers to the style
  return model.series.some((s) => s.marker) ? 'scatterStraightMarkers' : 'scatter'
}

/**
 * A column and line combo keeps its line on the columns' axes or on a secondary pair. A
 * marked line on a secondary pair is the older `comboBarLine`.
 */
export function comboSubKind(model: ChartModel): ComboSubKind {
  const lines = model.series.filter((s) => s.plotKind === 'line')
  if (!lines.some((s) => s.secondaryAxis)) return 'comboBarLinePrimary'
  return lines.some((s) => s.marker) ? 'comboBarLine' : 'comboBarLineSecondary'
}

// labels set on single points leave the chart-wide flag off
export const chartHasLabels = (model: ChartModel): boolean =>
  !!model.dataLabels || model.series.some((s) => s.dataLabels)

/**
 * What a chart's labels are, as a rebuild writes them again: on every point, on the last
 * series alone, or on the last point of each series; undefined for the plain values.
 */
export function chartLabelSpec(model: ChartModel): ChartLabelSpec | undefined {
  if (!chartHasLabels(model)) return undefined
  const shown = model.series.filter((s) => s.dataLabels)
  const last = (s: (typeof model.series)[number]) =>
    s.dLblOnlyPoints
      ? s.dLblOverrides?.filter((o) => !o.hidden && o.idx === s.values.length - 1)
      : undefined
  const points = model.series.map(last)
  const first = points[0]?.[0]
  if (
    first &&
    points.every((p, i) => p?.length === 1 && model.series[i]!.dLblOverrides!.length === 1)
  )
    return {
      on: 'lastPoint',
      ...(first.val ? { value: true } : {}),
      ...(first.ser ? { seriesName: true } : {}),
      ...(first.cat ? { categoryName: true } : {}),
      ...(first.pct ? { percent: true } : {}),
      ...(first.pos ? { pos: first.pos } : {}),
    }
  const lastSeries =
    model.series.length > 1 && shown.length === 1 && shown[0] === model.series.at(-1)
  const percent = !!model.dataLabelsPct || !!model.dataLabelsValPct
  const value = !model.dataLabelNoValue && !model.dataLabelsPct
  const spec: ChartLabelSpec = {
    on: lastSeries ? 'lastSeries' : 'all',
    ...(value ? { value } : {}),
    ...(model.dataLabelSerName ? { seriesName: true } : {}),
    ...(model.dataLabelCatName ? { categoryName: true } : {}),
    ...(percent ? { percent } : {}),
    ...(model.dataLabelPos ? { pos: model.dataLabelPos } : {}),
  }
  const plain = spec.on === 'all' && Object.keys(spec).length === 2 && spec.value
  return plain ? undefined : spec
}
