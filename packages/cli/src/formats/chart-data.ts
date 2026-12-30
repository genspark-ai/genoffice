/** Points per series a read shows without `--full`. */
export const CHART_PREVIEW_POINTS = 24

/** A chart's data as `docs read` and `slides read` report it; the positions are the ones a chart edit counts. */
export interface ChartData {
  kind: string
  title?: string
  categories: string[]
  series: ChartSeriesData[]
  /** points in the longest list, set when the lists were cut to the preview; `--full` returns them all */
  points?: number
  truncated?: true
}

export interface ChartSeriesData {
  name?: string
  /** null = the point is empty in the file */
  values: (number | null)[]
  /** scatter and bubble charts: x of each point */
  x?: (number | null)[]
  /** bubble charts: size of each point */
  sizes?: (number | null)[]
}

/** what the Word and PowerPoint chart models have in common */
interface ChartSource {
  kind: string
  title?: string
  categories: string[]
  series: Array<{
    name?: string
    values: (number | null)[]
    xValues?: (number | null)[]
    sizes?: (number | null)[]
    bubbleSizes?: (number | null)[]
  }>
}

export function chartData(chart: ChartSource, full: boolean): ChartData {
  const lists = chart.series.flatMap((s) => [s.values, s.xValues, s.sizes ?? s.bubbleSizes])
  const points = Math.max(chart.categories.length, ...lists.map((list) => list?.length ?? 0))
  const cut = !full && points > CHART_PREVIEW_POINTS
  const shown = <T>(list: T[]): T[] => (cut ? list.slice(0, CHART_PREVIEW_POINTS) : list)
  return {
    kind: chart.kind,
    ...(chart.title ? { title: chart.title } : {}),
    categories: shown(chart.categories),
    series: chart.series.map((s) => {
      const sizes = s.sizes ?? s.bubbleSizes
      return {
        ...(s.name ? { name: s.name } : {}),
        values: shown(s.values),
        ...(s.xValues?.length ? { x: shown(s.xValues) } : {}),
        ...(sizes?.length ? { sizes: shown(sizes) } : {}),
      }
    }),
    ...(cut ? { points, truncated: true as const } : {}),
  }
}
