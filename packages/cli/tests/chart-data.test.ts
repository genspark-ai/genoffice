import { describe, expect, it } from 'vitest'
import { chartData, CHART_PREVIEW_POINTS } from '../src/formats/chart-data'

describe('chartData', () => {
  it('cuts every list of a long chart and says so', () => {
    const long = Array.from({ length: 30 }, (_, i) => i)
    const chart = {
      kind: 'bubble',
      categories: [],
      series: [{ values: [1, 2, 3], xValues: long, sizes: long }],
    }
    const { points, truncated, series } = chartData(chart, false)
    expect({ points, truncated }).toEqual({ points: 30, truncated: true })
    expect(series[0].values).toEqual([1, 2, 3])
    expect(series[0].x).toHaveLength(CHART_PREVIEW_POINTS)
    expect(series[0].sizes).toHaveLength(CHART_PREVIEW_POINTS)
    expect(chartData(chart, true).series[0].sizes).toHaveLength(30)
  })
})
