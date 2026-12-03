/** Surface charts are drawn; bars and pie wedges carry pick targets; the stock close tick is drawn only on charts this app wrote. */
import { describe, expect, it } from 'vitest'
import type { ChartModel } from '@genoffice/pptx-engine'
import { buildChartNode } from '../src/build-chart'
import { HeuristicMetrics } from '../src/metrics'
import { makeViewport } from '../src/coords'

const vp = makeViewport({ cx: 12192000, cy: 6858000 }, 1280)
const metrics = new HeuristicMetrics()
const box = {
  x: 100,
  y: 100,
  w: 600,
  h: 400,
  centerX: 400,
  centerY: 300,
  rotationDeg: 0,
  flipH: false,
  flipV: false,
}
const build = (model: ChartModel) => buildChartNode('r', 'el', model, box, vp, metrics)

const GRID: Pick<ChartModel, 'categories' | 'series'> = {
  categories: ['Category 1', 'Category 2', 'Category 3', 'Category 4'],
  series: [
    { name: 'Series 1', values: [4.3, 2.5, 3.5, 4.5] },
    { name: 'Series 2', values: [2.4, 4.4, 1.8, 2.8] },
    { name: 'Series 3', values: [2, 2, 3, 5] },
  ],
}
const surface = (threeD: boolean, wireframe: boolean): ChartModel => ({
  kind: 'surface',
  ...GRID,
  legendPos: 'r',
  surface: { threeD, wireframe, rotX: threeD ? 15 : 90, rotY: threeD ? 20 : 0 },
})

describe('surface charts', () => {
  it('fills the sheet band by band and lists the bands in the legend', () => {
    const node = build(surface(true, false))!
    expect(node.type).toBe('chart')
    const filled = node.paths!.filter((p) => p.fill !== 'transparent')
    expect(filled.length).toBeGreaterThan(20)
    // values run from 1.8 to 5: the bands 1-2 to 4-5 are on the sheet, 0-1 is not
    expect(new Set(filled.map((p) => p.fill)).size).toBe(4)
    const texts = node.labels.map((l) => l.text)
    expect(texts).toEqual(expect.arrayContaining(['0-1', '1-2', '2-3', '3-4', '4-5']))
    expect(texts).toEqual(expect.arrayContaining(['Category 1', 'Series 3', '5']))
    expect(node.swatches).toHaveLength(5)
    for (const p of node.paths!) expect(p.d).not.toContain('NaN')
  })

  it('draws a wireframe as lines only', () => {
    for (const threeD of [true, false]) {
      const node = build(surface(threeD, true))!
      expect(node.paths!.length).toBeGreaterThan(5)
      expect(node.paths!.every((p) => p.fill === 'transparent' && !!p.stroke)).toBe(true)
    }
  })

  it('lays the view from above over the whole plot rectangle', () => {
    const node = build(surface(false, false))!
    const plot = node.plotRect!
    const xs = node
      .paths!.flatMap((p) => [...p.d.matchAll(/[ML] (-?[\d.]+) (-?[\d.]+)/g)])
      .map((m) => Number(m[1]))
    expect(Math.min(...xs)).toBeCloseTo(plot.x, 1)
    expect(Math.max(...xs)).toBeCloseTo(plot.x + plot.w, 1)
    // no value axis: the values are read from the legend
    expect(node.labels.map((l) => l.text)).not.toContain('5')
  })

  it('needs two series and two categories', () => {
    const one = surface(true, false)
    one.series = [one.series[0]!]
    expect(build(one)).toBeNull()
  })
})

describe('pick targets', () => {
  const bars: ChartModel = { kind: 'bar', barDir: 'col', ...GRID }

  it('a clustered column chart has one per bar, on the bar', () => {
    const node = build(bars)!
    expect(node.picks).toHaveLength(12)
    node.picks!.forEach((pick, i) => {
      const bar = node.bars[i]!
      expect(pick).toMatchObject({ x: bar.x, y: bar.y, w: bar.w, h: bar.h })
    })
    expect(node.picks!.slice(0, 5).map((p) => [p.row, p.pt])).toEqual([
      [0, 0],
      [0, 1],
      [0, 2],
      [0, 3],
      [1, 0],
    ])
  })

  it('stacked columns and horizontal bars have them too, and a title moves them with the bars', () => {
    for (const model of [
      { ...bars, grouping: 'stacked' },
      { ...bars, barDir: 'bar' },
      { ...bars, barDir: 'bar', grouping: 'stacked' },
      { ...bars, title: 'Sales' },
    ] as ChartModel[]) {
      const node = build(model)!
      expect(node.picks).toHaveLength(node.bars.length)
      for (const pick of node.picks!)
        expect(
          node.bars.some((b) => 'y' in pick && b.x === pick.x && b.y === pick.y && b.h === pick.h),
        ).toBe(true)
    }
  })

  it('a pie has one per wedge', () => {
    const node = build({
      kind: 'pie',
      categories: ['a', 'b', 'c'],
      series: [{ values: [1, 2, 3] }],
    })!
    expect(node.picks).toHaveLength(3)
    node.picks!.forEach((pick, i) => {
      const wedge = node.wedges![i]!
      expect(pick).toMatchObject({
        row: 0,
        pt: i,
        cx: wedge.cx,
        cy: wedge.cy,
        startDeg: wedge.startDeg,
        sweepDeg: wedge.sweepDeg,
      })
    })
  })

  it('a line chart is picked by its lines and points, for a series fill only', () => {
    const picks = build({ kind: 'line', ...GRID })!.picks!
    expect(picks.length).toBeGreaterThan(0)
    expect(picks.every((p) => p.fill === 'series' && ('tol' in p || 'px' in p))).toBe(true)
  })
})

describe('stock close mark', () => {
  const stock = (appWritten: boolean, dash: boolean): ChartModel => ({
    kind: 'line',
    categories: ['d1', 'd2', 'd3'],
    legendPos: 'b',
    stock: { hiLowLines: true, upDownBars: false, ...(appWritten ? { appWritten } : {}) },
    series: [
      { name: 'High', values: [55, 57, 57], fromStock: true, marker: false },
      { name: 'Low', values: [11, 12, 13], fromStock: true, marker: false },
      {
        name: 'Close',
        values: [32, 35, 34],
        fromStock: true,
        marker: true,
        ...(dash ? { markerDash: true } : {}),
      },
    ],
  })

  it('is a tick to the right of the high-low line, with the tick as its legend key', () => {
    const plain = build(stock(true, false))!
    const ticked = build(stock(true, true))!
    // three round close marks and the legend's become three ticks and a short key line
    expect(plain.markers.length - ticked.markers.length).toBe(4)
    expect(ticked.polylines.length - plain.polylines.length).toBe(4)
    const ticks = ticked.polylines.filter(
      (p) => p.points.length === 4 && p.points[1] === p.points[3],
    )
    expect(ticks.length).toBeGreaterThanOrEqual(4)
  })

  it('a chart from another application is drawn as before', () => {
    expect(build(stock(false, true))).toEqual(build(stock(false, false)))
  })
})
