/** The column-like and tiled kinds of the 2014 chart extension: their statistics and where their marks go. */
import { describe, it, expect } from 'vitest'
import type { ChartModel } from '@genoffice/pptx-engine'
import {
  boxStats,
  buildChartNode,
  histogramBins,
  paretoColumns,
  squarify,
} from '../src/build-chart'
import { HeuristicMetrics } from '../src/metrics'
import { makeViewport } from '../src/coords'

const vp = makeViewport({ cx: 12192000, cy: 6858000 }, 1280)
const metrics = new HeuristicMetrics()
const box = {
  x: 0,
  y: 0,
  w: 600,
  h: 400,
  centerX: 300,
  centerY: 200,
  rotationDeg: 0,
  flipH: false,
  flipV: false,
}
const build = (model: ChartModel) => buildChartNode('c', 'c', model, box, vp, metrics)!

describe('histogramBins', () => {
  it('automatic bins are 3.49·σ·n^(−1/3) wide, from the minimum, closed on the right', () => {
    // n = 8, sample σ = √6 → width 4.274…; range 7 → two bins
    const { labels, counts } = histogramBins([1, 2, 3, 4, 5, 6, 7, 8], { closedRight: true })
    expect(labels).toEqual(['[1, 5.27]', '(5.27, 9.54]'])
    expect(counts).toEqual([5, 3])
  })

  it('the automatic width is taken at three significant digits, as PowerPoint labels the bins', () => {
    // 3.0029… wide: PowerPoint draws [2, 5] (5, 8] (8, 11] with 10, 6 and 2 values
    const values = [2, 3, 3, 4, 4, 4, 5, 5, 5, 5, 6, 6, 6, 7, 7, 8, 9, 11]
    const { labels, counts } = histogramBins(values, { closedRight: true })
    expect(labels).toEqual(['[2, 5]', '(5, 8]', '(8, 11]'])
    expect(counts).toEqual([10, 6, 2])
  })

  it('a value on an edge goes to the bin below when closed on the right, above when on the left', () => {
    const values = [0, 5, 10]
    expect(histogramBins(values, { binWidth: 5, closedRight: true }).counts).toEqual([2, 1])
    expect(histogramBins(values, { binWidth: 5, closedRight: false }).counts).toEqual([1, 2])
    expect(histogramBins(values, { binWidth: 5, closedRight: false }).labels).toEqual([
      '[0, 5)',
      '[5, 10]',
    ])
  })

  it('a bin count divides the range; equal values make one bin', () => {
    expect(histogramBins([0, 1, 2, 3, 4, 6], { binCount: 3, closedRight: true }).counts).toEqual([
      3, 2, 1,
    ])
    expect(histogramBins([4, 4, 4], { closedRight: true }).counts).toEqual([3])
  })
})

describe('paretoColumns', () => {
  it('sums by category, largest first, with the running share', () => {
    const p = paretoColumns(['a', 'b', 'a', 'c'], [1, 5, 2, 2])
    expect(p.labels).toEqual(['b', 'a', 'c'])
    expect(p.sums).toEqual([5, 3, 2])
    expect(p.cumulative).toEqual([0.5, 0.8, 1])
  })
})

describe('boxStats', () => {
  const data = [1, 2, 3, 4, 5, 6, 7, 8, 9, 20]
  it('exclusive quartiles rank over n+1, inclusive over n−1', () => {
    expect(boxStats(data, true)).toMatchObject({ q1: 2.75, median: 5.5, q3: 8.25 })
    expect(boxStats(data, false)).toMatchObject({ q1: 3.25, median: 5.5, q3: 7.75 })
  })

  it('whiskers stop at the last value within 1.5 box heights; the rest are outliers', () => {
    const s = boxStats(data, true)
    expect(s.low).toBe(1)
    expect(s.high).toBe(9)
    expect(s.outliers).toEqual([20])
    expect(s.mean).toBe(6.5)
  })

  it('one observation is its own box', () => {
    expect(boxStats([7], true)).toMatchObject({ q1: 7, median: 7, q3: 7, low: 7, high: 7 })
  })
})

describe('squarify', () => {
  it('fills the rectangle exactly, areas in proportion, largest first', () => {
    const cells = squarify([{ value: 6 }, { value: 3 }, { value: 2 }, { value: 1 }], {
      x: 0,
      y: 0,
      w: 120,
      h: 100,
    })
    expect(cells.map((c) => Math.round(c.w * c.h))).toEqual([6000, 3000, 2000, 1000])
    for (const c of cells) {
      expect(c.x).toBeGreaterThanOrEqual(-1e-6)
      expect(c.x + c.w).toBeLessThanOrEqual(120 + 1e-6)
      expect(c.y + c.h).toBeLessThanOrEqual(100 + 1e-6)
    }
  })

  it('leaves out what has no size', () => {
    expect(squarify([{ value: 0 }, { value: 4 }], { x: 0, y: 0, w: 10, h: 10 })).toHaveLength(1)
  })
})

describe('chartEx column kinds', () => {
  it('waterfall: each column spans the running total; a subtotal starts at zero', () => {
    const node = build({
      kind: 'waterfall',
      categories: ['Start', 'Costs', 'Sales', 'End'],
      series: [{ values: [100, -40, 60, 120] }],
      waterfall: { subtotals: [3] },
    })
    const [start, costs, sales, end] = node.bars
    // Costs hangs from the top of Start; Sales rises from the bottom of Costs
    expect(costs!.y).toBeCloseTo(start!.y, 5)
    expect(sales!.y + sales!.h).toBeCloseTo(costs!.y + costs!.h, 5)
    // the total stands on the same base line as Start and reaches the top of Sales
    expect(end!.y + end!.h).toBeCloseTo(start!.y + start!.h, 5)
    expect(end!.y).toBeCloseTo(sales!.y, 5)
    expect(new Set(node.bars.map((b) => b.color)).size).toBe(3)
    expect(costs!.color).not.toBe(start!.color)
  })

  it('histogram: a column per bin, heights in proportion to the counts', () => {
    const node = build({
      kind: 'histogram',
      categories: [],
      series: [{ values: [0, 1, 2, 3, 4, 6] }],
      histogram: { binCount: 3, closedRight: true },
    })
    expect(node.bars).toHaveLength(3)
    expect(node.bars[0]!.h / node.bars[2]!.h).toBeCloseTo(3, 1)
    expect(node.labels.map((l) => l.text)).toContain('(2, 4]')
  })

  it('histogram: with the gap a new chart is written with, neighbouring bins touch', () => {
    const node = build({
      kind: 'histogram',
      categories: [],
      series: [{ values: [0, 1, 2, 3, 4, 6] }],
      histogram: { binCount: 3, closedRight: true },
      gapWidthPct: 0,
    })
    const [first, second] = node.bars
    expect(second!.x - (first!.x + first!.w)).toBeLessThanOrEqual(1)
  })

  it('pareto: sorted columns under a cumulative line that ends at 100%', () => {
    const node = build({
      kind: 'pareto',
      categories: ['a', 'b', 'a', 'c'],
      series: [{ values: [1, 5, 2, 2] }],
    })
    expect(node.bars.map((b) => Math.round(b.h))).toEqual(
      [...node.bars.map((b) => Math.round(b.h))].sort((x, y) => y - x),
    )
    const pts = node.polylines[0]!.points
    expect(pts).toHaveLength(6)
    const topOfPlot = Math.min(...node.gridLines.map((g) => g.y1))
    expect(pts[5]).toBeCloseTo(topOfPlot, 5)
    expect(node.labels.map((l) => l.text)).toContain('100%')
  })

  it('box and whisker: a box from the first to the third quartile, an outlier marked apart', () => {
    const node = build({
      kind: 'boxWhisker',
      categories: Array.from({ length: 10 }, () => 'g'),
      series: [{ values: [1, 2, 3, 4, 5, 6, 7, 8, 9, 20] }],
      boxWhisker: { exclusive: true, meanMarker: true, meanLine: false, outliers: true },
    })
    expect(node.bars).toHaveLength(1)
    expect(node.markers).toHaveLength(1)
    // the outlier sits above the upper whisker cap
    const cap = Math.min(...node.axisLines.slice(1).map((l) => Math.min(l.y1, l.y2)))
    expect(node.markers[0]!.y).toBeLessThan(cap)
  })

  it('box and whisker: the median and the mean are painted after the box they lie on', () => {
    const node = build({
      kind: 'boxWhisker',
      categories: Array.from({ length: 10 }, () => 'g'),
      series: [{ values: [1, 2, 3, 4, 5, 6, 7, 8, 9, 20] }],
      boxWhisker: { exclusive: true, meanMarker: true, meanLine: true, outliers: true },
    })
    const box = node.bars[0]!
    // consumers paint axisLines, then bars, then polylines: the median, the mean line and the
    // two strokes of the mean cross are polylines; nothing left in axisLines crosses the box
    expect(node.polylines).toHaveLength(4)
    const [median] = node.polylines
    expect(median!.points[1]).toBe(median!.points[3])
    expect(median!.points[1]).toBeGreaterThan(box.y)
    expect(median!.points[1]).toBeLessThan(box.y + box.h)
    expect(median!.points[2]! - median!.points[0]!).toBeCloseTo(box.w, 5)
    const inside = (y: number) => y > box.y + 0.01 && y < box.y + box.h - 0.01
    const overBox = node.axisLines.filter(
      (l) => l.x1 >= box.x && l.x2 <= box.x + box.w && (inside(l.y1) || inside(l.y2)),
    )
    expect(overBox).toEqual([])
  })

  it('treemap: cells fill the frame, a branch in one colour', () => {
    const node = build({
      kind: 'treemap',
      categories: ['x', 'y', 'z'],
      series: [{ values: [4, 2, 2] }],
      sunburst: {
        levels: [
          ['x', 'y', 'z'],
          ['P', 'P', 'Q'],
        ],
        sizes: [4, 2, 2],
      },
    })
    expect(node.bars).toHaveLength(3)
    const colours = node.bars.map((b) => b.color)
    expect(colours[0]).toBe(colours[1])
    expect(colours[2]).not.toBe(colours[0])
    const area = node.bars.reduce((a, b) => a + (b.w + 2) * (b.h + 2), 0)
    expect(area / ((600 - 24) * (400 - 24))).toBeCloseTo(1, 2)
  })
})
