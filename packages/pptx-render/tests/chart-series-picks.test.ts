/** The marks of a line, area, scatter, bubble, radar and stock series a click can pick: where they are, and what a fill reaches through them. */
import { describe, expect, it } from 'vitest'
import {
  addChart,
  createBlankPptx,
  openPptx,
  savePptx,
  type ChartElement,
  type ChartModel,
  type NewChartKind,
} from '@genoffice/pptx-engine'
import { buildChartNode } from '../src/build-chart'
import { HeuristicMetrics } from '../src/metrics'
import { makeViewport } from '../src/coords'
import type { ChartPick } from '../src/render-tree'

const vp = makeViewport({ cx: 12192000, cy: 6858000 }, 1280)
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
const build = (model: object) =>
  buildChartNode('c', 'c', model as ChartModel, box, vp, new HeuristicMetrics())!
const CATS = ['a', 'b', 'c']
const points = (picks: ChartPick[] | undefined, row: number) =>
  (picks ?? []).flatMap((p) => (p.row === row && 'px' in p ? [p] : []))
const halves = (picks: ChartPick[] | undefined, row: number) =>
  (picks ?? []).flatMap((p) => (p.row === row && 'tol' in p ? [p] : []))
const strips = (picks: ChartPick[] | undefined, row: number) =>
  (picks ?? []).flatMap((p) => (p.row === row && 'poly' in p ? [p] : []))

describe('picks of a line chart', () => {
  const model = {
    kind: 'line',
    categories: CATS,
    series: [
      { name: 'East', values: [4, 2, 3], marker: true },
      { name: 'West', values: [2, 4, 1] },
    ],
  }

  it('each point sits on its marker, and each half of a segment belongs to the point it ends at', () => {
    const node = build(model)
    const east = points(node.picks, 0)
    expect(east.map((p) => p.pt)).toEqual([0, 1, 2])
    // the three markers are the first series' points
    expect(east.map((p) => [p.px, p.py])).toEqual(node.markers.map((m) => [m.x, m.y]))
    expect(east.every((p) => p.r === node.markers[0]!.r)).toBe(true)
    // nothing marks the second series' points
    expect(points(node.picks, 1).map((p) => p.r)).toEqual([0, 0, 0])
    const line = halves(node.picks, 0)
    expect(line.map((h) => h.pt)).toEqual([0, 1, 1, 2])
    expect([line[0]!.x1, line[0]!.y1]).toEqual([east[0]!.px, east[0]!.py])
    expect(line[0]!.x2).toBeCloseTo((east[0]!.px + east[1]!.px) / 2, 6)
    expect([line[3]!.x2, line[3]!.y2]).toEqual([east[2]!.px, east[2]!.py])
    // a fill colours the line, not one point of it
    expect(node.picks!.every((p) => p.fill === 'series')).toBe(true)
  })

  it('the picks move with the plot when a title takes the top of the chart', () => {
    const node = build({ ...model, title: 'Sales' })
    expect(points(node.picks, 0).map((p) => [p.px, p.py])).toEqual(
      node.markers.map((m) => [m.x, m.y]),
    )
    const drawn = node.polylines[0]!.points
    const line = halves(node.picks, 0)
    expect([line[0]!.x1, line[0]!.y1]).toEqual([drawn[0], drawn[1]])
  })

  it('a missing value leaves no point to pick', () => {
    const node = build({ ...model, series: [{ name: 'East', values: [4, null, 3] }] })
    expect(points(node.picks, 0).map((p) => p.pt)).toEqual([0, 2])
  })
})

describe('picks of an area chart', () => {
  const series = [
    { name: 'East', values: [4, 2, 3] },
    { name: 'West', values: [2, 4, 1] },
  ]

  it.each(['standard', 'stacked'] as const)(
    '%s: a strip around each point from the band top to its bottom',
    (grouping) => {
      const node = build({ kind: 'area', grouping, categories: CATS, series })
      for (const row of [0, 1]) {
        const band = node.polylines[row]!.points
        const parts = strips(node.picks, row)
        expect(parts.map((p) => p.pt)).toEqual([0, 1, 2])
        // the middle strip holds its own point of the band's top edge
        const top = points(node.picks, row)
        expect(parts[1]!.poly.slice(2, 4)).toEqual([top[1]!.px, top[1]!.py])
        const xs = Array.from({ length: band.length / 2 }, (_, i) => band[2 * i]!)
        const ys = Array.from({ length: band.length / 2 }, (_, i) => band[2 * i + 1]!)
        // every strip lies inside the band's box
        for (const part of parts)
          for (let i = 0; i < part.poly.length; i += 2) {
            expect(part.poly[i]!).toBeGreaterThanOrEqual(Math.min(...xs) - 1e-6)
            expect(part.poly[i]!).toBeLessThanOrEqual(Math.max(...xs) + 1e-6)
            expect(part.poly[i + 1]!).toBeGreaterThanOrEqual(Math.min(...ys) - 1e-6)
            expect(part.poly[i + 1]!).toBeLessThanOrEqual(Math.max(...ys) + 1e-6)
          }
      }
    },
  )
})

describe('picks of scatter and bubble charts', () => {
  const xy = { name: 'Y', values: [2.7, 3.2, 0.8], xValues: [0.7, 1.8, 2.6] }

  it('a scatter series is picked by its markers, and by its line when it has one', () => {
    const joined = build({
      kind: 'scatter',
      scatterStyle: 'lineMarker',
      categories: [],
      series: [xy],
    })
    expect(points(joined.picks, 0).map((p) => [p.px, p.py])).toEqual(
      joined.markers.map((m) => [m.x, m.y]),
    )
    expect(halves(joined.picks, 0)).toHaveLength(4)
    const bare = build({
      kind: 'scatter',
      scatterStyle: 'lineMarker',
      categories: [],
      series: [{ ...xy, noLine: true }],
    })
    expect(halves(bare.picks, 0)).toHaveLength(0)
    expect(points(bare.picks, 0)).toHaveLength(3)
  })

  it('a bubble is picked over its whole disc, takes a fill of its own, and sits on its data row', () => {
    const bubble = (name: string, pointColors?: Array<string | undefined>) => ({
      ...xy,
      name,
      bubbleSizes: [10, 4, 8],
      ...(pointColors ? { pointColors } : {}),
    })
    const node = build({
      kind: 'scatter',
      categories: [],
      series: [bubble('One'), bubble('Two', [undefined, '#112233'])],
    })
    // a bubble series is two rows of the data: Y values, then sizes
    expect(node.picks!.map((p) => p.row)).toEqual([0, 0, 0, 2, 2, 2])
    expect(points(node.picks, 2).map((p) => [p.px, p.py, p.r])).toEqual(
      node.markers.slice(3).map((m) => [m.x, m.y, m.r]),
    )
    expect(node.picks!.every((p) => p.fill === undefined)).toBe(true)
    // the colour of one point is drawn on that bubble alone
    const [first, second, third] = node.markers.slice(3)
    expect(second!.color).toBe('#112233')
    expect(first!.color).toBe(third!.color)
    expect(first!.color).not.toBe('#112233')
  })
})

describe('picks of a radar chart', () => {
  const series = [{ name: 'East', values: [4, 2, 3, 5] }]
  const cats = ['a', 'b', 'c', 'd']

  it('the outline is picked all the way round, a filled one anywhere inside', () => {
    const outline = build({ kind: 'radar', radarStyle: 'marker', categories: cats, series })
    expect(points(outline.picks, 0).map((p) => [p.px, p.py])).toEqual(
      outline.markers.map((m) => [m.x, m.y]),
    )
    // four segments, the last one closing the ring
    expect(halves(outline.picks, 0).map((h) => h.pt)).toEqual([0, 1, 1, 2, 2, 3, 3, 0])
    expect(strips(outline.picks, 0)).toHaveLength(0)
    const filled = build({ kind: 'radar', radarStyle: 'filled', categories: cats, series })
    expect(strips(filled.picks, 0).map((p) => p.pt)).toEqual([0, 1, 2, 3])
  })
})

describe('picks of a stock chart', () => {
  const stock = (name: string, values: number[], extra: object = {}) => ({
    name,
    values,
    fromStock: true,
    noLine: true,
    marker: false,
    ...extra,
  })

  it('only the close is picked, by its tick, and no fill reaches it', () => {
    const node = build({
      kind: 'line',
      categories: CATS,
      series: [
        stock('High', [55, 57, 57]),
        stock('Low', [11, 12, 13]),
        stock('Close', [32, 35, 34], { marker: true, markerDash: true, markerDot: { size: 3 } }),
      ],
      stock: { hiLowLines: true, upDownBars: false },
    })
    expect(node.picks!.map((p) => [p.row, p.pt, p.fill])).toEqual([
      [2, 0, 'none'],
      [2, 1, 'none'],
      [2, 2, 'none'],
    ])
    const ticks = node.polylines.filter((p) => p.points.length === 4 && !p.closed)
    node.picks!.forEach((pick, i) => {
      if (!('h' in pick)) throw new Error('a tick is picked by its box')
      const tick = ticks[i]!.points
      expect(pick.x).toBe(tick[0])
      expect(pick.x + pick.w).toBeCloseTo(tick[2]!, 6)
      expect(pick.y + pick.h / 2).toBeCloseTo(tick[1]!, 6)
    })
  })
})

describe('picks of the kinds written as PowerPoint writes them', () => {
  const rows = {
    categories: ['a', 'b', 'c', 'd'],
    series: [
      { name: 'One', values: [4.3, 2.5, 3.5, 4.5] },
      { name: 'Two', values: [2.4, 4.4, 1.8, 2.8] },
      { name: 'Three', values: [2, 2, 3, 5] },
    ],
  }
  const xy = { categories: ['0.7', '1.8', '2.6'], series: [{ name: 'Y', values: [2.7, 3.2, 0.8] }] }
  const written = async (kind: NewChartKind, data: typeof rows) => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, {
      kind,
      ...data,
      offset: { x: 914400, y: 914400, cx: 5486400, cy: 3200400 },
    })
    const reopened = await openPptx(await savePptx(opened))
    const chart = reopened.deck.slides[0]!.elements.find((e) => e.type === 'chart') as ChartElement
    return build(chart.chart)
  }
  // what a series is picked by: its points, the halves of its line, its bars
  const shape = (picks: ChartPick[] | undefined, row: number) => ({
    points: points(picks, row).length,
    halves: halves(picks, row).length,
    bars: (picks ?? []).filter((p) => p.row === row && 'w' in p).length,
  })

  it.each([
    ['line', 'lineMarkers'],
    ['lineStacked', 'lineStackedMarkers'],
    ['line', 'lineNoMarkers'],
  ] as const)('%s and %s are picked alike', async (older, newer) => {
    const [a, b] = [await written(older, rows), await written(newer, rows)]
    for (const row of [0, 1, 2]) {
      expect(shape(b.picks, row)).toEqual({ points: 4, halves: 6, bars: 0 })
      expect(shape(b.picks, row)).toEqual(shape(a.picks, row))
      expect(points(b.picks, row).map((p) => [p.px, p.py])).toEqual(
        points(a.picks, row).map((p) => [p.px, p.py]),
      )
    }
  })

  it.each([
    ['scatterStraightMarkers', 4],
    ['scatterSmoothMarkers', 4],
    ['scatterStraight', 4],
    ['scatterMarkers', 0],
  ] as const)('%s is picked by its points and the halves of its line', async (kind, lineHalves) => {
    const node = await written(kind, xy)
    expect(shape(node.picks, 0)).toEqual({ points: 3, halves: lineHalves, bars: 0 })
    // the older kind has a legend and so a smaller plot: alike in what picks it, not where
    expect(shape((await written('scatter', xy)).picks, 0)).toEqual({
      points: 3,
      halves: 4,
      bars: 0,
    })
    expect(points(node.picks, 0).map((p) => p.r > 0)).toEqual(
      Array(3).fill(kind !== 'scatterStraight'),
    )
    expect(node.markers.map((m) => [m.x, m.y])).toEqual(
      kind === 'scatterStraight' ? [] : points(node.picks, 0).map((p) => [p.px, p.py]),
    )
  })

  it.each(['comboBarLine', 'comboBarLinePrimary', 'comboBarLineSecondary'] as const)(
    '%s: the columns by their bars, the line by its points and halves, where it is drawn',
    async (kind) => {
      const node = await written(kind, rows)
      expect(shape(node.picks, 0)).toEqual({ points: 0, halves: 0, bars: 4 })
      expect(shape(node.picks, 1)).toEqual({ points: 0, halves: 0, bars: 4 })
      expect(shape(node.picks, 2)).toEqual({ points: 4, halves: 6, bars: 0 })
      // on the line as drawn, whichever value axis it is measured on
      const drawn = node.polylines.find((p) => !p.closed && p.points.length === 8)!.points
      expect(points(node.picks, 2).flatMap((p) => [p.px, p.py])).toEqual(drawn)
      // the line is drawn over the columns and picked ahead of them
      const order = node.picks!.map((p) => p.row)
      expect(order.indexOf(2)).toBeGreaterThan(order.lastIndexOf(1))
    },
  )

  it('comboAreaColumn: the stacked areas are painted and picked under the columns, which stand on the same axis', async () => {
    const node = await written('comboAreaColumn', rows)
    // two bands painted before the bars, none as an outline over them
    expect(node.paths).toHaveLength(2)
    expect(node.polylines.filter((p) => p.closed)).toEqual([])
    expect(node.bars).toHaveLength(4)
    expect(shape(node.picks, 2)).toEqual({ points: 0, halves: 0, bars: 4 })
    const order = node.picks!.map((p) => p.row)
    expect(order.indexOf(2)).toBeGreaterThan(order.lastIndexOf(1))
    expect(order.indexOf(1)).toBeGreaterThan(order.lastIndexOf(0))
    // the second band starts where the first ends, and the axis reaches the top of the stack
    const ys = (d: string) => (d.match(/-?\d+(\.\d+)?/g) ?? []).map(Number).filter((_v, i) => i % 2)
    const [low, high] = node.paths!.map((p) => ys(p.d))
    expect(Math.min(...high!)).toBeLessThan(Math.min(...low!))
    expect(Math.min(...high!)).toBeGreaterThanOrEqual(0)
  })
})
