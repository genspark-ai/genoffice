/** A stock chart draws its close as PowerPoint does: a tick from the high-low line to the right, in the lines and colours the file gives. */
import { describe, expect, it } from 'vitest'
import type { ChartModel } from '@genoffice/pptx-engine'
import { buildChartNode } from '../src/build-chart'
import { HeuristicMetrics } from '../src/metrics'
import { makeViewport } from '../src/coords'

// 96 px to the inch: a point is 4/3 px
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
const build = (model: ChartModel) =>
  buildChartNode('c', 'c', model, box, vp, new HeuristicMetrics())!
const stock = (name: string, values: number[], extra: object = {}) => ({
  name,
  values,
  fromStock: true,
  noLine: true,
  marker: false,
  ...extra,
})
const HLC: ChartModel = {
  kind: 'line',
  categories: ['d1', 'd2', 'd3'],
  series: [
    stock('High', [55, 57, 57]),
    stock('Low', [11, 12, 13]),
    stock('Close', [32, 35, 34], {
      marker: true,
      markerDash: true,
      markerDot: { size: 3 },
      color: '#A5A5A5',
    }),
  ],
  stock: { hiLowLines: true, upDownBars: false, hiLowLine: { color: '#404040', widthPt: 0.75 } },
  legendPos: 'b',
}
const pt = (n: number) => (n * 96) / 72
// the vertical lines in the file's high-low colour (the value axis is a vertical line too)
const hiLow = (node: ReturnType<typeof build>) =>
  node.axisLines.filter((l) => l.x1 === l.x2 && l.y1 !== l.y2 && l.color === '#404040')

describe('High-Low-Close as PowerPoint draws it', () => {
  it('the close is a tick half its marker size long and a quarter thick, from the high-low line to the right, in its accent', () => {
    const node = build(HLC)
    const lines = hiLow(node)
    expect(lines).toHaveLength(3)
    const ticks = node.polylines.filter(
      (p) => !p.closed && p.points.length === 4 && lines.some((l) => l.x1 === p.points[0]),
    )
    expect(ticks).toHaveLength(3)
    for (const tick of ticks) {
      expect(tick.points[1]).toBe(tick.points[3])
      expect(tick.points[2]! - tick.points[0]!).toBeCloseTo(pt(1.5), 5)
      expect(tick.widthPx).toBeCloseTo(pt(0.75), 5)
      expect(tick.color).toBe('#A5A5A5')
    }
    expect(node.markers).toHaveLength(0)
  })

  it('a size 7 close is 3.5 pt long and 1.75 pt thick, in the plot and in the legend', () => {
    const big = build({
      ...HLC,
      series: HLC.series.map((s) => (s.markerDot ? { ...s, markerDot: { size: 7 } } : s)),
    })
    const ticks = big.polylines.filter(
      (p) => !p.closed && p.points.length === 4 && p.points[1] === p.points[3],
    )
    // one per day and the legend key
    expect(ticks).toHaveLength(4)
    for (const tick of ticks) {
      expect(tick.points[2]! - tick.points[0]!).toBeCloseTo(pt(3.5), 5)
      expect(tick.widthPx).toBeCloseTo(pt(1.75), 5)
    }
  })

  it('the high-low lines take the weight and colour of the file', () => {
    const node = build(HLC)
    const lines = hiLow(node)
    expect(lines).toHaveLength(3)
    for (const line of lines) expect(line.widthPx).toBeCloseTo(pt(0.75), 5)
    // without a format in the file they are the 1 pt black they were
    const plain = build({ ...HLC, stock: { hiLowLines: true, upDownBars: false } })
    expect(plain.axisLines.filter((l) => l.color === '#000000' && l.x1 === l.x2)).toHaveLength(3)
  })

  it('a chart from another application is drawn the same: no appWritten mark is needed', () => {
    const node = build(HLC)
    const label = (text: string) => node.labels.find((l) => l.text === text)!
    const near = (text: string) =>
      node.polylines.filter(
        (p) =>
          p.points.length === 4 &&
          Math.abs(p.points[1]! - label(text).y) < label(text).fontSizePx &&
          p.points[2]! <= label(text).x,
      )
    // the legend: a tick for Close, nothing for High and Low
    expect(near('Close').filter((p) => p.points[0]! > label('Low').x)).toHaveLength(1)
    expect(node.swatches).toHaveLength(0)
  })
})

describe('Open-High-Low-Close', () => {
  it('no series is marked; the bars take the fills and the outline of the file', () => {
    const model: ChartModel = {
      kind: 'line',
      categories: ['d1', 'd2'],
      series: [
        stock('Open', [44, 25]),
        stock('High', [55, 57]),
        stock('Low', [11, 12]),
        stock('Close', [25, 38]),
      ],
      stock: {
        hiLowLines: true,
        upDownBars: true,
        upBar: { fill: '#FFFFFF', line: { color: '#595959', widthPt: 0.75 } },
        downBar: { fill: '#404040', line: { color: '#595959', widthPt: 0.75 } },
      },
    }
    const node = build(model)
    expect(node.markers).toHaveLength(0)
    const bars = node.polylines.filter((p) => p.closed)
    expect(bars.map((b) => b.fill)).toEqual(['#404040', '#FFFFFF'])
    for (const bar of bars) {
      expect(bar.color).toBe('#595959')
      expect(bar.widthPx).toBeCloseTo(pt(0.75), 5)
    }
    expect(node.polylines.filter((p) => !p.closed)).toHaveLength(0)
  })
})
