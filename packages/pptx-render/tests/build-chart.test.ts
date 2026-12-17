import { describe, it, expect } from 'vitest'
import type { ChartModel } from '@genoffice/pptx-engine'
import { buildChartNode } from '../src/build-chart'
import { HeuristicMetrics } from '../src/metrics'
import { makeViewport, ptToPx } from '../src/coords'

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

const lineModel: ChartModel = {
  kind: 'line',
  categories: ['2016', '2017', '2018', '2019'],
  series: [
    { name: 'A', color: '#4CAF50', values: [100, 200, 300, 400], smooth: true, marker: true },
    { name: 'B', color: '#2196F3', values: [50, 150, 250, 350], marker: true },
  ],
  legendPos: 't',
  valAxis: { gridColor: '#E6E6E6', gridDash: true, labelColor: '#666666', labelSizePt: 10 },
}

describe('buildChartNode', () => {
  // 130,000-element series are real CPU work (up to ~5 s on a loaded CI
  // runner), so vitest's default 5 s budget flakes; this matches the 60 s
  // budget of build-chart-series-bounds.test.ts for the same workload
  const TIMEOUT = 60_000

  it(
    'renders a valid 130,000-point line series with its full value range',
    () => {
      const values = Array<number>(130_000).fill(10)
      values[0] = -5
      values[values.length - 1] = 30
      const model: ChartModel = {
        kind: 'line',
        categories: Array<string>(values.length).fill(''),
        series: [{ values, marker: false }],
        catAxis: { tickLblHidden: true },
      }
      const node = buildChartNode('large', 'large', model, box, vp, metrics)!
      const points = node.polylines[0]!.points
      expect(points).toHaveLength(values.length * 2)
      expect(points[1]).toBeGreaterThan(points[points.length - 1]!)
      expect(node.labels.some((label) => label.text === '30')).toBe(true)
    },
    TIMEOUT,
  )

  it(
    'renders 130,000 horizontal bars without spreading their values',
    () => {
      const values = Array<number>(130_000).fill(10)
      const model: ChartModel = {
        kind: 'bar',
        barDir: 'bar',
        categories: Array<string>(values.length).fill(''),
        series: [{ values }],
        catAxis: { tickLblHidden: true },
      }
      expect(
        buildChartNode('large-bars', 'large-bars', model, box, vp, metrics)?.bars,
      ).toHaveLength(values.length)
    },
    TIMEOUT,
  )

  it(
    'renders 130,000 scatter points without spreading axis values',
    () => {
      const values = Array<number>(130_000).fill(10)
      const model: ChartModel = {
        kind: 'scatter',
        scatterStyle: 'marker',
        categories: [],
        series: [{ values }],
      }
      expect(
        buildChartNode('large-scatter', 'large-scatter', model, box, vp, metrics)?.markers,
      ).toHaveLength(values.length)
    },
    TIMEOUT,
  )

  it('builds line chart: polylines within plot, markers, gridlines, legend', () => {
    const node = buildChartNode('r_1', 'el1', lineModel, box, vp, metrics)!
    expect(node.type).toBe('chart')
    // 2 series polylines + 2 legend line keys (with their markers)
    expect(node.polylines).toHaveLength(4)
    expect(node.markers.length).toBe(10)
    expect(node.gridLines.length).toBeGreaterThan(2)
    expect(node.swatches).toHaveLength(0)
    // All polyline points are inside the chart box
    for (const p of node.polylines) {
      for (let i = 0; i < p.points.length; i += 2) {
        expect(p.points[i]).toBeGreaterThanOrEqual(0)
        expect(p.points[i]).toBeLessThanOrEqual(box.w)
        expect(p.points[i + 1]).toBeGreaterThanOrEqual(0)
        expect(p.points[i + 1]).toBeLessThanOrEqual(box.h)
      }
    }
    // Larger values have smaller y
    const a = node.polylines[0]!.points
    expect(a[1]!).toBeGreaterThan(a[a.length - 1]!)
  })

  it('builds clustered bars with per-series colors and non-overlapping x', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      grouping: 'clustered',
      gapWidthPct: 50,
      categories: ['a', 'b'],
      series: [
        { name: 's1', color: '#111111', values: [10, 20] },
        { name: 's2', color: '#222222', values: [15, 5] },
      ],
    }
    const node = buildChartNode('r_2', 'el2', model, box, vp, metrics)!
    expect(node.bars).toHaveLength(4)
    // Bars of two series within a category don't overlap (bars order = series-major: s1[a,b] then s2[a,b])
    const s1 = node.bars.filter((b) => b.color === '#111111')
    const s2 = node.bars.filter((b) => b.color === '#222222')
    expect(s2[0]!.x).toBeGreaterThanOrEqual(s1[0]!.x + s1[0]!.w - 0.01)
    // Larger values give taller bars (smaller y)
    expect(s1[1]!.y).toBeLessThan(s1[0]!.y)
  })

  it('negative overlap spreads clustered bars apart; positive overlap tucks them together', () => {
    const base: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      grouping: 'clustered',
      gapWidthPct: 76,
      categories: ['a'],
      series: [
        { name: 's1', color: '#111111', values: [-0.7] },
        { name: 's2', color: '#222222', values: [-1.0] },
      ],
    }
    const flat = buildChartNode('r_o0', 'el', base, box, vp, metrics)!
    const spread = buildChartNode('r_o1', 'el', { ...base, overlapPct: -95 }, box, vp, metrics)!
    // overlap -95: adjacent series sit 1.95 bar-widths apart, so bars must shrink
    expect(spread.bars[0]!.w).toBeLessThan(flat.bars[0]!.w * 0.75)
    const gapPx = spread.bars[1]!.x - (spread.bars[0]!.x + spread.bars[0]!.w)
    expect(gapPx).toBeCloseTo(spread.bars[0]!.w * 0.95, 0)
    // all-negative data with autoZero: bars hang from the zero line (same top edge)
    expect(spread.bars[0]!.y).toBeCloseTo(spread.bars[1]!.y, 1)
  })

  it('builds bar+line combo: bar series as bars, line series as overlaid polyline', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      grouping: 'clustered',
      gapWidthPct: 100,
      legendPos: 'b',
      categories: ['Q1', 'Q2', 'Q3'],
      series: [
        { name: 'Sales', color: '#4472C4', values: [10, 20, 30], plotKind: 'bar' },
        { name: 'Growth Rate', color: '#ED7D31', values: [5, 8, 12], plotKind: 'line' },
      ],
    }
    const node = buildChartNode('r_c', 'elc', model, box, vp, metrics)!
    // The bar series yields only 3 bars (not 6), the line series yields 1 polyline
    expect(node.bars).toHaveLength(3)
    expect(node.bars.every((b) => b.color === '#4472C4')).toBe(true)
    // series polyline + the line series' legend key
    expect(node.polylines).toHaveLength(2)
    expect(node.polylines[0]!.color).toBe('#ED7D31')
    expect(node.polylines[0]!.points).toHaveLength(6)
    // The legend includes both series: bar swatch + line key
    expect(node.swatches).toHaveLength(1)
    expect(node.polylines[1]!.points).toHaveLength(4)
  })

  it('combo dual axis: line maps to the right secondary value-axis range, right axis line and tick labels drawn', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      grouping: 'clustered',
      gapWidthPct: 100,
      categories: ['Q1', 'Q2', 'Q3'],
      series: [
        { name: 'Revenue', color: '#4472C4', values: [120, 180, 240], plotKind: 'bar' },
        {
          name: 'Growth',
          color: '#ED7D31',
          values: [10, 20, 30],
          plotKind: 'line',
          secondaryAxis: true,
        },
      ],
      valAxis: { min: 0, max: 250 },
      valAxis2: { min: 0, max: 30 },
    }
    const node = buildChartNode('r_c2', 'elc2', model, box, vp, metrics)!
    // Three axis lines: bottom x axis + left primary value axis + right secondary value axis (vertical, x = plot-area right edge)
    expect(node.axisLines).toHaveLength(3)
    const rightAxis = node.axisLines[2]!
    expect(rightAxis.x1).toBe(rightAxis.x2)
    expect(rightAxis.x1).toBeGreaterThan(node.axisLines[1]!.x1)
    // Secondary tick labels are drawn outside the right axis, including its top value 30 (range 0-30 independent of the left axis 0-250)
    const secLabels = node.labels.filter((l) => l.x > rightAxis.x1)
    expect(secLabels.length).toBeGreaterThanOrEqual(2)
    expect(secLabels.map((l) => l.text)).toContain('30')
    expect(secLabels.map((l) => l.text)).not.toContain('250')
    // The line's last value 30 = secondary full scale → y at the plot-area top (misusing the primary 0-250 would land ~88% down)
    const line = node.polylines[0]!
    const lastY = line.points[line.points.length - 1]!
    expect(lastY).toBeCloseTo(rightAxis.y1, 1)
    // Bars still use the primary range: the tallest bar 240/250 doesn't reach the top
    expect(Math.min(...node.bars.map((b) => b.y))).toBeGreaterThan(rightAxis.y1)
  })

  it('lays out a logarithmic value axis with one gridline per decade and log-spaced points', () => {
    const model: ChartModel = {
      kind: 'line',
      categories: ['a', 'b', 'c', 'd'],
      series: [{ name: 's', color: '#4472C4', values: [9, 101, 870, 960], plotKind: 'line' }],
      valAxis: { logBase: 10, min: 1, max: 10000, gridColor: '#DDDDDD' },
    }
    const node = buildChartNode('r_log', 'elog', model, box, vp, metrics)!
    const texts = node.labels.map((l) => l.text)
    for (const t of ['1', '10', '100', '1000', '10000']) expect(texts).toContain(t)
    expect(texts).not.toContain('9,001')
    expect(node.gridLines).toHaveLength(5)
    const ys = node.gridLines.map((g) => g.y1).sort((a, b) => a - b)
    const gaps = ys.slice(1).map((y, i) => y - ys[i]!)
    for (const g of gaps) expect(g).toBeCloseTo(gaps[0]!, 3)
    // 101 sits just above the 100 gridline, 960 just below 1000
    const pts = node.polylines[0]!.points
    const y100 = ys[2]!
    expect(pts[3]!).toBeLessThan(y100)
    expect(pts[3]!).toBeGreaterThan(y100 - gaps[0]! * 0.02)
  })

  it('auto-ranges a logarithmic axis to the enclosing powers of the base', () => {
    const model: ChartModel = {
      kind: 'line',
      categories: ['a', 'b'],
      series: [{ name: 's', color: '#4472C4', values: [9, 960], plotKind: 'line' }],
      valAxis: { logBase: 10 },
    }
    const node = buildChartNode('r_log2', 'elog2', model, box, vp, metrics)!
    const texts = node.labels.map((l) => l.text)
    expect(texts).toEqual(expect.arrayContaining(['1', '10', '100', '1000']))
    expect(texts).not.toContain('10000')
  })

  it('keeps exact powers as log-axis ends and puts minors at 2..9 of each decade', () => {
    const model: ChartModel = {
      kind: 'line',
      categories: ['a', 'b'],
      series: [{ name: 's', color: '#4472C4', values: [1000, 5000], plotKind: 'line' }],
      valAxis: { logBase: 10, gridColor: '#DDDDDD', minorGridColor: '#EEEEEE' },
    }
    const node = buildChartNode('r_log3', 'elog3', model, box, vp, metrics)!
    const texts = node.labels.map((l) => l.text)
    expect(texts).toContain('1000')
    expect(texts).not.toContain('100')
    // one decade 1000..10000: 2 majors + 8 minors (2000..9000)
    expect(node.gridLines).toHaveLength(10)
  })

  it('moves the value axis to the right when the category axis is reversed', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      categories: ['Jun', 'May', 'Apr'],
      series: [{ name: 's', color: '#4472C4', values: [3, 2, 1], plotKind: 'bar' }],
      catAxis: { reversed: true },
      valAxis: { min: 0, max: 4 },
    }
    const node = buildChartNode('r_rev', 'erev', model, box, vp, metrics)!
    const [xAxis, yAxis] = node.axisLines
    expect(yAxis!.x1).toBeCloseTo(xAxis!.x2, 3)
    const valLabels = node.labels.filter((l) => /^[0-4]$/.test(l.text))
    expect(valLabels.length).toBeGreaterThan(0)
    for (const l of valLabels) expect(l.x).toBeGreaterThan(xAxis!.x2)
    // the tallest bar (first category) sits on the right
    const tallest = node.bars.reduce((a, b) => (b.h > a.h ? b : a))
    expect(tallest.x).toBeGreaterThan(node.bars[1]!.x)
  })

  it('a right legend clears the right-hand value-axis labels', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      categories: ['Jun', 'May', 'Apr'],
      series: [{ name: 'Series one', color: '#4472C4', values: [3, 2, 1], plotKind: 'bar' }],
      catAxis: { reversed: true },
      valAxis: { min: 0, max: 4 },
      legendPos: 'r',
    }
    const node = buildChartNode('r_rev3', 'erev3', model, box, vp, metrics)!
    const valLabels = node.labels.filter((l) => /^[0-4]$/.test(l.text))
    const legend = node.labels.find((l) => l.text === 'Series one')!
    const labelRight = Math.max(...valLabels.map((l) => l.x + ptToPx(10, vp.scale) * l.text.length))
    expect(legend.x).toBeGreaterThan(labelRight)
  })

  it('crosses=max on the value axis cancels the reversed-category side switch', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      categories: ['Jun', 'May', 'Apr'],
      series: [{ name: 's', color: '#4472C4', values: [3, 2, 1], plotKind: 'bar' }],
      catAxis: { reversed: true },
      valAxis: { min: 0, max: 4, crosses: 'max' },
    }
    const node = buildChartNode('r_rev2', 'erev2', model, box, vp, metrics)!
    const [xAxis, yAxis] = node.axisLines
    expect(yAxis!.x1).toBeCloseTo(xAxis!.x1, 3)
  })

  it('horizontal bars put series 1 on top of each group when the category axis is reversed', () => {
    const mk = (reversed: boolean): ChartModel => ({
      kind: 'bar',
      barDir: 'bar',
      categories: ['a', 'b'],
      series: [
        { name: 's1', color: '#111111', values: [50, 40], plotKind: 'bar' },
        { name: 's2', color: '#999999', values: [30, 20], plotKind: 'bar' },
      ],
      catAxis: { reversed },
      valAxis: { min: 0, max: 60 },
    })
    const normal = buildChartNode('r_h1', 'eh1', mk(false), box, vp, metrics)!
    const flipped = buildChartNode('r_h2', 'eh2', mk(true), box, vp, metrics)!
    const top = (node: typeof normal, color: string) =>
      Math.min(...node.bars.filter((b) => b.color === color).map((b) => b.y))
    // series 1 sits below series 2 normally (bottom-up), above it once the axis is reversed
    expect(top(normal, '#111111')).toBeGreaterThan(top(normal, '#999999'))
    expect(top(flipped, '#111111')).toBeLessThan(top(flipped, '#999999'))
  })

  it('data labels format with the series numFmt and carry their box colors', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      categories: ['a', 'b'],
      series: [
        {
          name: 's1',
          color: '#111111',
          values: [50.6, 38.9],
          plotKind: 'bar',
          dataLabels: true,
          dataLabelFmt: '#,##0',
          dataLabelFill: '#FFFF00',
          dLblOverrides: [{ idx: 1, val: true, fill: '#FF0000', border: '#000000' }],
        },
      ],
      valAxis: { min: 0, max: 60 },
    }
    const node = buildChartNode('r_lb', 'elb', model, box, vp, metrics)!
    const l0 = node.labels.find((l) => l.text === '51')!
    const l1 = node.labels.find((l) => l.text === '39')!
    expect(l0.fill).toBe('#FFFF00')
    expect(l0.w).toBeGreaterThan(0)
    expect(l1.fill).toBe('#FF0000')
    expect(l1.stroke).toBe('#000000')
  })

  it('a point dLbl with a:noFill clears the series label box', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      categories: ['a', 'b'],
      series: [
        {
          name: 's1',
          color: '#111111',
          values: [33, 27],
          plotKind: 'bar',
          dataLabels: true,
          dataLabelFill: '#FFFF00',
          dataLabelBorder: '#000000',
          dLblOverrides: [{ idx: 1, val: true, fill: null, border: null }],
        },
      ],
      valAxis: { min: 0, max: 60 },
    }
    const node = buildChartNode('r_nf', 'enf', model, box, vp, metrics)!
    expect(node.labels.find((l) => l.text === '33')!.fill).toBe('#FFFF00')
    const cleared = node.labels.find((l) => l.text === '27')!
    expect(cleared.fill).toBeUndefined()
    expect(cleared.stroke).toBeUndefined()
  })

  it('a reversed horizontal-bar chart lists the legend in document order', () => {
    const mk = (reversed: boolean): ChartModel => ({
      kind: 'bar',
      barDir: 'bar',
      categories: ['a'],
      series: [
        { name: 'First', color: '#111111', values: [5], plotKind: 'bar' },
        { name: 'Second', color: '#999999', values: [3], plotKind: 'bar' },
      ],
      catAxis: { reversed },
      valAxis: { min: 0, max: 6 },
      legendPos: 'b',
    })
    const legendY = (node: ReturnType<typeof buildChartNode>, name: string) =>
      node!.labels.find((l) => l.text === name)!.x
    const normal = buildChartNode('r_lg1', 'elg1', mk(false), box, vp, metrics)
    const flipped = buildChartNode('r_lg2', 'elg2', mk(true), box, vp, metrics)
    // bottom-up stacking lists Second first; the reversed axis restores document order
    expect(legendY(normal, 'Second')).toBeLessThan(legendY(normal, 'First'))
    expect(legendY(flipped, 'First')).toBeLessThan(legendY(flipped, 'Second'))
  })

  it('a point dLbl txPr color and size apply to bar labels', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      categories: ['a', 'b'],
      series: [
        {
          name: 's1',
          color: '#111111',
          values: [33, 27],
          plotKind: 'bar',
          dataLabels: true,
          dLblOverrides: [{ idx: 0, val: true, color: '#FF0000', sizePt: 9 }],
        },
      ],
      valAxis: { min: 0, max: 60 },
    }
    const node = buildChartNode('r_lc', 'elc', model, box, vp, metrics)!
    const l0 = node.labels.find((l) => l.text === '33')!
    const l1 = node.labels.find((l) => l.text === '27')!
    expect(l0.color).toBe('#FF0000')
    expect(l0.fontSizePx).toBeCloseTo(ptToPx(9, vp.scale), 3)
    expect(l1.color).not.toBe('#FF0000')
  })

  it('returns null for unsupported kinds (falls back to chip upstream)', () => {
    const unknown: ChartModel = { kind: 'unknown', categories: ['x'], series: [{ values: [1] }] }
    expect(buildChartNode('r', 's', unknown, box, vp, metrics)).toBeNull()
  })

  it('builds stacked columns: one bar per category per series, segments cumulative', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      grouping: 'stacked',
      gapWidthPct: 100,
      categories: ['a', 'b'],
      series: [
        { name: 's1', color: '#111111', values: [10, 20] },
        { name: 's2', color: '#222222', values: [30, 40] },
      ],
    }
    const node = buildChartNode('r_3', 'el3', model, box, vp, metrics)!
    expect(node.bars).toHaveLength(4)
    // Both segments of a category share the same x (same bar)
    const catA = node.bars.filter((_b, i) => i % 2 === 0) // the two segments of category a
    const xs = new Set(node.bars.map((b) => Math.round(b.x)))
    expect(xs.size).toBe(2) // two categories → two x values
    // The s2 segment stacks above s1 (smaller y), and s1 bottom = s2 top + s1 height
    const aSegs = node.bars.filter((b) => Math.round(b.x) === [...xs][0])
    expect(aSegs).toHaveLength(2)
    const [seg1, seg2] = aSegs.sort((p, q) => q.y - p.y) // bottom segment first
    expect(seg2!.y + seg2!.h).toBeCloseTo(seg1!.y, 1)
    void catA
  })

  it('percentStacked normalizes each category to 100%', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      grouping: 'percentStacked',
      categories: ['a'],
      series: [
        { name: 's1', color: '#111111', values: [25] },
        { name: 's2', color: '#222222', values: [75] },
      ],
    }
    const node = buildChartNode('r_4', 'el4', model, box, vp, metrics)!
    expect(node.bars).toHaveLength(2)
    // The two segments' total height = the whole plot-area height (0..100%)
    const total = node.bars.reduce((a, b) => a + b.h, 0)
    const top = Math.min(...node.bars.map((b) => b.y))
    const bottom = Math.max(...node.bars.map((b) => b.y + b.h))
    expect(total).toBeCloseTo(bottom - top, 1)
    // 25/75 split
    const [h1, h2] = node.bars.map((b) => b.h).sort((a, b) => a - b)
    expect(h2! / h1!).toBeCloseTo(3, 1)
  })

  it('outline-only pie points carry noFill + per-point stroke; legend swatch takes the outline color', () => {
    const pie: ChartModel = {
      kind: 'pie',
      categories: ['x', 'y', 'z'],
      series: [
        {
          values: [1, 1, 2],
          pointNoFill: [true, undefined, true],
          pointLines: [{ color: '#AA0000', widthPt: 1.5 }, { color: null }, undefined],
        },
      ],
      legendPos: 'r',
    }
    const node = buildChartNode('r_pie2', 'el', pie, box, vp, metrics)!
    const [w0, w1, w2] = node.wedges!
    expect(w0).toMatchObject({
      noFill: true,
      stroke: '#AA0000',
      strokeWidthPx: ptToPx(1.5, vp.scale),
    })
    expect(w1!.noFill).toBeUndefined()
    expect(w1!.strokeWidthPx).toBe(0)
    expect(w1!.stroke).toBeUndefined()
    expect(w2).toMatchObject({ noFill: true })
    expect(w2!.stroke).toBeUndefined()
    expect(node.swatches[0]!.color).toBe('#AA0000')

    // Pseudo-3D: top faces follow the same semantics, outline-only points grow no rim
    const node3d = buildChartNode('r_pie3', 'el', { ...pie, pseudo3D: true }, box, vp, metrics)!
    expect(node3d.wedges).toHaveLength(0)
    // rims are pushed first, then one top face per point
    const faces = node3d.paths!.slice(-3)
    expect(faces[0]).toMatchObject({
      fill: 'transparent',
      stroke: '#AA0000',
      strokeWidthPx: ptToPx(1.5, vp.scale),
    })
    expect(faces[1]!.fill).not.toBe('transparent')
    expect(faces[1]!.stroke).toBeUndefined()
    expect(faces[2]).toMatchObject({ fill: 'transparent', stroke: '#ffffff' })
    // rims exist only for the filled point
    expect(node3d.paths!.length - faces.length).toBeGreaterThan(0)
  })

  it('builds pie wedges summing to 360° with per-point colors', () => {
    const pie: ChartModel = {
      kind: 'pie',
      categories: ['x', 'y', 'z'],
      series: [{ values: [1, 1, 2], pointColors: ['#AA0000', undefined, '#0000AA'] }],
      legendPos: 'r',
    }
    const node = buildChartNode('r_5', 'el5', pie, box, vp, metrics)!
    expect(node.wedges).toHaveLength(3)
    const sweep = node.wedges!.reduce((a, w) => a + w.sweepDeg, 0)
    expect(sweep).toBeCloseTo(360, 5)
    expect(node.wedges![2]!.sweepDeg).toBeCloseTo(180, 5)
    expect(node.wedges![0]!.color).toBe('#AA0000')
    expect(node.wedges![2]!.color).toBe('#0000AA')
    // Starts at 12 o'clock (-90°)
    expect(node.wedges![0]!.startDeg).toBeCloseTo(-90, 5)
    // Pie has no center hole
    expect(node.wedges![0]!.innerR).toBe(0)
    // Legend: 3 category swatches
    expect(node.swatches).toHaveLength(3)
  })

  it('writes pie and doughnut value labels in the number format of the labels', () => {
    const shares: ChartModel = {
      kind: 'pie',
      holePct: 58,
      categories: ['x', 'y', 'z'],
      series: [{ values: [0.45, 0.3, 0.25] }],
      dataLabels: true,
    }
    const texts = (model: ChartModel) =>
      buildChartNode('r_fmt', 'el', model, box, vp, metrics)!.labels.map((l) => l.text)
    expect(texts({ ...shares, dataLabelFmt: '0%' })).toEqual(['45%', '30%', '25%'])
    // without a format the value is written as it is
    expect(texts(shares)).toEqual(['0.45', '0.3', '0.25'])
  })

  it('3-D pie with a single 360° slice still emits a filled face', () => {
    const pie: ChartModel = {
      kind: 'pie',
      pseudo3D: true,
      categories: ['only', 'zero'],
      series: [{ values: [5, 0] }],
    }
    const node = buildChartNode('r_5b', 'el5b', pie, box, vp, metrics)!
    expect(node.wedges ?? []).toHaveLength(0)
    const faces = node.paths!.filter((p) => p.stroke === '#ffffff')
    expect(faces).toHaveLength(1)
    // the whole rim of the disc, not a wedge closed through its centre
    const nums = faces[0]!.d.match(/-?\d+(\.\d+)?/g)!.map(Number)
    expect(nums.length / 2).toBeGreaterThanOrEqual(120)
    const xs = nums.filter((_, k) => k % 2 === 0)
    const ys = nums.filter((_, k) => k % 2 === 1)
    // tilted by 30°: wider than it is high
    expect(Math.max(...xs) - Math.min(...xs)).toBeGreaterThan(Math.max(...ys) - Math.min(...ys))
  })

  it('exploded 2D pie: wedge centers offset along mid-angles, radius shrunk to keep the footprint', () => {
    const base: ChartModel = {
      kind: 'pie',
      categories: ['x', 'y'],
      series: [{ values: [1, 1] }],
    }
    const plain = buildChartNode('r_e0', 'ele0', base, box, vp, metrics)!
    const exploded = buildChartNode(
      'r_e1',
      'ele1',
      { ...base, series: [{ values: [1, 1], explosionPct: 25 }] },
      box,
      vp,
      metrics,
    )!
    const r0 = plain.wedges![0]!.outerR
    const [w1, w2] = exploded.wedges!
    // offset = 25% of diameter, radius / (1 + 2·25%)
    expect(w1!.outerR).toBeCloseTo(r0 / 1.5, 5)
    const off = 0.5 * w1!.outerR
    // slice 1 sweeps [-90°, 90°] → mid-angle 0° (right); slice 2 mirrors left
    expect(w1!.cx - plain.wedges![0]!.cx).toBeCloseTo(off, 5)
    expect(w1!.cy).toBeCloseTo(plain.wedges![0]!.cy, 5)
    expect(w2!.cx - plain.wedges![1]!.cx).toBeCloseTo(-off, 5)
  })

  it('exploded pseudo-3D pie: per-point explosion separates only that slice', () => {
    const pie: ChartModel = {
      kind: 'pie',
      pseudo3D: true,
      rotXDeg: 30,
      categories: ['x', 'y'],
      series: [{ values: [1, 1], pointExplosionPct: [25, undefined] }],
    }
    const node = buildChartNode('r_e2', 'ele2', pie, box, vp, metrics)!
    const faces = node.paths!.filter((p) => p.stroke === '#ffffff')
    expect(faces).toHaveLength(2)
    // face path apex = wedge center: "M cx cy L …"
    const apex = (d: string) =>
      d
        .match(/-?\d+(\.\d+)?/g)!
        .slice(0, 2)
        .map(Number)
    const [a1, a2] = [apex(faces[0]!.d), apex(faces[1]!.d)]
    expect(a1[0]).toBeGreaterThan(a2[0]!)
    expect(a1[1]).toBeCloseTo(a2[1]!, 5)
  })

  it('doughnut hole uses holePct of outer radius', () => {
    const dough: ChartModel = {
      kind: 'pie',
      holePct: 50,
      categories: ['x', 'y'],
      series: [{ values: [1, 1] }],
    }
    const node = buildChartNode('r_6', 'el6', dough, box, vp, metrics)!
    const w = node.wedges![0]!
    expect(w.innerR).toBeCloseTo(w.outerR / 2, 5)
  })

  it('builds horizontal bar: bars extend along x axis, first category at bottom, larger values give longer bars', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'bar',
      grouping: 'clustered',
      categories: ['Alpha', 'Beta'],
      series: [{ name: 's1', color: '#111111', values: [10, 30] }],
      legendPos: 'b',
    }
    const node = buildChartNode('r_h', 'elh', model, box, vp, metrics)!
    expect(node.bars).toHaveLength(2)
    const [b1, b2] = node.bars
    // PowerPoint default (minMax): the first category is at the bottom
    expect(b1!.y).toBeGreaterThan(b2!.y)
    // The value-30 bar is longer than the value-10 bar (in the width direction)
    expect(b2!.w).toBeGreaterThan(b1!.w)
    // Bar height > 0 and within the box
    for (const b of node.bars) {
      expect(b.h).toBeGreaterThan(0)
      expect(b.x + b.w).toBeLessThanOrEqual(box.w)
    }
  })

  it('horizontal bar honors the manual inner plot layout (labels stay in the reserved strip)', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'bar',
      grouping: 'clustered',
      categories: ['Alpha', 'Beta'],
      series: [{ name: 's1', color: '#111111', values: [10, 30] }],
      // Deck-authored inner rect: decks place hbar frames partly off-slide and
      // rely on this for what stays visible
      plotLayout: { x: 0.2, y: 0.05, w: 0.7, h: 0.8 },
    }
    const node = buildChartNode('r_hl', 'elhl', model, box, vp, metrics)!
    for (const b of node.bars) {
      expect(b.x).toBeCloseTo(0.2 * box.w, 5) // bars start at the manual plot left edge
      expect(b.x + b.w).toBeLessThanOrEqual(0.9 * box.w + 1)
    }
    // Category labels sit inside the reserved left strip, right-aligned to the plot
    const cats = node.labels.filter((l) => l.text === 'Alpha' || l.text === 'Beta')
    expect(cats).toHaveLength(2)
    for (const l of cats) {
      expect(l.x).toBeGreaterThanOrEqual(0)
      expect(l.x).toBeLessThan(0.2 * box.w)
    }
  })

  it('horizontal bar reversed (orientation maxMin): first category on top', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'bar',
      categories: ['Alpha', 'Beta'],
      series: [{ values: [10, 30] }],
      catAxis: { reversed: true },
    }
    const node = buildChartNode('r_h2', 'elh2', model, box, vp, metrics)!
    const [b1, b2] = node.bars
    expect(b1!.y).toBeLessThan(b2!.y)
  })

  it('doughnut honors the manual inner plot rect and skips the 4mm ring on it', () => {
    const model: ChartModel = {
      kind: 'pie',
      holePct: 50,
      categories: ['A', 'B', 'C'],
      series: [{ values: [8, 2, 2] }],
      legendPos: 'b',
      // the title must not shrink/shift the frame the manual rect measures against
      title: 'Chart title',
      plotLayout: { x: 0.2, y: 0.05, w: 0.5, h: 0.5 },
    }
    const node = buildChartNode('r_d', 'eld', model, box, vp, metrics)!
    expect(node.wedges!.length).toBe(3)
    const w0 = node.wedges![0]!
    // Center = manual rect center; radius = half the rect's short side (no ring shrink)
    expect(w0.cx).toBeCloseTo((0.2 + 0.25) * box.w, 3)
    expect(w0.cy).toBeCloseTo((0.05 + 0.25) * box.h, 3)
    expect(w0.outerR).toBeCloseTo(Math.min(0.5 * box.w, 0.5 * box.h) / 2, 3)
  })

  it('legend flows one entry per row inside a too-narrow manual rect, RTL rows right-aligned', () => {
    const model: ChartModel = {
      kind: 'pie',
      categories: [
        'first long legend entry text',
        'second long legend entry text',
        'third long legend entry text',
      ],
      series: [{ values: [5, 3, 2] }],
      legendPos: 'b',
      plotLayout: { x: 0.2, y: 0.05, w: 0.5, h: 0.5 },
      legendLayout: { x: 0.05, xMode: 'edge', y: 0.6, yMode: 'edge', w: 0.3, h: 0.35 },
      legendRtl: true,
    }
    const node = buildChartNode('r_dl', 'eldl', model, box, vp, metrics)!
    const rows = node.labels.filter((l) => String(l.text).includes('legend entry'))
    expect(rows).toHaveLength(3)
    const ys = rows.map((l) => l.y)
    expect(new Set(ys).size).toBe(3) // one row each
    // right-aligned to the rect's right edge: every row ends at x + width ~= rect right
    for (const l of rows) {
      expect(l.x).toBeGreaterThanOrEqual(0.05 * box.w - 1)
    }
    // RTL: each row's swatch sits right of its text start
    for (const swatch of node.swatches) {
      const row = rows.find((l) => Math.abs(l.y - swatch.y + 0) < 20)!
      expect(swatch.x).toBeGreaterThan(row.x)
    }
  })

  it('builds scatter: positioned by two value axes, lineMarker draws points and lines by default', () => {
    const model: ChartModel = {
      kind: 'scatter',
      scatterStyle: 'lineMarker',
      categories: [],
      series: [{ name: 's', color: '#333333', xValues: [1, 2, 4], values: [10, 20, 15] }],
      valAxis: { gridColor: '#E6E6E6' },
      catAxis: { min: 0, max: 5 },
    }
    const node = buildChartNode('r_s', 'els', model, box, vp, metrics)!
    expect(node.markers).toHaveLength(3)
    expect(node.polylines).toHaveLength(1)
    // x=1 < x=2 < x=4 map to monotonically increasing pixel x
    const [m1, m2, m3] = node.markers
    expect(m1!.x).toBeLessThan(m2!.x)
    expect(m2!.x).toBeLessThan(m3!.x)
    // The y=20 point sits above (smaller pixel y) the y=10 point
    expect(m2!.y).toBeLessThan(m1!.y)
  })

  it('scatter marker-only style (marker) draws no connecting lines', () => {
    const model: ChartModel = {
      kind: 'scatter',
      scatterStyle: 'marker',
      categories: [],
      series: [{ xValues: [1, 2], values: [1, 2] }],
    }
    const node = buildChartNode('r_s2', 'els2', model, box, vp, metrics)!
    expect(node.markers).toHaveLength(2)
    expect(node.polylines).toHaveLength(0)
  })

  it('builds radar: one closed polygon per series, filled style has semi-transparent fill', () => {
    const model: ChartModel = {
      kind: 'radar',
      radarStyle: 'filled',
      categories: ['Listen', 'Speak', 'Read', 'Write'],
      series: [{ name: 'A', color: '#ED7D31', values: [3, 4, 5, 2] }],
      legendPos: 'b',
    }
    const node = buildChartNode('r_r', 'elr', model, box, vp, metrics)!
    // Grid rings + 1 series polygon (all closed polylines)
    const seriesPoly = node.polylines.filter((p) => p.fill)
    expect(seriesPoly).toHaveLength(1)
    expect(seriesPoly[0]!.closed).toBe(true)
    expect(seriesPoly[0]!.points).toHaveLength(8)
    expect(seriesPoly[0]!.fill).toMatch(/^rgba\(237, 125, 49/)
    // Spokes = 4 radial grid lines
    expect(node.gridLines).toHaveLength(4)
    // All category labels are drawn
    const catLabels = node.labels.filter((l) =>
      ['Listen', 'Speak', 'Read', 'Write'].includes(l.text),
    )
    expect(catLabels).toHaveLength(4)
  })

  it('radar with fewer than 3 vertices falls back to null (upstream shows a chip)', () => {
    const model: ChartModel = {
      kind: 'radar',
      categories: ['a', 'b'],
      series: [{ values: [1, 2] }],
    }
    expect(buildChartNode('r_r2', 'elr2', model, box, vp, metrics)).toBeNull()
  })

  it('builds area: solid polygon closed to the baseline', () => {
    const model: ChartModel = {
      kind: 'area',
      categories: ['a', 'b', 'c'],
      series: [{ name: 's', color: '#70AD47', values: [10, 30, 20] }],
    }
    const node = buildChartNode('r_a', 'ela', model, box, vp, metrics)!
    expect(node.polylines).toHaveLength(1)
    const p = node.polylines[0]!
    expect(p.closed).toBe(true)
    expect(p.fill).toBe('#70AD47')
    // First and last points land on the same baseline y
    expect(p.points[1]).toBeCloseTo(p.points[p.points.length - 1]!, 5)
  })
})

describe('chartSpace default text size reaches every label group', () => {
  const ptToPxAt = (pt: number) => (pt * 96) / 72 // vp scale is 1280/12192000EMU ≈ 96dpi ⇒ px = pt×96/72×(scale)
  it('category + value labels fall back to defaultTextPt, not 10pt', () => {
    const model: ChartModel = {
      kind: 'bar',
      barDir: 'col',
      grouping: 'clustered',
      categories: ['A', 'B'],
      series: [{ name: 'S', values: [1, 2] }],
      defaultTextPt: 18,
    }
    const node = buildChartNode('r_1', 'el1', model, box, vp, metrics)!
    const sizes = new Set(node.labels.map((l) => Math.round(l.fontSizePx)))
    const scale = vp.scale
    expect(sizes.has(Math.round(ptToPxAt(18) * scale))).toBe(true)
    expect(sizes.has(Math.round(ptToPxAt(10) * scale))).toBe(false)
  })
})

describe('sunburst / funnel (chartEx)', () => {
  it('merges a row ending at an ancestor with deeper rows sharing the path', () => {
    // Row 0 ends at "Stem" (its own value); rows 1-2 are leaves under the same "Stem"
    const model: ChartModel = {
      kind: 'sunburst',
      categories: ['', 'Leaf1', 'Leaf2'],
      series: [{ values: [10, 20, 30] }],
      sunburst: {
        levels: [
          ['', 'Leaf1', 'Leaf2'],
          ['Stem', 'Stem', 'Stem'],
        ],
        sizes: [10, 20, 30],
      },
    }
    const node = buildChartNode('r_1', 'el1', model, box, vp, metrics)!
    const stemWedges = node.wedges!.filter(
      (w) => w.innerR === Math.min(...node.wedges!.map((x) => x.innerR)),
    )
    // One merged "Stem" ring segment spanning the full circle, not two siblings
    expect(stemWedges).toHaveLength(1)
    expect(stemWedges[0]!.sweepDeg).toBeCloseTo(360)
    // Two leaf segments on the outer ring (the ancestor's own 10 leaves a gap)
    expect(node.wedges!.length).toBe(3)
  })

  it('funnel draws centered bars with category labels', () => {
    const model: ChartModel = {
      kind: 'funnel',
      categories: ['A', 'B'],
      series: [{ values: [50, 100] }],
      gapWidthPct: 6,
    }
    const node = buildChartNode('r_1', 'el1', model, box, vp, metrics)!
    expect(node.bars).toHaveLength(2)
    // Widest bar is centered: symmetric margins
    const b = node.bars[1]!
    expect(Math.abs(b.x - (node.box.w - (b.x + b.w)))).toBeLessThan(30)
    expect(node.bars[1]!.w).toBeCloseTo(node.bars[0]!.w * 2, 0)
  })
})

describe('horizontal bar series order and labels (python-pptx barH sheets)', () => {
  const barHModel: ChartModel = {
    kind: 'bar',
    barDir: 'bar',
    categories: ['Foo', 'Bar'],
    series: [
      { name: 'Series 1', color: '#4472C4', values: [1.2, 2.3], dataLabels: true },
      { name: 'Series 2', color: '#ED7D31', values: [4.5, 5.6], dataLabels: true },
    ],
    legendPos: 'r',
    dataLabels: true,
  } as any

  it('series 1 sits nearest the category axis (bottom of each group)', () => {
    const node = buildChartNode('r_1', 'el1', barHModel, box, vp, metrics)!
    // two bars per category; within a group the series-1 bar has the LARGER y
    const s1 = node.bars.filter((b) => b.color === '#4472C4')
    const s2 = node.bars.filter((b) => b.color === '#ED7D31')
    expect(s1[0]!.y).toBeGreaterThan(s2[0]!.y)
  })

  it('legend lists series in reverse (Series 2 first)', () => {
    const node = buildChartNode('r_1', 'el1', barHModel, box, vp, metrics)!
    const legendTexts = node.labels.filter((l) => l.text.startsWith('Series')).map((l) => l.text)
    expect(legendTexts[0]).toBe('Series 2')
  })
})

describe('composite data labels (c:showSerName/showCatName)', () => {
  it('prepends series and category names to the value', () => {
    const m: ChartModel = {
      kind: 'bar',
      barDir: 'bar',
      categories: ['Category 1'],
      series: [{ name: 'Series 2', color: '#ED7D31', values: [2.4], dataLabels: true }],
      dataLabels: true,
      dataLabelSerName: true,
      dataLabelCatName: true,
    } as any
    const node = buildChartNode('r_1', 'el1', m, box, vp, metrics)!
    expect(node.labels.some((l) => l.text === 'Series 2, Category 1, 2.4')).toBe(true)
  })
})

describe('size-aware tick cap', () => {
  const mk = (): ChartModel =>
    ({
      kind: 'bar',
      categories: ['A', 'B'],
      series: [{ name: 'S', color: '#4472C4', values: [12.3, 8] }],
    }) as any

  it('a short chart steps the unit up the 1/2/5 ladder (range 13 -> unit 5)', () => {
    const small = { ...box, h: 110 }
    const node = buildChartNode('r_1', 'el1', mk(), small, vp, metrics)!
    const ticks = node.labels.filter((l) => /^\d+$/.test(l.text)).map((l) => Number(l.text))
    expect(Math.max(...ticks)).toBe(15)
    expect(ticks).toContain(5)
    expect(ticks).not.toContain(2)
  })

  it('a tall chart keeps the dense ratio-rule unit', () => {
    const tall = { ...box, h: 900 }
    const node = buildChartNode('r_1', 'el1', mk(), tall, vp, metrics)!
    const ticks = node.labels.filter((l) => /^\d+$/.test(l.text)).map((l) => Number(l.text))
    expect(ticks).toContain(2)
  })
})

describe('chart wave2: palette idx colors, multi-level cats, barH hidden labels', () => {
  it('automatic series colors key off paletteIdx, not document order', () => {
    const m: ChartModel = {
      kind: 'bar',
      categories: ['A'],
      series: [
        { values: [1], paletteIdx: 2 },
        { values: [2], paletteIdx: 0 },
      ],
      themePalette: ['#111111', '#222222', '#333333'],
    } as any
    const node = buildChartNode('r_1', 'el1', m, box, vp, metrics)!
    const colors = node.bars.map((b) => b.color)
    expect(colors[0]).toBe('#333333')
    expect(colors[1]).toBe('#111111')
  })

  it('renders outer-level group labels centered under their spans', () => {
    const m: ChartModel = {
      kind: 'bar',
      categories: ['SF', 'LA', 'NY', 'Albany'],
      series: [{ values: [1, 2, 3, 4] }],
      categoryGroups: [
        { label: 'CA', start: 0 },
        { label: 'NY2', start: 2 },
      ],
    } as any
    const node = buildChartNode('r_1', 'el1', m, box, vp, metrics)!
    const ca = node.labels.find((l) => l.text === 'CA')!
    const ny = node.labels.find((l) => l.text === 'NY2')!
    expect(ca).toBeTruthy()
    expect(ny.x).toBeGreaterThan(ca.x)
    // group row sits below the leaf category labels
    const leaf = node.labels.find((l) => l.text === 'SF')!
    expect(ca.y).toBeGreaterThan(leaf.y)
  })

  it('reversed category axis (maxMin) mirrors the group label spans', () => {
    const m: ChartModel = {
      kind: 'bar',
      categories: ['SF', 'LA', 'NY', 'Albany'],
      series: [{ values: [1, 2, 3, 4] }],
      catAxis: { reversed: true },
      categoryGroups: [
        { label: 'CA', start: 0 },
        { label: 'NY2', start: 2 },
      ],
    } as any
    const node = buildChartNode('r_1', 'el1', m, box, vp, metrics)!
    const ca = node.labels.find((l) => l.text === 'CA')!
    const ny = node.labels.find((l) => l.text === 'NY2')!
    // categories render right-to-left, so CA's span now sits on the right
    expect(ca.x).toBeGreaterThan(ny.x)
  })

  it('barH with tickLblPos none draws no category labels', () => {
    const m: ChartModel = {
      kind: 'bar',
      barDir: 'bar',
      categories: ['Category 1', 'Category 2'],
      series: [{ values: [1, 2] }],
      catAxis: { tickLblHidden: true },
    } as any
    const node = buildChartNode('r_1', 'el1', m, box, vp, metrics)!
    expect(node.labels.some((l) => l.text.startsWith('Category'))).toBe(false)
  })
})

describe('legend swatch metrics (PowerPoint ~0.5em squares)', () => {
  it('side legend swatches are half-em and reserve a tight width', () => {
    const node = buildChartNode('r_1', 'el1', lineModel, box, vp, metrics)!
    for (const sw of node.swatches) {
      expect(sw.w).toBeLessThan(20)
      expect(Math.abs(sw.w - sw.h)).toBeLessThan(1)
    }
  })
})

describe('buildBar3DNode (c:bar3DChart true 3D stage)', () => {
  const bar3DModel: ChartModel = {
    kind: 'bar',
    grouping: 'standard',
    categories: ['C1', 'C2', 'C3', 'C4'],
    series: [
      { name: 'S1', values: [4.3, 2.5, 3.5, 4.5] },
      { name: 'S2', values: [2.4, 4.4, 1.8, 2.8] },
      { name: 'S3', values: [2, 2, 3, 5] },
    ],
    legendPos: 'r',
    bar3D: { rotX: 15, rotY: 20, depthPct: 100, rAngAx: true, gapDepthPct: 150, serAxLabels: true },
  }

  it('draws three faces per bar in painter order (back series first)', () => {
    const node = buildChartNode('r3d', 'e3d', bar3DModel, box, vp, metrics)!
    // 12 bars × 3 faces (top/right/front)
    expect(node.paths!.length).toBe(36)
    // front face of the first-emitted (back row, series 3) bar is the series-3 palette color
    expect(node.paths![2]!.fill).toBe('#A5A5A5')
  })

  it('3D value axis snaps to the data ceiling without headroom (max 5, not 6)', () => {
    const node = buildChartNode('r3d2', 'e3d2', bar3DModel, box, vp, metrics)!
    const tickTexts = node.labels.filter((l) => /^\d+$/.test(l.text)).map((l) => l.text)
    expect(tickTexts).toContain('5')
    expect(tickTexts).not.toContain('6')
  })

  it('labels series names along the depth axis and categories along the leaning front edge', () => {
    const node = buildChartNode('r3d3', 'e3d3', bar3DModel, box, vp, metrics)!
    // series names appear twice: legend + depth axis
    expect(node.labels.filter((l) => l.text === 'S2').length).toBe(2)
    const c1 = node.labels.find((l) => l.text === 'C1')!
    const c4 = node.labels.find((l) => l.text === 'C4')!
    expect(c4.y).toBeGreaterThan(c1.y) // category axis leans down to the right
  })

  it('stacked 3D bars stand on the stage end on end', () => {
    const stacked = { ...bar3DModel, grouping: 'stacked' as const }
    const node = buildChartNode('r3d4', 'e3d4', stacked, box, vp, metrics)!
    expect(node.bars).toHaveLength(0)
    expect(node.paths!.length).toBe(36)
    expect(node.labels.map((l) => l.text)).toContain('12')
  })
})

describe('buildArea3DNode (c:area3DChart true 3D stage)', () => {
  const area3DModel: ChartModel = {
    kind: 'area',
    grouping: 'standard',
    categories: ['', '', '', '', ''],
    series: [
      { name: 'Series 1', values: [32, 28, 12, 15, 28] },
      { name: 'Series 2', values: [12, 12, 18, 24, 28] },
    ],
    area3D: { rotX: 15, rotY: 20, gapDepthPct: 150, serAxLabels: false },
  }

  it('standard grouping extrudes one ribbon per series, back row first', () => {
    const node = buildChartNode('a3d', 'ea3d', area3DModel, box, vp, metrics)!
    // per series: 4 roof segments + 1 end cap + 1 front silhouette
    expect(node.paths!.length).toBe(12)
    // back row (series 2) emits first; its front silhouette is the series-2 palette color
    expect(node.paths![5]!.fill).toBe('#ED7D31')
    expect(node.paths![11]!.fill).toBe('#4472C4')
  })

  it('stacked grouping piles all series into a single ribbon with one exposed roof', () => {
    const stacked = { ...area3DModel, grouping: 'stacked' as const }
    const node = buildChartNode('a3d2', 'ea3d2', stacked, box, vp, metrics)!
    // 2 front bands + 2 end caps + 4 roof segments (topmost series only)
    expect(node.paths!.length).toBe(8)
  })

  it('3D value axis snaps to the data ceiling without headroom and thins ticks to the stage height', () => {
    const node = buildChartNode('a3d3', 'ea3d3', area3DModel, box, vp, metrics)!
    const tickTexts = node.labels.map((l) => l.text)
    expect(tickTexts).toContain('35')
    expect(tickTexts).not.toContain('40')
  })

  it('percentStacked pins the axis to 0-100%', () => {
    const pct = { ...area3DModel, grouping: 'percentStacked' as const }
    const node = buildChartNode('a3d4', 'ea3d4', pct, box, vp, metrics)!
    expect(node.labels.some((l) => l.text === '100%')).toBe(true)
  })
})

// ── Plot-area geometry & axis calibration (PPT-measured, python-pptx/aspose corpus) ──

describe('axis calibration', () => {
  const negModel: ChartModel = {
    kind: 'bar',
    barDir: 'col',
    grouping: 'clustered',
    categories: ['C1', 'C2'],
    series: [{ name: 'A', values: [-4, 5] }],
    valAxis: { gridColor: '#E6E6E6' },
  }

  it('reversed value axis flips the mapping (maxMin: min renders at the top)', () => {
    const normal = buildChartNode('n', 'e', negModel, box, vp, metrics)!
    const reversed = buildChartNode(
      'r',
      'e',
      { ...negModel, valAxis: { reversed: true } },
      box,
      vp,
      metrics,
    )!
    const yNormal = normal.bars.map((b) => b.y)
    const yReversed = reversed.bars.map((b) => b.y)
    // The negative bar hangs below the zero line normally, above it when reversed
    expect(yNormal[0]!).toBeGreaterThan(yNormal[1]!)
    expect(yReversed[0]!).toBeLessThan(yReversed[1]!)
    // Bar rects keep their real extent under the flipped mapping (Bugbot: h collapsed to 0.5)
    for (const b of [...normal.bars, ...reversed.bars]) expect(b.h).toBeGreaterThan(20)
  })

  it('a range spanning zero puts the category axis and its labels at the zero line', () => {
    const node = buildChartNode('z', 'e', negModel, box, vp, metrics)!
    const xAxis = node.axisLines[0]!
    // zero sits strictly inside the plot, not at its bottom
    const plotBottom = Math.max(...node.gridLines.map((g) => g.y1))
    expect(xAxis.y1).toBeLessThan(plotBottom - 10)
    // category labels hug the axis line, not the frame bottom
    const cat = node.labels.find((l) => l.text === 'C1')!
    expect(Math.abs(cat.y - xAxis.y1)).toBeLessThan(30)
  })

  it('explicit majorUnit/minorUnit drive tick spacing and minor subdivision', () => {
    const model: ChartModel = {
      kind: 'line',
      categories: ['a', 'b'],
      series: [{ name: 'A', values: [1, 14] }],
      valAxis: {
        min: -2,
        max: 15,
        majorUnit: 2,
        minorUnit: 0.5,
        gridColor: '#0000FF',
        minorGridColor: '#FF0000',
      },
    }
    const node = buildChartNode('u', 'e', model, box, vp, metrics)!
    const majors = node.gridLines.filter((g) => g.color === '#0000FF')
    const minors = node.gridLines.filter((g) => g.color === '#FF0000')
    // ticks -2..14 step 2 → 9 majors; minor slots k=1..33 minus the 8 major-coincident ones
    expect(majors).toHaveLength(9)
    expect(minors.length).toBe(25)
  })

  it('no-style-part charts default to the dark PPT gridline grays', () => {
    const model: ChartModel = {
      kind: 'line',
      categories: ['a', 'b'],
      series: [{ name: 'A', values: [1, 4] }],
      valAxis: { gridColor: '#E6E6E6', gridColorAuto: true, minorGridAuto: true },
    }
    const node = buildChartNode('g', 'e', model, box, vp, metrics)!
    expect(node.gridLines.some((g) => g.color === '#868686')).toBe(true)
    expect(node.gridLines.some((g) => g.color === '#B7B7B7')).toBe(true)
    // with a style part, the explicit-ish default stays light and minors stay hidden
    const styled = buildChartNode('g2', 'e', { ...model, hasStylePart: true }, box, vp, metrics)!
    expect(styled.gridLines.every((g) => g.color === '#E6E6E6')).toBe(true)
  })

  it('overlay axis titles reserve no plot space', () => {
    const base: ChartModel = {
      kind: 'line',
      categories: ['a', 'b'],
      series: [{ name: 'A', values: [1, 4] }],
      valAxis: { title: 'Primary', gridColor: '#E6E6E6' },
    }
    const reserved = buildChartNode('t1', 'e', base, box, vp, metrics)!
    const overlay = buildChartNode(
      't2',
      'e',
      { ...base, valAxis: { title: 'Primary', titleOverlay: true, gridColor: '#E6E6E6' } },
      box,
      vp,
      metrics,
    )!
    const left = (n: typeof reserved) => Math.min(...n.gridLines.map((g) => g.x1))
    expect(left(overlay)).toBeLessThan(left(reserved) - 10)
  })

  it('garbage-baseline tick labels reserve a formatted-zero slot, not the full label width', () => {
    // Aspose INT_MIN baseline (ChartEntities measured): nothing draws, but PowerPoint
    // keeps a slot ≈ the formatted zero plus the top half-label headroom
    const base: ChartModel = {
      kind: 'line',
      categories: ['a', 'b'],
      series: [{ name: 'A', values: [1, 14] }],
      valAxis: { min: -2, max: 15, majorUnit: 2, numFmt: '0.0%', gridColor: '#E6E6E6' },
    }
    const normal = buildChartNode('n', 'e', base, box, vp, metrics)!
    const garbage = buildChartNode(
      'g',
      'e',
      { ...base, valAxis: { ...base.valAxis, tickLblGarbage: true } },
      box,
      vp,
      metrics,
    )!
    const left = (n: typeof normal) => Math.min(...n.gridLines.map((g) => g.x1))
    const top = (n: typeof normal) => Math.min(...n.gridLines.map((g) => Math.min(g.y1, g.y2)))
    // narrower than the real labels ("1400.0%") but wider than no reserve at all
    expect(left(garbage)).toBeLessThan(left(normal) - 5)
    expect(left(garbage)).toBeGreaterThan(40)
    // headroom kept: same plot top as with drawn labels
    expect(Math.abs(top(garbage) - top(normal))).toBeLessThan(1)
    expect(garbage.labels.every((l) => !/%$/.test(l.text))).toBe(true)
  })

  it('value tick labels honor the axis numFmt', () => {
    const model: ChartModel = {
      kind: 'line',
      categories: ['a', 'b'],
      series: [{ name: 'A', values: [0.2, 0.8] }],
      valAxis: { numFmt: '0%' },
    }
    const node = buildChartNode('f', 'e', model, box, vp, metrics)!
    expect(node.labels.some((l) => /%$/.test(l.text))).toBe(true)
  })

  it('a number format keeps the text written around its digits, and scales by its trailing commas', () => {
    const ticks = (numFmt: string, values: number[]) =>
      buildChartNode(
        'f',
        'e',
        {
          kind: 'line',
          categories: ['a', 'b'],
          series: [{ name: 'A', values }],
          valAxis: { numFmt },
        },
        box,
        vp,
        metrics,
      )!.labels.map((l) => l.text)
    expect(ticks('$0.0"M"', [40, 120])).toContain('$120.0M')
    expect(ticks('0"%"', [40, 120])).toContain('120%')
    expect(ticks('#,##0,"k"', [40000, 120000])).toContain('120k')
    expect(ticks('[$\u20AC-407]#,##0', [4000, 12000])).toContain('\u20AC12,000')
    expect(ticks('$0.0"M"', [-120, 40])).toContain('-$120.0M')
    const optional = ticks('#,##0.##', [1000, 5000])
    expect(optional).toContain('5,000')
    expect(optional.some((t) => t.includes('.'))).toBe(false)
    expect(ticks('0.0#', [0.25, 1.5])).toEqual(expect.arrayContaining(['0.0', '0.2']))
    // not a plain number: the value is printed as it is
    expect(ticks('0.00E+00', [40, 120])).toContain('120')
  })

  it('pure line charts stack in stacked/percentStacked grouping', () => {
    const model: ChartModel = {
      kind: 'line',
      grouping: 'stacked',
      categories: ['a', 'b'],
      series: [
        { name: 'A', values: [2, 3] },
        { name: 'B', values: [4, 5] },
      ],
    }
    const node = buildChartNode('ls', 'e', model, box, vp, metrics)!
    // series B draws at the cumulative value (6/8), so its axis shows ticks up to 8
    expect(node.labels.some((l) => l.text === '8')).toBe(true)
    const [a, b] = node.polylines
    expect(b!.points[1]!).toBeLessThan(a!.points[1]!)
  })
})

describe('chartSpace default text color + legacy line width', () => {
  it('defaultTextColor drives tick labels, legend text, the title and outside data labels', () => {
    const model: ChartModel = {
      ...lineModel,
      title: 'T',
      valAxis: { gridColor: '#E6E6E6' },
      defaultTextColor: '#FFFFFF',
      dataLabels: true,
    }
    const node = buildChartNode('r_1', 'el1', model, box, vp, metrics)!
    expect(node.labels.length).toBeGreaterThan(0)
    expect(node.labels.every((l) => l.color === '#FFFFFF')).toBe(true)
  })

  it('no style part: line stroke defaults to 2.25pt; with a style part 1.5pt', () => {
    const legacy = buildChartNode('r_1', 'el1', lineModel, box, vp, metrics)!
    expect(legacy.polylines[0]!.widthPx).toBeCloseTo(ptToPx(2.25, vp.scale), 3)
    const modern = buildChartNode(
      'r_1',
      'el1',
      { ...lineModel, hasStylePart: true },
      box,
      vp,
      metrics,
    )!
    expect(modern.polylines[0]!.widthPx).toBeCloseTo(ptToPx(1.5, vp.scale), 3)
  })
})

describe('per-point picture fills', () => {
  it('paint the bar with the resolved image instead of the series color (c:dPt blipFill)', () => {
    const bar: ChartModel = {
      kind: 'bar',
      categories: ['a', 'b'],
      series: [
        {
          values: [1, 2],
          pointFills: [
            undefined,
            { type: 'image', mediaRef: 'ppt/media/image9.png', mode: 'stretch' },
          ],
        },
      ],
    }
    const media = () => 'data:image/png;base64,AAAA'
    const node = buildChartNode('r_9', 'el9', bar, box, vp, metrics, media)!
    expect(node.bars).toHaveLength(2)
    expect(node.bars[0]!.fill).toBeUndefined()
    expect(node.bars[1]!.fill).toMatchObject({
      kind: 'image',
      dataUrl: 'data:image/png;base64,AAAA',
    })
  })
})

describe('legend top slot under a title with a manual plot layout', () => {
  const base: ChartModel = {
    kind: 'bar',
    barDir: 'col',
    categories: ['T1', 'T2'],
    series: [
      { name: 'Y1', color: '#5B9BD5', values: [1, 2] },
      { name: 'Y2', color: '#ED7D31', values: [2, 3] },
    ],
    title: 'Total output',
    titlePt: 30,
    legendPos: 't',
    plotLayout: { x: 0.05, y: 0.14, w: 0.95, h: 0.73 },
  }
  const legendY = (model: ChartModel) =>
    buildChartNode('lg', 'lg', model, box, vp, metrics)!.labels.find((l) => l.text === 'Y1')!.y
  const titleH = ptToPx(30, vp.scale) * (0.5 + 1.17) - 1

  it('keeps the auto-placed legend below the title row', () => {
    expect(legendY(base)).toBeGreaterThanOrEqual(titleH)
  })

  it('an overlay title reserves nothing', () => {
    expect(legendY({ ...base, titleOverlay: true })).toBeLessThan(titleH)
  })
})
