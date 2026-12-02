/** What a Quick Layout sets is told in the style info and drawn: labels where the file puts them, tick marks, drop and high-low lines. */
import { describe, expect, it } from 'vitest'
import type { ChartModel, Slide } from '@genoffice/pptx-engine'
import { buildRenderSlide } from '../src/build-slide'
import type { ChartRenderNode } from '../src/render-tree'

const SIZE = { cx: 12192000, cy: 6858000 }
const nodeOf = (chart: Partial<ChartModel>, descr?: string) => {
  const el = {
    type: 'chart',
    id: 'c1',
    name: 'Chart',
    ...(descr ? { descr } : {}),
    transform: {
      offset: { x: 0, y: 0, cx: 4000000, cy: 3000000 },
      rot: 0,
      flipH: false,
      flipV: false,
    },
    chart: {
      kind: 'bar',
      categories: ['a', 'b'],
      series: [{ name: 'S', values: [7.3, 3.7] }],
      ...chart,
    },
  }
  const slide = { elements: [el], decorations: [] } as unknown as Slide
  return buildRenderSlide(slide, SIZE, { fitWidthPx: 960 }).nodes[0] as ChartRenderNode
}

describe('chart style info for the parts of a layout', () => {
  it('tells minor gridlines, a data table, tick marks and the axis and line parts, and leaves them out when absent', () => {
    const plain = nodeOf({}).styleInfo!
    for (const key of [
      'minorGridlines',
      'dataTable',
      'dataLabelSpec',
      'valAxisTickOut',
      'catAxisTickOut',
      'catAxisHidden',
      'catAxisLineHidden',
      'dropLines',
      'hiLowLines',
    ] as const)
      expect(plain[key]).toBeUndefined()
    expect(nodeOf({ valAxis: { minorGridAuto: true } }).styleInfo!.minorGridlines).toBe(true)
    expect(nodeOf({ valAxis: { minorGridColor: '#CCCCCC' } }).styleInfo!.minorGridlines).toBe(true)
    const table = { showKeys: true, horzBorder: true, vertBorder: true, outline: true }
    expect(nodeOf({ dataTable: table }).styleInfo!.dataTable).toBe(true)
    expect(
      nodeOf({ valAxis: { majorTickOut: true }, catAxis: { majorTickOut: true, lineHidden: true } })
        .styleInfo,
    ).toMatchObject({ valAxisTickOut: true, catAxisTickOut: true, catAxisLineHidden: true })
    expect(nodeOf({ catAxis: { hidden: true } }).styleInfo!.catAxisHidden).toBe(true)
    expect(nodeOf({ kind: 'line', dropLines: true, hiLowLines: true }).styleInfo).toMatchObject({
      dropLines: true,
      hiLowLines: true,
    })
  })

  it('tells what the labels are on, say and where they sit; plain values need no telling', () => {
    expect(nodeOf({ dataLabels: true }).styleInfo).toMatchObject({ dataLabels: true })
    expect(nodeOf({ dataLabels: true }).styleInfo!.dataLabelSpec).toBeUndefined()
    expect(nodeOf({ dataLabels: true, dataLabelPos: 'inEnd' }).styleInfo!.dataLabelSpec).toEqual({
      on: 'all',
      value: true,
      pos: 'inEnd',
    })
    // a position without labels is not a state of the chart
    expect(nodeOf({ dataLabelPos: 'inEnd' }).styleInfo!.dataLabelSpec).toBeUndefined()
    const two = (a: object, b: object) => [
      { name: 'A', values: [1, 2], ...a },
      { name: 'B', values: [2, 1], ...b },
    ]
    expect(
      nodeOf({ dataLabels: true, series: two({ dataLabels: false }, { dataLabels: true }) })
        .styleInfo!.dataLabelSpec,
    ).toEqual({ on: 'lastSeries', value: true })
    const last = {
      dataLabels: true,
      dLblOnlyPoints: true,
      dLblOverrides: [{ idx: 1, val: true, ser: true, pos: 'r' as const }],
    }
    // labels on single points leave the chart-wide flag off: they still count as labels
    expect(nodeOf({ kind: 'line', series: two(last, last) }).styleInfo).toMatchObject({
      dataLabels: true,
      dataLabelSpec: { on: 'lastPoint', value: true, seriesName: true, pos: 'r' },
    })
    expect(
      nodeOf({
        kind: 'pie',
        dataLabels: true,
        dataLabelsPct: true,
        dataLabelCatName: true,
        series: [{ name: 'S', values: [3, 1], dataLabels: true }],
      }).styleInfo!.dataLabelSpec,
    ).toEqual({ on: 'all', categoryName: true, percent: true })
  })
})

describe('bar labels inside the end', () => {
  const labelOf = (node: ChartRenderNode, text: string) => node.labels.find((l) => l.text === text)!

  it('a column label sits inside the top of its column, not above it', () => {
    const out = nodeOf({ dataLabels: true })
    const inEnd = nodeOf({ dataLabels: true, dataLabelPos: 'inEnd' })
    for (const [i, text] of ['7.3', '3.7'].entries()) {
      const bar = inEnd.bars[i]!
      expect(labelOf(out, text).y).toBeLessThan(out.bars[i]!.y)
      const label = labelOf(inEnd, text)
      expect(label.y).toBeGreaterThan(bar.y)
      expect(label.y + label.fontSizePx).toBeLessThan(bar.y + bar.h)
      // the bars themselves do not move
      expect(bar).toEqual(out.bars[i])
    }
  })

  it('a horizontal bar label ends inside the tip of its bar', () => {
    const out = nodeOf({ barDir: 'bar', dataLabels: true })
    const inEnd = nodeOf({ barDir: 'bar', dataLabels: true, dataLabelPos: 'inEnd' })
    const bar = inEnd.bars[0]!
    expect(labelOf(out, '7.3').x).toBeGreaterThan(bar.x + bar.w)
    expect(labelOf(inEnd, '7.3').x).toBeLessThan(bar.x + bar.w)
    expect(labelOf(inEnd, '7.3').x).toBeGreaterThan(bar.x)
  })
})

describe('one rule for where a bar label sits', () => {
  // two series, so that a stacked chart has two segments to a column
  const series = [
    { name: 'A', values: [7.3, -3.7] },
    { name: 'B', values: [2.6, -1.4] },
  ]
  const place = (chart: Partial<ChartModel>, text: string, bar: number) => {
    const node = nodeOf({ series, dataLabels: true, ...chart })
    const label = node.labels.find((l) => l.text === text)!
    const b = node.bars[bar]!
    const horizontal = chart.barDir === 'bar'
    // along the bar's length: the label's two ends against the bar's two ends
    const w = text.length * label.fontSizePx * 0.6
    return horizontal
      ? { from: label.x - b.x, to: b.x + b.w - label.x, white: label.color === '#FFFFFF', w }
      : { from: label.y - b.y, to: b.y + b.h - label.y, white: label.color === '#FFFFFF', w }
  }
  const kinds = [
    ['clustered column', {}],
    ['stacked column', { grouping: 'stacked' as const }],
    ['100% stacked column', { grouping: 'percentStacked' as const }],
    ['clustered bar', { barDir: 'bar' as const }],
    ['stacked bar', { barDir: 'bar' as const, grouping: 'stacked' as const }],
  ] as const

  it.each(kinds)(
    '%s: inside the end is inside the bar, at the end its value points to',
    (_n, kind) => {
      const horizontal = 'barDir' in kind
      // a positive value: the end is the top of a column, the right of a bar
      const up = place({ ...kind, dataLabelPos: 'inEnd' }, '7.3', 0)
      expect(up.white).toBe(false)
      expect(up.from).toBeGreaterThan(0)
      expect(up.to).toBeGreaterThan(0)
      if (horizontal) expect(up.to).toBeLessThan(up.from)
      else expect(up.from).toBeLessThan(up.to)
      // a negative value: the other end
      const node = nodeOf({ series, dataLabels: true, ...kind, dataLabelPos: 'inEnd' })
      const i = node.bars.findIndex(
        (b, k) => k > 0 && (horizontal ? b.x < node.bars[0]!.x : b.y > node.bars[0]!.y),
      )
      const down = place({ ...kind, dataLabelPos: 'inEnd' }, '-3.7', i)
      expect(down.from).toBeGreaterThan(0)
      expect(down.to).toBeGreaterThan(0)
      if (horizontal) expect(down.from).toBeLessThan(down.to)
      else expect(down.to).toBeLessThan(down.from)
    },
  )

  it('a position the file does not name: beyond the end of a clustered bar, the middle of a stacked segment', () => {
    for (const [name, kind] of kinds) {
      const p = place(kind, '7.3', 0)
      const stacked = name.includes('stacked')
      expect(p.white, name).toBe(stacked)
      // beyond the end: the label lies outside the bar
      if (!stacked) expect(Math.min(p.from, p.to), name).toBeLessThan(0)
      else expect(Math.min(p.from, p.to), name).toBeGreaterThan(0)
    }
  })

  it('centred when the file says so, on a clustered bar too', () => {
    for (const [name, kind] of kinds) {
      const p = place({ ...kind, dataLabelPos: 'ctr' }, '7.3', 0)
      expect(p.white, name).toBe(true)
      expect(Math.min(p.from, p.to), name).toBeGreaterThan(0)
    }
  })
})

describe('parts drawn for a chart this app wrote', () => {
  const app = (chart: Partial<ChartModel>) => nodeOf(chart, 'aislides-chart')
  const stubs = (node: ChartRenderNode, dir: 'h' | 'v') =>
    node.axisLines.filter((l) =>
      dir === 'h'
        ? l.y1 === l.y2 && Math.abs(l.x2 - l.x1) < 10
        : l.x1 === l.x2 && Math.abs(l.y2 - l.y1) < 10,
    )

  it('value tick marks stand left of the axis at every tick, category ones below it at every slot edge', () => {
    const none = app({})
    expect(stubs(none, 'h')).toHaveLength(0)
    const value = app({ valAxis: { majorTickOut: true } })
    const ticks = stubs(value, 'h')
    // one per value label
    const numbers = value.labels.filter(
      (l) => /^\d+(\.\d+)?$/.test(l.text) && l.text !== '7.3' && l.text !== '3.7',
    )
    expect(ticks).toHaveLength(numbers.length)
    expect(ticks.every((t) => t.x2 < t.x1)).toBe(true)
    const category = app({ catAxis: { majorTickOut: true } })
    // two categories: three slot edges
    expect(stubs(category, 'v')).toHaveLength(3)
    expect(stubs(category, 'v').every((t) => t.y2 > t.y1)).toBe(true)
    // no tick marks on an axis that is deleted or has no line
    expect(stubs(app({ valAxis: { majorTickOut: true, hidden: true } }), 'h')).toHaveLength(0)
    expect(stubs(app({ catAxis: { majorTickOut: true, lineHidden: true } }), 'v')).toHaveLength(0)
  })

  it('a deleted axis draws no line, no tick marks and no labels, on a column, a bar and a line chart', () => {
    for (const kind of [{}, { barDir: 'bar' as const }, { kind: 'line' as const }]) {
      const shown = app({ ...kind, catAxis: { majorTickOut: true } })
      const gone = app({ ...kind, catAxis: { majorTickOut: true, hidden: true } })
      const noLine = app({ ...kind, catAxis: { majorTickOut: true, lineHidden: true } })
      // the category axis line and its three tick marks
      expect(shown.axisLines.length - gone.axisLines.length).toBe(4)
      expect(noLine.axisLines).toHaveLength(gone.axisLines.length)
      const names = (node: ChartRenderNode) => node.labels.filter((l) => /^[ab]$/.test(l.text))
      expect(names(shown)).toHaveLength(2)
      expect(names(gone)).toHaveLength(0)
      // an axis that only lost its line keeps its labels
      expect(names(noLine)).toHaveLength(2)
      // and the value axis alike
      const value = app({ ...kind, valAxis: { majorTickOut: true } })
      const valueGone = app({ ...kind, valAxis: { majorTickOut: true, hidden: true } })
      expect(valueGone.axisLines.length).toBeLessThan(value.axisLines.length)
      expect(valueGone.axisLines).toHaveLength(
        app({ ...kind, valAxis: { hidden: true } }).axisLines.length,
      )
    }
  })

  it('a chart from another application is drawn without them, as before', () => {
    const model = { valAxis: { majorTickOut: true }, catAxis: { majorTickOut: true } }
    expect(nodeOf(model).axisLines).toEqual(nodeOf({}).axisLines)
    expect(nodeOf(model).styleInfo).toMatchObject({ valAxisTickOut: true, catAxisTickOut: true })
    const line = { kind: 'line' as const, dropLines: true }
    expect(nodeOf(line).axisLines).toEqual(nodeOf({ kind: 'line' }).axisLines)
  })

  it('drop lines run from the highest point of a category to the axis, high-low lines to its lowest point', () => {
    const series = [
      { name: 'A', values: [7.3, 3.7] },
      { name: 'B', values: [2.1, 5.9] },
    ]
    const plain = app({ kind: 'line', series })
    const added = (node: ChartRenderNode) =>
      node.axisLines.filter((l) => !plain.axisLines.some((p) => p.x1 === l.x1 && p.y1 === l.y1))
    const ys = (node: ChartRenderNode, i: number) =>
      node.polylines.slice(0, 2).map((p) => p.points[2 * i + 1]!)
    const drop = app({ kind: 'line', series, dropLines: true })
    const lines = added(drop)
    expect(lines).toHaveLength(2)
    const axisY = Math.max(...plain.axisLines.map((l) => l.y1))
    lines.forEach((l, i) => {
      expect(l.x1).toBe(drop.polylines[0]!.points[2 * i])
      expect(l.y1).toBe(Math.min(...ys(drop, i)))
      expect(l.y2).toBeCloseTo(axisY, 6)
    })
    const hiLow = added(app({ kind: 'line', series, hiLowLines: true }))
    expect(hiLow).toHaveLength(2)
    hiLow.forEach((l, i) => {
      expect(l.y1).toBe(Math.min(...ys(drop, i)))
      expect(l.y2).toBe(Math.max(...ys(drop, i)))
    })
  })

  it('drop lines end at the category axis where the value axis puts it, not at the foot of the plot', () => {
    // the axis crosses at zero, in the middle of the plot
    const series = [
      { name: 'A', values: [6, -2] },
      { name: 'B', values: [3, -7] },
    ]
    const plain = app({ kind: 'line', series })
    const axisY = plain.axisLines.find((l) => l.y1 === l.y2)!.y1
    const foot = Math.max(...plain.axisLines.map((l) => Math.max(l.y1, l.y2)))
    expect(axisY).toBeLessThan(foot - 20)
    const drop = app({ kind: 'line', series, dropLines: true })
    const lines = drop.axisLines.filter((l) => l.color === '#000000')
    expect(lines).toHaveLength(2)
    const yOf = (si: number, i: number) => drop.polylines[si]!.points[2 * i + 1]!
    // above the axis: from the highest point down to it
    expect([lines[0]!.y1, lines[0]!.y2]).toEqual([yOf(0, 0), axisY])
    // below the axis: from the axis down to the highest point, never on to the foot
    expect([lines[1]!.y1, lines[1]!.y2]).toEqual([axisY, yOf(0, 1)])
    expect(lines[1]!.y2).toBeLessThan(foot)
    // high-low lines join the points themselves and do not involve the axis
    const hiLow = app({ kind: 'line', series, hiLowLines: true }).axisLines.filter(
      (l) => l.color === '#000000',
    )
    expect([hiLow[1]!.y1, hiLow[1]!.y2]).toEqual([yOf(0, 1), yOf(1, 1)])
  })

  it('a line label sits right of its point or on it when the file says so, above it otherwise', () => {
    const series = [{ name: 'A', values: [7.3, 3.7], marker: false }]
    const at = (model: Partial<ChartModel>) => {
      const node = app({ kind: 'line', series, dataLabels: true, ...model })
      const [x, y] = node.polylines[0]!.points
      const label = node.labels.find((l) => l.text === '7.3')!
      return { dx: label.x - x!, dy: label.y + label.fontSizePx / 2 - y! }
    }
    const above = at({})
    expect(above.dy).toBeLessThan(-4)
    expect(above.dx).toBeLessThan(0)
    const right = at({ dataLabelPos: 'r' })
    expect(right.dx).toBeGreaterThan(0)
    expect(Math.abs(right.dy)).toBeLessThan(3)
    const centred = at({ dataLabelPos: 'ctr' })
    expect(centred.dx).toBeLessThan(0)
    expect(Math.abs(centred.dy)).toBeLessThan(3)
  })
})

describe('an X Y chart draws what its layouts set', () => {
  const app = (chart: Partial<ChartModel>) =>
    nodeOf(
      {
        kind: 'scatter',
        scatterStyle: 'lineMarker',
        categories: [],
        series: [{ name: 'Y', values: [2.7, 3.2, 0.8], xValues: [0.7, 1.8, 2.6], noLine: true }],
        ...chart,
      },
      'aislides-chart',
    )
  const plain = app({})

  it('axis titles: the X one under the plot, the Y one on its side, with room made for both', () => {
    const titled = app({ catAxis: { title: 'Days' }, valAxis: { title: 'Units' } })
    const x = titled.labels.find((l) => l.text === 'Days')!
    const y = titled.labels.find((l) => l.text === 'Units')!
    expect(y.rotationDeg).toBe(-90)
    expect(x.rotationDeg).toBeUndefined()
    // the plot gives way: its points move right and it gets shorter
    expect(titled.markers[0]!.x).toBeGreaterThan(plain.markers[0]!.x)
    const foot = (node: ChartRenderNode) => Math.max(...node.axisLines.map((l) => l.y1))
    expect(foot(titled)).toBeLessThan(foot(plain))
    expect(x.y).toBeGreaterThan(foot(titled))
    expect(plain.labels.some((l) => l.text === 'Days')).toBe(false)
  })

  it('tick marks at every tick of an axis that has its line; a deleted Y axis draws neither', () => {
    const ticked = app({ catAxis: { majorTickOut: true }, valAxis: { majorTickOut: true } })
    const numbers = (node: ChartRenderNode) => node.labels.filter((l) => /^[\d.]+$/.test(l.text))
    expect(ticked.axisLines.length - plain.axisLines.length).toBe(numbers(plain).length)
    const gone = app({ valAxis: { majorTickOut: true, hidden: true } })
    expect(gone.axisLines).toHaveLength(plain.axisLines.length - 1)
  })

  it('minor gridlines on either axis, four between two major ones', () => {
    const major = app({ valAxis: { gridColor: '#D9D9D9' }, catAxis: { gridColor: '#D9D9D9' } })
    const minor = app({
      valAxis: { gridColor: '#D9D9D9', minorGridColor: '#EEEEEE' },
      catAxis: { gridColor: '#D9D9D9', minorGridColor: '#EEEEEE' },
    })
    const fine = minor.gridLines.filter((l) => l.color === '#EEEEEE')
    expect(minor.gridLines.length - fine.length).toBe(major.gridLines.length)
    expect(fine.length).toBe(4 * major.gridLines.length)
    expect(fine.some((l) => l.x1 === l.x2)).toBe(true)
    expect(fine.some((l) => l.y1 === l.y2)).toBe(true)
  })

  it('a label right of its point says the X value as the category name', () => {
    const above = app({ dataLabels: true, dataLabelCatName: true })
    const right = app({ dataLabels: true, dataLabelCatName: true, dataLabelPos: 'r' })
    const first = (node: ChartRenderNode) => node.labels.find((l) => l.text === '0.7, 2.7')!
    expect(first(above).y).toBeLessThan(above.markers[0]!.y - above.markers[0]!.r)
    expect(first(right).x).toBeGreaterThan(right.markers[0]!.x)
    expect(
      Math.abs(first(right).y + first(right).fontSizePx / 2 - right.markers[0]!.y),
    ).toBeLessThan(3)
  })

  it('a legend at the right has room beside the plot instead of running out of the chart', () => {
    const right = app({ legendPos: 'r' })
    const name = right.labels.find((l) => l.text === 'Y')!
    const plotRight = Math.max(...right.axisLines.map((l) => l.x2))
    expect(name.x).toBeGreaterThan(plotRight)
    expect(name.x + 8).toBeLessThan(right.box.w)
    expect(plotRight).toBeLessThan(Math.max(...plain.axisLines.map((l) => l.x2)))
  })

  it('the style info tells gridlines on the X axis and a doughnut its hole', () => {
    expect(plain.styleInfo?.catGridlines).toBeUndefined()
    expect(app({ catAxis: { gridColor: '#D9D9D9', minorGridAuto: true } }).styleInfo).toMatchObject(
      { catGridlines: true, catMinorGridlines: true },
    )
    expect(
      nodeOf({ kind: 'pie', holePct: 50, series: [{ name: 'S', values: [3, 1] }] }).styleInfo,
    ).toMatchObject({ kind: 'doughnut', holeSizePct: 50 })
  })
})

describe('drop lines of an area chart', () => {
  it('stand over the fills, from the top of the stack to the category axis', () => {
    const series = [
      { name: 'A', values: [3, 5] },
      { name: 'B', values: [2, 1] },
    ]
    const model = { kind: 'area' as const, grouping: 'stacked' as const, series }
    const plain = nodeOf(model, 'aislides-chart')
    const drop = nodeOf({ ...model, dropLines: true }, 'aislides-chart')
    const lines = drop.polylines.slice(plain.polylines.length)
    expect(lines).toHaveLength(2)
    // drawn after both bands
    expect(drop.polylines.slice(0, plain.polylines.length)).toEqual(plain.polylines)
    const axisY = Math.max(...plain.axisLines.map((l) => l.y1))
    const top = (i: number) =>
      Math.min(
        ...plain.polylines.flatMap((p) =>
          p.points.filter((_, k) => k % 2 === 1 && p.points[k - 1] === lines[i]!.points[0]),
        ),
      )
    lines.forEach((l, i) => {
      expect(l.points[0]).toBe(l.points[2])
      expect(l.points[1]).toBe(top(i))
      expect(l.points[3]).toBeCloseTo(axisY, 6)
    })
    // a chart from another application is drawn without them
    expect(nodeOf({ ...model, dropLines: true }).polylines).toEqual(plain.polylines)
  })
})
