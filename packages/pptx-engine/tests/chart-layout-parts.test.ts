/**
 * The parts a Quick Layout sets beyond title and legend: minor gridlines, labels on part of
 * the chart and their contents and position, tick marks, a hidden category axis, drop and
 * high-low lines, the data table. Each is written as PowerPoint writes it, read back, kept
 * by a later edit, and left out of a kind that cannot carry it.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { addChart, createBlankPptx, editChartElement, openPptx, savePptx } from '../src/index'
import { chartLabelSpec } from '../src/chart-subkind'
import type { NewChartKind } from '../src/chart-insert'
import type { ChartElement } from '../src/types'

const OFF = { x: 914400, y: 914400, cx: 5486400, cy: 3200400 }
const ROWS = {
  categories: ['A', 'B', 'C'],
  series: [
    { name: 'Series 1', values: [1, 2, 3] },
    { name: 'Series 2', values: [3, 2, 1] },
  ],
}
type Opened = Awaited<ReturnType<typeof openPptx>>
type Patch = Parameters<typeof editChartElement>[3]
const chartOf = (opened: Opened) =>
  opened.deck.slides[0]!.elements.find((e) => e.type === 'chart') as ChartElement
async function saved(opened: Opened) {
  const bytes = await savePptx(opened)
  const xml = await (await JSZip.loadAsync(bytes)).file('ppt/charts/chart1.xml')!.async('string')
  const reopened = await openPptx(bytes)
  return { xml, reopened, chart: chartOf(reopened).chart }
}
async function edited(kind: NewChartKind, ...patches: Patch[]) {
  let opened = await openPptx(await createBlankPptx())
  addChart(opened, 0, { kind, ...ROWS, offset: OFF })
  let last = await saved(opened)
  for (const patch of patches) {
    opened = last.reopened
    expect(editChartElement(opened, 0, chartOf(opened).id, patch)).toBe(true)
    last = await saved(opened)
  }
  return last
}

const TABLE =
  '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/>' +
  '<c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>'

describe('minor gridlines', () => {
  it('follow the major ones on the value axis, are read back and kept by a data edit', async () => {
    const { xml, chart, reopened } = await edited('bar', { gridlines: true, minorGridlines: true })
    expect(xml).toContain('<c:axPos val="l"/><c:majorGridlines/><c:minorGridlines/>')
    expect(chart.valAxis?.minorGridAuto).toBe(true)
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    expect((await saved(reopened)).xml).toContain('<c:majorGridlines/><c:minorGridlines/>')
  })

  it('are taken off again, and a chart without them writes none', async () => {
    const off = await edited('bar', { minorGridlines: true }, { minorGridlines: false })
    expect(off.xml).not.toContain('minorGridlines')
    expect((await edited('bar', { gridlines: true })).xml).not.toContain('minorGridlines')
  })
})

const FLAGS = (val: 0 | 1, ser: 0 | 1 = 0) =>
  `<c:showLegendKey val="0"/><c:showVal val="${val}"/><c:showCatName val="0"/>` +
  `<c:showSerName val="${ser}"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>`
const NO_LABELS = `<c:dLbls>${FLAGS(0)}</c:dLbls>`

describe('labels on the last series, inside the end of its bars', () => {
  const spec = { on: 'lastSeries', value: true, pos: 'inEnd' } as const
  const ON_SERIES = `<c:dLbls><c:dLblPos val="inEnd"/>${FLAGS(1)}</c:dLbls><c:cat>`

  it('are the last series own labels, with the plot saying none; read back and kept by a data edit', async () => {
    const { xml, chart, reopened } = await edited('bar', { dataLabelSpec: spec })
    expect(xml.match(/<c:dLblPos val="inEnd"\/>/g)).toHaveLength(1)
    expect(xml.slice(xml.lastIndexOf('<c:ser>'))).toContain(ON_SERIES)
    expect(xml).toContain(`</c:ser>${NO_LABELS}`)
    expect(chart.series.map((s) => !!s.dataLabels)).toEqual([false, true])
    expect(chart.dataLabelPos).toBe('inEnd')
    expect(chartLabelSpec(chart)).toEqual(spec)
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    expect(chartLabelSpec((await saved(reopened)).chart)).toEqual(spec)
  })

  it('labels switched on by themselves are the values of every series again; switched off, none', async () => {
    const all = await edited('bar', { dataLabelSpec: spec }, { dataLabels: true })
    expect(all.xml).toContain(`</c:ser><c:dLbls>${FLAGS(1)}</c:dLbls>`)
    expect(all.xml).not.toContain('dLblPos')
    expect(chartLabelSpec(all.chart)).toBeUndefined()
    const none = await edited('bar', { dataLabelSpec: spec }, { dataLabels: false })
    expect(none.xml).not.toContain('<c:showVal val="1"/>')
    expect(none.chart.dataLabels).toBeFalsy()
  })

  it('a line chart, which has no such position, is not given one', async () => {
    const line = await edited('lineNoMarkers', { dataLabelSpec: spec })
    expect(line.xml).toContain('<c:showVal val="1"/>')
    expect(line.xml).not.toContain('dLblPos')
    const changed = await edited('bar', { dataLabelSpec: spec }, { kind: 'lineMarkers' })
    expect(changed.xml).not.toContain('dLblPos')
    expect(chartLabelSpec(changed.chart)).toEqual({ on: 'lastSeries', value: true })
  })
})

describe('value and series name on the last point of every series', () => {
  const spec = { on: 'lastPoint', value: true, seriesName: true } as const
  const point = (pos = '') =>
    `<c:dLbls><c:dLbl><c:idx val="2"/>${pos}${FLAGS(1, 1)}</c:dLbl>${FLAGS(0)}</c:dLbls><c:cat>`

  it('each series labels its last point alone; the series and the plot say none', async () => {
    const { xml, chart, reopened } = await edited('bar', { dataLabelSpec: spec })
    expect(xml.split(point()).length - 1).toBe(2)
    expect(xml).toContain(`</c:ser>${NO_LABELS}`)
    for (const s of chart.series) {
      expect(s.dLblOnlyPoints).toBe(true)
      expect(s.dLblOverrides).toEqual([expect.objectContaining({ idx: 2, val: true, ser: true })])
    }
    expect(chartLabelSpec(chart)).toEqual(spec)
    // a title edit keeps them, and an edit of the data moves them to the new last point
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    const titled = await saved(reopened)
    expect(chartLabelSpec(titled.chart)).toEqual(spec)
    editChartElement(titled.reopened, 0, chartOf(titled.reopened).id, {
      categories: ['A', 'B', 'C', 'D', 'E'],
      series: [{ name: 'Only', values: [1, 2, 3, 4, 5] }],
    })
    const longer = await saved(titled.reopened)
    expect(longer.xml).toContain('<c:dLbl><c:idx val="4"/>')
    expect(longer.xml.match(/<c:dLbl>/g)).toHaveLength(1)
    expect(chartLabelSpec(longer.chart)).toEqual(spec)
  })

  it('on a line the label sits right of the point; a column drops that position', async () => {
    const right = { ...spec, pos: 'r' } as const
    const line = await edited('lineNoMarkers', { dataLabelSpec: right })
    expect(line.xml.split(point('<c:dLblPos val="r"/>')).length - 1).toBe(2)
    expect(line.chart.series[0]!.dLblOverrides![0]!.pos).toBe('r')
    expect(chartLabelSpec(line.chart)).toEqual(right)
    const column = await edited('lineNoMarkers', { dataLabelSpec: right }, { kind: 'bar' })
    expect(column.xml).not.toContain('dLblPos')
    expect(chartLabelSpec(column.chart)).toEqual(spec)
  })
})

describe('labels on part of a chart whose series are written by hand', () => {
  const XY = { categories: ['0.7', '1.8', '2.6'], series: [{ name: 'Y', values: [2.7, 3.2, 0.8] }] }
  const cases = [
    ['scatterStraightMarkers', XY, 1],
    [
      'bubble',
      { categories: XY.categories, series: [...XY.series, { name: 'Size', values: [10, 4, 8] }] },
      1,
    ],
    [
      'stockHLC',
      {
        categories: ['d1', 'd2', 'd3'],
        series: [
          { name: 'High', values: [55, 57, 57] },
          { name: 'Low', values: [11, 12, 13] },
          { name: 'Close', values: [32, 35, 34] },
        ],
      },
      3,
    ],
  ] as const

  it.each(cases)(
    '%s: the last point of every series, and the last series alone',
    async (kind, data, series) => {
      const make = async (dataLabelSpec: Patch['dataLabelSpec']) => {
        const opened = await openPptx(await createBlankPptx())
        addChart(opened, 0, {
          kind,
          categories: [...data.categories],
          series: data.series.map((ser) => ({ name: ser.name, values: [...ser.values] })),
          offset: OFF,
        })
        const first = await saved(opened)
        editChartElement(first.reopened, 0, chartOf(first.reopened).id, { dataLabelSpec })
        return saved(first.reopened)
      }
      const points = await make({ on: 'lastPoint', value: true, seriesName: true })
      expect(points.xml.match(/<c:dLbl><c:idx val="2"\/>/g)).toHaveLength(series)
      expect(chartLabelSpec(points.chart)).toEqual({
        on: 'lastPoint',
        value: true,
        seriesName: true,
      })
      const last = await make({ on: 'lastSeries', value: true })
      expect(last.xml.match(/<c:ser>(?:(?!<\/c:ser>).)*?<c:dLbls>/gs)).toHaveLength(1)
      expect(last.xml.slice(last.xml.lastIndexOf('<c:ser>'))).toContain(
        `<c:dLbls>${FLAGS(1)}</c:dLbls>`,
      )
    },
  )
})

describe('label contents', () => {
  it('a pie says what its layout names, with leader lines on; the plain values stay as they were', async () => {
    const pie = (dataLabelSpec: Patch['dataLabelSpec']) => edited('pie', { dataLabelSpec })
    const named = await pie({ on: 'all', categoryName: true, percent: true })
    expect(named.xml).toContain(
      '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="1"/>' +
        '<c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/>' +
        '<c:showLeaderLines val="1"/></c:dLbls>',
    )
    expect(chartLabelSpec(named.chart)).toEqual({ on: 'all', categoryName: true, percent: true })
    const nameOnly = await pie({ on: 'all', categoryName: true })
    expect(nameOnly.chart.series[0]!.dataLabels).toBe(true)
    expect(chartLabelSpec(nameOnly.chart)).toEqual({ on: 'all', categoryName: true })
    const both = await pie({ on: 'all', value: true, categoryName: true })
    expect(chartLabelSpec(both.chart)).toEqual({ on: 'all', value: true, categoryName: true })
    const plain = await edited('pie', { dataLabels: true })
    expect(plain.xml).toContain(`<c:dLbls>${FLAGS(1)}</c:dLbls>`)
    expect(plain.xml).not.toContain('showLeaderLines')
  })

  it('values centred on the points of a line', async () => {
    const spec = { on: 'all', value: true, pos: 'ctr' } as const
    const { xml, chart } = await edited('lineNoMarkers', { dataLabelSpec: spec })
    expect(xml).toContain(`</c:ser><c:dLbls><c:dLblPos val="ctr"/>${FLAGS(1)}</c:dLbls>`)
    expect(chartLabelSpec(chart)).toEqual(spec)
  })
})

describe('axis parts', () => {
  const OUT = '<c:majorTickMark val="out"/>'

  it('major tick marks stand out from the axis that asks for them, are read back and kept', async () => {
    const value = await edited('bar', { valAxisTickOut: true })
    expect(value.xml).toContain(`<c:axPos val="l"/>${OUT}<c:crossAx val="111111111"/></c:valAx>`)
    expect(value.xml.match(/majorTickMark/g)).toHaveLength(1)
    expect(value.chart.valAxis?.majorTickOut).toBe(true)
    expect(value.chart.catAxis?.majorTickOut).toBeUndefined()
    const both = await edited(
      'bar',
      { valAxisTickOut: true, catAxisTickOut: true, valAxisTitle: 'V', gridlines: true },
      { title: 'T' },
    )
    expect(both.xml.match(/<c:majorTickMark val="out"\/>/g)).toHaveLength(2)
    // after the gridlines and the title, ahead of the crossing
    expect(both.xml).toMatch(
      /<c:majorGridlines\/><c:title>.*?<\/c:title><c:majorTickMark val="out"\/><c:crossAx/s,
    )
    const off = await edited('bar', { valAxisTickOut: true }, { valAxisTickOut: false })
    expect(off.xml).not.toContain('majorTickMark')
  })

  it('the category axis is deleted, or keeps its labels without its line', async () => {
    const gone = await edited('lineNoMarkers', { catAxisHidden: true, valAxisHidden: true })
    expect(gone.xml.match(/<c:delete val="1"\/>/g)).toHaveLength(2)
    expect(gone.chart.catAxis?.hidden).toBe(true)
    const bare = await edited('lineNoMarkers', { catAxisLineHidden: true }, { title: 'T' })
    expect(bare.xml).toContain(
      '<c:axPos val="b"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:crossAx val="222222222"/>',
    )
    expect(bare.chart.catAxis).toMatchObject({ lineHidden: true })
    expect(bare.chart.catAxis?.hidden).toBeFalsy()
    const back = await edited('lineNoMarkers', { catAxisHidden: true }, { catAxisHidden: false })
    expect(back.xml).not.toContain('<c:delete val="1"/>')
  })
})

describe('drop lines and high-low lines of a line chart', () => {
  it('follow the labels of the plot, are read back, kept, and left out of a column chart', async () => {
    const drop = await edited('lineNoMarkers', { dropLines: true }, { title: 'T' })
    expect(drop.xml).toContain(`${NO_LABELS}<c:dropLines/><c:smooth val="0"/>`)
    expect(drop.chart).toMatchObject({ dropLines: true })
    expect(drop.chart.stock).toBeUndefined()
    const hiLow = await edited('lineMarkers', { hiLowLines: true }, { title: 'T' })
    expect(hiLow.xml).toContain(`${NO_LABELS}<c:hiLowLines/><c:marker val="1"/>`)
    expect(hiLow.chart).toMatchObject({ hiLowLines: true })
    // a line chart with high-low lines is still a line chart: its series keep their lines
    expect(hiLow.chart.stock).toBeUndefined()
    expect(hiLow.chart.series.some((s) => s.fromStock)).toBe(false)
    const column = await edited(
      'lineNoMarkers',
      { dropLines: true, hiLowLines: true },
      { kind: 'bar' },
    )
    expect(column.xml).not.toContain('dropLines')
    expect(column.xml).not.toContain('hiLowLines')
    const off = await edited('lineNoMarkers', { dropLines: true }, { dropLines: false })
    expect(off.xml).not.toContain('dropLines')
  })
})

describe('data table', () => {
  it('closes the plot area after the axes with all four parts on, is read back and kept', async () => {
    const { xml, chart, reopened } = await edited('bar', { dataTable: true, legendPos: 'none' })
    expect(xml).toContain(`</c:valAx>${TABLE}</c:plotArea>`)
    expect(xml).not.toContain('<c:legend>')
    expect(chart.dataTable).toMatchObject({
      showKeys: true,
      horzBorder: true,
      vertBorder: true,
      outline: true,
    })
    editChartElement(reopened, 0, chartOf(reopened).id, {
      series: [{ name: 'Only', values: [5, 6, 7] }],
    })
    expect((await saved(reopened)).xml).toContain(`</c:valAx>${TABLE}</c:plotArea>`)
  })

  it('goes with the chart into a bar, line or area kind, and is dropped by a pie', async () => {
    for (const kind of ['barStacked', 'lineMarkers', 'areaStacked'] as const)
      expect((await edited('bar', { dataTable: true }, { kind })).xml).toContain(TABLE)
    const horizontal = await edited('bar', { dataTable: true }, { kind: 'bar', barDir: 'bar' })
    expect(horizontal.xml).toContain(TABLE)
    const pie = await edited('bar', { dataTable: true }, { kind: 'pie' })
    expect(pie.xml).not.toContain('dTable')
    expect((await edited('bar', { dataTable: true }, { dataTable: false })).xml).not.toContain(
      'dTable',
    )
  })
})

describe('axis parts on the kinds that write their own axes', () => {
  const THREE = { ...ROWS, series: [...ROWS.series, { name: 'Series 3', values: [2, 2, 3] }] }
  const XY = { categories: ['0.7', '1.8', '2.6'], series: [{ name: 'Y', values: [2.7, 3.2, 0.8] }] }
  const STOCK = {
    categories: ['d1', 'd2', 'd3'],
    series: [
      { name: 'High', values: [55, 57, 57] },
      { name: 'Low', values: [11, 12, 13] },
      { name: 'Close', values: [32, 35, 34] },
    ],
  }
  const made = async (kind: NewChartKind, data: typeof ROWS, ...patches: Patch[]) => {
    let opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind, ...data, offset: OFF })
    let last = await saved(opened)
    for (const patch of patches) {
      opened = last.reopened
      expect(editChartElement(opened, 0, chartOf(opened).id, patch)).toBe(true)
      last = await saved(opened)
    }
    return last
  }
  const OUT = '<c:majorTickMark val="out"/>'

  it.each(['scatterMarkers', 'bubble'] as const)(
    '%s: gridlines on the X axis, tick marks, a deleted Y axis and labels right of the points',
    async (kind) => {
      const data =
        kind === 'bubble'
          ? { ...XY, series: [...XY.series, { name: 'Size', values: [1, 2, 3] }] }
          : XY
      const grids = await made(
        kind,
        data,
        { catGridlines: true, catMinorGridlines: true, gridlines: true, catAxisTitle: 'X' },
        { title: 'T' },
      )
      // on the X axis: gridlines, then its title; on the Y axis its own gridlines
      expect(grids.xml).toMatch(
        /<c:axPos val="b"\/><c:majorGridlines\/><c:minorGridlines\/><c:title>/,
      )
      expect(grids.xml).toContain('<c:axPos val="l"/><c:majorGridlines/><c:crossAx')
      expect(grids.chart.catAxis?.gridColor).toBeTruthy()
      expect(grids.chart.catAxis?.minorGridAuto).toBe(true)
      const off = await made(kind, data, { catGridlines: true }, { catGridlines: false })
      expect(off.xml).not.toContain('Gridlines')

      const ticks = await made(kind, data, {
        valAxisTickOut: true,
        catAxisTickOut: true,
        valAxisHidden: true,
      })
      expect(ticks.xml.match(/<c:majorTickMark val="out"\/>/g)).toHaveLength(2)
      expect(ticks.xml).toContain(`<c:delete val="1"/><c:axPos val="l"/>${OUT}`)
      expect(ticks.chart.valAxis?.hidden).toBe(true)

      const right = { on: 'all', value: true, categoryName: true, pos: 'r' } as const
      const labels = await made(kind, data, { dataLabelSpec: right }, { title: 'T' })
      expect(labels.xml).toContain('<c:dLbls><c:dLblPos val="r"/>')
      expect(chartLabelSpec(labels.chart)).toEqual(right)
    },
  )

  it('a stock chart: data table, tick marks, a category axis without its line, labels right of the marks', async () => {
    const r = await made(
      'stockHLC',
      STOCK,
      { dataTable: true, catAxisTickOut: true, valAxisTickOut: true, catAxisLineHidden: true },
      { title: 'T' },
    )
    expect(r.xml).toContain(`</c:valAx>${TABLE}</c:plotArea>`)
    expect(r.xml.match(/<c:majorTickMark val="out"\/>/g)).toHaveLength(2)
    expect(r.xml).toMatch(/<c:catAx>(?:(?!<\/c:catAx>).)*<a:ln><a:noFill\/><\/a:ln>/s)
    // still a stock chart
    expect(r.chart.stock).toBeTruthy()
    expect(r.chart.dataTable).toBeTruthy()
    const labels = await made('stockHLC', STOCK, {
      dataLabelSpec: { on: 'all', value: true, pos: 'r' },
    })
    expect(labels.xml).toContain('<c:dLblPos val="r"/>')
  })

  it.each([
    'comboBarLinePrimary',
    'comboBarLineSecondary',
    'comboBarLine',
    'comboAreaColumn',
  ] as const)(
    '%s: overlap, tick marks, a deleted value axis and the data table, kept by a later edit',
    async (kind) => {
      const r = await made(
        kind,
        THREE,
        {
          overlapPct: -25,
          gapWidthPct: 75,
          valAxisTickOut: true,
          valAxisHidden: true,
          dataTable: true,
        },
        { title: 'T' },
      )
      expect(r.xml).toContain('<c:gapWidth val="75"/><c:overlap val="-25"/>')
      expect(r.xml).toContain(`<c:delete val="1"/><c:axPos val="l"/>${OUT}`)
      expect(r.xml).toContain(`${TABLE}</c:plotArea>`)
      expect(r.chart.overlapPct).toBe(-25)
      const none = await made(kind, THREE, { overlapPct: 40 }, { overlapPct: 0, dataTable: false })
      expect(none.xml).not.toContain('<c:overlap')
      expect(none.xml).not.toContain('dTable')
    },
  )

  it('an overlap does not follow a combo into a chart of another kind', async () => {
    const line = await made(
      'comboBarLinePrimary',
      THREE,
      { overlapPct: 40 },
      { kind: 'lineMarkers' },
    )
    expect(line.xml).not.toContain('<c:overlap')
  })

  it('an area chart takes drop lines; a column chart does not', async () => {
    const area = await made('areaStacked', ROWS, { dropLines: true }, { title: 'T' })
    expect(area.xml).toContain('<c:dropLines/><c:axId')
    expect(area.chart.dropLines).toBe(true)
    const column = await made('area', ROWS, { dropLines: true }, { kind: 'bar' })
    expect(column.xml).not.toContain('dropLines')
  })
})
