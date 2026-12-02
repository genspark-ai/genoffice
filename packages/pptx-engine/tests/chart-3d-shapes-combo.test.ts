/** Column shapes per series, the data table of the 3-D kinds, and chart types sharing a plot area. */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  addChart,
  createBlankPptx,
  editChartElement,
  getChartElementData,
  markChartEditable,
  openPptx,
  savePptx,
} from '../src/index'
import { parseChartXml } from '../src/chart'
import { buildChartSpaceXml, type ChartPlotSpec, type NewChartKind } from '../src/chart-insert'
import type { ChartElement } from '../src/types'

const OFF = { x: 914400, y: 914400, cx: 5486400, cy: 3200400 }
const ROWS = {
  categories: ['Category 1', 'Category 2', 'Category 3'],
  series: [
    { name: 'Series 1', values: [4.3, 2.5, 3.5] },
    { name: 'Series 2', values: [2.4, 4.4, 1.8] },
    { name: 'Series 3', values: [2, 2, 3] },
  ],
}
type Opened = Awaited<ReturnType<typeof openPptx>>
const chartOf = (opened: Opened) =>
  opened.deck.slides[0]!.elements.find((e) => e.type === 'chart') as ChartElement
async function saved(opened: Opened) {
  const bytes = await savePptx(opened)
  const xml = await (await JSZip.loadAsync(bytes)).file('ppt/charts/chart1.xml')!.async('string')
  const reopened = await openPptx(bytes)
  return { xml, reopened, chart: chartOf(reopened).chart }
}
async function inserted(kind: NewChartKind, more: Record<string, unknown> = {}) {
  const opened = await openPptx(await createBlankPptx())
  addChart(opened, 0, { kind, ...ROWS, offset: OFF, ...more })
  return opened
}
/** A deck whose chart part is `xml`, as if another application had written it */
async function fromFile(xml: string) {
  const opened = await inserted('bar')
  opened.archive.entries.set('ppt/charts/chart1.xml', Buffer.from(xml, 'utf8'))
  const reopened = await openPptx(await savePptx(opened))
  markChartEditable(reopened.deck.slides[0]!, chartOf(reopened).id)
  return reopened
}
const shapesOf = (chart: ChartElement['chart']) => chart.series.map((s) => s.shape)
const kindsOf = (chart: ChartElement['chart']) => chart.series.map((s) => s.plotKind)

describe('column shape of a 3-D series', () => {
  it('is written after the values of its own series and read back', async () => {
    const opened = await inserted('bar3D')
    expect(getChartElementData(opened.deck.slides[0]!, chartOf(opened).id)?.seriesShapes).toEqual([
      'box',
      'box',
      'box',
    ])
    expect(
      editChartElement(opened, 0, chartOf(opened).id, { seriesShapes: { 1: 'cylinder' } }),
    ).toBe(true)
    const { xml, chart, reopened } = await saved(opened)
    expect(xml.match(/<c:shape val="cylinder"\/>/g)).toHaveLength(1)
    expect(xml).toContain('</c:val><c:shape val="cylinder"/></c:ser>')
    // the chart's own shape stays the box PowerPoint writes
    expect(xml).toContain('<c:gapWidth val="150"/><c:shape val="box"/>')
    expect(shapesOf(chart)).toEqual([undefined, 'cylinder', undefined])
    expect(
      getChartElementData(reopened.deck.slides[0]!, chartOf(reopened).id)?.seriesShapes,
    ).toEqual(['box', 'cylinder', 'box'])

    // another edit keeps it; a second series takes its own
    editChartElement(reopened, 0, chartOf(reopened).id, {
      title: 'T',
      seriesShapes: { 2: 'pyramidToMax' },
    })
    const again = await saved(reopened)
    expect(shapesOf(again.chart)).toEqual([undefined, 'cylinder', 'pyramidToMax'])
    // back to a box: nothing is written for the series
    editChartElement(again.reopened, 0, chartOf(again.reopened).id, { seriesShapes: { 1: 'box' } })
    expect(shapesOf((await saved(again.reopened)).chart)).toEqual([
      undefined,
      undefined,
      'pyramidToMax',
    ])
  })

  it('stays with stacked, standard and horizontal bars and leaves with the 3-D type', async () => {
    for (const [kind, barDir] of [
      ['bar3DStacked', undefined],
      ['bar3DStandard', undefined],
      ['bar3D', 'bar'],
    ] as const) {
      const opened = await inserted(kind, barDir ? { barDir } : {})
      editChartElement(opened, 0, chartOf(opened).id, { seriesShapes: { 0: 'cone' } })
      const { chart, reopened } = await saved(opened)
      expect(shapesOf(chart)).toEqual(['cone', undefined, undefined])
      editChartElement(reopened, 0, chartOf(reopened).id, { kind: 'bar' })
      const flat = await saved(reopened)
      expect(flat.xml).not.toContain('<c:shape')
      expect(
        getChartElementData(flat.reopened.deck.slides[0]!, chartOf(flat.reopened).id)?.seriesShapes,
      ).toBeUndefined()
    }
  })

  it('a shape the file gives the whole chart goes to each series on a rebuild', async () => {
    const xml = buildChartSpaceXml({ kind: 'bar3D', ...ROWS, offset: OFF }).replace(
      '<c:shape val="box"/>',
      '<c:shape val="cylinder"/>',
    )
    const opened = await fromFile(xml)
    expect(chartOf(opened).chart.barShape).toBe('cylinder')
    editChartElement(opened, 0, chartOf(opened).id, { seriesShapes: { 0: 'pyramid' } })
    const { chart } = await saved(opened)
    expect(shapesOf(chart)).toEqual(['pyramid', 'cylinder', 'cylinder'])
  })

  it('is not written for a flat chart', async () => {
    const opened = await inserted('bar')
    editChartElement(opened, 0, chartOf(opened).id, { seriesShapes: { 0: 'cone' } })
    expect((await saved(opened)).xml).not.toContain('<c:shape')
  })
})

describe('data table of the 3-D kinds', () => {
  it.each(['bar3D', 'bar3DStandard', 'line3D', 'area3DStacked'] as const)('%s', async (kind) => {
    const opened = await inserted(kind)
    editChartElement(opened, 0, chartOf(opened).id, { dataTable: true })
    const { xml, chart, reopened } = await saved(opened)
    expect(xml).toMatch(/<\/c:(valAx|serAx)><c:dTable>/)
    expect(chart.dataTable).toMatchObject({ showKeys: true, outline: true })
    editChartElement(reopened, 0, chartOf(reopened).id, { dataTable: false })
    expect((await saved(reopened)).chart.dataTable).toBeUndefined()
  })
})

describe('a gradient on a series', () => {
  it('is read with the series', () => {
    const xml = buildChartSpaceXml({ kind: 'bar3D', ...ROWS, offset: OFF }).replace(
      '<c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill>',
      '<c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>' +
        '<a:gs pos="100000"><a:srgbClr val="FFFF00"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>',
    )
    const grad = {
      type: 'gradient' as const,
      stops: [
        { pos: 0, color: '#FF0000' },
        { pos: 1, color: '#FFFF00' },
      ],
      angle: 5400000,
    }
    const model = parseChartXml(xml, undefined, (spPr) =>
      spPr && typeof spPr === 'object' && 'a:gradFill' in spPr ? grad : undefined,
    )!
    expect(model.series[0]!.gradFill).toEqual(grad)
    expect(model.series[1]!.gradFill).toBeUndefined()
    // without a fill resolver nothing is read
    expect(parseChartXml(xml)!.series[0]!.gradFill).toBeUndefined()
  })
})

describe('chart types sharing one plot area', () => {
  const combo = (kind: NewChartKind, plots: ChartPlotSpec[], more: Record<string, unknown> = {}) =>
    buildChartSpaceXml({ kind, ...ROWS, offset: OFF, plots, ...more })

  it('stacked columns under a line stay stacked columns under a line', async () => {
    const opened = await fromFile(
      combo('barStacked', [
        { kind: 'bar', grouping: 'stacked', count: 2 },
        { kind: 'line', grouping: 'standard', count: 1, secondary: true },
      ]),
    )
    const before = chartOf(opened).chart
    expect(before.grouping).toBe('stacked')
    expect(kindsOf(before)).toEqual(['bar', 'bar', 'line'])
    expect(before.series[2]!.secondaryAxis).toBe(true)
    editChartElement(opened, 0, chartOf(opened).id, { title: 'T' })
    const { xml, chart } = await saved(opened)
    expect(xml).toContain('<c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>')
    expect(xml).toContain('<c:overlap val="100"/>')
    expect(chart.grouping).toBe('stacked')
    expect(kindsOf(chart)).toEqual(['bar', 'bar', 'line'])
    expect(chart.series[2]!.secondaryAxis).toBe(true)
    expect(chart.title).toBe('T')
  })

  it('areas with a line, and columns with areas behind them', async () => {
    const areaLine = await fromFile(
      combo('areaStacked', [
        { kind: 'area', grouping: 'stacked', count: 2 },
        { kind: 'line', grouping: 'standard', count: 1, markers: true },
      ]),
    )
    editChartElement(areaLine, 0, chartOf(areaLine).id, { gridlines: true })
    const a = await saved(areaLine)
    expect(a.chart.kind).toBe('area')
    expect(a.chart.grouping).toBe('stacked')
    expect(kindsOf(a.chart)).toEqual(['area', 'area', 'line'])
    expect(a.chart.series[2]!.marker).toBe(true)

    const colArea = await fromFile(
      combo('bar', [
        { kind: 'bar', grouping: 'clustered', count: 1 },
        { kind: 'area', grouping: 'standard', count: 2 },
      ]),
    )
    editChartElement(colArea, 0, chartOf(colArea).id, { title: 'T' })
    const b = await saved(colArea)
    expect(kindsOf(b.chart)).toEqual(['bar', 'area', 'area'])
    expect(b.chart.areaGrouping).toBe('standard')
    expect(b.chart.areaUnderBars).toBeUndefined()
  })

  it('3-D columns with a 3-D line or 3-D areas keep both types and their shapes', async () => {
    for (const second of ['line', 'area'] as const) {
      const opened = await fromFile(
        combo(
          'bar3D',
          [
            { kind: 'bar', grouping: 'clustered', count: 2, threeD: true },
            { kind: second, grouping: 'standard', count: 1, threeD: true },
          ],
          { seriesShapes: [undefined, 'cylinder'] },
        ),
      )
      const before = chartOf(opened).chart
      // only the columns have a column shape to offer
      expect(getChartElementData(opened.deck.slides[0]!, chartOf(opened).id)?.seriesShapes).toEqual(
        ['box', 'cylinder', null],
      )
      expect(before.bar3D).toBeDefined()
      expect(second === 'line' ? before.line3D : before.area3D).toBeDefined()
      editChartElement(opened, 0, chartOf(opened).id, { title: 'T' })
      const { xml, chart } = await saved(opened)
      expect(xml).toContain('<c:bar3DChart>')
      expect(xml).toContain(`<c:${second}3DChart>`)
      expect(xml).toContain('<c:view3D>')
      expect(xml.match(/<c:serAx>/g)).toHaveLength(1)
      expect(kindsOf(chart)).toEqual(['bar', 'bar', second])
      expect(shapesOf(chart)).toEqual([undefined, 'cylinder', undefined])
    }
  })

  it('a series added goes to the last type, one removed leaves it; a type change is a type change', async () => {
    const plots: ChartPlotSpec[] = [
      { kind: 'bar', grouping: 'stacked', count: 2 },
      { kind: 'line', grouping: 'standard', count: 1 },
    ]
    const more = await fromFile(combo('barStacked', plots))
    editChartElement(more, 0, chartOf(more).id, {
      series: [...ROWS.series, { name: 'Series 4', values: [1, 2, 3] }],
    })
    expect(kindsOf((await saved(more)).chart)).toEqual(['bar', 'bar', 'line', 'line'])

    const fewer = await fromFile(combo('barStacked', plots))
    editChartElement(fewer, 0, chartOf(fewer).id, { series: ROWS.series.slice(0, 2) })
    const one = (await saved(fewer)).chart
    expect(one.grouping).toBe('stacked')
    expect(kindsOf(one)).toEqual([undefined, undefined])

    const typed = await fromFile(combo('barStacked', plots))
    editChartElement(typed, 0, chartOf(typed).id, { kind: 'pie' })
    expect((await saved(typed)).chart.kind).toBe('pie')
  })

  it("PowerPoint's own Combo entries are still written as PowerPoint writes them", async () => {
    for (const kind of [
      'comboBarLinePrimary',
      'comboBarLineSecondary',
      'comboAreaColumn',
    ] as const) {
      const opened = await inserted(kind)
      // a rebuild spells the colours out; everything else is the same part
      const plain = (xml: string) => xml.replace(/<a:(schemeClr|srgbClr) val="[^"]+"\/>/g, '')
      const first = (await saved(opened)).xml
      const reopened = await openPptx(await savePptx(opened))
      editChartElement(reopened, 0, chartOf(reopened).id, {})
      expect(plain((await saved(reopened)).xml)).toBe(plain(first))
    }
  })
})
