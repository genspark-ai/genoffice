/** A bubble chart's size column header, single point and single series colours, the stock close mark, and surface charts. */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  addChart,
  createBlankPptx,
  editChartElement,
  getChartElementData,
  openPptx,
  savePptx,
} from '../src/index'
import { parseChartXml } from '../src/chart'
import { bubbleSizeHeaderRefs, workbookCellTexts } from '../src/chart-workbook-read'
import type { ChartElement } from '../src/types'

const OFF = { x: 914400, y: 914400, cx: 5486400, cy: 3200400 }
const ROWS = {
  categories: ['Q1', 'Q2', 'Q3'],
  series: [
    { name: 'East', values: [4, 2, 3] },
    { name: 'West', values: [2, 4, 1] },
  ],
}
const BUBBLE = {
  kind: 'bubble' as const,
  categories: ['0.7', '1.8', '2.6'],
  series: [
    { name: 'Y-Values', values: [2.7, 3.2, 0.8] },
    { name: 'Size', values: [10, 4, 8] },
  ],
}
type Opened = Awaited<ReturnType<typeof openPptx>>
const chartOf = (opened: Opened) =>
  opened.deck.slides[0]!.elements.find((e) => e.type === 'chart') as ChartElement
const dataOf = (opened: Opened) =>
  getChartElementData(opened.deck.slides[0]!, chartOf(opened).id, opened)!
const reopen = async (opened: Opened) => openPptx(await savePptx(opened))
const partOf = async (opened: Opened) =>
  (await JSZip.loadAsync(await savePptx(opened))).file('ppt/charts/chart1.xml')!.async('string')

describe('bubble size column', () => {
  it('reads its header back from the embedded workbook and keeps a rename', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { ...BUBBLE, offset: OFF })
    const saved = await reopen(opened)
    expect(dataOf(saved).series.map((s) => s.name)).toEqual(['Y-Values', 'Size'])
    expect(dataOf(saved).sizeRows).toEqual([1])
    // without the package the header cannot be looked up
    expect(getChartElementData(saved.deck.slides[0]!, chartOf(saved).id)!.series[1]!.name).toBe('')

    // an edit that leaves the data alone writes the header again
    expect(editChartElement(saved, 0, chartOf(saved).id, { title: 'T' })).toBe(true)
    const titled = await reopen(saved)
    expect(dataOf(titled).series[1]!.name).toBe('Size')
    const renamed = [BUBBLE.series[0]!, { name: 'Volume', values: [1, 2, 3] }]
    expect(editChartElement(titled, 0, chartOf(titled).id, { series: renamed })).toBe(true)
    const after = await reopen(titled)
    expect(dataOf(after).series[1]).toEqual({ name: 'Volume', values: [1, 2, 3] })
  })

  it('finds the header cell above each size range', () => {
    const xml =
      '<c:ser><c:bubbleSize><c:numRef><c:f>Sheet1!$C$2:$C$4</c:f></c:numRef></c:bubbleSize></c:ser>' +
      '<c:ser><c:bubbleSize><c:numRef><c:f>Sheet1!$E$1:$E$3</c:f></c:numRef></c:bubbleSize></c:ser>'
    expect(bubbleSizeHeaderRefs(xml)).toEqual(['C1', undefined])
  })

  it('reads shared, inline and missing cells from a compressed workbook', async () => {
    const zip = new JSZip()
    zip.file(
      'xl/sharedStrings.xml',
      '<sst><si><t>Y &amp; more</t></si><si><r><t>Si</t></r><r><t>ze</t></r></si></sst>',
    )
    zip.file(
      'xl/worksheets/sheet1.xml',
      '<worksheet><sheetData><row r="1"><c r="A1"/><c t="s" r="B1"><v>0</v></c>' +
        '<c r="C1" s="1" t="s"><v>1</v></c><c r="D1" t="inlineStr"><is><t>In &lt;line&gt;</t></is></c>' +
        '<c r="E1"><v>7</v></c></row></sheetData></worksheet>',
    )
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
    expect(workbookCellTexts(bytes, ['A1', 'B1', 'C1', 'D1', 'E1', 'F1'])).toEqual([
      undefined,
      'Y & more',
      'Size',
      'In <line>',
      undefined,
      undefined,
    ])
    expect(workbookCellTexts(new Uint8Array([1, 2, 3]), ['B1'])).toEqual([undefined])
  })
})

describe('single point and single series colours', () => {
  it('a bubble point keeps its colour on its data row through a later edit', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { ...BUBBLE, offset: OFF })
    expect(
      editChartElement(opened, 0, chartOf(opened).id, { pointColors: { 0: { 1: '#FF0000' } } }),
    ).toBe(true)
    expect(await partOf(opened)).toMatch(
      /<c:invertIfNegative val="0"\/><c:dPt><c:idx val="1"\/>.*?FF0000.*?<\/c:dPt><c:xVal>/,
    )
    const saved = await reopen(opened)
    expect(dataOf(saved).pointColors).toEqual([[undefined, '#FF0000'], undefined])
    expect(editChartElement(saved, 0, chartOf(saved).id, { title: 'T' })).toBe(true)
    expect(dataOf(await reopen(saved)).pointColors[0]).toEqual([undefined, '#FF0000'])
  })

  it('one series is recoloured and the others stay automatic', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'bar', ...ROWS, offset: OFF })
    expect(
      editChartElement(opened, 0, chartOf(opened).id, { seriesColors: { 1: '#00AA00' } }),
    ).toBe(true)
    const saved = await reopen(opened)
    expect(chartOf(saved).chart.series.map((s) => s.color)).toEqual([undefined, '#00AA00'])
    // the one colour outlives an edit of something else
    expect(editChartElement(saved, 0, chartOf(saved).id, { title: 'T' })).toBe(true)
    expect(chartOf(await reopen(saved)).chart.series.map((s) => s.color)).toEqual([
      undefined,
      '#00AA00',
    ])
    // a second series colour keeps the first
    expect(editChartElement(saved, 0, chartOf(saved).id, { seriesColors: { 0: '#112233' } })).toBe(
      true,
    )
    expect(dataOf(await reopen(saved)).seriesColors).toEqual(['#112233', '#00AA00'])
  })

  it('a series added to a partly coloured chart gets no colour of its own', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'bar', ...ROWS, offset: OFF })
    editChartElement(opened, 0, chartOf(opened).id, { seriesColors: { 0: '#112233' } })
    const saved = await reopen(opened)
    const series = [...ROWS.series, { name: 'North', values: [1, 1, 1] }]
    expect(editChartElement(saved, 0, chartOf(saved).id, { series })).toBe(true)
    expect(chartOf(await reopen(saved)).chart.series.map((s) => s.color)).toEqual([
      '#112233',
      undefined,
      undefined,
    ])
  })
})

describe('stock close mark', () => {
  const HLC = {
    kind: 'stockHLC' as const,
    categories: ['d1', 'd2'],
    series: [
      { name: 'High', values: [55, 57] },
      { name: 'Low', values: [11, 12] },
      { name: 'Close', values: [32, 35] },
    ],
  }

  it('is a dash on the close series of the chart this app writes', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { ...HLC, offset: OFF })
    const { chart } = chartOf(await reopen(opened))
    expect(chart.series.map((s) => !!s.markerDash)).toEqual([false, false, true])
    expect(chart.stock?.appWritten).toBe(true)
  })

  it('leaves the same part from another application unmarked', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { ...HLC, offset: OFF })
    const zip = await JSZip.loadAsync(await savePptx(opened))
    const slide = await zip.file('ppt/slides/slide1.xml')!.async('string')
    zip.file('ppt/slides/slide1.xml', slide.replace(' descr="aislides-chart"', ''))
    const foreign = await openPptx(await zip.generateAsync({ type: 'uint8array' }))
    const stock = chartOf(foreign).chart.stock!
    expect(stock).toMatchObject({ hiLowLines: true, upDownBars: false })
    expect(stock.appWritten).toBeUndefined()
  })
})

describe('surface charts', () => {
  it.each([
    ['surface3D', 'surface3DChart', true, false, 15, 20],
    ['surfaceWireframe3D', 'surface3DChart', true, true, 15, 20],
    ['contour', 'surfaceChart', false, false, 90, 0],
    ['contourWireframe', 'surfaceChart', false, true, 90, 0],
  ] as const)(
    '%s is written as c:%s, read back as itself and survives a data edit',
    async (kind, tag, threeD, wireframe, rotX, rotY) => {
      const opened = await openPptx(await createBlankPptx())
      addChart(opened, 0, { kind, ...ROWS, offset: OFF, dataLabels: true })
      const xml = await partOf(opened)
      expect(xml).toContain(`<c:${tag}><c:wireframe val="${wireframe ? 1 : 0}"/><c:ser>`)
      expect(xml).toContain(`<c:view3D><c:rotX val="${rotX}"/><c:rotY val="${rotY}"/>`)
      expect(xml).toContain('<c:serAx>')
      // CT_SurfaceChart has no place for data labels
      expect(xml).not.toContain('<c:dLbls>')
      const saved = await reopen(opened)
      expect(chartOf(saved).chart.kind).toBe('surface')
      expect(chartOf(saved).chart.surface).toEqual({ threeD, wireframe, rotX, rotY })
      expect(dataOf(saved).series).toEqual(ROWS.series)

      const series = [{ name: 'East', values: [9, 9, 9] }, ROWS.series[1]!]
      expect(editChartElement(saved, 0, chartOf(saved).id, { series })).toBe(true)
      const after = await reopen(saved)
      expect(chartOf(after).chart.surface).toEqual({ threeD, wireframe, rotX, rotY })
      expect(chartOf(after).chart.series[0]!.values).toEqual([9, 9, 9])
    },
  )

  it('reads a surface without c:wireframe or c:view3D as filled, at the default rotation', () => {
    const ser = (i: number) =>
      `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:val><c:numRef><c:numCache>` +
      '<c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt>' +
      '</c:numCache></c:numRef></c:val></c:ser>'
    const model = parseChartXml(
      '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart>' +
        `<c:plotArea><c:surface3DChart>${ser(0)}${ser(1)}</c:surface3DChart></c:plotArea>` +
        '</c:chart></c:chartSpace>',
    )!
    expect(model.kind).toBe('surface')
    expect(model.surface).toEqual({ threeD: true, wireframe: false, rotX: 15, rotY: 20 })
    expect(model.series.map((s) => s.values)).toEqual([
      [1, 2],
      [1, 2],
    ])
  })
})
