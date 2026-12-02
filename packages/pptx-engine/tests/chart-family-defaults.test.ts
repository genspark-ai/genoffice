/**
 * The line, scatter and combo kinds PowerPoint lists: each writes the series and plot markup
 * PowerPoint writes for a new chart of that entry, and reads back as itself. The kinds that
 * were there before write what they wrote.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { addChart, createBlankPptx, editChartElement, openPptx, savePptx } from '../src/index'
import { comboSubKind, isAreaColumnCombo, lineSubKind, scatterSubKind } from '../src/chart-subkind'
import { parseChartXml } from '../src/chart'
import type { NewChartKind } from '../src/chart-insert'
import type { ChartElement } from '../src/types'

const OFF = { x: 914400, y: 914400, cx: 5486400, cy: 3200400 }
const ROWS = {
  categories: ['Category 1', 'Category 2', 'Category 3'],
  series: [
    { name: 'Series 1', values: [4.3, 2.5, 3.5] },
    { name: 'Series 2', values: [2.4, 4.4, 1.8] },
  ],
}
const XY = {
  categories: ['0.7', '1.8', '2.6'],
  series: [{ name: 'Y-Values', values: [2.7, 3.2, 0.8] }],
}
type Opened = Awaited<ReturnType<typeof openPptx>>
const chartOf = (opened: Opened) =>
  opened.deck.slides[0]!.elements.find((e) => e.type === 'chart') as ChartElement
async function written(kind: NewChartKind, data: typeof ROWS) {
  const opened = await openPptx(await createBlankPptx())
  addChart(opened, 0, { kind, ...data, offset: OFF })
  return saved(opened)
}
async function saved(opened: Opened) {
  const bytes = await savePptx(opened)
  const xml = await (await JSZip.loadAsync(bytes)).file('ppt/charts/chart1.xml')!.async('string')
  const reopened = await openPptx(bytes)
  return { xml, reopened, chart: chartOf(reopened).chart }
}

// what PowerPoint writes, with `N` the series' accent
const accent = (n: number) => `<a:solidFill><a:schemeClr val="accent${n}"/></a:solidFill>`
const LINE_28575 = (n: number) =>
  `<c:spPr><a:ln w="28575" cap="rnd">${accent(n)}<a:round/></a:ln><a:effectLst/></c:spPr>`
const LINE_19050 = (n: number) =>
  `<c:spPr><a:ln w="19050" cap="rnd">${accent(n)}<a:round/></a:ln><a:effectLst/></c:spPr>`
const NO_LINE =
  '<c:spPr><a:ln w="28575" cap="rnd"><a:noFill/><a:round/></a:ln><a:effectLst/></c:spPr>'
const CIRCLE = (n: number) =>
  `<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${accent(n)}` +
  `<a:ln w="9525">${accent(n)}</a:ln><a:effectLst/></c:spPr></c:marker>`
const NO_MARKER = '<c:marker><c:symbol val="none"/></c:marker>'
const FILL = (n: number) =>
  `<c:spPr>${accent(n)}<a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr><c:invertIfNegative val="0"/>`
const NO_LABELS =
  '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/>' +
  '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
/** A plot with each series' name, categories and values cut out, leaving its format */
const plotOf = (xml: string, tag: string) =>
  new RegExp(`<c:${tag}>.*?</c:${tag}>`, 's')
    .exec(xml)![0]
    .replace(/<c:(tx|cat|val|xVal|yVal)>.*?<\/c:\1>/gs, '')
const ser = (i: number, before: string, after = '') =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${before}${after}</c:ser>`
const AXES = '<c:axId val="111111111"/><c:axId val="222222222"/>'

describe('line kinds as PowerPoint writes them', () => {
  it.each([
    ['lineNoMarkers', 'standard', false],
    ['lineStackedNoMarkers', 'stacked', false],
    ['linePercentStackedNoMarkers', 'percentStacked', false],
    ['lineMarkers', 'standard', true],
    ['lineStackedMarkers', 'stacked', true],
    ['linePercentStackedMarkers', 'percentStacked', true],
  ] as const)('%s', async (kind, grouping, markers) => {
    const { xml, chart, reopened } = await written(kind, ROWS)
    const mark = (n: number) => (markers ? CIRCLE(n) : NO_MARKER)
    expect(plotOf(xml, 'lineChart')).toBe(
      `<c:lineChart><c:grouping val="${grouping}"/><c:varyColors val="0"/>` +
        ser(0, LINE_28575(1) + mark(1), '<c:smooth val="0"/>') +
        ser(1, LINE_28575(2) + mark(2), '<c:smooth val="0"/>') +
        `${NO_LABELS}${markers ? '<c:marker val="1"/>' : ''}<c:smooth val="0"/>${AXES}</c:lineChart>`,
    )
    expect(xml).toContain('<c:legendPos val="b"/>')
    expect(chart.series.map((s) => !!s.marker)).toEqual([markers, markers])
    expect(lineSubKind(chart)).toBe(markers ? 'Markers' : 'NoMarkers')
    // an edit keeps the entry and the grouping
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    const again = await saved(reopened)
    expect(lineSubKind(again.chart)).toBe(markers ? 'Markers' : 'NoMarkers')
    expect(again.xml).toContain(`<c:grouping val="${grouping}"/>`)
    expect(again.xml).toContain(markers ? '<c:symbol val="circle"/>' : NO_MARKER)
  })

  it('line still marks its points, written as before', async () => {
    const { xml, chart, reopened } = await written('line', ROWS)
    expect(xml).toContain('</c:ser><c:marker val="1"/><c:axId val="111111111"/>')
    expect(xml).not.toContain('<c:symbol')
    expect(xml).not.toContain('<c:dLbls>')
    expect(chart.series.every((s) => s.marker)).toBe(true)
    expect(lineSubKind(chart)).toBe('')
    // and an edit leaves it the kind it was
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    const again = await saved(reopened)
    expect(again.xml).toContain('</c:ser><c:marker val="1"/><c:axId val="111111111"/>')
    expect(again.xml).not.toContain('<c:symbol')
  })

  it('a colour scheme replaces the accent on the line and on its marker', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'lineMarkers', ...ROWS, offset: OFF, colorScheme: ['#112233'] })
    const { xml, chart } = await saved(opened)
    const rgb = '<a:solidFill><a:srgbClr val="112233"/></a:solidFill>'
    expect(xml).toContain(
      `<c:spPr><a:ln w="28575" cap="rnd">${rgb}<a:round/></a:ln><a:effectLst/></c:spPr>` +
        `<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${rgb}<a:ln w="9525">${rgb}</a:ln>`,
    )
    expect(xml).not.toContain('schemeClr val="accent')
    expect(chart.series.map((s) => s.color?.toUpperCase())).toEqual(['#112233', '#112233'])
  })

  it('plain and marked lines change into each other', async () => {
    const plain = await written('lineNoMarkers', ROWS)
    editChartElement(plain.reopened, 0, chartOf(plain.reopened).id, { kind: 'lineStackedMarkers' })
    const marked = await saved(plain.reopened)
    expect(marked.xml).toContain('<c:grouping val="stacked"/>')
    expect(lineSubKind(marked.chart)).toBe('Markers')
    editChartElement(marked.reopened, 0, chartOf(marked.reopened).id, { kind: 'lineNoMarkers' })
    const back = await saved(marked.reopened)
    expect(lineSubKind(back.chart)).toBe('NoMarkers')
    expect(back.chart.grouping).toBe('standard')
  })
})

describe('scatter kinds as PowerPoint writes them', () => {
  it.each([
    ['scatterMarkers', 'lineMarker', NO_LINE + CIRCLE(1), '0'],
    ['scatterSmoothMarkers', 'smoothMarker', LINE_19050(1) + CIRCLE(1), '1'],
    ['scatterSmooth', 'smoothMarker', LINE_19050(1) + NO_MARKER, '1'],
    ['scatterStraightMarkers', 'lineMarker', LINE_19050(1) + CIRCLE(1), '0'],
    ['scatterStraight', 'lineMarker', LINE_19050(1) + NO_MARKER, '0'],
  ] as const)('%s', async (kind, style, format, smooth) => {
    const { xml, chart, reopened } = await written(kind, XY)
    expect(plotOf(xml, 'scatterChart')).toBe(
      `<c:scatterChart><c:scatterStyle val="${style}"/><c:varyColors val="0"/>` +
        ser(0, format, `<c:smooth val="${smooth}"/>`) +
        `${NO_LABELS}${AXES}</c:scatterChart>`,
    )
    // one series over two value axes, and no legend
    expect(xml.match(/<c:valAx>/g)).toHaveLength(2)
    expect(xml).not.toContain('<c:legend>')
    expect(chart.series[0]).toMatchObject({ name: 'Y-Values', xValues: [0.7, 1.8, 2.6] })
    expect(scatterSubKind(chart)).toBe(kind)
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    const again = await saved(reopened)
    expect(scatterSubKind(again.chart)).toBe(kind)
    expect(again.xml).toContain(`<c:scatterStyle val="${style}"/>`)
    expect(again.xml).not.toContain('<c:legend>')
  })

  it('scatter still joins marked points with straight lines, written as before', async () => {
    const { xml, chart, reopened } = await written('scatter', XY)
    expect(xml).toContain('</c:tx><c:xVal>')
    expect(xml).toContain('<c:smooth val="0"/></c:ser><c:axId val="111111111"/>')
    expect(xml).toContain('<c:legendPos val="b"/>')
    expect(scatterSubKind(chart)).toBe('scatter')
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    const again = await saved(reopened)
    expect(again.xml).toContain('</c:tx><c:xVal>')
    expect(scatterSubKind(again.chart)).toBe('scatter')
  })

  it('a colour on a line-less scatter goes on its markers and is read back', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'scatterMarkers', ...XY, offset: OFF, colorScheme: ['#112233'] })
    const { xml, chart } = await saved(opened)
    const rgb = '<a:solidFill><a:srgbClr val="112233"/></a:solidFill>'
    expect(xml).toContain(
      `${NO_LINE}<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${rgb}`,
    )
    expect(chart.series[0]).toMatchObject({ noLine: true })
    expect(chart.series[0]!.color?.toUpperCase()).toBe('#112233')
  })

  it('a scatter from another application is told by what its series draw', () => {
    const part = (style: string, ser: string) =>
      parseChartXml(
        '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
          'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea>' +
          `<c:scatterChart><c:scatterStyle val="${style}"/><c:ser><c:idx val="0"/><c:order val="0"/>` +
          `${ser}<c:yVal><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt>` +
          '<c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:yVal></c:ser>' +
          '<c:axId val="1"/><c:axId val="2"/></c:scatterChart></c:plotArea></c:chart></c:chartSpace>',
      )!
    const noLine = '<c:spPr><a:ln w="25400" cap="rnd"><a:noFill/><a:round/></a:ln></c:spPr>'
    expect(scatterSubKind(part('lineMarker', noLine))).toBe('scatterMarkers')
    expect(scatterSubKind(part('marker', ''))).toBe('scatterMarkers')
    expect(scatterSubKind(part('smoothMarker', ''))).toBe('scatterSmoothMarkers')
    expect(scatterSubKind(part('lineMarker', NO_MARKER))).toBe('scatterStraight')
    expect(
      scatterSubKind(part('lineMarker', '<c:marker><c:symbol val="square"/></c:marker>')),
    ).toBe('scatterStraightMarkers')
  })
})

describe('column and line combos as PowerPoint writes them', () => {
  const THREE = { ...ROWS, series: [...ROWS.series, { name: 'Series 3', values: [2, 2, 3] }] }
  const COLUMNS =
    '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
    ser(0, FILL(1)) +
    ser(1, FILL(2)) +
    `${NO_LABELS}<c:gapWidth val="150"/>${AXES}</c:barChart>`
  const lineOn = (axes: string) =>
    '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' +
    ser(2, LINE_28575(3) + NO_MARKER, '<c:smooth val="0"/>') +
    `${NO_LABELS}<c:marker val="1"/><c:smooth val="0"/>${axes}</c:lineChart>`

  it('Clustered Column - Line: series 1 and 2 as columns, series 3 as a line on their axes', async () => {
    const { xml, chart, reopened } = await written('comboBarLinePrimary', THREE)
    expect(plotOf(xml, 'barChart')).toBe(COLUMNS)
    expect(plotOf(xml, 'lineChart')).toBe(lineOn(AXES))
    expect(xml.match(/<c:valAx>/g)).toHaveLength(1)
    expect(xml.match(/<c:catAx>/g)).toHaveLength(1)
    expect(xml).toContain('<c:legendPos val="b"/>')
    expect(comboSubKind(chart)).toBe('comboBarLinePrimary')
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    const again = await saved(reopened)
    expect(again.xml).not.toContain('444444444')
    expect(comboSubKind(again.chart)).toBe('comboBarLinePrimary')
  })

  it('Clustered Column - Line on Secondary Axis: the line on a value axis at the right', async () => {
    const { xml, chart, reopened } = await written('comboBarLineSecondary', THREE)
    expect(plotOf(xml, 'barChart')).toBe(COLUMNS)
    expect(plotOf(xml, 'lineChart')).toBe(
      lineOn('<c:axId val="333333333"/><c:axId val="444444444"/>'),
    )
    expect(xml).toContain(
      '<c:valAx><c:axId val="444444444"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
        '<c:delete val="0"/><c:axPos val="r"/><c:crossAx val="333333333"/><c:crosses val="max"/></c:valAx>' +
        '<c:catAx><c:axId val="333333333"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
        '<c:delete val="1"/><c:axPos val="b"/><c:crossAx val="444444444"/></c:catAx>',
    )
    expect(chart.series.map((s) => !!s.secondaryAxis)).toEqual([false, false, true])
    expect(comboSubKind(chart)).toBe('comboBarLineSecondary')
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    expect(comboSubKind((await saved(reopened)).chart)).toBe('comboBarLineSecondary')
  })

  it('Stacked Area - Clustered Column: series 1 and 2 as stacked areas, series 3 as columns on their axes', async () => {
    const { xml, chart, reopened } = await written('comboAreaColumn', THREE)
    expect(plotOf(xml, 'areaChart')).toBe(
      '<c:areaChart><c:grouping val="stacked"/><c:varyColors val="0"/>' +
        ser(0, FILL(1).replace('<c:invertIfNegative val="0"/>', '')) +
        ser(1, FILL(2).replace('<c:invertIfNegative val="0"/>', '')) +
        `${NO_LABELS}${AXES}</c:areaChart>`,
    )
    expect(plotOf(xml, 'barChart')).toBe(
      '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
        ser(2, FILL(3)) +
        `${NO_LABELS}<c:gapWidth val="150"/>${AXES}</c:barChart>`,
    )
    // the areas come first, as PowerPoint writes them, and nothing else is in the plot
    expect(xml.indexOf('<c:areaChart>')).toBeLessThan(xml.indexOf('<c:barChart>'))
    expect(xml).not.toContain('<c:lineChart>')
    expect(xml.match(/<c:valAx>/g)).toHaveLength(1)
    expect(xml.match(/<c:catAx>/g)).toHaveLength(1)
    expect(xml).toContain('<c:legendPos val="b"/>')
    // read back: the columns lead, the areas keep their own stacking and their place under them
    expect(chart).toMatchObject({
      kind: 'bar',
      grouping: 'clustered',
      areaGrouping: 'stacked',
      areaUnderBars: true,
    })
    expect(chart.series.map((s) => s.plotKind ?? 'bar')).toEqual(['area', 'area', 'bar'])
    expect(isAreaColumnCombo(chart)).toBe(true)
    // an edit of the title keeps the kind
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    const again = await saved(reopened)
    expect(again.xml.indexOf('<c:areaChart>')).toBeLessThan(again.xml.indexOf('<c:barChart>'))
    expect(again.chart.series.map((s) => [s.name, s.plotKind ?? 'bar'])).toEqual([
      ['Series 1', 'area'],
      ['Series 2', 'area'],
      ['Series 3', 'bar'],
    ])
    expect(isAreaColumnCombo(again.chart)).toBe(true)
  })

  it('a colour scheme fills the columns and draws the line', async () => {
    const opened = await openPptx(await createBlankPptx())
    const colorScheme = ['#111111', '#222222', '#333333']
    addChart(opened, 0, { kind: 'comboBarLinePrimary', ...THREE, offset: OFF, colorScheme })
    const { chart } = await saved(opened)
    expect(chart.series.map((s) => s.color)).toEqual(colorScheme)
  })

  it('comboBarLine still puts a marked line on a secondary axis, written as before', async () => {
    const { xml, chart, reopened } = await written('comboBarLine', THREE)
    expect(xml).toContain(
      '</c:ser><c:marker val="1"/><c:axId val="333333333"/><c:axId val="444444444"/></c:lineChart>',
    )
    expect(xml).not.toContain('<c:symbol')
    expect(xml).not.toContain('<c:invertIfNegative')
    expect(xml.match(/<c:valAx>/g)).toHaveLength(2)
    expect(comboSubKind(chart)).toBe('comboBarLine')
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    const again = await saved(reopened)
    expect(again.xml).not.toContain('<c:symbol')
    expect(comboSubKind(again.chart)).toBe('comboBarLine')
  })
})
