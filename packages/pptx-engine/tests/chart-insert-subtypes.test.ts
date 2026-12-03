/** Stacked line and area, bubble and stock charts are written as the standard parts, read back as themselves and survive an edit. */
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
import type { ChartElement } from '../src/types'

const OFF = { x: 914400, y: 914400, cx: 5486400, cy: 3200400 }
const DATA = {
  categories: ['Q1', 'Q2', 'Q3'],
  series: [
    { name: 'East', values: [4, 2, 3] },
    { name: 'West', values: [2, 4, 1] },
  ],
}
const chartOf = (opened: Awaited<ReturnType<typeof openPptx>>) =>
  opened.deck.slides[0]!.elements.find((e) => e.type === 'chart') as ChartElement
const partOf = async (bytes: Uint8Array) =>
  (await JSZip.loadAsync(bytes)).file('ppt/charts/chart1.xml')!.async('string')

describe('stacked line and area', () => {
  it.each([
    ['lineStacked', 'lineChart', 'stacked'],
    ['linePercentStacked', 'lineChart', 'percentStacked'],
    ['areaStacked', 'areaChart', 'stacked'],
    ['areaPercentStacked', 'areaChart', 'percentStacked'],
  ] as const)(
    '%s writes its grouping and keeps it through a data edit',
    async (kind, tag, grouping) => {
      const opened = await openPptx(await createBlankPptx())
      addChart(opened, 0, { kind, ...DATA, offset: OFF })
      const reopened = await openPptx(await savePptx(opened))
      expect(await partOf(await savePptx(reopened))).toContain(
        `<c:${tag}><c:grouping val="${grouping}"/>`,
      )
      expect(chartOf(reopened).chart.grouping).toBe(grouping)
      expect(
        editChartElement(reopened, 0, chartOf(reopened).id, {
          series: [{ name: 'East', values: [9, 9, 9] }, DATA.series[1]!],
        }),
      ).toBe(true)
      const after = await openPptx(await savePptx(reopened))
      expect(chartOf(after).chart.grouping).toBe(grouping)
      expect(chartOf(after).chart.series[0]!.values).toEqual([9, 9, 9])
    },
  )
})

describe('bubble', () => {
  const BUBBLE = {
    categories: ['0.7', '1.8', '2.6'],
    series: [
      { name: 'Y-Values', values: [2.7, 3.2, 0.8] },
      { name: 'Size', values: [10, 4, 8] },
    ],
  }

  it('one bubble series from an X column and a Y and size pair', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'bubble', ...BUBBLE, offset: OFF })
    const saved = await savePptx(opened)
    const part = await partOf(saved)
    expect(part.match(/<c:ser>/g)).toHaveLength(1)
    expect(part).toContain('<c:bubbleSize>')
    expect(part).toContain('<c:f>Sheet1!$C$2:$C$4</c:f>')
    const chart = chartOf(await openPptx(saved)).chart
    expect(chart.kind).toBe('scatter')
    expect(chart.series[0]).toMatchObject({
      name: 'Y-Values',
      xValues: [0.7, 1.8, 2.6],
      values: [2.7, 3.2, 0.8],
      bubbleSizes: [10, 4, 8],
    })
  })

  it('the data sheet shows X, Y and size, and a style edit keeps all three', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'bubble', ...BUBBLE, offset: OFF })
    const reopened = await openPptx(await savePptx(opened))
    const data = getChartElementData(reopened.deck.slides[0]!, chartOf(reopened).id)!
    expect(data.categories).toEqual(['0.7', '1.8', '2.6'])
    expect(data.series.map((s) => s.values)).toEqual([
      [2.7, 3.2, 0.8],
      [10, 4, 8],
    ])
    expect(editChartElement(reopened, 0, chartOf(reopened).id, { title: 'Bubbles' })).toBe(true)
    const chart = chartOf(await openPptx(await savePptx(reopened))).chart
    expect(chart.title).toBe('Bubbles')
    expect(chart.series[0]).toMatchObject({
      xValues: [0.7, 1.8, 2.6],
      values: [2.7, 3.2, 0.8],
      bubbleSizes: [10, 4, 8],
    })
  })
})

describe('scatter', () => {
  it('a style edit keeps the X values instead of renumbering the points', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, {
      kind: 'scatter',
      categories: ['0.7', '1.8', '2.6'],
      series: [{ name: 'Y', values: [2.7, 3.2, 0.8] }],
      offset: OFF,
    })
    const reopened = await openPptx(await savePptx(opened))
    expect(editChartElement(reopened, 0, chartOf(reopened).id, { title: 'Points' })).toBe(true)
    const chart = chartOf(await openPptx(await savePptx(reopened))).chart
    expect(chart.series[0]!.xValues).toEqual([0.7, 1.8, 2.6])
  })
})

describe('stock', () => {
  const days = ['1/5/02', '1/6/02', '1/7/02']
  const HLC = [
    { name: 'High', values: [55, 57, 57] },
    { name: 'Low', values: [11, 12, 13] },
    { name: 'Close', values: [32, 35, 34] },
  ]

  it('High-Low-Close has high-low lines and no up/down bars', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'stockHLC', categories: days, series: HLC, offset: OFF })
    const saved = await savePptx(opened)
    const part = await partOf(saved)
    expect(part).toContain('<c:hiLowLines><c:spPr>')
    expect(part).not.toContain('<c:upDownBars>')
    const chart = chartOf(await openPptx(saved)).chart
    expect(chart.stock).toMatchObject({ hiLowLines: true, upDownBars: false })
    expect(chart.categories).toEqual(days)
    expect(chart.series.map((s) => s.name)).toEqual(['High', 'Low', 'Close'])
  })

  it('Open-High-Low-Close adds up/down bars and stays a stock chart through an edit', async () => {
    const opened = await openPptx(await createBlankPptx())
    const series = [{ name: 'Open', values: [44, 25, 38] }, ...HLC]
    addChart(opened, 0, { kind: 'stockOHLC', categories: days, series, offset: OFF })
    const reopened = await openPptx(await savePptx(opened))
    expect(chartOf(reopened).chart.stock).toMatchObject({ hiLowLines: true, upDownBars: true })
    expect(editChartElement(reopened, 0, chartOf(reopened).id, { title: 'Prices' })).toBe(true)
    const saved = await savePptx(reopened)
    expect(await partOf(saved)).toContain('<c:upDownBars>')
    const chart = chartOf(await openPptx(saved)).chart
    expect(chart.stock).toMatchObject({ hiLowLines: true, upDownBars: true })
    expect(chart.series).toHaveLength(4)
  })
})
