/** A chart of the 2014 extension is inserted as a chartEx part, reads back as its kind, and is rebuilt by an edit. */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { addChart, createBlankPptx, editChartElement, openPptx, savePptx } from '../src/index'
import type { ChartElement } from '../src/types'

const OFF = { x: 914400, y: 914400, cx: 5486400, cy: 3200400 }
const DATA = {
  title: 'Cash flow',
  categories: ['Start', 'Costs', 'Sales'],
  series: [{ name: 'Amount', values: [100, -40, 60] }],
}
const KINDS = [
  'waterfall',
  'funnel',
  'treemap',
  'sunburst',
  'boxWhisker',
  'histogram',
  'pareto',
] as const

const chartOf = (opened: Awaited<ReturnType<typeof openPptx>>) =>
  opened.deck.slides[0]!.elements.find((e) => e.type === 'chart') as ChartElement | undefined

describe('chartEx insert', () => {
  it.each(KINDS)('%s is saved as a chartEx part and reads back as itself', async (kind) => {
    const opened = await openPptx(await createBlankPptx())
    expect(addChart(opened, 0, { kind, ...DATA, offset: OFF })).not.toBeNull()
    const saved = await savePptx(opened)
    const zip = await JSZip.loadAsync(saved)
    const part = await zip.file('ppt/charts/chartEx1.xml')!.async('string')
    expect(part).toContain('<cx:chartSpace')
    expect(zip.file('ppt/charts/styleEx1.xml')).not.toBeNull()
    expect(zip.file('ppt/charts/colorsEx1.xml')).not.toBeNull()
    const types = await zip.file('[Content_Types].xml')!.async('string')
    expect(types).toContain(
      '/ppt/charts/chartEx1.xml" ContentType="application/vnd.ms-office.chartex+xml"',
    )
    const slideXml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    expect(slideXml).toContain('Requires="cx1"')
    const rels = await zip.file('ppt/charts/_rels/chartEx1.xml.rels')!.async('string')
    expect(rels.match(/<Relationship /g)).toHaveLength(3)

    const chart = chartOf(await openPptx(saved))!
    expect(chart.chart.kind).toBe(kind)
    expect(chart.chart.title).toBe('Cash flow')
    expect(chart.chart.series[0]!.values).toEqual([100, -40, 60])
    expect(chart.descr).toBe('aislides-chart')
  })

  it.each([
    ['waterfall', 50],
    ['funnel', 6],
    ['boxWhisker', 100],
    ['histogram', 0],
    ['pareto', 0],
  ] as const)('%s is written with the gap PowerPoint gives a new one', async (kind, gap) => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind, ...DATA, offset: OFF })
    const saved = await savePptx(opened)
    const zip = await JSZip.loadAsync(saved)
    const part = await zip.file('ppt/charts/chartEx1.xml')!.async('string')
    expect(part).toContain(`<cx:catScaling gapWidth="${gap / 100}"/>`)
    expect(chartOf(await openPptx(saved))!.chart.gapWidthPct).toBe(gap)
  })

  it('a funnel has no value axis', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'funnel', ...DATA, offset: OFF })
    const zip = await JSZip.loadAsync(await savePptx(opened))
    const part = await zip.file('ppt/charts/chartEx1.xml')!.async('string')
    expect(part.match(/<cx:axis /g)).toHaveLength(1)
  })

  it('an edit rebuilds the part with the new data and layout; a classic kind is refused', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'waterfall', ...DATA, offset: OFF })
    const id = chartOf(opened)!.id
    expect(editChartElement(opened, 0, id, { kind: 'bar' })).toBe(false)
    expect(
      editChartElement(opened, 0, id, {
        kind: 'funnel',
        categories: ['A', 'B'],
        series: [{ name: 'S', values: [5, 3] }],
      }),
    ).toBe(true)
    const back = chartOf(await openPptx(await savePptx(opened)))!
    expect(back.chart.kind).toBe('funnel')
    expect(back.chart.categories).toEqual(['A', 'B'])
    expect(back.chart.series[0]!.values).toEqual([5, 3])
    expect(back.descr).toBe('aislides-chart')
  })

  it('a classic chart cannot be turned into one of the extension', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'bar', ...DATA, offset: OFF })
    expect(editChartElement(opened, 0, chartOf(opened)!.id, { kind: 'treemap' })).toBe(false)
  })
})
