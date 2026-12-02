/** The 3-D kinds of Insert > Chart: each is written as its own plot and survives an edit as itself. */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { addChart, createBlankPptx, editChartElement, openPptx, savePptx } from '../src/index'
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
type Opened = Awaited<ReturnType<typeof openPptx>>
const chartOf = (opened: Opened) =>
  opened.deck.slides[0]!.elements.find((e) => e.type === 'chart') as ChartElement
async function saved(opened: Opened) {
  const bytes = await savePptx(opened)
  const xml = await (await JSZip.loadAsync(bytes)).file('ppt/charts/chart1.xml')!.async('string')
  const reopened = await openPptx(bytes)
  return { xml, reopened, chart: chartOf(reopened).chart }
}
async function written(kind: NewChartKind, barDir?: 'bar') {
  const opened = await openPptx(await createBlankPptx())
  addChart(opened, 0, { kind, ...ROWS, offset: OFF, ...(barDir ? { barDir } : {}) })
  return saved(opened)
}
// as PowerPoint 16.108 writes a chart inserted from its gallery
const WALL =
  '<c:thickness val="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/><a:sp3d/></c:spPr>'
const WALLS = `<c:floor>${WALL}</c:floor><c:sideWall>${WALL}</c:sideWall><c:backWall>${WALL}</c:backWall>`
const view = (rAngAx: 0 | 1, depth = true) =>
  `<c:view3D><c:rotX val="15"/><c:rotY val="20"/>${depth ? '<c:depthPercent val="100"/>' : ''}<c:rAngAx val="${rAngAx}"/></c:view3D>`
const SOLID = (n: number) =>
  `<c:spPr><a:solidFill><a:schemeClr val="accent${n}"/></a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst/><a:sp3d/></c:spPr>`
const NO_LABELS =
  '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/>' +
  '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'

describe('3-D column and bar kinds', () => {
  it.each([
    ['bar3D', 'clustered'],
    ['bar3DStacked', 'stacked'],
    ['bar3DPercentStacked', 'percentStacked'],
    ['bar3DStandard', 'standard'],
  ] as const)('%s', async (kind, grouping) => {
    for (const barDir of [undefined, 'bar'] as const) {
      const { xml, chart, reopened } = await written(kind, barDir)
      expect(xml).toContain(
        `<c:bar3DChart><c:barDir val="${barDir ?? 'col'}"/><c:grouping val="${grouping}"/>`,
      )
      expect(xml).toContain(`${view(1)}${WALLS}<c:plotArea>`)
      expect(xml).toContain(`${SOLID(2)}<c:invertIfNegative val="0"/>`)
      // a series axis only where the series stand behind one another
      const serAx = grouping === 'standard'
      expect(xml).toContain(
        `${NO_LABELS}<c:gapWidth val="150"/><c:shape val="box"/><c:axId val="111111111"/>` +
          `<c:axId val="222222222"/><c:axId val="${serAx ? '333333333' : '0'}"/></c:bar3DChart>`,
      )
      expect(xml.includes('<c:serAx>')).toBe(serAx)
      expect(chart).toMatchObject({ kind: 'bar', barDir: barDir ?? 'col', grouping })
      expect(chart.bar3D).toBeDefined()
      expect(chart.view3D).toEqual({ rotX: 15, rotY: 20, rAngAx: true, depthPct: 100 })
      // a data edit rebuilds the part: the grouping, the direction and the 3-D plot stay
      editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
      const after = await saved(reopened)
      expect(after.chart).toMatchObject({ kind: 'bar', barDir: barDir ?? 'col', grouping })
      expect(after.xml).toContain('<c:bar3DChart>')
    }
  })
})

describe('3-D line and area kinds', () => {
  it('line3D is c:line3DChart with a series axis, and stays one through an edit', async () => {
    const { xml, chart, reopened } = await written('line3D')
    expect(xml).toContain('<c:line3DChart><c:grouping val="standard"/><c:varyColors val="0"/>')
    expect(xml).toContain(
      '<c:axId val="111111111"/><c:axId val="222222222"/><c:axId val="333333333"/></c:line3DChart>',
    )
    expect(xml).toContain('<c:serAx>')
    expect(xml).toContain(`${view(0, false)}${WALLS}<c:plotArea>`)
    expect(xml).toContain(`${SOLID(1)}<c:cat>`)
    expect(xml).toContain(`</c:val><c:smooth val="0"/></c:ser>`)
    expect(chart.kind).toBe('line')
    expect(chart.line3D).toEqual({ gapDepthPct: 150, serAxLabels: true })
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    expect((await saved(reopened)).chart.line3D).toBeDefined()
  })

  it.each([
    ['area3D', 'standard', true],
    ['area3DStacked', 'stacked', false],
    ['area3DPercentStacked', 'percentStacked', false],
  ] as const)('%s', async (kind, grouping, serAx) => {
    const { xml, chart, reopened } = await written(kind)
    expect(xml).toContain(`<c:area3DChart><c:grouping val="${grouping}"/>`)
    expect(xml).toContain(`${view(0)}${WALLS}<c:plotArea>`)
    expect(xml.includes('<c:serAx>')).toBe(serAx)
    expect(xml).toContain(
      serAx ? '<c:axId val="333333333"/></c:area3DChart>' : '<c:axId val="0"/></c:area3DChart>',
    )
    expect(chart).toMatchObject({ kind: 'area', grouping })
    expect(chart.area3D).toBeDefined()
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    const after = await saved(reopened)
    expect(after.chart.area3D).toBeDefined()
    expect(after.chart.grouping).toBe(grouping)
  })

  it('a flat chart can become a 3-D one and back', async () => {
    const { reopened } = await written('lineNoMarkers')
    editChartElement(reopened, 0, chartOf(reopened).id, { kind: 'line3D' })
    const threeD = await saved(reopened)
    expect(threeD.chart.line3D).toBeDefined()
    editChartElement(threeD.reopened, 0, chartOf(threeD.reopened).id, { kind: 'lineNoMarkers' })
    const flat = await saved(threeD.reopened)
    expect(flat.chart.line3D).toBeUndefined()
    expect(flat.chart.view3D).toBeUndefined()
    expect(flat.xml).not.toContain('view3D')
  })
})

describe('c:shape', () => {
  const chart = (plotShape: string, serShape: string) =>
    parseChartXml(`<c:chartSpace xmlns:c="c"><c:chart><c:plotArea>
      <c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>
      <c:ser><c:idx val="0"/><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val>${serShape}</c:ser>
      <c:ser><c:idx val="1"/><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
      ${plotShape}</c:bar3DChart></c:plotArea></c:chart></c:chartSpace>`)!

  it('is read for the chart and for a series of its own; an unknown value is left out', () => {
    const m = chart('<c:shape val="pyramidToMax"/>', '<c:shape val="cone"/>')
    expect(m.barShape).toBe('pyramidToMax')
    expect(m.series.map((s) => s.shape)).toEqual(['cone', undefined])
    expect(chart('<c:shape val="sphere"/>', '').barShape).toBeUndefined()
  })
})

describe('3-D pie and 3-D bubble', () => {
  it("pie3D takes PowerPoint's view and walls", async () => {
    const { xml, chart } = await written('pie3D')
    expect(xml).toContain(
      `<c:view3D><c:rotX val="30"/><c:rotY val="0"/><c:depthPercent val="100"/><c:rAngAx val="0"/></c:view3D>${WALLS}<c:plotArea>`,
    )
    expect(chart.view3D).toEqual({ rotX: 30, rotY: 0, depthPct: 100, rAngAx: false })
  })

  it('bubble3D is a bubble chart with c:bubble3D on, no c:view3D, and stays one through an edit', async () => {
    const { xml, chart, reopened } = await written('bubble3D')
    expect(xml).toContain('<c:bubbleChart>')
    expect(xml).toContain('<c:bubble3D val="1"/></c:ser>')
    expect(xml).not.toContain('view3D')
    expect(chart.series[0]!.bubble3D).toBe(true)
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'T' })
    const after = await saved(reopened)
    expect(after.xml).toContain('<c:bubble3D val="1"/></c:ser>')
    const flat = await written('bubble')
    expect(flat.xml).toContain('<c:bubble3D val="0"/></c:ser>')
    expect(flat.chart.series[0]!.bubble3D).toBeUndefined()
  })
})

describe('floor and walls', () => {
  const chart = (walls: string) =>
    parseChartXml(`<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart>
      <c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D>${walls}
      <c:plotArea><c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>
      <c:ser><c:idx val="0"/><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
      </c:bar3DChart></c:plotArea></c:chart></c:chartSpace>`)!

  it('a fill, a line and a thickness are read; walls with none of them are left out', () => {
    const m = chart(
      '<c:floor><c:thickness val="12"/><c:spPr><a:solidFill><a:srgbClr val="C9C9C9"/></a:solidFill></c:spPr></c:floor>' +
        '<c:sideWall><c:thickness val="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:sideWall>' +
        '<c:backWall><c:spPr><a:solidFill><a:srgbClr val="F2F2F2"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></c:spPr></c:backWall>',
    )
    expect(m.walls).toEqual({
      floor: { fill: '#C9C9C9', thicknessPct: 12 },
      back: { fill: '#F2F2F2', line: '#BFBFBF' },
    })
    // what PowerPoint writes for a new chart: nothing to draw
    const wall =
      '<c:thickness val="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/><a:sp3d/></c:spPr>'
    expect(
      chart(
        `<c:floor>${wall}</c:floor><c:sideWall>${wall}</c:sideWall><c:backWall>${wall}</c:backWall>`,
      ).walls,
    ).toBeUndefined()
  })
})
