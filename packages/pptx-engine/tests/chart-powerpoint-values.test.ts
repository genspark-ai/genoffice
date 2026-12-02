/**
 * Stock and surface charts are written with the markup PowerPoint gives a new one: the
 * expected fragments are PowerPoint's own for each kind.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { addChart, createBlankPptx, editChartElement, openPptx, savePptx } from '../src/index'
import type { NewChartKind } from '../src/chart-insert'
import type { ChartElement } from '../src/types'

const OFF = { x: 914400, y: 914400, cx: 5486400, cy: 3200400 }
const DAYS = ['1/5/2002', '1/6/2002', '1/7/2002', '1/8/2002', '1/9/2002']
const HLC = [
  { name: 'High', values: [55, 57, 57, 58, 58] },
  { name: 'Low', values: [11, 12, 13, 11, 35] },
  { name: 'Close', values: [32, 35, 34, 35, 43] },
]
const ROWS = {
  categories: ['Category 1', 'Category 2', 'Category 3', 'Category 4'],
  series: [
    { name: 'Series 1', values: [4.3, 2.5, 3.5, 4.5] },
    { name: 'Series 2', values: [2.4, 4.4, 1.8, 2.8] },
    { name: 'Series 3', values: [2, 2, 3, 5] },
  ],
}

async function written(kind: NewChartKind, data: { categories: string[]; series: typeof HLC }) {
  const opened = await openPptx(await createBlankPptx())
  addChart(opened, 0, { kind, ...data, offset: OFF })
  const bytes = await savePptx(opened)
  const xml = await (await JSZip.loadAsync(bytes)).file('ppt/charts/chart1.xml')!.async('string')
  const reopened = await openPptx(bytes)
  const chart = (reopened.deck.slides[0]!.elements.find((e) => e.type === 'chart') as ChartElement)
    .chart
  return { xml, chart }
}

const HIDDEN_LINE =
  '<c:spPr><a:ln w="28575" cap="rnd"><a:noFill/><a:round/></a:ln><a:effectLst/></c:spPr>'
const NO_MARKER = '<c:marker><c:symbol val="none"/></c:marker>'
const stockLn = (lumMod: number) =>
  '<a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="tx1">' +
  `<a:lumMod val="${lumMod}"/><a:lumOff val="${100000 - lumMod}"/></a:schemeClr></a:solidFill>` +
  '<a:round/></a:ln><a:effectLst/>'
const HI_LOW_LINES = `<c:hiLowLines><c:spPr>${stockLn(75000)}</c:spPr></c:hiLowLines>`

describe('stock charts', () => {
  it('High-Low-Close: hidden 2.25 pt lines, a dot of size 3 in the third accent on the close', async () => {
    const { xml, chart } = await written('stockHLC', { categories: DAYS, series: HLC })
    expect(xml.split(HIDDEN_LINE)).toHaveLength(4)
    expect(xml.split(NO_MARKER)).toHaveLength(3)
    expect(xml).toContain(
      `${HIDDEN_LINE}<c:marker><c:symbol val="dot"/><c:size val="3"/>` +
        '<c:spPr><a:solidFill><a:schemeClr val="accent3"/></a:solidFill>' +
        '<a:ln w="9525"><a:solidFill><a:schemeClr val="accent3"/></a:solidFill></a:ln>' +
        '<a:effectLst/></c:spPr></c:marker>',
    )
    expect(xml).toContain(HI_LOW_LINES)
    expect(xml).not.toContain('<c:upDownBars>')
    expect(xml).toContain('<c:v>1/5/2002</c:v>')
    // read back, the close is still the series drawn as a tick
    expect(chart.stock).toMatchObject({ hiLowLines: true, upDownBars: false })
    expect(chart.series.map((s) => !!s.markerDash)).toEqual([false, false, true])
    expect(chart.series.map((s) => s.markerDot)).toEqual([undefined, undefined, { size: 3 }])
    expect(chart.series.map((s) => !!s.noLine)).toEqual([true, true, true])
    expect(chart.stock!.hiLowLine).toMatchObject({ widthPt: 0.75 })
    expect(chart.series[1]!.values).toEqual([11, 12, 13, 11, 35])
  })

  it('Open-High-Low-Close: no marker on any series, up and down bars at a gap of 150', async () => {
    const series = [
      { name: 'Open', values: [44, 25, 38, 50, 34] },
      { name: 'High', values: [55, 57, 57, 58, 36] },
      { name: 'Low', values: [11, 12, 13, 11, 5] },
      { name: 'Close', values: [25, 38, 50, 34, 18] },
    ]
    const { xml, chart } = await written('stockOHLC', { categories: DAYS, series })
    expect(xml.split(`${HIDDEN_LINE}${NO_MARKER}`)).toHaveLength(5)
    expect(xml).toContain(
      `${HI_LOW_LINES}<c:upDownBars><c:gapWidth val="150"/>` +
        `<c:upBars><c:spPr><a:solidFill><a:schemeClr val="lt1"/></a:solidFill>${stockLn(65000)}</c:spPr></c:upBars>` +
        '<c:downBars><c:spPr><a:solidFill><a:schemeClr val="dk1"><a:lumMod val="75000"/>' +
        `<a:lumOff val="25000"/></a:schemeClr></a:solidFill>${stockLn(65000)}</c:spPr></c:downBars>` +
        '</c:upDownBars>',
    )
    // read back: the bars keep their fills and their 0.75 pt outline
    expect(chart.stock!.upBar).toMatchObject({ line: { widthPt: 0.75 } })
    expect(chart.stock!.downBar!.fill).toMatch(/^#[0-9A-Fa-f]{6}$/)
    expect(chart.series.every((s) => !s.markerDot && !s.marker)).toBe(true)
    expect(chart.stock).toMatchObject({ hiLowLines: true, upDownBars: true })
    expect(chart.series.map((s) => s.values[4])).toEqual([34, 36, 5, 18])
  })
})

const WALL =
  '<c:thickness val="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/><a:sp3d/></c:spPr>'
const WALLS = `<c:floor>${WALL}</c:floor><c:sideWall>${WALL}</c:sideWall><c:backWall>${WALL}</c:backWall>`
const bandsOf = (xml: string) => xml.match(/<c:bandFmt>.*?<\/c:bandFmt>/g) ?? []

describe('surface charts', () => {
  it('3-D Surface: no perspective, the floor and walls, fifteen filled bands', async () => {
    const { xml, chart } = await written('surface3D', ROWS)
    expect(xml).toContain(
      `<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="0"/></c:view3D>${WALLS}<c:plotArea>`,
    )
    expect(xml).toContain('<c:surface3DChart><c:wireframe val="0"/>')
    const bands = bandsOf(xml)
    expect(bands).toHaveLength(15)
    expect(bands[0]).toBe(
      '<c:bandFmt><c:idx val="0"/><c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill>' +
        '<a:ln/><a:effectLst/><a:sp3d/></c:spPr></c:bandFmt>',
    )
    expect(bands[5]).toContain('<a:schemeClr val="accent6"/>')
    expect(bands[6]).toBe(
      '<c:bandFmt><c:idx val="6"/><c:spPr><a:solidFill><a:schemeClr val="accent1">' +
        '<a:lumMod val="60000"/></a:schemeClr></a:solidFill><a:ln/><a:effectLst/><a:sp3d/></c:spPr></c:bandFmt>',
    )
    expect(bands[11]).toContain('<a:schemeClr val="accent6"><a:lumMod val="60000"/></a:schemeClr>')
    expect(bands[14]).toBe(
      '<c:bandFmt><c:idx val="14"/><c:spPr><a:solidFill><a:schemeClr val="accent3">' +
        '<a:lumMod val="80000"/><a:lumOff val="20000"/></a:schemeClr></a:solidFill>' +
        '<a:ln/><a:effectLst/><a:sp3d/></c:spPr></c:bandFmt>',
    )
    expect(chart.surface).toMatchObject({ threeD: true, wireframe: false, rotX: 15, rotY: 20 })
  })

  it('Wireframe 3-D Surface: the same view and walls, the band colours on a line', async () => {
    const { xml, chart } = await written('surfaceWireframe3D', ROWS)
    expect(xml).toContain(
      `<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="0"/></c:view3D>${WALLS}<c:plotArea>`,
    )
    expect(xml).toContain('<c:surface3DChart><c:wireframe val="1"/>')
    const bands = bandsOf(xml)
    expect(bands).toHaveLength(15)
    expect(bands[0]).toBe(
      '<c:bandFmt><c:idx val="0"/><c:spPr><a:ln w="9525" cap="rnd"><a:solidFill>' +
        '<a:schemeClr val="accent1"/></a:solidFill><a:round/></a:ln><a:effectLst/></c:spPr></c:bandFmt>',
    )
    expect(bands[14]).toBe(
      '<c:bandFmt><c:idx val="14"/><c:spPr><a:ln w="9525" cap="rnd"><a:solidFill>' +
        '<a:schemeClr val="accent3"><a:lumMod val="80000"/><a:lumOff val="20000"/></a:schemeClr>' +
        '</a:solidFill><a:round/></a:ln><a:effectLst/></c:spPr></c:bandFmt>',
    )
    expect(chart.surface).toMatchObject({ threeD: true, wireframe: true })
  })

  it('Wireframe Contour: seen from above, a hairline in its accent on each series and band', async () => {
    const { xml, chart } = await written('contourWireframe', ROWS)
    expect(xml).toContain(
      '<c:view3D><c:rotX val="90"/><c:rotY val="0"/><c:rAngAx val="0"/><c:perspective val="0"/></c:view3D>' +
        `${WALLS}<c:plotArea>`,
    )
    expect(xml).toContain('<c:surfaceChart><c:wireframe val="1"/>')
    const line = (clr: string) =>
      `<c:spPr><a:ln w="9525" cap="rnd"><a:solidFill>${clr}</a:solidFill><a:round/></a:ln><a:effectLst/></c:spPr>`
    for (const n of [1, 2, 3])
      expect(xml).toContain(`<c:idx val="${n - 1}"/><c:order val="${n - 1}"/><c:tx>`)
    expect(xml.split(line('<a:schemeClr val="accent2"/>'))).toHaveLength(3)
    const bands = bandsOf(xml)
    expect(bands).toHaveLength(15)
    expect(bands[0]).toBe(
      `<c:bandFmt><c:idx val="0"/>${line('<a:schemeClr val="accent1"/>')}</c:bandFmt>`,
    )
    expect(bands[6]).toBe(
      `<c:bandFmt><c:idx val="6"/>${line('<a:schemeClr val="accent1"><a:lumMod val="60000"/></a:schemeClr>')}</c:bandFmt>`,
    )
    expect(bands[12]).toBe(
      `<c:bandFmt><c:idx val="12"/>${line('<a:schemeClr val="accent1"><a:lumMod val="80000"/><a:lumOff val="20000"/></a:schemeClr>')}</c:bandFmt>`,
    )
    expect(chart.surface).toMatchObject({ threeD: false, wireframe: true, rotX: 90, rotY: 0 })
  })

  it('a filled surface series carries its accent as PowerPoint writes it', async () => {
    const { xml } = await written('surface3D', ROWS)
    expect(xml).toContain(
      '</c:tx><c:spPr><a:solidFill><a:schemeClr val="accent3"/></a:solidFill><a:ln/><a:effectLst/><a:sp3d/></c:spPr><c:cat>',
    )
  })

  it('Contour: seen from above with a perspective of 0, the walls, filled bands', async () => {
    const { xml, chart } = await written('contour', ROWS)
    expect(xml).toContain(
      '<c:view3D><c:rotX val="90"/><c:rotY val="0"/><c:rAngAx val="0"/><c:perspective val="0"/></c:view3D>' +
        `${WALLS}<c:plotArea>`,
    )
    expect(xml).toContain('<c:surfaceChart><c:wireframe val="0"/>')
    expect(bandsOf(xml)).toHaveLength(15)
    expect(bandsOf(xml)[0]).toContain('<a:sp3d/>')
    expect(chart.surface).toMatchObject({ threeD: false, wireframe: false, rotX: 90 })
  })
})

describe('Quick Layout values on a column chart', () => {
  const column = async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'bar', ...ROWS, offset: OFF })
    return openPptx(await savePptx(opened))
  }
  const chartOf = (opened: Awaited<ReturnType<typeof openPptx>>) =>
    opened.deck.slides[0]!.elements.find((e) => e.type === 'chart') as ChartElement
  const partOf = async (opened: Awaited<ReturnType<typeof openPptx>>) => {
    const bytes = await savePptx(opened)
    const xml = await (await JSZip.loadAsync(bytes)).file('ppt/charts/chart1.xml')!.async('string')
    return { xml, reopened: await openPptx(bytes) }
  }

  it('Layout 2: bars set apart by a quarter, the value axis deleted, values on the bars', async () => {
    const opened = await column()
    editChartElement(opened, 0, chartOf(opened).id, {
      legendPos: 't',
      dataLabels: true,
      gridlines: false,
      gapWidthPct: 150,
      overlapPct: -25,
      valAxisHidden: true,
    })
    const { xml, reopened } = await partOf(opened)
    expect(xml).toContain('<c:gapWidth val="150"/><c:overlap val="-25"/><c:axId')
    expect(xml).toContain(
      '<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/>',
    )
    expect(xml).toContain('<c:legendPos val="t"/>')
    expect(xml).not.toContain('<c:majorGridlines/>')
    const chart = chartOf(reopened).chart
    expect(chart).toMatchObject({ overlapPct: -25, gapWidthPct: 150, dataLabels: true })
    expect(chart.valAxis?.hidden).toBe(true)

    // a data edit keeps the layout; Layout 1 afterwards takes the overlap and the hidden axis back
    editChartElement(reopened, 0, chartOf(reopened).id, { title: 'Sales' })
    const kept = await partOf(reopened)
    expect(kept.xml).toContain('<c:overlap val="-25"/>')
    expect(kept.xml).toContain('<c:delete val="1"/><c:axPos val="l"/>')
    editChartElement(kept.reopened, 0, chartOf(kept.reopened).id, {
      legendPos: 'r',
      dataLabels: false,
      gridlines: true,
      gapWidthPct: 150,
      overlapPct: 0,
      valAxisHidden: false,
    })
    const first = await partOf(kept.reopened)
    expect(first.xml).toContain('<c:gapWidth val="150"/><c:axId')
    expect(first.xml).not.toContain('<c:overlap')
    expect(first.xml).toContain('<c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>')
  })

  it('a stacked chart made clustered has its bars side by side: the stacked overlap does not follow', async () => {
    for (const barDir of ['col', 'bar'] as const) {
      const opened = await openPptx(await createBlankPptx())
      addChart(opened, 0, { kind: 'barStacked', barDir, ...ROWS, offset: OFF })
      const stacked = await openPptx(await savePptx(opened))
      expect(chartOf(stacked).chart.overlapPct).toBe(100)
      editChartElement(stacked, 0, chartOf(stacked).id, { kind: 'bar', barDir })
      const { xml, reopened } = await partOf(stacked)
      expect(xml).toContain('<c:grouping val="clustered"/>')
      expect(xml).not.toContain('<c:overlap')
      expect(chartOf(reopened).chart.overlapPct ?? 0).toBe(0)
    }
  })

  it("a clustered chart's overlap does not follow it into a stacked kind and back", async () => {
    const opened = await column()
    editChartElement(opened, 0, chartOf(opened).id, { overlapPct: -25, gapWidthPct: 75 })
    const spread = await partOf(opened)
    editChartElement(spread.reopened, 0, chartOf(spread.reopened).id, { kind: 'barStacked' })
    const stacked = await partOf(spread.reopened)
    expect(stacked.xml).toContain('<c:gapWidth val="75"/><c:overlap val="100"/>')
    editChartElement(stacked.reopened, 0, chartOf(stacked.reopened).id, { kind: 'bar' })
    const back = await partOf(stacked.reopened)
    // the gap the user set stays with the bars; the overlap starts again
    expect(back.xml).toContain('<c:gapWidth val="75"/><c:axId')
    expect(back.xml).not.toContain('<c:overlap')
  })

  it('a Quick Layout on a stacked chart leaves it stacked', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'barPercentStacked', ...ROWS, offset: OFF })
    const stacked = await openPptx(await savePptx(opened))
    editChartElement(stacked, 0, chartOf(stacked).id, {
      legendPos: 'b',
      gridlines: true,
      gapWidthPct: 75,
      overlapPct: -25,
      valAxisHidden: false,
    })
    const { xml, reopened } = await partOf(stacked)
    expect(xml).toContain('<c:grouping val="percentStacked"/>')
    expect(xml).toContain('<c:gapWidth val="75"/><c:overlap val="100"/>')
    expect(chartOf(reopened).chart.grouping).toBe('percentStacked')
  })

  it('a hidden value axis does not reach a kind without one, and a pie made a column has its axis', async () => {
    const opened = await column()
    editChartElement(opened, 0, chartOf(opened).id, { valAxisHidden: true })
    const hidden = await partOf(opened)
    editChartElement(hidden.reopened, 0, chartOf(hidden.reopened).id, { kind: 'pie' })
    const pie = await partOf(hidden.reopened)
    expect(pie.xml).not.toContain('<c:valAx>')
    expect(pie.xml).not.toContain('<c:gapWidth')
    editChartElement(pie.reopened, 0, chartOf(pie.reopened).id, { kind: 'bar' })
    const bar = await partOf(pie.reopened)
    expect(bar.xml).toContain('<c:delete val="0"/><c:axPos val="l"/>')
    expect(bar.xml).not.toContain('<c:overlap')
  })

  it('Layout 3: a gap of 75 with the same overlap', async () => {
    const opened = await column()
    editChartElement(opened, 0, chartOf(opened).id, {
      legendPos: 'b',
      gridlines: true,
      gapWidthPct: 75,
      overlapPct: -25,
      valAxisHidden: false,
    })
    const { xml } = await partOf(opened)
    expect(xml).toContain('<c:gapWidth val="75"/><c:overlap val="-25"/><c:axId')
  })
})
