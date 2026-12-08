import { describe, it, expect } from 'vitest'
import { parseChartExXml } from '../src/chartex'

const FUNNEL = `<?xml version="1.0"?><cx:chartSpace xmlns:cx="cx" xmlns:a="a" xmlns:r="r">
<cx:chartData><cx:data id="0">
<cx:strDim type="cat"><cx:f>S!A</cx:f><cx:lvl ptCount="3"><cx:pt idx="0">C1</cx:pt><cx:pt idx="1">C2</cx:pt><cx:pt idx="2">C3</cx:pt></cx:lvl></cx:strDim>
<cx:numDim type="val"><cx:f>S!B</cx:f><cx:lvl ptCount="3"><cx:pt idx="0">50</cx:pt><cx:pt idx="1">100</cx:pt><cx:pt idx="2">200</cx:pt></cx:lvl></cx:numDim>
</cx:data></cx:chartData>
<cx:chart><cx:title/><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="funnel"><cx:dataId val="0"/></cx:series></cx:plotAreaRegion>
<cx:axis id="1"><cx:catScaling gapWidth="0.06"/></cx:axis></cx:plotArea></cx:chart></cx:chartSpace>`

const SUNBURST = `<?xml version="1.0"?><cx:chartSpace xmlns:cx="cx" xmlns:a="a" xmlns:r="r">
<cx:chartData><cx:data id="0">
<cx:strDim type="cat"><cx:f>S!A</cx:f>
<cx:lvl ptCount="3"><cx:pt idx="0">Leaf1</cx:pt><cx:pt idx="1">Leaf2</cx:pt><cx:pt idx="2"/></cx:lvl>
<cx:lvl ptCount="3"><cx:pt idx="0">Stem1</cx:pt><cx:pt idx="1">Stem1</cx:pt><cx:pt idx="2">Leaf3</cx:pt></cx:lvl>
<cx:lvl ptCount="3"><cx:pt idx="0">Root</cx:pt><cx:pt idx="1">Root</cx:pt><cx:pt idx="2">Root</cx:pt></cx:lvl>
</cx:strDim>
<cx:numDim type="size"><cx:f>S!B</cx:f><cx:lvl ptCount="3"><cx:pt idx="0">10</cx:pt><cx:pt idx="1">20</cx:pt><cx:pt idx="2">30</cx:pt></cx:lvl></cx:numDim>
</cx:data></cx:chartData>
<cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="sunburst">
<cx:dataPt idx="2"><cx:spPr><a:solidFill><a:srgbClr val="B0F0FF"><a:alpha val="0"/></a:srgbClr></a:solidFill></cx:spPr></cx:dataPt>
<cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>`

describe('parseChartExXml', () => {
  it('funnel: categories + values + gap fraction + placeholder title', () => {
    const m = parseChartExXml(FUNNEL)!
    expect(m.kind).toBe('funnel')
    expect(m.categories).toEqual(['C1', 'C2', 'C3'])
    expect(m.series[0]!.values).toEqual([50, 100, 200])
    expect(m.gapWidthPct).toBeCloseTo(6)
    expect(m.title).toBe('Chart Title')
    expect(m.titleBold).toBe(false)
  })

  it('sunburst: leaf-first levels, sizes, transparent per-point color', () => {
    const m = parseChartExXml(SUNBURST)!
    expect(m.kind).toBe('sunburst')
    expect(m.sunburst!.levels).toEqual([
      ['Leaf1', 'Leaf2', ''],
      ['Stem1', 'Stem1', 'Leaf3'],
      ['Root', 'Root', 'Root'],
    ])
    expect(m.sunburst!.sizes).toEqual([10, 20, 30])
    expect(m.sunburst!.pointColors![2]).toBe('#B0F0FF00')
    expect(m.title).toBeUndefined()
  })

  it('explicit rich title text wins over the placeholder (incl. xml:space form)', () => {
    const withTitle = FUNNEL.replace(
      '<cx:title/>',
      '<cx:title><cx:tx><cx:rich><a:p><a:r><a:t xml:space="preserve">My </a:t></a:r><a:r><a:t>Funnel</a:t></a:r></a:p></cx:rich></cx:tx></cx:title>',
    )
    expect(parseChartExXml(withTitle)!.title).toBe('My Funnel')
    expect(parseChartExXml(withTitle)!.titleBold).toBeUndefined()
  })

  it('unsupported layoutId returns null', () => {
    expect(parseChartExXml(FUNNEL.replace('layoutId="funnel"', 'layoutId="regionMap"'))).toBeNull()
  })

  it('caps hostile ptCount and ignores negative idx', () => {
    const hostile = FUNNEL.replace(
      '<cx:lvl ptCount="3"><cx:pt idx="0">C1</cx:pt><cx:pt idx="1">C2</cx:pt><cx:pt idx="2">C3</cx:pt></cx:lvl>',
      '<cx:lvl ptCount="50000000"><cx:pt idx="0">C1</cx:pt><cx:pt idx="-1">NEG</cx:pt></cx:lvl>',
    )
    const start = Date.now()
    const m = parseChartExXml(hostile)!
    expect(Date.now() - start).toBeLessThan(10000)
    expect(m.categories?.length).toBeLessThanOrEqual(10000)
    expect(m.categories?.[0]).toBe('C1')
    expect((m as { categories?: string[] }).categories).not.toContain('NEG')
  })

  const part = (series: string, extra = '') =>
    '<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">' +
    '<cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:lvl ptCount="4">' +
    '<cx:pt idx="0">A</cx:pt><cx:pt idx="1">B</cx:pt><cx:pt idx="2">A</cx:pt><cx:pt idx="3">C</cx:pt>' +
    '</cx:lvl></cx:strDim><cx:numDim type="val"><cx:lvl ptCount="4">' +
    '<cx:pt idx="0">5</cx:pt><cx:pt idx="1">-3</cx:pt><cx:pt idx="2">8</cx:pt><cx:pt idx="3">10</cx:pt>' +
    `</cx:lvl></cx:numDim></cx:data>${extra}</cx:chartData>` +
    `<cx:chart><cx:plotArea><cx:plotAreaRegion>${series}</cx:plotAreaRegion>` +
    '<cx:axis id="0"><cx:catScaling gapWidth="0.5"/></cx:axis><cx:axis id="1"><cx:valScaling/></cx:axis>' +
    '</cx:plotArea></cx:chart></cx:chartSpace>'
  const ser = (layoutId: string, layoutPr = '', dataId = 0) =>
    `<cx:series layoutId="${layoutId}"><cx:tx><cx:txData><cx:v>S${dataId}</cx:v></cx:txData></cx:tx>` +
    `<cx:dataId val="${dataId}"/>${layoutPr ? `<cx:layoutPr>${layoutPr}</cx:layoutPr>` : ''}</cx:series>`

  it('waterfall: the points named as subtotals, the gap between columns, the series name', () => {
    const m = parseChartExXml(
      part(ser('waterfall', '<cx:subtotals><cx:idx val="3"/><cx:idx val="9"/></cx:subtotals>')),
    )!
    expect(m.kind).toBe('waterfall')
    expect(m.waterfall).toEqual({ subtotals: [3] })
    expect(m.gapWidthPct).toBe(50)
    expect(m.series[0]).toMatchObject({ name: 'S0', values: [5, -3, 8, 10] })
  })

  it('a clusteredColumn is a histogram with its bins; with a paretoLine beside it, a Pareto', () => {
    const histogram = parseChartExXml(
      part(
        ser(
          'clusteredColumn',
          '<cx:binning intervalClosed="l"><cx:binCount val="3"/></cx:binning>',
        ),
      ),
    )!
    expect(histogram.kind).toBe('histogram')
    expect(histogram.histogram).toEqual({ closedRight: false, binCount: 3 })
    const pareto = parseChartExXml(
      part(
        ser('clusteredColumn', '<cx:aggregation/>') +
          '<cx:series layoutId="paretoLine" ownerIdx="0"><cx:axisId val="2"/></cx:series>',
      ),
    )!
    expect(pareto.kind).toBe('pareto')
    expect(pareto.series).toHaveLength(1)
  })

  it('bins with an overflow, and a Pareto over bins, keep the chip', () => {
    expect(parseChartExXml(part(ser('clusteredColumn', '<cx:binning overflow="9"/>')))).toBeNull()
    expect(
      parseChartExXml(
        part(
          ser('clusteredColumn', '<cx:binning intervalClosed="r"/>') +
            '<cx:series layoutId="paretoLine" ownerIdx="0"/>',
        ),
      ),
    ).toBeNull()
  })

  it('box and whisker: every series with its own data, the quartile method and what is shown', () => {
    const second =
      '<cx:data id="1"><cx:numDim type="val"><cx:lvl ptCount="2">' +
      '<cx:pt idx="0">1</cx:pt><cx:pt idx="1">2</cx:pt></cx:lvl></cx:numDim></cx:data>'
    const pr =
      '<cx:visibility meanLine="1" meanMarker="0" outliers="1"/><cx:statistics quartileMethod="inclusive"/>'
    const m = parseChartExXml(part(ser('boxWhisker', pr) + ser('boxWhisker', pr, 1), second))!
    expect(m.kind).toBe('boxWhisker')
    expect(m.series.map((s) => s.values)).toEqual([
      [5, -3, 8, 10],
      [1, 2],
    ])
    expect(m.boxWhisker).toEqual({
      exclusive: false,
      meanMarker: false,
      meanLine: true,
      outliers: true,
    })
  })

  it('treemap: the same hierarchy and sizes a sunburst reads', () => {
    const m = parseChartExXml(part(ser('treemap')))!
    expect(m.kind).toBe('treemap')
    expect(m.sunburst).toEqual({ levels: [['A', 'B', 'A', 'C']], sizes: [5, -3, 8, 10] })
  })
})
