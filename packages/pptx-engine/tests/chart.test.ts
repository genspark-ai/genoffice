import { describe, it, expect } from 'vitest'
import { parseChartXml } from '../src/chart'
import { buildChartSpaceXml } from '../src/chart-insert'
import { addChart, addElement, createBlankPptx, openPptx, savePptx } from '../src/index'

const LINE_CHART = `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:lineChart><c:ser>
  <c:idx val="0"/><c:tx><c:strRef><c:f>S!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Revenue</c:v></c:pt></c:strCache></c:strRef></c:tx>
  <c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="4CAF50"/></a:solidFill></a:ln></c:spPr>
  <c:marker><c:symbol val="circle"/></c:marker>
  <c:cat><c:strRef><c:f>S!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/>
    <c:pt idx="0"><c:v>2016</c:v></c:pt><c:pt idx="1"><c:v>2017</c:v></c:pt><c:pt idx="2"><c:v>2018</c:v></c:pt></c:strCache></c:strRef></c:cat>
  <c:val><c:numRef><c:f>S!$B$2:$B$4</c:f><c:numCache><c:ptCount val="3"/>
    <c:pt idx="0"><c:v>100</c:v></c:pt><c:pt idx="1"><c:v>120</c:v></c:pt><c:pt idx="2"><c:v>145</c:v></c:pt></c:numCache></c:numRef></c:val>
  <c:smooth val="1"/>
</c:ser></c:lineChart>
<c:valAx><c:scaling><c:orientation val="minMax"/></c:scaling><c:majorGridlines><c:spPr><a:ln><a:solidFill><a:srgbClr val="E6E6E6"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr></c:majorGridlines>
  <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1200"><a:solidFill><a:srgbClr val="666666"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr></c:valAx>
</c:plotArea><c:legend><c:legendPos val="t"/></c:legend></c:chart></c:chartSpace>`

const BAR_CHART = `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
<c:ser><c:idx val="0"/>
  <c:spPr><a:solidFill><a:srgbClr val="629BF8"/></a:solidFill></c:spPr>
  <c:cat><c:strRef><c:f>x</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>AAPL</c:v></c:pt><c:pt idx="1"><c:v>MSFT</c:v></c:pt></c:strCache></c:strRef></c:cat>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>30.5</c:v></c:pt><c:pt idx="1"><c:v>35</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser><c:gapWidth val="28"/></c:barChart>
</c:plotArea></c:chart></c:chartSpace>`

describe('parseChartXml', () => {
  it('parses line chart: series name/color/smooth/marker + categories + values + legend + axis', () => {
    const m = parseChartXml(LINE_CHART)!
    expect(m.kind).toBe('line')
    expect(m.series).toHaveLength(1)
    expect(m.series[0]!.name).toBe('Revenue')
    expect(m.series[0]!.color).toBe('#4CAF50')
    expect(m.series[0]!.smooth).toBe(true)
    expect(m.series[0]!.marker).toBe(true)
    expect(m.series[0]!.values).toEqual([100, 120, 145])
    expect(m.categories).toEqual(['2016', '2017', '2018'])
    expect(m.legendPos).toBe('t')
    expect(m.valAxis?.gridColor).toBe('#E6E6E6')
    expect(m.valAxis?.gridDash).toBe(true)
    expect(m.valAxis?.labelColor).toBe('#666666')
    expect(m.valAxis?.labelSizePt).toBe(12)
  })

  /**
   * sz="auto" is a legal attribute value that parseInt turns into NaN, and a
   * NaN labelSizePt is not nullish: the render layer's
   * `valAxis?.labelSizePt ?? default` takes the NaN and the value axis label
   * gutter collapses.
   */
  it('ignores a non-numeric axis label size instead of storing NaN', () => {
    const m = parseChartXml(LINE_CHART.replace('sz="1200"', 'sz="auto"'))!
    expect(m.valAxis?.labelSizePt).toBeUndefined()
    // the rest of the axis text properties still parse
    expect(m.valAxis?.labelColor).toBe('#666666')
  })

  it('parses clustered bar chart with fill color and gapWidth', () => {
    const m = parseChartXml(BAR_CHART)!
    expect(m.kind).toBe('bar')
    expect(m.barDir).toBe('col')
    expect(m.grouping).toBe('clustered')
    expect(m.gapWidthPct).toBe(28)
    expect(m.series[0]!.color).toBe('#629BF8')
    expect(m.series[0]!.values).toEqual([30.5, 35])
    expect(m.legendPos).toBeUndefined()
  })

  it('gapWidth: a valid value is kept, a malformed one falls back to 150 (never NaN)', () => {
    const withGap = (gap: string) =>
      parseChartXml(BAR_CHART.replace('<c:gapWidth val="28"/>', gap))!

    // Valid: parsed through untouched
    expect(withGap('<c:gapWidth val="28"/>').gapWidthPct).toBe(28)
    expect(withGap('<c:gapWidth val="0"/>').gapWidthPct).toBe(0)

    // Malformed: parseInt yields NaN, which must never reach the chart geometry
    // (it would be rounded on write-back and make every bar disappear)
    for (const bad of [
      '<c:gapWidth val="abc"/>',
      '<c:gapWidth val=""/>',
      '<c:gapWidth val="  "/>',
      '<c:gapWidth/>',
      '',
    ]) {
      const gapWidthPct = withGap(bad).gapWidthPct
      expect(gapWidthPct).toBe(150)
      expect(Number.isFinite(gapWidthPct)).toBe(true)
    }
  })

  it('returns null for chart space without recognizable plot', () => {
    expect(parseChartXml('<c:chartSpace><c:chart/></c:chartSpace>')).toBeNull()
  })

  const legendVariant = (legend: string) =>
    parseChartXml(
      BAR_CHART.replace('</c:plotArea>', `</c:plotArea><c:legend>${legend}</c:legend>`),
    )!

  it('legend without c:legendPos floats: defaults to right + overlay (PowerPoint measured)', () => {
    const m = legendVariant('<c:layout/>')
    expect(m.legendPos).toBe('r')
    expect(m.legendOverlay).toBe(true)
  })

  it('explicit c:legendPos without c:overlay reserves space (no overlay)', () => {
    const m = legendVariant('<c:legendPos val="r"/><c:layout/>')
    expect(m.legendOverlay).toBeUndefined()
  })

  it('explicit c:overlay val=0 wins even without c:legendPos', () => {
    const m = legendVariant('<c:overlay val="0"/>')
    expect(m.legendOverlay).toBeUndefined()
  })

  it('parses legend manual layout: factor offsets and edge absolutes', () => {
    const m = legendVariant(
      '<c:legendPos val="b"/><c:layout><c:manualLayout>' +
        '<c:xMode val="factor"/><c:yMode val="edge"/><c:x val="-0.5"/><c:y val="0.9"/>' +
        '</c:manualLayout></c:layout><c:overlay val="1"/>',
    )
    expect(m.legendOverlay).toBe(true)
    expect(m.legendLayout).toEqual({ x: -0.5, xMode: 'factor', y: 0.9, yMode: 'edge' })
  })

  it('parses doughnut hole size + per-point colors (c:dPt)', () => {
    const DOUGHNUT = `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:doughnutChart><c:ser><c:idx val="0"/>
  <c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></c:spPr></c:dPt>
  <c:dPt><c:idx val="2"/><c:spPr><a:solidFill><a:srgbClr val="0000AA"/></a:solidFill></c:spPr></c:dPt>
  <c:cat><c:strRef><c:f>x</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt><c:pt idx="2"><c:v>C</c:v></c:pt></c:strCache></c:strRef></c:cat>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt><c:pt idx="2"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser><c:firstSliceAng val="90"/><c:holeSize val="60"/></c:doughnutChart>
</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(DOUGHNUT)!
    expect(m.kind).toBe('pie')
    expect(m.holePct).toBe(60)
    expect(m.firstSliceAngDeg).toBe(90)
    expect(m.series[0]!.pointColors?.[0]).toBe('#AA0000')
    expect(m.series[0]!.pointColors?.[1]).toBeUndefined()
    expect(m.series[0]!.pointColors?.[2]).toBe('#0000AA')
  })

  it('parses outline-only pie points: c:dPt noFill + per-point a:ln', () => {
    const PIE = `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea>
<c:pieChart><c:varyColors val="1"/><c:ser><c:idx val="0"/>
  <c:dPt><c:idx val="0"/><c:spPr><a:noFill/><a:ln w="19050"><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></a:ln></c:spPr></c:dPt>
  <c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="0000AA"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dPt>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt><c:pt idx="2"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>`
    const s = parseChartXml(PIE)!.series[0]!
    expect(s.pointNoFill).toEqual([true])
    expect(s.pointLines?.[0]).toEqual({ color: '#AA0000', widthPt: 1.5 })
    expect(s.pointColors?.[1]).toBe('#0000AA')
    expect(s.pointLines?.[1]).toEqual({ color: null })
    expect(s.pointNoFill?.[1]).toBeUndefined()
    expect(s.pointLines?.[2]).toBeUndefined()
  })

  it('parses pie explosion: series-level c:explosion and per-point c:dPt overrides', () => {
    const PIE = `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea>
<c:pie3DChart><c:ser><c:idx val="0"/>
  <c:explosion val="25"/>
  <c:dPt><c:idx val="1"/><c:explosion val="10"/></c:dPt>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser></c:pie3DChart>
</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(PIE)!
    expect(m.series[0]!.explosionPct).toBe(25)
    expect(m.series[0]!.pointExplosionPct?.[0]).toBeUndefined()
    expect(m.series[0]!.pointExplosionPct?.[1]).toBe(10)
  })

  it('pie chart without holeSize defaults holePct 0', () => {
    const PIE = `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea>
<c:pieChart><c:ser><c:idx val="0"/>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser></c:pieChart>
</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(PIE)!
    expect(m.kind).toBe('pie')
    expect(m.holePct).toBe(0)
  })

  it('parses stacked column grouping', () => {
    const STACKED = BAR_CHART.replace('val="clustered"', 'val="stacked"')
    const m = parseChartXml(STACKED)!
    expect(m.grouping).toBe('stacked')
  })

  it('parses horizontal bar (barDir=bar) with reversed category axis', () => {
    const HBAR = BAR_CHART.replace('val="col"', 'val="bar"').replace(
      '</c:plotArea>',
      '<c:catAx><c:scaling><c:orientation val="maxMin"/></c:scaling></c:catAx></c:plotArea>',
    )
    const m = parseChartXml(HBAR)!
    expect(m.barDir).toBe('bar')
    expect(m.catAxis?.reversed).toBe(true)
  })

  it('parses scatter chart: xVal/yVal + scatterStyle + dual value-axis dispatch', () => {
    const SCATTER = `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea>
<c:scatterChart><c:scatterStyle val="lineMarker"/>
<c:ser><c:idx val="0"/>
  <c:tx><c:strRef><c:f>t</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Sample</c:v></c:pt></c:strCache></c:strRef></c:tx>
  <c:marker><c:symbol val="none"/></c:marker>
  <c:xVal><c:numRef><c:f>x</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>1.5</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt><c:pt idx="2"><c:v>4</c:v></c:pt></c:numCache></c:numRef></c:xVal>
  <c:yVal><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>15</c:v></c:pt></c:numCache></c:numRef></c:yVal>
</c:ser></c:scatterChart>
<c:valAx><c:axPos val="b"/><c:scaling><c:min val="0"/><c:max val="5"/></c:scaling></c:valAx>
<c:valAx><c:axPos val="l"/><c:majorGridlines/></c:valAx>
</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(SCATTER)!
    expect(m.kind).toBe('scatter')
    expect(m.scatterStyle).toBe('lineMarker')
    expect(m.series[0]!.name).toBe('Sample')
    expect(m.series[0]!.xValues).toEqual([1.5, 2, 4])
    expect(m.series[0]!.values).toEqual([10, 20, 15])
    expect(m.series[0]!.marker).toBe(false) // explicit symbol=none
    // The value axis with axPos=b goes into the catAxis slot (x axis); the other goes into valAxis
    expect(m.catAxis?.min).toBe(0)
    expect(m.catAxis?.max).toBe(5)
    expect(m.valAxis?.gridColor).toBe('#E6E6E6')
  })

  it('drops non-finite chart axis bounds instead of poisoning scale math', () => {
    const HOSTILE = `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea>
<c:scatterChart><c:scatterStyle val="lineMarker"/>
<c:ser><c:idx val="0"/>
  <c:xVal><c:numRef><c:f>x</c:f><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:xVal>
  <c:yVal><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:yVal>
</c:ser></c:scatterChart>
<c:valAx><c:axPos val="b"/><c:scaling><c:min val="Infinity"/><c:max val="NaN"/></c:scaling></c:valAx>
</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(HOSTILE)!
    expect(m.catAxis?.min).toBeUndefined()
    expect(m.catAxis?.max).toBeUndefined()
    expect(m.series[0]!.values).toEqual([2])
  })

  it('parses radar chart: radarStyle + categories', () => {
    const RADAR = `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea>
<c:radarChart><c:radarStyle val="filled"/>
<c:ser><c:idx val="0"/>
  <c:spPr><a:solidFill><a:srgbClr val="ED7D31"/></a:solidFill></c:spPr>
  <c:cat><c:strRef><c:f>x</c:f><c:strCache><c:ptCount val="4"/><c:pt idx="0"><c:v>Listen</c:v></c:pt><c:pt idx="1"><c:v>Speak</c:v></c:pt><c:pt idx="2"><c:v>Read</c:v></c:pt><c:pt idx="3"><c:v>Write</c:v></c:pt></c:strCache></c:strRef></c:cat>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="4"/><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt><c:pt idx="2"><c:v>5</c:v></c:pt><c:pt idx="3"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser></c:radarChart>
</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(RADAR)!
    expect(m.kind).toBe('radar')
    expect(m.radarStyle).toBe('filled')
    expect(m.categories).toEqual(['Listen', 'Speak', 'Read', 'Write'])
    expect(m.series[0]!.color).toBe('#ED7D31')
    expect(m.series[0]!.values).toEqual([3, 4, 5, 2])
  })

  it('caps hostile ptCount and ignores sparse out-of-range idx', () => {
    const HOSTILE = `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea>
<c:barChart><c:barDir val="col"/>
<c:ser><c:idx val="0"/>
  <c:cat><c:strRef><c:f>x</c:f><c:strCache><c:ptCount val="1000000000"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="999999999"><c:v>Z</c:v></c:pt></c:strCache></c:strRef></c:cat>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser></c:barChart>
</c:plotArea></c:chart></c:chartSpace>`
    const start = Date.now()
    const m = parseChartXml(HOSTILE)!
    expect(Date.now() - start).toBeLessThan(10000)
    expect(m.categories?.length).toBeLessThanOrEqual(1_048_576)
    expect(m.categories?.[0]).toBe('A')
    expect(m.series[0]!.values).toEqual([1, 2])
  })

  it('ignores per-point overrides outside the series point count', () => {
    const xml = `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea>
<c:pieChart><c:ser><c:idx val="0"/>
  <c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></c:spPr></c:dPt>
  <c:dPt><c:idx val="20000000"/><c:spPr><a:solidFill><a:srgbClr val="0000AA"/></a:solidFill></c:spPr><c:explosion val="10"/></c:dPt>
  <c:val><c:numRef><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>`
    const s = parseChartXml(xml)!.series[0]!
    expect(s.pointColors).toEqual(['#AA0000'])
    expect(s.pointExplosionPct).toBeUndefined()
  })

  it('parses bar+line combo: both plots kept, series tagged with plotKind', () => {
    const COMBO = `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
<c:ser><c:idx val="0"/>
  <c:tx><c:strRef><c:f>n</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Sales</c:v></c:pt></c:strCache></c:strRef></c:tx>
  <c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr>
  <c:cat><c:strRef><c:f>x</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:strCache></c:strRef></c:cat>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser><c:gapWidth val="150"/></c:barChart>
<c:lineChart><c:ser><c:idx val="1"/>
  <c:tx><c:strRef><c:f>n2</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Growth Rate</c:v></c:pt></c:strCache></c:strRef></c:tx>
  <c:spPr><a:ln><a:solidFill><a:srgbClr val="ED7D31"/></a:solidFill></a:ln></c:spPr>
  <c:val><c:numRef><c:f>y2</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>5</c:v></c:pt><c:pt idx="1"><c:v>8</c:v></c:pt><c:pt idx="2"><c:v>12</c:v></c:pt></c:numCache></c:numRef></c:val>
  <c:smooth val="1"/>
</c:ser></c:lineChart>
</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(COMBO)!
    expect(m.kind).toBe('bar') // primary type: bar > line
    expect(m.barDir).toBe('col')
    expect(m.series).toHaveLength(2)
    expect(m.series[0]!.name).toBe('Sales')
    expect(m.series[0]!.plotKind).toBe('bar')
    expect(m.series[0]!.values).toEqual([10, 20, 30])
    expect(m.series[1]!.name).toBe('Growth Rate')
    expect(m.series[1]!.plotKind).toBe('line')
    expect(m.series[1]!.values).toEqual([5, 8, 12])
    expect(m.series[1]!.smooth).toBe(true)
    expect(m.categories).toEqual(['Q1', 'Q2', 'Q3'])
  })

  it('single-plot chart keeps plotKind undefined (non-combo unchanged)', () => {
    const m = parseChartXml(BAR_CHART)!
    expect(m.series[0]!.plotKind).toBeUndefined()
  })

  it('combo dual axis: secondary value axis (axPos=r) matched via plot axId → series assignment + min/max of both axes', () => {
    const COMBO_DUAL = `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
<c:ser><c:idx val="0"/>
  <c:tx><c:strRef><c:f>n</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Revenue</c:v></c:pt></c:strCache></c:strRef></c:tx>
  <c:cat><c:strRef><c:f>x</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:strCache></c:strRef></c:cat>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>120</c:v></c:pt><c:pt idx="1"><c:v>180</c:v></c:pt><c:pt idx="2"><c:v>240</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser><c:axId val="111111111"/><c:axId val="222222222"/></c:barChart>
<c:lineChart><c:ser><c:idx val="1"/>
  <c:tx><c:strRef><c:f>n2</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Growth</c:v></c:pt></c:strCache></c:strRef></c:tx>
  <c:val><c:numRef><c:f>y2</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser><c:axId val="333333333"/><c:axId val="444444444"/></c:lineChart>
<c:catAx><c:axId val="111111111"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="222222222"/></c:catAx>
<c:valAx><c:axId val="222222222"/><c:scaling><c:min val="0"/><c:max val="250"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="111111111"/></c:valAx>
<c:valAx><c:axId val="444444444"/><c:scaling><c:min val="0"/><c:max val="30"/></c:scaling><c:delete val="0"/><c:axPos val="r"/><c:crossAx val="333333333"/><c:crosses val="max"/></c:valAx>
<c:catAx><c:axId val="333333333"/><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="444444444"/></c:catAx>
</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(COMBO_DUAL)!
    // Series → axis assignment: bars on primary, line on secondary (lineChart's axId 444444444 matches the axPos=r value axis)
    expect(m.series.map((s) => !!s.secondaryAxis)).toEqual([false, true])
    // Primary/secondary value axes parse their min/max independently
    expect(m.valAxis?.min).toBe(0)
    expect(m.valAxis?.max).toBe(250)
    expect(m.valAxis2?.min).toBe(0)
    expect(m.valAxis2?.max).toBe(30)
    // Category axis is the non-deleted one (the secondary plot's hidden category axis is skipped)
    expect(m.categories).toEqual(['Q1', 'Q2', 'Q3'])
  })
})

describe('buildChartSpaceXml comboBarLine (generate → parse round-trip)', () => {
  const OPTS = {
    kind: 'comboBarLine' as const,
    title: 'Quarterly Results',
    categories: ['Q1', 'Q2', 'Q3', 'Q4'],
    series: [
      { name: 'Sales Amount', values: [4.3, 2.5, 3.5, 4.5] },
      { name: 'Cost', values: [2.4, 1.8, 2.6, 2.8] },
      { name: 'Growth Rate', values: [2.0, 1.2, 2.6, 3.4] },
    ],
    offset: { x: 0, y: 0, cx: 100, cy: 100 },
  }

  it('first N-1 series go to barChart, the last to lineChart, line attached to the right secondary value axis', () => {
    const xml = buildChartSpaceXml(OPTS)
    // Both bars and a line inside the same plotArea
    expect(xml).toContain('<c:barChart>')
    expect(xml).toContain('<c:lineChart>')
    // Bars on the primary axes, line on the secondary (own axId + right value axis crosses=max + hidden category axis)
    expect(xml).toContain('<c:axId val="333333333"/><c:axId val="444444444"/>')
    expect(xml).toMatch(
      /<c:valAx><c:axId val="444444444"\/>.*?<c:axPos val="r"\/>.*?<c:crosses val="max"\/>/,
    )
    expect(xml).toMatch(/<c:catAx><c:axId val="333333333"\/>.*?<c:delete val="1"\/>/)
    // 2 bar series, 1 line series
    expect((xml.match(/<c:barChart>.*?<\/c:barChart>/)![0].match(/<c:ser>/g) ?? []).length).toBe(2)
    expect((xml.match(/<c:lineChart>.*?<\/c:lineChart>/)![0].match(/<c:ser>/g) ?? []).length).toBe(
      1,
    )
  })

  it('round-trip: parses back as combo (primary type bar + plotKind markers), data and categories intact', () => {
    const m = parseChartXml(buildChartSpaceXml(OPTS))!
    expect(m.kind).toBe('bar')
    expect(m.series).toHaveLength(3)
    expect(m.series.map((s) => s.plotKind)).toEqual(['bar', 'bar', 'line'])
    // Series → axis assignment round-trip: bars on primary, line on the right secondary value axis
    expect(m.series.map((s) => !!s.secondaryAxis)).toEqual([false, false, true])
    expect(m.series.map((s) => s.name)).toEqual(['Sales Amount', 'Cost', 'Growth Rate'])
    expect(m.series[0]!.values).toEqual([4.3, 2.5, 3.5, 4.5])
    expect(m.series[2]!.values).toEqual([2.0, 1.2, 2.6, 3.4])
    expect(m.categories).toEqual(['Q1', 'Q2', 'Q3', 'Q4'])
  })

  it('single series degrades to a plain bar chart (no lineChart / secondary axis)', () => {
    const xml = buildChartSpaceXml({ ...OPTS, series: [OPTS.series[0]!] })
    expect(xml).toContain('<c:barChart>')
    expect(xml).not.toContain('<c:lineChart>')
    expect(xml).not.toContain('444444444')
    const m = parseChartXml(xml)!
    expect(m.kind).toBe('bar')
    expect(m.series[0]!.plotKind).toBeUndefined()
  })
})

describe('buildChartSpaceXml spreadsheet column references', () => {
  it('uses base-26 columns after Z', () => {
    const xml = buildChartSpaceXml({
      kind: 'line',
      categories: ['x'],
      series: Array.from({ length: 27 }, (_, i) => ({ name: `S${i}`, values: [i] })),
      offset: { x: 0, y: 0, cx: 100, cy: 100 },
    })
    expect(xml).toContain('Sheet1!$AA$1')
    expect(xml).toContain('Sheet1!$AA$2:$AA$2')
    expect(xml).toContain('Sheet1!$AB$1')
    expect(xml).not.toMatch(/Sheet1!\$[[\\]/)
  })
})

describe('buildChartSpaceXml style options (generate → parse round-trip)', () => {
  const BASE = {
    kind: 'bar' as const,
    categories: ['A', 'B', 'C'],
    series: [{ name: 'S1', values: [1, 2, 3] }],
    offset: { x: 0, y: 0, cx: 100, cy: 100 },
  }

  it('defaults: legend at bottom, no gridlines, no data labels, no axis titles', () => {
    const m = parseChartXml(buildChartSpaceXml(BASE))!
    expect(m.legendPos).toBe('b')
    expect(m.valAxis?.gridColor).toBeUndefined()
    expect(m.dataLabels).toBeUndefined()
    expect(m.valAxis?.title).toBeUndefined()
  })

  it('legendPos/dataLabels/gridlines/axis titles/gapWidth full round-trip', () => {
    const m = parseChartXml(
      buildChartSpaceXml({
        ...BASE,
        legendPos: 'r',
        dataLabels: true,
        gridlines: true,
        catAxisTitle: 'Quarter',
        valAxisTitle: 'Sales (100M)',
        gapWidthPct: 80,
      }),
    )!
    expect(m.legendPos).toBe('r')
    expect(m.dataLabels).toBe(true)
    expect(m.dataLabelsPct).toBeUndefined()
    expect(m.valAxis?.gridColor).toBeTruthy()
    expect(m.catAxis?.title).toBe('Quarter')
    expect(m.valAxis?.title).toBe('Sales (100M)')
    expect(m.gapWidthPct).toBe(80)
  })

  it('an empty axis <c:title> (no c:tx) reads as the "Axis Title" placeholder', () => {
    const xml = buildChartSpaceXml({ ...BASE, valAxisTitle: 'Sales' }).replace(
      /(<c:valAx>.*?<c:title>)<c:tx>.*?<\/c:tx>/s,
      '$1',
    )
    expect(xml).toContain('<c:title>')
    const m = parseChartXml(xml)!
    expect(m.valAxis?.title).toBe('Axis Title')
    expect(m.catAxis?.title).toBeUndefined()
  })

  it('a cell-linked axis title (c:tx/c:strRef) keeps its cached text', () => {
    const xml = buildChartSpaceXml({ ...BASE, valAxisTitle: 'Sales' }).replace(
      /(<c:valAx>.*?<c:title>)<c:tx>.*?<\/c:tx>/s,
      '$1<c:tx><c:strRef><c:f>Sheet1!$$A$$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Linked</c:v></c:pt></c:strCache></c:strRef></c:tx>',
    )
    expect(parseChartXml(xml)!.valAxis?.title).toBe('Linked')
  })

  it('legendPos none writes no c:legend', () => {
    const xml = buildChartSpaceXml({ ...BASE, legendPos: 'none' })
    expect(xml).not.toContain('<c:legend>')
    expect(parseChartXml(xml)!.legendPos).toBeUndefined()
  })

  it('combo charts carry dLbls on both plots; pie/line/scatter supported too', () => {
    for (const kind of ['comboBarLine', 'pie', 'line', 'scatter'] as const) {
      const xml = buildChartSpaceXml({
        ...BASE,
        kind,
        series: [
          { name: 'S1', values: [1, 2, 3] },
          { name: 'S2', values: [4, 5, 6] },
        ],
        dataLabels: true,
      })
      expect(parseChartXml(xml)!.dataLabels, kind).toBe(true)
    }
  })

  it('empty series/category names round-trip as empty: c:tx and c:cat omitted, no placeholders injected', () => {
    const xml = buildChartSpaceXml({
      ...BASE,
      categories: ['', '', ''],
      series: [{ name: '', values: [1, 2, 3] }],
    })
    expect(xml).not.toContain('<c:tx>')
    expect(xml).not.toContain('<c:cat>')
    const m = parseChartXml(xml)!
    expect(m.series[0]!.name).toBeUndefined()
    expect(m.series[0]!.values).toEqual([1, 2, 3])
    expect(m.categories).toEqual(['', '', ''])
  })

  it('partially empty category names keep empty slots (no pt written for empty strings)', () => {
    const xml = buildChartSpaceXml({
      ...BASE,
      categories: ['Q1', '', 'Q3'],
      series: [{ name: 'S', values: [4, 5, 6] }],
    })
    const m = parseChartXml(xml)!
    expect(m.categories).toEqual(['Q1', '', 'Q3'])
    expect(m.series[0]!.name).toBe('S')
  })

  it('dLbls with only showPercent parses as dataLabelsPct (common in external pie charts)', () => {
    const PIE = `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:pieChart><c:ser><c:idx val="0"/>
  <c:cat><c:strRef><c:f>x</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:cat>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>7</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser><c:dLbls><c:showVal val="0"/><c:showPercent val="1"/></c:dLbls></c:pieChart>
</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(PIE)!
    expect(m.dataLabels).toBe(true)
    expect(m.dataLabelsPct).toBe(true)
  })
})

describe('chart theme palette and default text size', () => {
  const PIE_V = `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea>
    <c:pieChart><c:varyColors val="1"/><c:ser><c:idx val="0"/><c:order val="0"/>
      <c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:cat>
      <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val>
    </c:ser></c:pieChart></c:plotArea></c:chart>
    <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1800"/></a:pPr></a:p></c:txPr>
  </c:chartSpace>`
  const theme = {
    colors: {
      accent1: '#4F81BD',
      accent2: '#C0504D',
      accent3: '#9BBB59',
      accent4: '#8064A2',
      accent5: '#4BACC6',
      accent6: '#F79646',
    },
    clrMap: {},
  } as unknown as import('../src/theme').Theme

  it('exposes theme accents as the default palette', () => {
    const m = parseChartXml(PIE_V, theme)!
    expect(m.themePalette).toEqual([
      '#4F81BD',
      '#C0504D',
      '#9BBB59',
      '#8064A2',
      '#4BACC6',
      '#F79646',
    ])
  })

  it('reads the chartSpace-level default text size', () => {
    const m = parseChartXml(PIE_V, theme)!
    expect(m.defaultTextPt).toBe(18)
  })

  it('leaves both unset without theme/txPr', () => {
    const m = parseChartXml(PIE_V.replace(/<c:txPr>[\s\S]*<\/c:txPr>/, ''))!
    expect(m.themePalette).toBeUndefined()
    expect(m.defaultTextPt).toBeUndefined()
  })
})

describe('3D chart variants flatten to their 2D projection', () => {
  it('pie3DChart parses as pie with data', () => {
    const m = parseChartXml(`<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea>
      <c:pie3DChart><c:varyColors val="1"/><c:ser><c:idx val="0"/><c:order val="0"/>
        <c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:cat>
        <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>7</c:v></c:pt><c:pt idx="1"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:val>
      </c:ser></c:pie3DChart></c:plotArea></c:chart></c:chartSpace>`)!
    expect(m.kind).toBe('pie')
    expect(m.holePct).toBe(0)
    expect(m.series[0]!.values).toEqual([7, 3])
    expect(m.categories).toEqual(['A', 'B'])
  })

  it('bar3DChart parses as bar (standard grouping renders clustered)', () => {
    const m = parseChartXml(`<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea>
      <c:bar3DChart><c:barDir val="col"/><c:grouping val="standard"/>
        <c:ser><c:idx val="0"/><c:order val="0"/>
          <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser></c:bar3DChart></c:plotArea></c:chart></c:chartSpace>`)!
    expect(m.kind).toBe('bar')
    expect(m.barDir).toBe('col')
    expect(m.grouping).toBe('standard')
    expect(m.series[0]!.values).toEqual([1, 2])
  })
})

describe('buildChartSpaceXml 3D kinds (generate → parse round-trip)', () => {
  const data = {
    categories: ['A', 'B', 'C'],
    series: [{ name: 'S1', values: [3, 1, 2] }],
    offset: { x: 0, y: 0, cx: 100, cy: 100 },
  }
  it('pie3D writes c:pie3DChart + c:view3D and parses back as pseudo-3D pie', () => {
    const xml = buildChartSpaceXml({ kind: 'pie3D', ...data })
    expect(xml).toContain('<c:pie3DChart>')
    expect(xml).toContain('<c:view3D><c:rotX val="30"/>')
    const m = parseChartXml(xml)!
    expect(m.kind).toBe('pie')
    expect(m.pseudo3D).toBe(true)
    expect(m.rotXDeg).toBe(30)
    expect(m.series[0]!.values).toEqual([3, 1, 2])
  })
  it('bar3D writes c:bar3DChart + c:view3D as PowerPoint does and parses back as pseudo-3D bar', () => {
    const xml = buildChartSpaceXml({ kind: 'bar3D', ...data })
    expect(xml).toContain('<c:bar3DChart>')
    // clustered columns share one depth row: no series axis, a third axis id of 0
    expect(xml).not.toContain('<c:serAx>')
    expect(xml).toContain('<c:axId val="0"/></c:bar3DChart>')
    expect(xml).toContain('<c:view3D><c:rotX val="15"/>')
    const m = parseChartXml(xml)!
    expect(m.kind).toBe('bar')
    expect(m.barDir).toBe('col')
    expect(m.pseudo3D).toBe(true)
  })
})

describe('bubble / stock / varyColors / default background', () => {
  const BUBBLE_CHART = `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:bubbleChart><c:varyColors val="0"/><c:ser><c:idx val="0"/>
  <c:xVal><c:numRef><c:f>x</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt><c:pt idx="2"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:xVal>
  <c:yVal><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>15</c:v></c:pt></c:numCache></c:numRef></c:yVal>
  <c:bubbleSize><c:numRef><c:f>s</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt><c:pt idx="2"><c:v>8</c:v></c:pt></c:numCache></c:numRef></c:bubbleSize>
</c:ser><c:bubbleScale val="75"/></c:bubbleChart>
</c:plotArea></c:chart></c:chartSpace>`

  it('bubble chart parses as scatter with per-point sizes and bubbleScale', () => {
    const m = parseChartXml(BUBBLE_CHART)!
    expect(m.kind).toBe('scatter')
    expect(m.series[0]!.xValues).toEqual([1, 2, 3])
    expect(m.series[0]!.values).toEqual([10, 20, 15])
    expect(m.series[0]!.bubbleSizes).toEqual([10, 4, 8])
    expect(m.bubbleScale).toBe(75)
    expect(m.bubbleSizeIsWidth).toBeUndefined()
  })

  it('bubble sizeRepresents=w maps size to diameter', () => {
    const m = parseChartXml(
      BUBBLE_CHART.replace(
        '<c:bubbleScale val="75"/>',
        '<c:bubbleScale val="75"/><c:sizeRepresents val="w"/>',
      ),
    )!
    expect(m.bubbleSizeIsWidth).toBe(true)
  })

  const STOCK_CHART = `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:stockChart>
<c:ser><c:idx val="0"/><c:tx><c:strRef><c:f>o</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Open</c:v></c:pt></c:strCache></c:strRef></c:tx>
  <c:val><c:numRef><c:f>a</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>30</c:v></c:pt><c:pt idx="1"><c:v>25</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
<c:ser><c:idx val="1"/><c:val><c:numRef><c:f>b</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>40</c:v></c:pt><c:pt idx="1"><c:v>35</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
<c:ser><c:idx val="2"/><c:val><c:numRef><c:f>c</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>20</c:v></c:pt><c:pt idx="1"><c:v>15</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
<c:ser><c:idx val="3"/><c:val><c:numRef><c:f>d</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>35</c:v></c:pt><c:pt idx="1"><c:v>18</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
<c:hiLowLines/><c:upDownBars><c:gapWidth val="120"/><c:upBars/><c:downBars/></c:upDownBars>
</c:stockChart>
</c:plotArea></c:chart></c:chartSpace>`

  it('stock chart parses as line with stock flags and gap width', () => {
    const m = parseChartXml(STOCK_CHART)!
    expect(m.kind).toBe('line')
    expect(m.series).toHaveLength(4)
    expect(m.stock).toEqual({ hiLowLines: true, upDownBars: true, gapWidthPct: 120 })
    expect(m.series.every((s) => s.fromStock)).toBe(true)
  })

  it('bubble series color prefers the fill over the outline', () => {
    const withBorder = BUBBLE_CHART.replace(
      '<c:ser><c:idx val="0"/>',
      '<c:ser><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="4CAF50"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="111111"/></a:solidFill></a:ln></c:spPr>',
    )
    const m = parseChartXml(withBorder)!
    expect(m.series[0]!.color).toBe('#4CAF50')
  })

  const PLAIN_PIE = `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:pieChart><c:varyColors val="0"/><c:ser><c:idx val="0"/>
  <c:cat><c:strRef><c:f>c</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>B</c:v></c:pt><c:pt idx="1"><c:v>C</c:v></c:pt></c:strCache></c:strRef></c:cat>
  <c:val><c:numRef><c:f>v</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser></c:pieChart>
</c:plotArea></c:chart></c:chartSpace>`

  it('pie varyColors=0 is exposed (all wedges use the series color)', () => {
    const m = parseChartXml(PLAIN_PIE)!
    expect(m.varyColors).toBe(false)
  })

  it('pie without varyColors stays multi-color (flag unset)', () => {
    const m = parseChartXml(PLAIN_PIE.replace('<c:varyColors val="0"/>', ''))!
    expect(m.varyColors).toBeUndefined()
  })
})

describe('date axis and stacked area', () => {
  const AREA = `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:areaChart><c:grouping val="stacked"/><c:ser><c:idx val="0"/>
  <c:cat><c:numRef><c:f>x</c:f><c:numCache><c:formatCode>m/d/yyyy</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>37261</c:v></c:pt><c:pt idx="1"><c:v>37262</c:v></c:pt></c:numCache></c:numRef></c:cat>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser></c:areaChart>
<c:dateAx><c:delete val="0"/><c:tickLblPos val="nextTo"/></c:dateAx>
</c:plotArea></c:chart></c:chartSpace>`

  it('date-formatted numeric categories render as dates', () => {
    const m = parseChartXml(AREA)!
    expect(m.categories).toEqual(['1/5/2002', '1/6/2002'])
  })

  const withDateSystem = (flag: string) => AREA.replace('<c:chart>', `${flag}<c:chart>`)

  it.each([
    '<c:date1904 val="1"/>',
    '<c:date1904 val="true"/>',
    '<c:date1904 val="True"/>',
    '<c:date1904 val="on"/>',
    "<c:date1904 val='1'/>",
    '<c:date1904/>',
  ])('uses the 1904 date system for %s', (flag) => {
    const m = parseChartXml(withDateSystem(flag))!
    expect(m.categories).toEqual(['1/6/2006', '1/7/2006'])
    expect(m.series[0]!.values).toEqual([1, 2])
  })

  it.each([
    '',
    '<c:date1904 val="0"/>',
    '<c:date1904 val="false"/>',
    '<c:date1904 val="False"/>',
    '<c:date1904 val="off"/>',
  ])('preserves the 1900 date system for %s', (flag) => {
    expect(parseChartXml(withDateSystem(flag))!.categories).toEqual(['1/5/2002', '1/6/2002'])
  })

  it.each([
    ['0', '1', 'm/d/yyyy', ['1/1/1904', '1/2/1904']],
    ['59', '60', 'yyyy-mm-dd', ['1904-02-29', '1904-03-01']],
    ['24107', '24108', 'dd-mmm-yy', ['01-Jan-70', '02-Jan-70']],
  ])('formats 1904 serials %s and %s with %s', (first, second, format, expected) => {
    const xml = withDateSystem('<c:date1904 val="1"/>')
      .replace('37261', first)
      .replace('37262', second)
      .replace('m/d/yyyy', format)
    expect(parseChartXml(xml)!.categories).toEqual(expected)
  })

  it.each([
    'barChart',
    'bar3DChart',
    'lineChart',
    'line3DChart',
    'areaChart',
    'area3DChart',
    'pieChart',
    'pie3DChart',
    'doughnutChart',
    'radarChart',
    'stockChart',
  ])('uses the chart date system for %s categories', (plot) => {
    const xml = withDateSystem('<c:date1904 val="true"/>').replaceAll('c:areaChart', `c:${plot}`)
    expect(parseChartXml(xml)!.categories).toEqual(['1/6/2006', '1/7/2006'])
  })

  it('uses the chart date system when a combo gets categories from a later plot', () => {
    const xml = withDateSystem('<c:date1904/>').replace(
      '<c:areaChart>',
      '<c:barChart><c:ser><c:idx val="1"/><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart><c:areaChart>',
    )
    const m = parseChartXml(xml)!
    expect(m.categories).toEqual(['1/6/2006', '1/7/2006'])
    expect(m.series.map((s) => s.plotKind)).toEqual(['bar', 'area'])
    expect(m.series.map((s) => s.values)).toEqual([
      [3, 4],
      [1, 2],
    ])
  })

  it.each([
    ['mmmm yyyy', ['January 2002', 'January 2002']],
    ['mmmmm', ['J', 'J']],
    ['ddd d-mmm', ['Sat 5-Jan', 'Sun 6-Jan']],
    ['dddd, mmmm dd', ['Saturday, January 05', 'Sunday, January 06']],
    ['d-mmm AM/PM', ['5-Jan AM/PM', '6-Jan AM/PM']],
    ['ddmmyyyy', ['05012002', '06012002']],
  ])('spells out month and weekday names for %s', (format, expected) => {
    expect(parseChartXml(AREA.replace('m/d/yyyy', format))!.categories).toEqual(expected)
  })

  it('does not reread the letters of an inserted month name as tokens', () => {
    // 37383 is 2002-05-07: "May" must not have its M turned into the month number
    const xml = AREA.replace('37261', '37383').replace('37262', '37384')
    expect(parseChartXml(xml.replace('m/d/yyyy', 'mmmmm d'))!.categories).toEqual(['M 7', 'M 8'])
    expect(parseChartXml(xml.replace('m/d/yyyy', 'mmm d'))!.categories).toEqual(['May 7', 'May 8'])
  })

  it('leaves non-date numeric and string categories unchanged', () => {
    const numeric = withDateSystem('<c:date1904/>').replace('m/d/yyyy', '0.00')
    expect(parseChartXml(numeric)!.categories).toEqual(['37261', '37262'])
    const strings = LINE_CHART.replace('<c:chart>', '<c:date1904/><c:chart>')
    expect(parseChartXml(strings)).toEqual(parseChartXml(LINE_CHART))
  })

  it('preserves sparse category indices and nonnumeric cached values', () => {
    const xml = withDateSystem('<c:date1904/>').replace(
      '<c:ptCount val="2"/><c:pt idx="0"><c:v>37261</c:v></c:pt><c:pt idx="1"><c:v>37262</c:v></c:pt>',
      '<c:ptCount val="4"/><c:pt idx="3"><c:v>#N/A</c:v></c:pt><c:pt idx="1"><c:v>37261</c:v></c:pt>',
    )
    expect(parseChartXml(xml)!.categories).toEqual(['', '1/6/2006', '', '#N/A'])
  })

  it.each(['<c:date1904 val="1"/>', '<c:date1904/>'])(
    'preserves chart bytes and formatted dates through no-op and edited saves with %s',
    async (flag) => {
      const opened = await openPptx(await createBlankPptx())
      const offset = { x: 914400, y: 914400, cx: 6096000, cy: 3657600 }
      addChart(opened, 0, {
        kind: 'area',
        categories: ['A', 'B'],
        series: [{ name: 'S', values: [1, 2] }],
        offset,
      })
      const staged = await openPptx(await savePptx(opened))
      const chartPart = [...staged.archive.entries.keys()].find((p) =>
        /^ppt\/charts\/chart\d+\.xml$/.test(p),
      )!
      const chartBytes = new TextEncoder().encode(withDateSystem(flag))
      staged.archive.entries.set(chartPart, chartBytes)
      const reopened = await openPptx(await savePptx(staged))
      const chart = reopened.deck.slides[0]!.elements.find((e) => e.type === 'chart')!
      expect(chart.chart.categories).toEqual(['1/6/2006', '1/7/2006'])
      const frameXml = chart.anchor.originalXml

      const noOp = await openPptx(await savePptx(reopened))
      expect(noOp.archive.readBytes(chartPart)).toEqual(chartBytes)
      addElement(noOp.deck.slides[0]!, { kind: 'rect', offset: { ...offset, y: 5000000 } })
      const saved = await openPptx(await savePptx(noOp))
      expect(saved.archive.readBytes(chartPart)).toEqual(chartBytes)
      const savedChart = saved.deck.slides[0]!.elements.find((e) => e.type === 'chart')!
      expect(savedChart.anchor.originalXml).toBe(frameXml)
      expect(savedChart.chart.categories).toEqual(['1/6/2006', '1/7/2006'])
    },
  )

  it('area charts carry their grouping; c:dateAx parses as the category axis', () => {
    const m = parseChartXml(AREA)!
    expect(m.grouping).toBe('stacked')
  })
})

const COMBO_LABELED = `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
<c:ser><c:idx val="0"/>
  <c:dLbls><c:showVal val="1"/></c:dLbls>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>94</c:v></c:pt><c:pt idx="1"><c:v>97</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser>
<c:axId val="1"/><c:axId val="2"/></c:barChart>
<c:lineChart><c:ser><c:idx val="1"/>
  <c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="404040"/></a:solidFill><a:prstDash val="sysDash"/></a:ln></c:spPr>
  <c:val><c:numRef><c:f>z</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>100</c:v></c:pt><c:pt idx="1"><c:v>100</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser><c:axId val="1"/><c:axId val="2"/></c:lineChart>
<c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/></c:valAx>
</c:plotArea></c:chart></c:chartSpace>`

describe('per-series data labels + line dash (acsa combo chart)', () => {
  it('only the series carrying c:dLbls shows labels; the index line stays label-free', () => {
    const m = parseChartXml(COMBO_LABELED)!
    const bar = m.series.find((s) => s.plotKind !== 'line') ?? m.series[0]!
    const line = m.series.find((s) => s.plotKind === 'line')!
    expect(bar.dataLabels).toBe(true)
    expect(line.dataLabels).toBe(false)
  })

  it('parses the line series prstDash and stroke width', () => {
    const m = parseChartXml(COMBO_LABELED)!
    const line = m.series.find((s) => s.plotKind === 'line')!
    expect(line.dash).toBe('sysDash')
    expect(line.lineWidthPt).toBeCloseTo(1.5, 3)
  })
})

describe('showSerName/showCatName data labels', () => {
  it('parses name flags and value-less labels', () => {
    const xml = COMBO_LABELED.replace(
      '<c:dLbls><c:showVal val="1"/></c:dLbls>',
      '<c:dLbls><c:showSerName val="1"/><c:showCatName val="1"/></c:dLbls>',
    )
    const m = parseChartXml(xml)!
    expect(m.dataLabels).toBe(true)
    expect(m.dataLabelSerName).toBe(true)
    expect(m.dataLabelCatName).toBe(true)
    expect(m.dataLabelNoValue).toBe(true)
  })
})

const MULTILVL_CHART = `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
<c:ser><c:idx val="2"/><c:order val="0"/>
  <c:cat><c:multiLvlStrRef><c:f>S!$A$2:$B$5</c:f><c:multiLvlStrCache><c:ptCount val="4"/>
    <c:lvl><c:pt idx="0"><c:v>SF</c:v></c:pt><c:pt idx="1"><c:v>LA</c:v></c:pt><c:pt idx="2"><c:v>NY</c:v></c:pt><c:pt idx="3"><c:v>Albany</c:v></c:pt></c:lvl>
    <c:lvl><c:pt idx="0"><c:v>CA</c:v></c:pt><c:pt idx="2"><c:v>NY</c:v></c:pt></c:lvl>
  </c:multiLvlStrCache></c:multiLvlStrRef></c:cat>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="4"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt><c:pt idx="2"><c:v>3</c:v></c:pt><c:pt idx="3"><c:v>4</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser></c:barChart>
<c:catAx><c:tickLblPos val="none"/></c:catAx>
</c:plotArea></c:chart></c:chartSpace>`

describe('multi-level categories + palette idx + hidden tick labels', () => {
  it('parses leaf categories, outer group labels, and the series palette index', () => {
    const m = parseChartXml(MULTILVL_CHART)!
    expect(m.categories).toEqual(['SF', 'LA', 'NY', 'Albany'])
    expect(m.categoryGroups).toEqual([
      { label: 'CA', start: 0 },
      { label: 'NY', start: 2 },
    ])
    expect(m.series[0]!.paletteIdx).toBe(2)
    expect(m.catAxis?.tickLblHidden).toBe(true)
  })
})

const BAR3D_CHART = `<?xml version="1.0"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<c:chart><c:view3D><c:rotX val="25"/><c:perspective val="30"/></c:view3D><c:plotArea><c:layout/>
<c:bar3DChart><c:barDir val="col"/><c:grouping val="standard"/>
<c:ser><c:idx val="0"/><c:order val="0"/>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser><c:gapDepth val="80"/><c:shape val="box"/></c:bar3DChart>
<c:serAx><c:axId val="1"/><c:delete val="0"/></c:serAx>
</c:plotArea></c:chart></c:chartSpace>`

describe('bar3D view parameters', () => {
  it('parses view3D overrides with ECMA defaults and the serAx flag', () => {
    const m = parseChartXml(BAR3D_CHART)!
    expect(m.bar3D).toEqual({
      rotX: 25,
      rotY: 20,
      depthPct: 100,
      rAngAx: true,
      gapDepthPct: 80,
      serAxLabels: true,
    })
    expect(m.pseudo3D).toBe(true)
  })
})

describe('chart title and axis-title styling', () => {
  it('reads bold/italic/color from the first rich title run', () => {
    const xml = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <c:chart><c:title><c:tx><c:rich><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:rPr sz="2000" b="1" i="1"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:rPr><a:t>T</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="1"/></c:title>
      <c:plotArea><c:lineChart><c:ser><c:idx val="0"/><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:lineChart>
      <c:catAx><c:axId val="1"/><c:title><c:tx><c:rich><a:p><a:r><a:rPr sz="1400" i="1"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:rPr><a:t>Cat</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="1"/></c:title><c:delete val="0"/></c:catAx>
      <c:valAx><c:axId val="2"/><c:delete val="0"/></c:valAx>
      </c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(xml)!
    expect(m.title).toBe('T')
    expect(m.titleBold).toBe(true)
    expect(m.titleItalic).toBe(true)
    expect(m.titleColor).toBe('#808080')
    expect(m.catAxis?.title).toBe('Cat')
    expect(m.catAxis?.titleItalic).toBe(true)
    expect(m.catAxis?.titleColor).toBe('#808080')
    expect(m.catAxis?.titleSizePt).toBe(14)
  })

  it('explicit b="0" on the title run reaches the model as non-bold', () => {
    const xml = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <c:chart><c:title><c:tx><c:rich><a:p><a:r><a:rPr sz="1200" b="0"/><a:t>T</a:t></a:r></a:p></c:rich></c:tx></c:title>
      <c:plotArea><c:lineChart><c:ser><c:idx val="0"/><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:lineChart>
      <c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(xml)!
    expect(m.titleBold).toBe(false)
  })

  it('a title with no b attribute: regular when its paragraph has no a:pPr, default weight otherwise', () => {
    const chart = (title: string) =>
      `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <c:style val="2"/><c:chart>${title}<c:autoTitleDeleted val="0"/>
      <c:plotArea><c:lineChart><c:ser><c:idx val="0"/><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:lineChart>
      <c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`
    const rich = (p: string) =>
      chart(
        `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>${p}</c:rich></c:tx><c:overlay val="0"/></c:title>`,
      )
    const run = (rPr: string) => `<a:r>${rPr}<a:t>T</a:t></a:r>`
    const bare = parseChartXml(rich(`<a:p>${run('<a:rPr lang="en-US"/>')}</a:p>`))!
    expect(bare.titleBold).toBe(false)
    expect(bare.titleFontFamily).toBe('Arial')
    expect(parseChartXml(rich(`<a:p>${run('')}</a:p>`))!.titleBold).toBe(false)
    expect(parseChartXml(rich(`<a:p>${run('<a:rPr lang="en-US" b="1"/>')}</a:p>`))!.titleBold).toBe(
      true,
    )
    expect(
      parseChartXml(rich(`<a:p>${run('<a:rPr><a:latin typeface="Georgia"/></a:rPr>')}</a:p>`))!
        .titleFontFamily,
    ).toBeUndefined()
    expect(
      parseChartXml(rich(`<a:p><a:pPr><a:defRPr/></a:pPr>${run('<a:rPr lang="en-US"/>')}</a:p>`))!
        .titleBold,
    ).toBeUndefined()
    expect(
      parseChartXml(rich(`<a:p><a:pPr><a:defRPr sz="1400"/></a:pPr>${run('')}</a:p>`))!.titleBold,
    ).toBeUndefined()
    const auto = parseChartXml(chart('<c:title><c:overlay val="0"/></c:title>'))!
    expect(auto.title).toBe('Chart Title')
    expect(auto.titleBold).toBeUndefined()
    expect(auto.titleFontFamily).toBeUndefined()
  })

  it('parses c15 datalabelsRange cell labels when the show flag is on', () => {
    const xml = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <c:chart><c:plotArea><c:bubbleChart><c:ser><c:idx val="0"/>
      <c:dLbls><c:showVal val="0"/><c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:showDataLabelsRange val="1"/></c:ext></c:extLst></c:dLbls>
      <c:xVal><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:xVal>
      <c:yVal><c:numRef><c:numCache><c:pt idx="0"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:yVal>
      <c:bubbleSize><c:numRef><c:numCache><c:pt idx="0"><c:v>5</c:v></c:pt></c:numCache></c:numRef></c:bubbleSize>
      <c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:datalabelsRange><c15:f>Sheet1!$A$1</c15:f><c15:dlblRangeCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Cell label</c:v></c:pt></c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>
      </c:ser></c:bubbleChart><c:valAx><c:axId val="1"/></c:valAx><c:valAx><c:axId val="2"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(xml)!
    expect(m.series[0]?.pointLabels).toEqual(['Cell label'])
  })

  it('stock series default to visible markers', () => {
    const xml = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <c:chart><c:plotArea><c:stockChart>
      <c:ser><c:idx val="0"/><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
      <c:ser><c:idx val="1"/><c:marker><c:symbol val="none"/></c:marker><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
      </c:stockChart><c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(xml)!
    expect(m.series[0]?.marker).toBe(true)
    expect(m.series[1]?.marker).toBe(false)
  })
})

const UNITS_CHART = `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:lineChart><c:grouping val="stacked"/><c:ser><c:idx val="0"/>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser></c:lineChart>
<c:catAx><c:majorGridlines/><c:minorGridlines/></c:catAx>
<c:valAx><c:scaling><c:orientation val="maxMin"/></c:scaling>
  <c:majorGridlines/><c:minorGridlines/>
  <c:title><c:tx><c:rich><a:p><a:r><a:rPr sz="2000"/><a:t>Primary</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="1"/></c:title>
  <c:majorUnit val="2"/><c:minorUnit val="0.5"/>
</c:valAx>
</c:plotArea></c:chart></c:chartSpace>`

describe('axis units / gridline defaults / title overlay', () => {
  it('parses majorUnit/minorUnit, orientation, line grouping and axis-title overlay', () => {
    const m = parseChartXml(UNITS_CHART)!
    expect(m.grouping).toBe('stacked')
    expect(m.valAxis?.majorUnit).toBe(2)
    expect(m.valAxis?.minorUnit).toBe(0.5)
    expect(m.valAxis?.reversed).toBe(true)
    expect(m.valAxis?.title).toBe('Primary')
    expect(m.valAxis?.titleOverlay).toBe(true)
  })

  it('flags default-colored gridlines so the render layer can pick style-aware grays', () => {
    const m = parseChartXml(UNITS_CHART)!
    expect(m.valAxis?.gridColor).toBe('#E6E6E6')
    expect(m.valAxis?.gridColorAuto).toBe(true)
    expect(m.valAxis?.minorGridAuto).toBe(true)
    expect(m.catAxis?.gridColorAuto).toBe(true)
  })
})

describe('dual plot groups and cache-less series', () => {
  const ser = (idx: number, name: string, vals: string, axIds = '') =>
    `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/>` +
    `<c:tx><c:strRef><c:f>S!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${name}</c:v></c:pt></c:strCache></c:strRef></c:tx>` +
    `<c:val>${vals}</c:val></c:ser>${axIds}`
  const cached =
    '<c:numRef><c:f>S!$B$2:$B$3</c:f><c:numCache><c:ptCount val="2"/>' +
    '<c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef>'
  const uncached = '<c:numRef><c:f>ext!$C$2:$C$3</c:f></c:numRef>'

  it('two c:lineChart nodes (secondary-axis group) both contribute series', () => {
    const xml =
      `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>` +
      `<c:lineChart>${ser(0, 'P', cached)}<c:axId val="1"/><c:axId val="2"/></c:lineChart>` +
      `<c:lineChart>${ser(1, 'S', cached)}<c:axId val="1"/><c:axId val="3"/></c:lineChart>` +
      `<c:catAx><c:axId val="1"/></c:catAx>` +
      `<c:valAx><c:axId val="2"/><c:axPos val="l"/><c:delete val="0"/></c:valAx>` +
      `<c:valAx><c:axId val="3"/><c:axPos val="r"/><c:delete val="0"/></c:valAx>` +
      `</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(xml)!
    expect(m).not.toBeNull()
    expect(m.series.length).toBe(2)
    expect(m.series.map((s) => s.name)).toEqual(['P', 'S'])
    expect(m.series[1]!.secondaryAxis).toBe(true)
  })

  it('a series whose val has a numRef but no cache is dropped (PowerPoint plots and lists nothing)', () => {
    const xml =
      `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>` +
      `<c:lineChart>${ser(0, 'Flow', uncached)}${ser(1, 'Temp', cached)}</c:lineChart>` +
      `</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(xml)!
    expect(m.series.length).toBe(1)
    expect(m.series[0]!.name).toBe('Temp')
  })

  it('an all-gaps cached series keeps its slot (ptCount sized, no points)', () => {
    const gaps =
      '<c:numRef><c:f>S!$B$2:$B$3</c:f><c:numCache><c:ptCount val="2"/></c:numCache></c:numRef>'
    const xml =
      `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>` +
      `<c:lineChart>${ser(0, 'Gaps', gaps)}</c:lineChart>` +
      `</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(xml)!
    expect(m.series.length).toBe(1)
    expect(m.series[0]!.values).toEqual([null, null])
  })
})

describe('category tick skips', () => {
  it('parses explicit c:tickLblSkip / c:tickMarkSkip on the category axis', () => {
    const xml =
      `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>` +
      `<c:lineChart><c:ser><c:idx val="0"/><c:val><c:numRef><c:f>S!$B$2</c:f><c:numCache><c:ptCount val="2"/>` +
      `<c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>` +
      `<c:axId val="1"/><c:axId val="2"/></c:lineChart>` +
      `<c:catAx><c:axId val="1"/><c:tickLblSkip val="192"/><c:tickMarkSkip val="192"/></c:catAx>` +
      `<c:valAx><c:axId val="2"/><c:axPos val="l"/><c:delete val="0"/></c:valAx>` +
      `</c:plotArea></c:chart></c:chartSpace>`
    const m = parseChartXml(xml)!
    expect(m.catAxis?.tickLblSkip).toBe(192)
    expect(m.catAxis?.tickMarkSkip).toBe(192)
  })
})

describe('buildChartSpaceXml colorScheme / holeSizePct (genpptx parity)', () => {
  const BASE2 = {
    kind: 'bar' as const,
    categories: ['A', 'B'],
    series: [
      { name: 'S1', values: [1, 2] },
      { name: 'S2', values: [3, 4] },
    ],
    offset: { x: 0, y: 0, cx: 100, cy: 100 },
  }

  it('per-series spPr lands at the schema position (after c:tx, before c:cat) and round-trips', () => {
    const xml = buildChartSpaceXml({ ...BASE2, colorScheme: ['#C00000', '#00B050'] })
    expect(xml).toMatch(
      /<c:ser><c:idx val="0"\/><c:order val="0"\/><c:tx>.*?<\/c:tx><c:spPr><a:solidFill><a:srgbClr val="C00000"\/><\/a:solidFill><\/c:spPr><c:cat>/s,
    )
    const m = parseChartXml(xml)!
    expect(m.series.map((s) => s.color)).toEqual(['#C00000', '#00B050'])
  })

  it('colors cycle over the series when the scheme is shorter', () => {
    const xml = buildChartSpaceXml({ ...BASE2, colorScheme: ['#112233'] })
    const m = parseChartXml(xml)!
    expect(m.series.map((s) => s.color)).toEqual(['#112233', '#112233'])
  })

  it('combo chart: the line series gets a stroke color, not a fill', () => {
    const xml = buildChartSpaceXml({
      ...BASE2,
      kind: 'comboBarLine',
      colorScheme: ['#C00000', '#0070C0'],
    })
    expect(xml).toMatch(
      /<c:lineChart>.*?<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="0070C0"\/><\/a:solidFill><\/a:ln><\/c:spPr>/s,
    )
  })

  it('doughnut holeSizePct is written and round-trips (clamped to 1..90)', () => {
    const opts = { ...BASE2, kind: 'doughnut' as const }
    expect(buildChartSpaceXml({ ...opts, holeSizePct: 72 })).toContain('<c:holeSize val="72"/>')
    expect(buildChartSpaceXml(opts)).toContain('<c:holeSize val="50"/>')
    expect(buildChartSpaceXml({ ...opts, holeSizePct: 400 })).toContain('<c:holeSize val="90"/>')
    const m = parseChartXml(buildChartSpaceXml({ ...opts, holeSizePct: 72 }))!
    expect(m.holePct).toBe(72)
  })
})

describe('colorScheme on line-family kinds (Bugbot: fill-only spPr keeps theme line colors)', () => {
  it('plain line chart series get stroke colors, not fills', () => {
    const xml = buildChartSpaceXml({
      kind: 'line',
      categories: ['A', 'B'],
      series: [{ name: 'S1', values: [1, 2] }],
      offset: { x: 0, y: 0, cx: 100, cy: 100 },
      colorScheme: ['#FF00FF'],
    })
    expect(xml).toContain('<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="FF00FF"/>')
    expect(xml).not.toMatch(/<c:spPr><a:solidFill>/)
  })

  it('scatter and radar are line-family too', () => {
    for (const kind of ['scatter', 'radar'] as const) {
      const xml = buildChartSpaceXml({
        kind,
        categories: ['1', '2'],
        series: [{ name: 'S', values: [3, 4] }],
        offset: { x: 0, y: 0, cx: 100, cy: 100 },
        colorScheme: ['#123456'],
      })
      expect(xml, kind).toContain('<a:ln w="28575"><a:solidFill><a:srgbClr val="123456"/>')
    }
  })
})

describe('legacy <c:style> dark row + literal data + automatic markers', () => {
  const SER = (idx: number, extra = '') =>
    `<c:ser><c:idx val="${idx}"/><c:tx><c:v>S${idx}</c:v></c:tx>${extra}
  <c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>Day 1</c:v></c:pt><c:pt idx="1"><c:v>Day 2</c:v></c:pt></c:strLit></c:cat>
  <c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:val></c:ser>`
  const wrap = (style: string, sers: string, plotMarker = '<c:marker val="1"/>', tail = '') =>
    `<c:chartSpace xmlns:c="c" xmlns:a="a">${style}<c:chart><c:plotArea>
<c:lineChart><c:grouping val="standard"/>${sers}${plotMarker}</c:lineChart>
</c:plotArea><c:legend><c:legendPos val="r"/></c:legend></c:chart>${tail}</c:chartSpace>`

  it('style 42: black chart area, #404040 plot area, white default text', () => {
    const m = parseChartXml(wrap('<c:style val="42"/>', SER(0)))!
    expect(m.bgFill).toEqual({ type: 'solid', color: '#000000' })
    expect(m.plotFill).toEqual({ type: 'solid', color: '#404040' })
    expect(m.defaultTextColor).toBe('#FFFFFF')
  })

  it('style 42 defers to an explicit chartSpace noFill and txPr color', () => {
    const tail =
      '<c:spPr><a:noFill/></c:spPr><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr>'
    const m = parseChartXml(wrap('<c:style val="42"/>', SER(0), '<c:marker val="1"/>', tail))!
    expect(m.bgFill).toBeUndefined()
    expect(m.defaultTextColor).toBe('#FF0000')
  })

  it('styles outside 41-48 keep the transparent chart area and no default text color', () => {
    for (const st of ['<c:style val="2"/>', '<c:style val="34"/>', '']) {
      const m = parseChartXml(wrap(st, SER(0)))!
      expect(m.bgFill).toBeUndefined()
      expect(m.plotFill).toBeUndefined()
      expect(m.defaultTextColor).toBeUndefined()
    }
  })

  it('chartSpace txPr color is read without a legacy style', () => {
    const tail =
      '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1200"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr>'
    const m = parseChartXml(wrap('', SER(0), '<c:marker val="1"/>', tail))!
    expect(m.defaultTextColor).toBe('#112233')
    expect(m.defaultTextPt).toBe(12)
  })

  it('literal series names (c:tx/c:v) and categories (c:strLit) parse', () => {
    const m = parseChartXml(wrap('', SER(0) + SER(1)))!
    expect(m.series.map((s) => s.name)).toEqual(['S0', 'S1'])
    expect(m.categories).toEqual(['Day 1', 'Day 2'])
    expect(m.legendPos).toBe('r')
  })

  it('plot-level <c:marker val="1"/> gives markers to series without an explicit symbol', () => {
    const sers =
      SER(0) +
      SER(
        1,
        '<c:marker><c:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></c:spPr></c:marker>',
      ) +
      SER(2, '<c:marker><c:symbol val="none"/></c:marker>') +
      SER(3, '<c:marker><c:symbol val="square"/></c:marker>')
    const m = parseChartXml(wrap('', sers))!
    expect(m.series.map((s) => s.marker)).toEqual([true, true, false, true])
  })

  it('no plot-level marker (or val=0): series without a symbol draw no markers', () => {
    expect(parseChartXml(wrap('', SER(0), ''))!.series[0]!.marker).toBe(false)
    expect(parseChartXml(wrap('', SER(0), '<c:marker val="0"/>'))!.series[0]!.marker).toBe(false)
  })
})

describe('per-point picture fills (c:dPt blipFill)', () => {
  it('resolve through the injected fill resolver instead of falling back to the series color', () => {
    const BAR = `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a" xmlns:r="r"><c:chart><c:plotArea><c:layout/>
<c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/>
  <c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr>
  <c:dPt><c:idx val="1"/><c:spPr><a:blipFill><a:blip r:embed="rId3"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></c:spPr></c:dPt>
  <c:cat><c:strRef><c:f>x</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:cat>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`
    const image = {
      type: 'image' as const,
      mediaRef: 'ppt/media/image9.png',
      mode: 'stretch' as const,
    }
    const m = parseChartXml(BAR, undefined, (spPr: any) =>
      spPr?.['a:blipFill'] ? image : undefined,
    )!
    expect(m.series[0]!.pointFills?.[1]).toEqual(image)
    expect(m.series[0]!.pointFills?.[0]).toBeUndefined()
    expect(m.series[0]!.pointColors).toBeUndefined()
  })
})

describe('chart text font, tick label position and per-point label overrides', () => {
  const wrap = (body: string) =>
    `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>${body}</c:plotArea></c:chart></c:chartSpace>`
  const bar = (extra: string, axExtra = '', plotExtra = '') =>
    wrap(
      `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
      <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>S</c:v></c:pt></c:strCache></c:strRef></c:tx>${extra}
      <c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:cat>
      <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>24</c:v></c:pt><c:pt idx="1"><c:v>-19</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
      ${plotExtra}<c:axId val="1"/><c:axId val="2"/></c:barChart>
      <c:catAx><c:axId val="1"/><c:axPos val="b"/>${axExtra}<c:crossAx val="2"/></c:catAx>
      <c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`,
    )

  it('takes the axis txPr typeface as the chart font when chartSpace has none', () => {
    const m = parseChartXml(
      bar(
        '',
        '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1000"><a:latin typeface="Arial"/></a:defRPr></a:pPr></a:p></c:txPr>',
      ),
    )!
    expect(m.fontFamily).toBe('Arial')
    expect(m.catAxis?.labelSizePt).toBe(10)
  })

  it('leaves fontFamily unset without any typeface (render layer keeps Calibri)', () => {
    expect(parseChartXml(bar(''))!.fontFamily).toBeUndefined()
  })

  it('reads tickLblPos low/high; none still hides the labels', () => {
    expect(parseChartXml(bar('', '<c:tickLblPos val="low"/>'))!.catAxis?.tickLblPos).toBe('low')
    expect(parseChartXml(bar('', '<c:tickLblPos val="high"/>'))!.catAxis?.tickLblPos).toBe('high')
    const none = parseChartXml(bar('', '<c:tickLblPos val="none"/>'))!.catAxis
    expect(none?.tickLblHidden).toBe(true)
    expect(none?.tickLblPos).toBeUndefined()
  })

  it('reads data-label rotation, cap="all" and letter spacing from c:dLbls txPr', () => {
    const m = parseChartXml(
      bar(`<c:dLbls><c:txPr><a:bodyPr rot="-5400000" vert="horz"/><a:lstStyle/>
        <a:p><a:pPr><a:defRPr sz="1800" cap="all" spc="120"/></a:pPr></a:p></c:txPr>
        <c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbls>`),
    )!
    expect(m.dataLabelRotDeg).toBe(-90)
    expect(m.dataLabelCaps).toBe(true)
    expect(m.dataLabelSpcPt).toBeCloseTo(1.2, 5)
    const plain = parseChartXml(
      bar(`<c:dLbls><c:txPr><a:bodyPr rot="-60000000"/><a:p><a:pPr><a:defRPr spc="0"/></a:pPr></a:p></c:txPr>
        <c:showVal val="1"/></c:dLbls>`),
    )!
    expect(plain.dataLabelRotDeg).toBeUndefined()
    expect(plain.dataLabelCaps).toBeUndefined()
    expect(plain.dataLabelSpcPt).toBeUndefined()
  })

  it('a series dLbls showing only values inherits cap/spc from the plot-level block', () => {
    const m = parseChartXml(
      bar(
        `<c:dLbls><c:showVal val="1"/></c:dLbls>`,
        '',
        `<c:dLbls><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr cap="all" spc="120"/></a:pPr></a:p></c:txPr><c:showVal val="1"/></c:dLbls>`,
      ),
    )!
    expect(m.dataLabels).toBe(true)
    expect(m.dataLabelCaps).toBe(true)
    expect(m.dataLabelSpcPt).toBeCloseTo(1.2, 5)
  })

  it('a blank title paragraph stays an empty line; an all-blank title is dropped', () => {
    const title = (paras: string) =>
      parseChartXml(
        bar('').replace(
          '<c:plotArea>',
          `<c:title><c:tx><c:rich>${paras}</c:rich></c:tx></c:title><c:plotArea>`,
        ),
      )!.title
    const blank = '<a:p><a:endParaRPr lang="en-US"/></a:p>'
    const run = (t: string) => `<a:p><a:r><a:t>${t}</a:t></a:r></a:p>`
    expect(title(run('A') + blank + run('B'))).toBe('A\n\nB')
    expect(title(blank)).toBeUndefined()
  })

  it('reads cap="all" and spc on the category axis labels and the title', () => {
    const m = parseChartXml(
      bar(
        '',
        `<c:txPr><a:bodyPr rot="-60000000"/><a:p><a:pPr><a:defRPr sz="1800" cap="all" spc="120"/></a:pPr></a:p></c:txPr>`,
      ).replace(
        '<c:plotArea>',
        `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="2160" b="1" cap="all" spc="120"/></a:pPr><a:r><a:rPr lang="en-US"/><a:t>Output</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:plotArea>`,
      ),
    )!
    expect(m.catAxis?.labelCaps).toBe(true)
    expect(m.catAxis?.labelSpcPt).toBeCloseTo(1.2, 5)
    expect(m.title).toBe('Output')
    expect(m.titleCaps).toBe(true)
    expect(m.titleSpcPt).toBeCloseTo(1.2, 5)
  })

  it('per-point c:dLbl flags, size and color override the series block', () => {
    const m = parseChartXml(
      bar(`<c:dLbls>
        <c:dLbl><c:idx val="1"/><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1000"><a:solidFill><a:srgbClr val="F7F2EA"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr>
          <c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbl>
        <c:dLbl><c:idx val="0"/><c:delete val="1"/></c:dLbl>
        <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1800"/></a:pPr></a:p></c:txPr>
        <c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="1"/></c:dLbls>`),
    )!
    expect(m.dataLabelCatName).toBe(true)
    expect(m.dataLabelPt).toBe(18)
    expect(m.series[0]!.dLblOverrides).toEqual([
      { idx: 1, val: true, cat: false, ser: false, pct: false, sizePt: 10, color: '#F7F2EA' },
      { idx: 0, hidden: true },
    ])
  })

  it('a point-level dLbl turns labels on for a series whose block shows nothing', () => {
    const m = parseChartXml(
      bar(`<c:dLbls><c:dLbl><c:idx val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbl>
        <c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbls>`),
    )!
    expect(m.series[0]!.dataLabels).toBe(true)
    expect(m.series[0]!.dLblOnlyPoints).toBe(true)
  })

  it('a series block that already shows values keeps its other points labelled', () => {
    const m = parseChartXml(
      bar(`<c:dLbls><c:dLbl><c:idx val="0"/><c:delete val="1"/></c:dLbl>
        <c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbls>`),
    )!
    expect(m.series[0]!.dataLabels).toBe(true)
    expect(m.series[0]!.dLblOnlyPoints).toBeUndefined()
  })

  it('a series block showing only category names is not treated as points-only', () => {
    const m = parseChartXml(
      bar(`<c:dLbls><c:dLbl><c:idx val="0"/><c:showVal val="1"/><c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbl>
        <c:showVal val="0"/><c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbls>`),
    )!
    expect(m.series[0]!.dataLabels).toBe(true)
    expect(m.series[0]!.dLblOnlyPoints).toBeUndefined()
  })

  it('the axis typeface outranks the title face when chartSpace names none', () => {
    const m = parseChartXml(
      wrap(
        `<c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/>
        <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
        <c:axId val="1"/><c:axId val="2"/></c:barChart>
        <c:catAx><c:axId val="1"/><c:axPos val="b"/><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr><a:latin typeface="Arial"/></a:defRPr></a:pPr></a:p></c:txPr><c:crossAx val="2"/></c:catAx>
        <c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`,
      ).replace(
        '<c:plotArea>',
        '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr><a:latin typeface="Georgia"/></a:rPr><a:t>T</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea>',
      ),
    )!
    expect(m.fontFamily).toBe('Arial')
  })
})

it('chart title weight falls back from a bare run rPr to the paragraph default (b="0" stays regular)', () => {
  const xml = `<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1400" b="0" i="1"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:defRPr></a:pPr><a:r><a:rPr lang="en-IN"/><a:t>Last</a:t></a:r><a:r><a:rPr lang="en-IN" baseline="0"/><a:t> 6 months</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`
  const m = parseChartXml(xml, undefined as never)!
  expect(m.title).toBe('Last 6 months')
  expect(m.titleBold).toBe(false)
  expect(m.titleItalic).toBe(true)
  expect(m.titleColor?.toUpperCase()).toBe('#595959')
})

it('reads a logarithmic value axis base from c:scaling', () => {
  const xml = `<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:lineChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>9</c:v></c:pt><c:pt idx="1"><c:v>960</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:lineChart>
<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:crossAx val="2"/></c:catAx>
<c:valAx><c:axId val="2"/><c:scaling><c:logBase val="10"/><c:orientation val="minMax"/><c:max val="10000"/><c:min val="1"/></c:scaling><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>
</c:plotArea></c:chart></c:chartSpace>`
  const m = parseChartXml(xml, undefined as never)!
  expect(m.valAxis?.logBase).toBe(10)
  expect(m.valAxis?.min).toBe(1)
  expect(m.valAxis?.max).toBe(10000)
})

it('drops logarithmic bases outside the OOXML range', () => {
  const withBase = (base: string) =>
    parseChartXml(
      LINE_CHART.replace(
        '<c:scaling><c:orientation val="minMax"/></c:scaling>',
        `<c:scaling><c:logBase val="${base}"/><c:orientation val="minMax"/></c:scaling>`,
      ),
    )!
  expect(withBase('1.999').valAxis?.logBase).toBeUndefined()
  expect(withBase('2').valAxis?.logBase).toBe(2)
  expect(withBase('1000').valAxis?.logBase).toBe(1000)
  expect(withBase('1001').valAxis?.logBase).toBeUndefined()
  expect(withBase('1000000000').valAxis?.logBase).toBeUndefined()
})

describe('date axis chronological order', () => {
  const chartXml = (orientation: string, serials: number[]) => {
    const pts = (vals: Array<number | string>) =>
      vals.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')
    return `<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/>
<c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt>
<c:cat><c:numRef><c:numCache><c:formatCode>mmm\\-yy</c:formatCode><c:ptCount val="${serials.length}"/>${pts(serials)}</c:numCache></c:numRef></c:cat>
<c:val><c:numRef><c:numCache><c:ptCount val="${serials.length}"/>${pts([10, 20, 30])}</c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>
<c:dateAx><c:axId val="1"/><c:scaling><c:orientation val="${orientation}"/></c:scaling><c:crossAx val="2"/></c:dateAx>
<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:crossAx val="1"/></c:valAx>
</c:plotArea></c:chart></c:chartSpace>`
  }

  it('sorts descending sheet dates ascending and moves the values and point overrides with them', () => {
    // 46174 = Jun-26, 46143 = May-26, 46113 = Apr-26 (sheet order newest first)
    const m = parseChartXml(chartXml('maxMin', [46174, 46143, 46113]), undefined as never)!
    expect(m.categories).toEqual(['Apr-26', 'May-26', 'Jun-26'])
    expect(m.series[0]!.values).toEqual([30, 20, 10])
    // the red point was Jun-26 (sheet index 0) and stays on Jun-26
    expect(m.series[0]!.pointColors?.[2]).toBe('#FF0000')
    expect(m.series[0]!.pointColors?.[0]).toBeUndefined()
    expect(m.catAxis?.reversed).toBe(true)
  })

  it('keeps date-axis sorting bounded when a point override has a huge index', () => {
    const xml = chartXml('maxMin', [46174, 46143, 46113]).replace(
      '</c:dPt>',
      '</c:dPt><c:dPt><c:idx val="20000000"/><c:spPr><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></c:spPr></c:dPt>',
    )
    const m = parseChartXml(xml)!
    expect(m.series[0]!.pointColors).toHaveLength(3)
    expect(m.series[0]!.pointColors?.[2]).toBe('#FF0000')
  })

  it('reorders a series shorter than the categories by point index', () => {
    const xml = chartXml('maxMin', [46174, 46143, 46113]).replace(
      /<c:val>.*?<\/c:val>/s,
      '<c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt></c:numCache></c:numRef></c:val>',
    )
    const m = parseChartXml(xml, undefined as never)!
    // Jun (10) and May (20) keep their dates; Apr has no point
    expect(m.series[0]!.values).toEqual([null, 20, 10])
  })

  it('leaves ascending dates and text categories untouched', () => {
    const m = parseChartXml(chartXml('minMax', [46113, 46143, 46174]), undefined as never)!
    expect(m.categories).toEqual(['Apr-26', 'May-26', 'Jun-26'])
    expect(m.series[0]!.values).toEqual([10, 20, 30])
  })

  it('moves value-from-cells labels with their points', () => {
    const dlbls = `<c:dLbls><c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:showDataLabelsRange val="1"/></c:ext></c:extLst></c:dLbls>`
    const dlblRange = `<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:datalabelsRange><c15:dlblRangeCache><c:pt idx="0"><c:v>Jun cell</c:v></c:pt><c:pt idx="1"><c:v>May cell</c:v></c:pt><c:pt idx="2"><c:v>Apr cell</c:v></c:pt></c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>`
    const xml = chartXml('maxMin', [46174, 46143, 46113])
      .replace('<c:cat>', `${dlbls}<c:cat>`)
      .replace('</c:val>', `</c:val>${dlblRange}`)
    const m = parseChartXml(xml, undefined as never)!
    // sheet order Jun/May/Apr carries labels Jun/May/Apr: the plot reads Apr/May/Jun
    expect(m.series[0]!.pointLabels).toEqual(['Apr cell', 'May cell', 'Jun cell'])
  })
})

describe('series-level data-label format and box', () => {
  const xml = `<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/>
<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>A</c:v></c:pt></c:strCache></c:strRef></c:tx>
<c:dLbls><c:dLbl><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl>
<c:numFmt formatCode="#,##0_);[Red]\\(#,##0\\)" sourceLinked="0"/><c:spPr><a:solidFill><a:srgbClr val="F2F2F2"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:ln></c:spPr><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>
<c:cat><c:strRef><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>x</c:v></c:pt><c:pt idx="1"><c:v>y</c:v></c:pt></c:strCache></c:strRef></c:cat>
<c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>50.6</c:v></c:pt><c:pt idx="1"><c:v>38.9</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
<c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:tx><c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
<c:axId val="1"/><c:axId val="2"/></c:barChart>
<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="maxMin"/></c:scaling><c:crossAx val="2"/></c:catAx>
<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:crossAx val="1"/></c:valAx>
</c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart></c:chartSpace>`
  const m = parseChartXml(xml, undefined as never)!

  it('keeps the series numFmt and the series/point label box colors', () => {
    const s = m.series[0]!
    expect(s.dataLabelFmt).toContain('#,##0')
    expect(s.dataLabelFill?.toUpperCase()).toBe('#F2F2F2')
    expect(s.dataLabelBorder?.toUpperCase()).toBe('#808080')
    // the point outline is an explicit a:noFill: null clears the series stroke
    expect(s.dLblOverrides?.[0]).toMatchObject({ idx: 1, fill: '#FFFF00', border: null })
  })

  it('horizontal bars on a maxMin category axis list the legend in document order', () => {
    expect(m.legendOrder).toBeUndefined()
  })
})

describe('parseChartXml: data table and value cache format', () => {
  const xml = `<?xml version="1.0"?><c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:layout/>
<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
<c:ser><c:idx val="0"/>
  <c:cat><c:strRef><c:f>x</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:cat>
  <c:val><c:numRef><c:f>y</c:f><c:numCache><c:formatCode>0.0%</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>0.5</c:v></c:pt><c:pt idx="1"><c:v>0.6</c:v></c:pt></c:numCache></c:numRef></c:val>
</c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>
<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx>
<c:valAx><c:axId val="2"/><c:numFmt formatCode="0.0%" sourceLinked="1"/><c:crossAx val="1"/></c:valAx>
<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="0"/><c:showOutline val="1"/><c:showKeys val="1"/>
  <c:spPr><a:ln><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr>
  <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1197"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr>
</c:dTable>
</c:plotArea></c:chart></c:chartSpace>`

  it('reads c:dTable flags, text style and border color', () => {
    const m = parseChartXml(xml)!
    expect(m.dataTable).toEqual({
      showKeys: true,
      horzBorder: true,
      vertBorder: false,
      outline: true,
      sizePt: 11.97,
      textColor: '#595959',
      lineColor: '#D9D9D9',
    })
  })

  it('keeps the value cache formatCode on the series', () => {
    const m = parseChartXml(xml)!
    expect(m.series[0]!.valFmt).toBe('0.0%')
    expect(
      parseChartXml(
        xml.replace('<c:formatCode>0.0%</c:formatCode>', '<c:formatCode>General</c:formatCode>'),
      )!.series[0]!.valFmt,
    ).toBeUndefined()
    expect(
      parseChartXml(xml.replace(/<c:dTable>[\s\S]*<\/c:dTable>/, ''))!.dataTable,
    ).toBeUndefined()
  })
})

describe('seriesless chart', () => {
  it('keeps a plot with no c:ser as a chart model (title survives, no series)', () => {
    const m = parseChartXml(
      `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Orders</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:barDir val="col"/><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:delete val="1"/></c:catAx><c:valAx><c:axId val="2"/><c:delete val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
    )
    expect(m).not.toBeNull()
    expect(m!.series).toEqual([])
    expect(m!.title).toBe('Orders')
  })
})
