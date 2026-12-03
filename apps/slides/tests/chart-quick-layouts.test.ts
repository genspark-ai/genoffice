import { describe, expect, it } from 'vitest'
import {
  quickLayoutActive,
  quickLayoutFamily,
  quickLayoutOp,
  quickLayoutsFor,
  type QuickLayout,
} from '../src/renderer/chart-quick-layouts'
import type { ChartStyleInfo } from '@genoffice/pptx-render'

const PLACEHOLDER = { title: 'Chart Title', axisTitle: 'Axis Title' }
const info = (over: Partial<ChartStyleInfo>): ChartStyleInfo => ({
  kind: 'bar',
  legendPos: 'b',
  dataLabels: false,
  gridlines: true,
  ...over,
})
const COLUMN = info({ kind: 'bar', presetKind: 'bar' })
const BAR = info({ kind: 'bar', presetKind: 'barH' })
const LINE = info({ kind: 'line', presetKind: 'lineNoMarkers' })
const PIE = info({ kind: 'pie', presetKind: 'pie' })
const layout = (of: ChartStyleInfo, n: number) => quickLayoutsFor(of).find((l) => l.n === n)!

/** One layout as a line of the measured table: only what differs from a new chart is said */
function row(l: QuickLayout): string {
  const labels = l.labels
    ? [
        l.labels.on,
        l.labels.value && 'value',
        l.labels.seriesName && 'series',
        l.labels.categoryName && 'category',
        l.labels.percent && 'percent',
        l.labels.pos,
      ]
        .filter(Boolean)
        .join('+')
    : ''
  return [
    l.title ? '' : 'no title',
    `legend ${l.legendPos}`,
    labels && `labels ${labels}`,
    l.catAxisTitle && l.valAxisTitle ? 'both titles' : l.valAxisTitle ? 'value title' : '',
    l.gridlines ? (l.minorGridlines ? 'major+minor' : 'major') : 'no gridlines',
    l.dataTable && 'table',
    l.valAxisHidden && l.catAxisHidden ? 'no axes' : l.valAxisHidden ? 'no value axis' : '',
    l.catAxisLineHidden && 'no category line',
    l.valAxisTickOut && l.catAxisTickOut ? 'ticks both' : l.valAxisTickOut ? 'ticks value' : '',
    l.dropLines && 'drop lines',
    l.hiLowLines && 'high-low lines',
    l.gapWidthPct != null && `gap ${l.gapWidthPct}/${l.overlapPct}`,
  ]
    .filter(Boolean)
    .join('; ')
}
const table = (of: ChartStyleInfo) => quickLayoutsFor(of).map((l) => `${l.n}: ${row(l)}`)

describe('the Quick Layout galleries as measured in PowerPoint', () => {
  it('a column chart has eleven', () => {
    expect(table(COLUMN)).toEqual([
      '1: legend r; major; gap 150/0',
      '2: legend t; labels all+value; no gridlines; no value axis; gap 150/-25',
      '3: legend b; major; gap 75/-25',
      '4: no title; legend b; labels all+value; no gridlines; gap 75/0',
      '5: legend none; value title; major; table; gap 150/0',
      '6: legend none; labels lastPoint+value+series; value title; major; gap 150/0',
      '7: no title; legend r; both titles; major+minor; ticks value; gap 300/0',
      '8: legend none; both titles; no gridlines; ticks value; gap 0/0',
      '9: legend r; both titles; major; ticks value; gap 150/0',
      '10: legend r; labels lastSeries+value+inEnd; major; gap 75/40',
      '11: no title; legend r; major; ticks both; gap 150/0',
    ])
  })

  it('a clustered bar chart has ten: no layout like the column chart 8, no value title in 5', () => {
    expect(table(BAR)).toEqual([
      '1: legend r; major; gap 150/0',
      '2: legend t; labels all+value; no gridlines; no value axis; gap 150/-25',
      '3: legend b; major; gap 75/-25',
      '4: no title; legend b; labels all+value; no gridlines; gap 75/0',
      '5: legend none; major; table; gap 150/0',
      '6: legend none; labels lastPoint+value+series; value title; major; gap 150/0',
      '7: no title; legend r; both titles; major+minor; ticks value; gap 300/0',
      '8: legend r; both titles; major; ticks value; gap 150/0',
      '9: legend r; labels lastSeries+value+inEnd; major; gap 75/40',
      '10: no title; legend r; major; ticks both; gap 150/0',
    ])
  })

  it('a line chart has twelve', () => {
    expect(table(LINE)).toEqual([
      '1: legend r; value title; major',
      '2: legend t; labels all+value; no gridlines; no value axis',
      '3: legend b; major',
      '4: no title; legend b; no gridlines',
      '5: legend none; value title; major; table',
      '6: legend none; labels lastPoint+value+series+r; value title; major',
      '7: no title; legend r; both titles; major; ticks value; drop lines',
      '8: legend b; labels all+value+ctr; no gridlines; no value axis; no category line',
      '9: legend r; labels all+value; major',
      '10: legend r; both titles; major; ticks value; high-low lines',
      '11: no title; legend none; no gridlines; no axes',
      '12: no title; legend r; major; ticks both',
    ])
  })

  it('a pie has seven, of a title, a legend and labels', () => {
    const said = quickLayoutsFor(PIE).map((l) => `${l.n}: ${row(l).replace('; no gridlines', '')}`)
    expect(said).toEqual([
      '1: legend none; labels all+category+percent',
      '2: legend t; labels all+percent',
      '3: no title; legend b',
      '4: no title; legend none; labels all+value+category',
      '5: legend none; labels all+category',
      '6: legend r; labels all+percent',
      '7: no title; legend r',
    ])
  })

  it('an area chart has eight', () => {
    expect(table(info({ kind: 'area', presetKind: 'area' }))).toEqual([
      '1: legend r; value title; major',
      '2: legend t; major',
      '3: legend b; major',
      '4: no title; legend b; labels all+value; no gridlines',
      '5: legend none; major; table',
      '6: legend r; both titles; major+minor',
      '7: legend r; major; drop lines',
      '8: no title; legend r; major; ticks both',
    ])
  })

  it('a stock chart has seven', () => {
    expect(table(info({ kind: 'line', presetKind: 'stockHLC' }))).toEqual([
      '1: legend none; major',
      '2: no title; legend none; labels all+value+r; no gridlines',
      '3: legend none; major; no category line',
      '4: legend none; major; table',
      '5: no title; legend none; both titles; major+minor',
      '6: legend none; labels lastPoint+value+r; both titles; major',
      '7: no title; legend r; major; ticks both',
    ])
  })

  it('a combo has the column chart eleven, with the labels of 10 on the line', () => {
    const combo = table(info({ kind: 'comboBarLine', presetKind: 'comboBarLinePrimary' }))
    expect(combo).toHaveLength(11)
    expect(combo.filter((line, i) => line !== table(COLUMN)[i])).toEqual([
      '10: legend r; labels lastSeries+value; major; gap 75/40',
    ])
  })

  it('each kind is offered the layouts of its own gallery that it can be given whole', () => {
    const offered = (over: Partial<ChartStyleInfo>) => quickLayoutsFor(info(over)).map((l) => l.n)
    expect(offered({ kind: 'area', presetKind: 'areaStacked' })).toEqual([1, 2, 3, 4, 5, 6, 7, 8])
    // Layouts 3 and 9 of an X Y chart add a trendline
    expect(offered({ kind: 'scatter', presetKind: 'scatterMarkers' })).toEqual([
      1, 2, 4, 5, 6, 7, 8, 10, 11,
    ])
    expect(offered({ kind: 'scatter', presetKind: 'bubble' })).toEqual([
      1, 2, 4, 5, 6, 7, 8, 10, 11,
    ])
    // a stock chart is read as a line chart and is not one
    expect(offered({ kind: 'line', presetKind: 'stockHLC' })).toEqual([1, 2, 3, 4, 5, 6, 7])
    expect(offered({ kind: 'comboBarLine', presetKind: 'comboBarLinePrimary' })).toHaveLength(11)
    // stacked areas under columns are read as a column chart and are a combo all the same
    expect(offered({ kind: 'bar', presetKind: 'comboAreaColumn' })).toHaveLength(11)
    expect(offered({ kind: 'doughnut' })).toEqual([1, 2, 3, 4, 5, 6, 7])
    expect(offered({ kind: 'pie3D' })).toEqual([1, 2, 3, 4, 5, 6, 7])
    // a 3-D column chart draws neither labels nor axis titles
    expect(offered({ kind: 'bar3D' })).toEqual([1, 3])
    expect(offered({ kind: 'radar' })).toEqual([])
    expect(offered({ kind: 'surface' })).toEqual([])
    // the first four kinds and their stacked kinds are offered every layout
    expect(offered(COLUMN)).toHaveLength(11)
    expect(offered(BAR)).toHaveLength(10)
    expect(offered(LINE)).toHaveLength(12)
    expect(offered(PIE)).toHaveLength(7)
    expect(offered({ kind: 'barStacked', presetKind: 'barPercentStacked' })).toHaveLength(11)
    expect(offered({ kind: 'line', presetKind: 'lineStackedMarkers' })).toHaveLength(12)
  })

  it('a chart takes the gallery of what it is; an unmeasured sub-kind its measured sibling', () => {
    const family = (over: Partial<ChartStyleInfo>) => quickLayoutFamily(info(over))
    expect(family({ kind: 'barStacked', presetKind: 'barPercentStacked' })).toBe('column')
    expect(family({ kind: 'barStacked', presetKind: 'barHStacked' })).toBe('bar')
    expect(family({ kind: 'line', presetKind: 'lineStackedMarkers' })).toBe('line')
    expect(family({ kind: 'line', presetKind: 'stockOHLC' })).toBe('stock')
    expect(family({ kind: 'bar', presetKind: 'comboAreaColumn' })).toBe('combo')
    expect(family({ kind: 'comboBarLine', presetKind: 'comboBarLineSecondary' })).toBe('combo')
    expect(family({ kind: 'doughnut' })).toBe('doughnut')
    expect(family({ kind: 'pie3D' })).toBe('pie')
    expect(family({ kind: 'area', presetKind: 'areaPercentStacked' })).toBe('area')
    expect(family({ kind: 'scatter', presetKind: 'bubble' })).toBe('scatter')
    expect(family({ kind: 'radar' })).toBe('radar')
    expect(family({ kind: 'bar3D' })).toBe('column3D')
    expect(family({ kind: 'surface' })).toBe('surface')
    expect(quickLayoutFamily(null)).toBe('column')
  })

  it('a doughnut has the pie layouts, six of which also set its hole to 50%', () => {
    const ring = quickLayoutsFor(info({ kind: 'doughnut' }))
    expect(ring.map((l) => l.holeSizePct)).toEqual([50, 50, 50, 50, 50, 50, undefined])
    expect(quickLayoutOp(ring[0]!, null, PLACEHOLDER)).toMatchObject({ holeSizePct: 50 })
    expect(quickLayoutOp(ring[6]!, null, PLACEHOLDER)).not.toHaveProperty('holeSizePct')
    // told apart from the same layout with another hole
    const now = info({ kind: 'doughnut', legendPos: 'b', gridlines: false, holeSizePct: 75 })
    expect(quickLayoutActive(ring[2]!, now)).toBe(false)
    expect(quickLayoutActive(ring[2]!, { ...now, holeSizePct: 50 })).toBe(true)
  })
})

describe('the chart edit of a layout', () => {
  it('sets every part, so that a part of the layout before it does not stay behind', () => {
    const op = quickLayoutOp(layout(COLUMN, 1), COLUMN, PLACEHOLDER)
    expect(op).toEqual({
      title: 'Chart Title',
      catAxisTitle: '',
      valAxisTitle: '',
      legendPos: 'r',
      dataLabels: false,
      gridlines: true,
      minorGridlines: false,
      dataTable: false,
      valAxisHidden: false,
      catAxisHidden: false,
      catAxisLineHidden: false,
      valAxisTickOut: false,
      catAxisTickOut: false,
      dropLines: false,
      hiLowLines: false,
      catGridlines: false,
      catMinorGridlines: false,
      gapWidthPct: 150,
      overlapPct: 0,
    })
    // a line chart has no bar spacing to set
    expect(Object.keys(quickLayoutOp(layout(LINE, 3), LINE, PLACEHOLDER))).not.toContain(
      'gapWidthPct',
    )
  })

  it('plain values need no spec; labels on part of the chart carry theirs', () => {
    const plain = quickLayoutOp(layout(COLUMN, 2), COLUMN, PLACEHOLDER)
    expect(plain).toMatchObject({ dataLabels: true })
    expect(plain).not.toHaveProperty('dataLabelSpec')
    expect(quickLayoutOp(layout(COLUMN, 6), COLUMN, PLACEHOLDER)).toMatchObject({
      dataLabels: true,
      dataLabelSpec: { on: 'lastPoint', value: true, seriesName: true },
    })
    expect(quickLayoutOp(layout(COLUMN, 10), COLUMN, PLACEHOLDER).dataLabelSpec).toEqual({
      on: 'lastSeries',
      value: true,
      pos: 'inEnd',
    })
    expect(quickLayoutOp(layout(LINE, 8), LINE, PLACEHOLDER).dataLabelSpec).toEqual({
      on: 'all',
      value: true,
      pos: 'ctr',
    })
  })

  it('a title and axis titles the chart already has are kept; a layout without them clears them', () => {
    const current = info({ title: 'Sales', catAxisTitle: 'Quarter', valAxisTitle: '' })
    expect(quickLayoutOp(layout(COLUMN, 9), current, PLACEHOLDER)).toMatchObject({
      title: 'Sales',
      catAxisTitle: 'Quarter',
      valAxisTitle: 'Axis Title',
    })
    expect(quickLayoutOp(layout(COLUMN, 5), current, PLACEHOLDER)).toMatchObject({
      title: 'Sales',
      catAxisTitle: '',
      valAxisTitle: 'Axis Title',
    })
    expect(quickLayoutOp(layout(COLUMN, 4), current, PLACEHOLDER)).toMatchObject({
      title: '',
      catAxisTitle: '',
      valAxisTitle: '',
    })
  })

  it('a pie that lost its title gets its series name back, as PowerPoint titles it', () => {
    const pie = info({ kind: 'pie', presetKind: 'pie', autoTitle: 'Sales' })
    expect(quickLayoutOp(layout(PIE, 1), pie, PLACEHOLDER).title).toBe('Sales')
    expect(quickLayoutOp(layout(PIE, 1), { ...pie, title: 'Mine' }, PLACEHOLDER).title).toBe('Mine')
    expect(quickLayoutOp(layout(PIE, 3), pie, PLACEHOLDER).title).toBe('')
  })
})

describe('the layout a chart is in', () => {
  // the style info a chart shows once a layout's edit has been applied to it
  const applied = (of: ChartStyleInfo, l: QuickLayout): ChartStyleInfo => {
    const { dataLabelSpec, gapWidthPct, overlapPct, ...op } = quickLayoutOp(
      l,
      null,
      PLACEHOLDER,
    ) as ReturnType<typeof quickLayoutOp> & Partial<ChartStyleInfo>
    const bars = of.kind === 'bar'
    return {
      ...of,
      ...op,
      ...(dataLabelSpec ? { dataLabelSpec } : {}),
      ...(bars && gapWidthPct != null ? { gapWidthPct } : {}),
      ...(bars && overlapPct ? { overlapPct } : {}),
    }
  }

  it.each([
    ['column', COLUMN],
    ['bar', BAR],
    ['line', LINE],
  ] as const)('%s: is the one marked, and only that one', (_name, of) => {
    for (const l of quickLayoutsFor(of)) {
      const now = applied(of, l)
      expect(
        quickLayoutsFor(of)
          .filter((x) => quickLayoutActive(x, now))
          .map((x) => x.n),
      ).toEqual([l.n])
    }
    expect(quickLayoutsFor(of).some((l) => quickLayoutActive(l, null))).toBe(false)
  })

  it('a pie is compared by its title, legend and labels alone', () => {
    for (const l of quickLayoutsFor(PIE)) {
      // what a pie reports: no axis title, gridline or axis of any kind
      const { title, legendPos, dataLabels, dataLabelSpec } = applied(PIE, l)
      const now = info({
        kind: 'pie',
        presetKind: 'pie',
        gridlines: false,
        legendPos,
        dataLabels,
        ...(title ? { title } : {}),
        ...(dataLabelSpec ? { dataLabelSpec } : {}),
      })
      expect(
        quickLayoutsFor(PIE)
          .filter((x) => quickLayoutActive(x, now))
          .map((x) => x.n),
      ).toEqual([l.n])
    }
  })

  it('a kind is compared by what it carries: no drop lines on a column, no overlap on stacked bars', () => {
    const stacked = info({
      ...applied(COLUMN, layout(COLUMN, 7)),
      kind: 'barStacked',
      presetKind: 'barStacked',
      overlapPct: 100,
    })
    expect(quickLayoutActive(layout(COLUMN, 7), stacked)).toBe(true)
    expect(quickLayoutActive(layout(COLUMN, 7), { ...stacked, gapWidthPct: 150 })).toBe(false)
    // a clustered chart with another overlap is in no layout
    const clustered = { ...applied(COLUMN, layout(COLUMN, 10)), overlapPct: 0 }
    expect(quickLayoutActive(layout(COLUMN, 10), clustered)).toBe(false)
    // an area chart has no bar spacing to be compared by
    const AREA = info({ kind: 'area', presetKind: 'area' })
    const area = applied(AREA, layout(AREA, 7))
    expect(area.gapWidthPct).toBeUndefined()
    expect(
      quickLayoutsFor(AREA)
        .filter((l) => quickLayoutActive(l, area))
        .map((l) => l.n),
    ).toEqual([7])
  })
})
