import { describe, expect, it } from 'vitest'
import { engineChartKind, isHorizontalBarKind } from '../src/shared/chart-kinds'
import {
  chartKindsFor,
  chartTypeChoice,
  isSurfaceKind,
  readsColumnsByPosition,
} from '../src/renderer/components/ChartTypeDialog'
import { MENU_LAYOUT, type MenuNode, type MenuTop } from '../src/shared/menu-layout'
import { CHART_GALLERY, chartInsertDefaults, chartSampleData } from '../src/renderer/insert-presets'

describe('chart gallery kinds', () => {
  it('a horizontal bar entry is its column kind with the bar direction', () => {
    expect(engineChartKind('barH')).toBe('bar')
    expect(engineChartKind('barHStacked')).toBe('barStacked')
    expect(engineChartKind('barHPercentStacked')).toBe('barPercentStacked')
    expect(engineChartKind('lineStacked')).toBe('lineStacked')
    expect(isHorizontalBarKind('barHStacked')).toBe(true)
    expect(isHorizontalBarKind('barStacked')).toBe(false)
  })

  it('the gallery lists each family clustered, stacked, 100% stacked', () => {
    const kinds = CHART_GALLERY.map((d) => d.kind)
    const run = (first: string) => kinds.slice(kinds.indexOf(first as never)).slice(0, 3)
    expect(run('barH')).toEqual(['barH', 'barHStacked', 'barHPercentStacked'])
    expect(run('lineNoMarkers')).toEqual([
      'lineNoMarkers',
      'lineStackedNoMarkers',
      'linePercentStackedNoMarkers',
    ])
    expect(run('lineMarkers')).toEqual([
      'lineMarkers',
      'lineStackedMarkers',
      'linePercentStackedMarkers',
    ])
    expect(run('area')).toEqual(['area', 'areaStacked', 'areaPercentStacked'])
    // each family opens with PowerPoint's default entry
    expect(kinds.indexOf('lineNoMarkers')).toBeLessThan(kinds.indexOf('lineMarkers'))
    expect(kinds.indexOf('scatterMarkers')).toBeLessThan(kinds.indexOf('scatterStraightMarkers'))
    expect(kinds.indexOf('comboBarLinePrimary')).toBe(kinds.indexOf('comboBarLineSecondary') - 1)
    expect(kinds.indexOf('comboAreaColumn')).toBe(kinds.indexOf('comboBarLineSecondary') + 1)
    // the kinds kept for documents written before are not offered
    for (const older of ['line', 'lineStacked', 'linePercentStacked', 'scatter', 'comboBarLine'])
      expect(kinds).not.toContain(older)
    expect(kinds.indexOf('bubble')).toBe(kinds.indexOf('scatterStraight') + 1)
    expect(kinds).toEqual(expect.arrayContaining(['stockHLC', 'stockOHLC']))
  })

  it('sample data has the shape each kind reads: X, Y and size; high, low, close; with the open first', () => {
    const bubble = chartSampleData('bubble')
    expect(bubble.categories.map(Number)).toEqual([0.7, 1.8, 2.6])
    expect(bubble.series.map((s) => s.values.length)).toEqual([3, 3])
    expect(chartSampleData('stockHLC').series).toHaveLength(3)
    const ohlc = chartSampleData('stockOHLC')
    expect(ohlc.series).toHaveLength(4)
    ohlc.categories.forEach((_, i) => {
      const [open, high, low, close] = ohlc.series.map((s) => s.values[i]!)
      expect(high).toBeGreaterThanOrEqual(Math.max(open!, close!))
      expect(low).toBeLessThanOrEqual(Math.min(open!, close!))
    })
  })

  it("the scatter and combo kinds carry PowerPoint's sample", () => {
    for (const kind of ['scatterMarkers', 'scatterSmooth', 'scatterStraightMarkers'] as const) {
      const sample = chartSampleData(kind)
      expect(sample.categories).toEqual(['0.7', '1.8', '2.6'])
      expect(sample.series.map((s) => s.values)).toEqual([[2.7, 3.2, 0.8]])
    }
    // a combo: the same three series as a column chart, the third as the line
    for (const kind of ['comboBarLinePrimary', 'comboBarLineSecondary', 'comboAreaColumn'] as const)
      expect(chartSampleData(kind)).toEqual(chartSampleData('bar'))
    expect(chartSampleData('bar').series).toHaveLength(3)
    expect(chartSampleData('bar').categories).toHaveLength(4)
  })

  it("Box and Whisker starts with PowerPoint's sample: three series of 22 observations in three categories", () => {
    const sample = chartSampleData('boxWhisker')
    expect(sample.series).toHaveLength(3)
    expect(sample.series.map((s) => s.values.length)).toEqual([22, 22, 22])
    const perCategory = [...new Set(sample.categories)].map(
      (c) => sample.categories.filter((x) => x === c).length,
    )
    expect(perCategory).toEqual([9, 7, 6])
    expect(sample.series[1]!.values.slice(0, 6)).toEqual([-3, 1, -6, 10, 34, 128])
  })

  it('Change Chart Type offers bubble and stock only to a chart that already is one', () => {
    expect(chartKindsFor('bar')).toEqual(
      expect.arrayContaining(['barHStacked', 'lineStackedMarkers']),
    )
    expect(chartKindsFor('bar')).not.toContain('bubble')
    expect(chartKindsFor('bar')).not.toContain('stockHLC')
    expect(chartKindsFor('bubble')).toEqual(expect.arrayContaining(['bubble', 'bar']))
    expect(chartKindsFor('stockHLC')).toContain('stockHLC')
    expect(chartKindsFor('stockHLC')).not.toContain('stockOHLC')
    expect(chartKindsFor('waterfall')).not.toContain('lineStackedMarkers')
  })

  it('Surface follows Stock, as in PowerPoint, with its four kinds, and takes the default sample data', () => {
    const kinds = CHART_GALLERY.map((d) => d.kind)
    expect(kinds.slice(kinds.indexOf('stockOHLC') + 1, kinds.indexOf('radar'))).toEqual([
      'surface3D',
      'surfaceWireframe3D',
      'contour',
      'contourWireframe',
    ])
    const nodes: readonly MenuNode[] = (MENU_LAYOUT as readonly MenuTop[]).flatMap(
      (top) => top.items,
    )
    const menu = nodes.find(
      (item) => typeof item === 'object' && 'submenu' in item && item.submenu === 'menuChart',
    ) as unknown as { items: Array<{ label: string; payload: string }> }
    const labels = menu.items.map((item) => item.label)
    expect(labels.slice(labels.indexOf('menuChartStock'))).toEqual([
      'menuChartStock',
      'menuChartSurface',
      'menuChartRadar',
    ])
    expect(menu.items.find((item) => item.label === 'menuChartSurface')!.payload).toBe('surface3D')
    expect(chartSampleData('surface3D')).toEqual(chartSampleData('bar'))
    expect(chartSampleData('contour').series).toHaveLength(3)
  })

  it('a surface can become any classic kind and back, and is told apart for the controls it has no use for', () => {
    expect(chartKindsFor('surface3D')).toEqual(
      expect.arrayContaining(['contour', 'bar', 'lineMarkers']),
    )
    expect(chartKindsFor('bar')).toEqual(expect.arrayContaining(['surface3D', 'contourWireframe']))
    expect(chartKindsFor('waterfall')).not.toContain('surface3D')
    expect(chartKindsFor('surface3D')).not.toContain('bubble')
    expect(
      ['surface3D', 'surfaceWireframe3D', 'contour', 'contourWireframe'].every(isSurfaceKind),
    ).toBe(true)
    expect([undefined, 'bar', 'stockHLC'].some(isSurfaceKind)).toBe(false)
    expect(chartTypeChoice({ kind: 'surface', presetKind: 'contour' } as never).current).toBe(
      'contour',
    )
  })

  it("PowerPoint's 3-D kinds follow their flat ones; a 3-D bar is its column kind laid flat", () => {
    const kinds = CHART_GALLERY.map((d) => d.kind)
    const after = (kind: string, count: number) =>
      kinds.slice(kinds.indexOf(kind as never) + 1, kinds.indexOf(kind as never) + 1 + count)
    expect(after('barPercentStacked', 4)).toEqual([
      'bar3D',
      'bar3DStacked',
      'bar3DPercentStacked',
      'bar3DStandard',
    ])
    expect(after('barHPercentStacked', 3)).toEqual([
      'barH3D',
      'barH3DStacked',
      'barH3DPercentStacked',
    ])
    expect(after('linePercentStackedMarkers', 1)).toEqual(['line3D'])
    expect(after('areaPercentStacked', 3)).toEqual([
      'area3D',
      'area3DStacked',
      'area3DPercentStacked',
    ])
    expect(after('bubble', 1)).toEqual(['bubble3D'])
    expect(
      (['barH3D', 'barH3DStacked', 'barH3DPercentStacked'] as const).map((kind) => [
        engineChartKind(kind),
        isHorizontalBarKind(kind),
      ]),
    ).toEqual([
      ['bar3D', true],
      ['bar3DStacked', true],
      ['bar3DPercentStacked', true],
    ])
    expect(isHorizontalBarKind('bar3DStandard')).toBe(false)
    expect(engineChartKind('line3D')).toBe('line3D')
    // a 3-D bubble chart reads the same columns as a flat one and can become it
    expect(chartSampleData('bubble3D')).toEqual(chartSampleData('bubble'))
    expect(chartKindsFor('bubble3D')).toEqual(expect.arrayContaining(['bubble', 'bubble3D', 'bar']))
    expect(chartKindsFor('bar')).not.toContain('bubble3D')
    expect(readsColumnsByPosition('bubble3D')).toBe(true)
    // a new 3-D area takes PowerPoint's own sample: five dates, two series
    for (const kind of ['area3D', 'area3DStacked', 'area3DPercentStacked'] as const) {
      const sample = chartSampleData(kind)
      expect(sample.categories).toEqual([
        '1/5/2002',
        '1/6/2002',
        '1/7/2002',
        '1/8/2002',
        '1/9/2002',
      ])
      expect(sample.series.map((s) => s.values)).toEqual([
        [32, 32, 28, 12, 15],
        [12, 12, 12, 21, 28],
      ])
    }
    expect(chartSampleData('area').categories).toHaveLength(4)
    // the value gridlines of a 3-D chart run over its walls: a new one has them
    for (const kind of ['bar3D', 'barH3DStacked', 'line3D', 'area3D'] as const)
      expect(chartInsertDefaults(kind, chartSampleData(kind), 'Chart Title')).toEqual({
        title: 'Chart Title',
        gridlines: true,
      })
  })

  it('Switch Row/Column is withheld from the kinds that read their columns by position', () => {
    expect(['bubble', 'stockHLC', 'stockOHLC'].map(readsColumnsByPosition)).toEqual([
      true,
      true,
      true,
    ])
    expect(['scatter', 'lineStacked', undefined].map(readsColumnsByPosition)).toEqual([
      false,
      false,
      false,
    ])
  })
})
