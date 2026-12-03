/** The style info names the Change Chart Type entry a chart is, where `kind` only names its parent. */
import { describe, expect, it } from 'vitest'
import type { ChartModel, Slide } from '@genoffice/pptx-engine'
import { buildRenderSlide } from '../src/build-slide'
import type { ChartRenderNode } from '../src/render-tree'

const SIZE = { cx: 12192000, cy: 6858000 }
const infoOf = (chart: Partial<ChartModel>) => {
  const el = {
    type: 'chart',
    id: 'c1',
    name: 'Chart',
    transform: {
      offset: { x: 0, y: 0, cx: 4000000, cy: 3000000 },
      rot: 0,
      flipH: false,
      flipV: false,
    },
    chart: { kind: 'bar', categories: ['a', 'b'], series: [{ values: [1, 2] }], ...chart },
  }
  const slide = { elements: [el], decorations: [] } as unknown as Slide
  const node = buildRenderSlide(slide, SIZE, { fitWidthPx: 960 }).nodes[0] as ChartRenderNode
  return node.styleInfo!
}

describe('chart style info preset kind', () => {
  it('a horizontal bar is barH while its kind stays bar', () => {
    expect(infoOf({ barDir: 'bar' })).toMatchObject({ kind: 'bar', presetKind: 'barH' })
    expect(infoOf({ barDir: 'col' })).toMatchObject({ kind: 'bar', presetKind: 'bar' })
  })

  it('a 100% stacked column is told from a stacked one', () => {
    expect(infoOf({ grouping: 'percentStacked' })).toMatchObject({
      kind: 'barStacked',
      presetKind: 'barPercentStacked',
    })
    expect(infoOf({ grouping: 'stacked' }).presetKind).toBe('barStacked')
  })

  it('a horizontal stacked bar has its own entries; a horizontal 3-D bar has none', () => {
    expect(infoOf({ barDir: 'bar', grouping: 'stacked' }).presetKind).toBe('barHStacked')
    expect(infoOf({ barDir: 'bar', grouping: 'percentStacked' }).presetKind).toBe(
      'barHPercentStacked',
    )
    expect(infoOf({ barDir: 'bar', pseudo3D: true }).presetKind).toBeUndefined()
  })

  it('stacked lines and areas, bubbles and stock charts are told from their parents', () => {
    const marked = [{ values: [1, 2], marker: true }]
    expect(infoOf({ kind: 'line', grouping: 'stacked', series: marked }).presetKind).toBe(
      'lineStackedMarkers',
    )
    // markers only the plot switches on are listed under the same entry
    const auto = [{ values: [1, 2], marker: true, markerAuto: true }]
    expect(infoOf({ kind: 'line', series: auto }).presetKind).toBe('lineMarkers')
    // a line chart whose series carry no marker is one of PowerPoint's plain Line entries
    expect(infoOf({ kind: 'line', grouping: 'stacked' }).presetKind).toBe('lineStackedNoMarkers')
    expect(infoOf({ kind: 'line' }).presetKind).toBe('lineNoMarkers')
    expect(infoOf({ kind: 'line', series: marked }).presetKind).toBe('lineMarkers')
    expect(infoOf({ kind: 'area', grouping: 'percentStacked' }).presetKind).toBe(
      'areaPercentStacked',
    )
    expect(infoOf({ kind: 'line', grouping: 'standard', series: marked }).presetKind).toBe(
      'lineMarkers',
    )
    const bubble = { values: [1, 2], xValues: [1, 2], bubbleSizes: [3, 4] }
    expect(infoOf({ kind: 'scatter', series: [bubble] })).toMatchObject({
      kind: 'scatter',
      presetKind: 'bubble',
    })
    const days = [{ values: [3, 4] }, { values: [1, 2] }, { values: [2, 3] }]
    expect(
      infoOf({ kind: 'line', series: days, stock: { hiLowLines: true, upDownBars: false } })
        .presetKind,
    ).toBe('stockHLC')
    expect(
      infoOf({ kind: 'line', series: days, stock: { hiLowLines: true, upDownBars: true } })
        .presetKind,
    ).toBe('stockOHLC')
  })

  it('scatter charts are told by their lines, markers and smoothing; a combo by its line axis', () => {
    const pts = { values: [1, 2], xValues: [1, 2] }
    const scatter = (style: string, ser: object = {}) =>
      infoOf({ kind: 'scatter', scatterStyle: style, series: [{ ...pts, ...ser }] }).presetKind
    expect(scatter('lineMarker')).toBe('scatterStraightMarkers')
    expect(scatter('lineMarker', { marker: true })).toBe('scatterStraightMarkers')
    expect(scatter('lineMarker', { noLine: true })).toBe('scatterMarkers')
    expect(scatter('lineMarker', { smooth: true })).toBe('scatterSmoothMarkers')
    expect(scatter('lineMarker', { smooth: true, marker: false })).toBe('scatterSmooth')
    expect(scatter('lineMarker', { marker: false })).toBe('scatterStraight')
    const combo = (secondaryAxis: boolean, marker = false) =>
      infoOf({
        kind: 'bar',
        series: [{ values: [1, 2] }, { values: [2, 1], plotKind: 'line', secondaryAxis, marker }],
      })
    const secondary = { kind: 'comboBarLine', presetKind: 'comboBarLineSecondary' }
    expect(combo(true)).toMatchObject(secondary)
    // the marked line the older kind writes is listed under the same entry
    expect(combo(true, true)).toMatchObject(secondary)
    expect(combo(false)).toMatchObject({ kind: 'comboBarLine', presetKind: 'comboBarLinePrimary' })
    // stacked areas with clustered columns over them are PowerPoint's third Combo entry
    const areaColumn = (over: Partial<ChartModel> = {}) =>
      infoOf({
        kind: 'bar',
        areaGrouping: 'stacked',
        series: [{ values: [1, 2], plotKind: 'area' }, { values: [2, 1] }],
        ...over,
      }).presetKind
    expect(areaColumn()).toBe('comboAreaColumn')
    expect(areaColumn({ areaGrouping: 'standard' })).toBe('bar')
    expect(areaColumn({ barDir: 'bar' })).not.toBe('comboAreaColumn')
  })
})
