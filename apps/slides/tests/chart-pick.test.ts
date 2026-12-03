import { describe, expect, it } from 'vitest'
import type { ChartRenderNode } from '@genoffice/pptx-render'
import {
  chartPickAt,
  nextChartSelection,
  pickHandles,
  pickTakesFill,
  pickedMarks,
  recolorPickOp,
} from '../src/renderer/chart-pick'

const chart = {
  picks: [
    { row: 0, pt: 0, x: 10, y: 50, w: 20, h: 100 },
    { row: 0, pt: 1, x: 60, y: 20, w: 20, h: 130 },
    { row: 1, pt: 0, x: 30, y: 80, w: 20, h: 70 },
    // drawn after the bar it overlaps: it is the one on top
    { row: 1, pt: 1, x: 70, y: 90, w: 20, h: 60 },
  ],
} as unknown as ChartRenderNode

const pie = {
  picks: [
    { row: 0, pt: 0, cx: 100, cy: 100, outerR: 50, innerR: 20, startDeg: -90, sweepDeg: 120 },
    { row: 0, pt: 1, cx: 100, cy: 100, outerR: 50, innerR: 20, startDeg: 30, sweepDeg: 240 },
  ],
} as unknown as ChartRenderNode

describe('picking inside a chart', () => {
  it('finds the bar under the pointer, the topmost where two overlap, and nothing beside them', () => {
    expect(chartPickAt(chart, 15, 60)).toMatchObject({ row: 0, pt: 0 })
    expect(chartPickAt(chart, 75, 100)).toMatchObject({ row: 1, pt: 1 })
    expect(chartPickAt(chart, 65, 30)).toMatchObject({ row: 0, pt: 1 })
    expect(chartPickAt(chart, 55, 60)).toBeNull()
    expect(chartPickAt({ picks: undefined } as unknown as ChartRenderNode, 1, 1)).toBeNull()
  })

  it('finds a wedge by its angle and ring, across the turn of the circle', () => {
    expect(chartPickAt(pie, 130, 80)).toMatchObject({ pt: 0 })
    // left of the centre: 180 degrees, inside the wedge that started at 30
    expect(chartPickAt(pie, 60, 100)).toMatchObject({ pt: 1 })
    // just before 12 o'clock, where the second wedge ends
    expect(chartPickAt(pie, 95, 60)).toMatchObject({ pt: 1 })
    expect(chartPickAt(pie, 105, 100)).toBeNull()
    expect(chartPickAt(pie, 100, 40)).toBeNull()
  })

  it('picks the series first and the point on the next click, as PowerPoint does', () => {
    const bar = chart.picks![1]!
    const series = nextChartSelection(null, 'c1', bar)
    expect(series).toEqual({ sourceId: 'c1', row: 0 })
    const point = nextChartSelection(series, 'c1', bar)
    expect(point).toEqual({ sourceId: 'c1', row: 0, pt: 1 })
    // another point of the same series moves the pick; another series starts over
    expect(nextChartSelection(point, 'c1', chart.picks![0]!)).toEqual({
      sourceId: 'c1',
      row: 0,
      pt: 0,
    })
    expect(nextChartSelection(point, 'c1', chart.picks![2]!)).toEqual({ sourceId: 'c1', row: 1 })
    expect(nextChartSelection(point, 'c2', bar)).toEqual({ sourceId: 'c2', row: 0 })
    expect(nextChartSelection(point, 'c1', null)).toBeNull()
  })

  it('marks every bar of a picked series and the one bar of a picked point', () => {
    expect(pickedMarks(chart, { sourceId: 'c', row: 0 })).toHaveLength(2)
    const one = pickedMarks(chart, { sourceId: 'c', row: 1, pt: 1 })
    expect(one).toHaveLength(1)
    expect(pickHandles(one[0]!)).toEqual([
      { x: 70, y: 90 },
      { x: 90, y: 90 },
      { x: 70, y: 150 },
      { x: 90, y: 150 },
    ])
    const [start] = pickHandles(pie.picks![0]!)
    expect(start!.x).toBeCloseTo(100)
    expect(start!.y).toBeCloseTo(50)
  })

  it('fills a point as a point, a series as a series, and a pie as all of its slices', () => {
    const bars = { kind: 'bar', series: [{ values: [1, 2] }, { values: [3, 4] }] }
    expect(recolorPickOp({ sourceId: 'c', row: 1, pt: 0 }, bars, '#FF0000')).toEqual({
      pointColors: { 1: { 0: '#FF0000' } },
    })
    expect(recolorPickOp({ sourceId: 'c', row: 1 }, bars, '#FF0000')).toEqual({
      seriesColors: { 1: '#FF0000' },
    })
    expect(
      recolorPickOp(
        { sourceId: 'c', row: 0 },
        { kind: 'pie', series: [{ values: [1, 2, 3] }] },
        '#00F',
      ),
    ).toEqual({ pointColors: { 0: { 0: '#00F', 1: '#00F', 2: '#00F' } } })
  })
})

describe('picking a series drawn through its points', () => {
  // a line from (10, 100) over (60, 20) to (110, 60), a marker of radius 4 on each point
  const fill = 'series' as const
  const line = {
    picks: [
      { row: 0, pt: 0, fill, x1: 10, y1: 100, x2: 35, y2: 60, tol: 3 },
      { row: 0, pt: 1, fill, x1: 35, y1: 60, x2: 60, y2: 20, tol: 3 },
      { row: 0, pt: 1, fill, x1: 60, y1: 20, x2: 85, y2: 40, tol: 3 },
      { row: 0, pt: 2, fill, x1: 85, y1: 40, x2: 110, y2: 60, tol: 3 },
      { row: 0, pt: 0, fill, px: 10, py: 100, r: 4 },
      { row: 0, pt: 1, fill, px: 60, py: 20, r: 4 },
      { row: 0, pt: 2, fill, px: 110, py: 60, r: 4 },
    ],
  } as unknown as ChartRenderNode

  it('a click on a marker or near the line picks, each half of a segment for the point it ends at', () => {
    expect(chartPickAt(line, 61, 22)).toMatchObject({ row: 0, pt: 1 })
    // on the first segment: its lower half is the first point's, its upper half the second's
    expect(chartPickAt(line, 20, 84)).toMatchObject({ pt: 0 })
    expect(chartPickAt(line, 50, 36)).toMatchObject({ pt: 1 })
    expect(chartPickAt(line, 100, 52)).toMatchObject({ pt: 2 })
    // a few pixels off the thin line still picks it; further away does not
    expect(chartPickAt(line, 23, 84)).toMatchObject({ pt: 0 })
    expect(chartPickAt(line, 35, 90)).toBeNull()
    // past the end of the line
    expect(chartPickAt(line, 125, 72)).toBeNull()
  })

  it('a picked series shows a handle on every point, a picked point one handle', () => {
    const series = pickedMarks(line, { sourceId: 'c', row: 0 }).flatMap(pickHandles)
    expect(series).toEqual([
      { x: 10, y: 100 },
      { x: 60, y: 20 },
      { x: 110, y: 60 },
    ])
    expect(pickedMarks(line, { sourceId: 'c', row: 0, pt: 1 }).flatMap(pickHandles)).toEqual([
      { x: 60, y: 20 },
    ])
  })

  it('a fill reaches the series of a line, not one of its points; a stock mark takes none', () => {
    expect(pickTakesFill(line, { sourceId: 'c', row: 0 })).toBe(true)
    expect(pickTakesFill(line, { sourceId: 'c', row: 0, pt: 1 })).toBe(false)
    const tick = {
      picks: [{ row: 2, pt: 0, fill: 'none', x: 0, y: 0, w: 4, h: 4 }],
    } as unknown as ChartRenderNode
    expect(pickTakesFill(tick, { sourceId: 'c', row: 2 })).toBe(false)
    // a bar and a bubble take both
    expect(pickTakesFill(chart, { sourceId: 'c', row: 0, pt: 1 })).toBe(true)
    // nothing picked that is still drawn
    expect(pickTakesFill(chart, { sourceId: 'c', row: 7 })).toBe(false)
  })

  it('an area is picked inside the strip of each point, a bubble anywhere on its disc', () => {
    const area = {
      picks: [
        { row: 0, pt: 0, fill, poly: [0, 50, 0, 50, 25, 40, 25, 100, 0, 100, 0, 100] },
        { row: 0, pt: 1, fill, poly: [25, 40, 50, 30, 50, 30, 50, 100, 50, 100, 25, 100] },
      ],
    } as unknown as ChartRenderNode
    expect(chartPickAt(area, 10, 80)).toMatchObject({ pt: 0 })
    expect(chartPickAt(area, 40, 80)).toMatchObject({ pt: 1 })
    // above the band's top edge
    expect(chartPickAt(area, 10, 30)).toBeNull()
    expect(pickedMarks(area, { sourceId: 'c', row: 0 }).flatMap(pickHandles)).toEqual([])

    const bubbles = {
      picks: [
        { row: 0, pt: 0, px: 100, py: 100, r: 30 },
        { row: 2, pt: 0, px: 200, py: 100, r: 12 },
      ],
    } as unknown as ChartRenderNode
    expect(chartPickAt(bubbles, 120, 115)).toMatchObject({ row: 0, pt: 0 })
    expect(chartPickAt(bubbles, 131, 100)).toBeNull()
    expect(chartPickAt(bubbles, 205, 108)).toMatchObject({ row: 2, pt: 0 })
    expect(pickHandles(bubbles.picks![0]!)).toEqual([
      { x: 100, y: 70 },
      { x: 130, y: 100 },
      { x: 100, y: 130 },
      { x: 70, y: 100 },
    ])
    expect(pickTakesFill(bubbles, { sourceId: 'c', row: 2, pt: 0 })).toBe(true)
    // the bubble's own colour goes on its Y row of the chart data
    expect(
      recolorPickOp({ sourceId: 'c', row: 2, pt: 0 }, { kind: 'scatter', series: [] }, '#123456'),
    ).toEqual({
      pointColors: { 2: { 0: '#123456' } },
    })
  })
})
