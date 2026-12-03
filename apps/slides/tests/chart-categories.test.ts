import { describe, expect, it } from 'vitest'
import { CHART_CATEGORIES, CHART_GALLERY } from '../src/renderer/insert-presets'
import { chartTypeChoice } from '../src/renderer/components/ChartTypeDialog'
import { en } from '../src/renderer/i18n/ribbon/en'

const name = (key: string) => (en as Record<string, string>)[key]

describe("PowerPoint's Insert > Chart categories", () => {
  it('lists its categories, their sub-headings and the kinds this app draws, by its names', () => {
    const shown = CHART_CATEGORIES.map((category) => [
      name(category.title),
      ...category.groups.map(
        (group) =>
          `${name(group.title)}: ${group.kinds.map(([, label]) => name(label)).join(', ')}`,
      ),
    ])
    expect(shown).toEqual([
      [
        'Column',
        '2-D Column: Clustered Column, Stacked Column, 100% Stacked Column',
        '3-D Column: 3-D Clustered Column, 3-D Stacked Column, 3-D 100% Stacked Column, 3-D Column',
        '2-D Bar: Clustered Bar, Stacked Bar, 100% Stacked Bar',
        '3-D Bar: 3-D Clustered Bar, 3-D Stacked Bar, 3-D 100% Stacked Bar',
      ],
      [
        'Line',
        '2-D Line: Line, Stacked Line, 100% Stacked Line, Line with Markers, Stacked Line with Markers, 100% Stacked Line with Markers',
        '3-D Line: 3-D Line',
        '2-D Area: Area, Stacked Area, 100% Stacked Area',
        '3-D Area: 3-D Area, 3-D Stacked Area, 3-D 100% Stacked Area',
      ],
      ['Pie', '2-D Pie: Pie', '3-D Pie: 3-D Pie', 'Doughnut: Doughnut'],
      ['Hierarchy', 'Treemap: Treemap', 'Sunburst: Sunburst'],
      ['Statistical', 'Histogram: Histogram, Pareto', 'Box and Whisker: Box and Whisker'],
      [
        'X Y (Scatter)',
        'Scatter: Scatter, Scatter with Smooth Lines and Markers, Scatter with Smooth Lines, Scatter with Straight Lines and Markers, Scatter with Straight Lines',
        'Bubble: Bubble, 3-D Bubble',
      ],
      [
        'Waterfall',
        'Waterfall: Waterfall',
        'Funnel: Funnel',
        'Stock: High-Low-Close, Open-High-Low-Close',
        'Surface: 3-D Surface, Wireframe 3-D Surface, Contour, Wireframe Contour',
        'Radar: Radar',
      ],
      [
        'Combo',
        'Combo: Clustered Column - Line, Clustered Column - Line on Secondary Axis, Stacked Area - Clustered Column',
      ],
    ])
  })

  it('every kind is listed once, and the flat gallery is the same list', () => {
    const kinds = CHART_CATEGORIES.flatMap((c) => c.groups.flatMap((g) => g.kinds.map(([k]) => k)))
    expect(new Set(kinds).size).toBe(kinds.length)
    expect(CHART_GALLERY.map((d) => d.kind)).toEqual(kinds)
  })

  it('Change Chart Type shows the categories a chart can move within, empty ones left out', () => {
    const info = (kind: string, presetKind = kind) =>
      ({ kind, presetKind, legendPos: 'b', dataLabels: false, gridlines: true }) as never
    const titles = (i: never) => chartTypeChoice(i).categories.map((c) => name(c.title))
    expect(titles(info('waterfall'))).toEqual(['Hierarchy', 'Statistical', 'Waterfall'])
    expect(titles(info('bar'))).toEqual([
      'Column',
      'Line',
      'Pie',
      'X Y (Scatter)',
      'Waterfall',
      'Combo',
    ])
    // a classic chart's Waterfall category holds the surface and radar kinds only
    const waterfall = chartTypeChoice(info('bar')).categories.find(
      (c) => name(c.title) === 'Waterfall',
    )!
    expect(waterfall.groups.map((g) => name(g.title))).toEqual(['Surface', 'Radar'])
    expect(chartTypeChoice(info('scatter', 'bubble')).current).toBe('bubble')
  })
})
