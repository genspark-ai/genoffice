/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { renderToStaticMarkup } from 'react-dom/server'
import { afterEach, describe, expect, it, vi } from 'vitest'

import { SHAPE_GALLERY_GROUPS, type ShapeGalleryGroup } from '@genoffice/ui'
import { CELL_STYLE_PRESETS, CHART_PALETTES } from '../src/renderer/app-constants'
import type { t as translate } from '../src/renderer/i18n/locale'
import { SHEET_MENU_GLYPHS } from '../src/renderer/menu-glyphs'
import { MARGIN_PRESETS } from '../src/renderer/print-settings'
import * as menus from '../src/renderer/ribbon-menu-options'
import { MenuDrop, type MenuLook, type MenuOption } from '../src/renderer/RibbonMenuDrop'
import { builtinTablePalette } from '../src/renderer/table-styles'
import { COLOR_SCHEMES } from '../src/renderer/themes'

const t = ((key: string) => key) as unknown as typeof translate
const pie = {
  isPie: true,
  hasAxes: false,
  canLabel: true,
  categoryCount: 2,
  series: [],
} satisfies menus.ChartMenuState
const column = { ...pie, isPie: false, hasAxes: true } satisfies menus.ChartMenuState

/** the last part of each command, a divider as `|` */
const order = (options: readonly MenuOption[]): string =>
  options.map((option) => `${option.sep ? '| ' : ''}${option.value.split(':').at(-1)}`).join(' ')

const ALL: Record<string, MenuOption[]> = {
  paste: menus.pasteOptions(t),
  borders: menus.borderOptions(t),
  orientation: menus.rotationOptions(t),
  merge: menus.mergeOptions(t),
  tableStyles: menus.tableStyleOptions(t),
  cellStyles: menus.cellStyleOptions(t),
  insert: menus.insertOptions(t),
  delete: menus.deleteOptions(t),
  format: menus.formatOptions(t),
  fill: menus.fillOptions(t),
  clear: menus.clearOptions(t),
  sortFilter: menus.sortFilterOptions(t),
  find: menus.findOptions(t),
  pivotChart: menus.pivotChartOptions(t),
  sparklines: menus.sparklineOptions(t),
  themes: menus.themeOptions(),
  themeColors: menus.themeColorOptions(),
  themeFonts: menus.themeFontOptions(),
  margins: menus.marginOptions(t),
  pageOrientation: menus.orientationOptions(t),
  paper: menus.paperOptions(),
  printArea: menus.printAreaOptions(t),
  breaks: menus.breakOptions(t),
  printTitles: menus.printTitleOptions(t),
  createNames: menus.createNamesOptions(t),
  textToColumns: menus.textToColumnsOptions(t),
  whatIf: menus.whatIfOptions(t),
  group: menus.groupOptions(t, { below: true, right: false }),
  ungroup: menus.ungroupOptions(t),
  notes: menus.noteOptions(t),
  freeze: menus.freezeOptions(t),
  front: menus.orderOptions(t, 'front'),
  back: menus.orderOptions(t, 'back'),
  align: menus.alignOptions(t),
  rotate: menus.rotateOptions(t),
  pieElements: menus.chartElementOptions(t, pie),
  columnElements: menus.chartElementOptions(t, column),
  layouts: menus.chartLayoutOptions(t, false),
  colors: menus.chartColorOptions(t),
  grouping: menus.chartGroupingOptions(t, null),
}

describe('ribbon menu order', () => {
  it.each([
    ['paste', 'value formula format col-width besides-border | open-paste-special'],
    ['borders', 'bottom top left right | none all outer thick-outer'],
    [
      'cellStyles',
      'bad good neutral | calculation input output warning-text | heading-1 heading-2 title total | accent1-20 accent1-40 accent1',
    ],
    ['insert', 'insert-cells | insert-row-here insert-col-here'],
    ['delete', 'delete-cells | delete-row-here delete-col-here'],
    [
      'format',
      'row-height-open autofit-row-height | col-width-open autofit-col-width | format-cells',
    ],
    ['sortFilter', 'asc desc sort-custom-open | filter-toggle filter-clear filter-reapply'],
    ['margins', 'normal wide narrow | custom'],
    ['paper', '1 3 5 7 8 9 11'],
    ['themeFonts', 'office arial candara georgia segoe trebuchet'],
    ['breaks', 'insert remove | reset'],
    ['pivotChart', 'column bar line pie doughnut radar'],
  ])('%s', (name, expected) => {
    const actual = order(ALL[name]!)
    // the dialog command's own id is not what this test is about
    expect(actual.replace(/\| \S*paste-special\S*$/, '| open-paste-special')).toBe(expected)
  })

  it('orders the shape gallery without dropping a shape', () => {
    expect(menus.SHEET_SHAPE_GROUPS.map((group) => group.groupKey)).toEqual([
      'ribbonShapeGroupRects',
      'ribbonShapeGroupBasic',
      'ribbonShapeGroupArrows',
      'ribbonShapeGroupCallouts',
      'ribbonShapeGroupFlowchart',
      'ribbonShapeGroupStars',
    ])
    const stars = menus.SHEET_SHAPE_GROUPS.at(-1)!.shapes.map((shape) => shape.prst)
    expect(stars.slice(0, 3)).toEqual(['irregularSeal1', 'irregularSeal2', 'star4'])
    const shapes = (groups: readonly ShapeGalleryGroup[]): string[] =>
      groups.flatMap((group) => group.shapes.map((shape) => `${group.groupKey} ${shape.prst}`))
    const shared = SHAPE_GALLERY_GROUPS.filter(
      (group) => group.groupKey !== 'ribbonShapeGroupLines',
    )
    expect(shapes(menus.SHEET_SHAPE_GROUPS).sort()).toEqual(shapes(shared).sort())
  })
})

describe('ribbon menu pictures', () => {
  it('gives every entry a glyph or a preview, and no menu the same value twice', () => {
    for (const [name, options] of Object.entries(ALL)) {
      expect(new Set(options.map((option) => option.value)).size, name).toBe(options.length)
      for (const option of options) {
        const markup = renderToStaticMarkup(createElement('i', null, option.icon))
        expect(markup, `${name} ${option.value}`).toMatch(/<svg|cell-style-sample/)
        expect(markup, `${name} ${option.value}`).not.toMatch(/NaN|undefined/)
      }
    }
  })

  it('leaves no drawn glyph unused', () => {
    const drawn = new Set<string>()
    const visit = (options: MenuOption[]): void => {
      for (const option of options) {
        const name = (option.icon as { props?: { name?: string } } | undefined)?.props?.name
        if (name) drawn.add(name)
      }
    }
    Object.values(ALL).forEach(visit)
    // the underline menu is written in the ribbon itself
    drawn.add('underlineDouble')
    expect(Object.keys(SHEET_MENU_GLYPHS).filter((name) => !drawn.has(name))).toEqual([])
  })

  it('shows chart samples only where there are several types to choose from', () => {
    const type = (id: string, icon: 'chartColumn' | 'chartArea' | 'chartScatter') => ({
      id,
      label: 'appChartColumn' as const,
      icon,
    })
    const drawn = (options: MenuOption[]): string[] =>
      options.map((option) => renderToStaticMarkup(createElement('i', null, option.icon)))
    const several = menus.chartTypeOptions(t, [
      type('line', 'chartColumn'),
      type('area', 'chartArea'),
    ])
    expect(several.map((option) => option.value)).toEqual([
      'insert-chart:line',
      'insert-chart:area',
    ])
    const samples = [...drawn(several), ...drawn(ALL.pivotChart!)]
    for (const sample of samples) {
      expect(sample).toContain('menu-preview')
      expect(sample).toContain(CHART_PALETTES.office![0])
    }
    // line is offered by both menus; every other sample is its own drawing
    expect(new Set(samples).size).toBe(samples.length - 1)
    expect(drawn(menus.chartTypeOptions(t, [type('scatter', 'chartScatter')]))[0]).not.toContain(
      'menu-preview',
    )
  })

  it('fits the title sample to its cell and leaves the applied size alone', () => {
    const title = ALL.cellStyles!.find((option) => option.value === 'cell-style:title')!
    expect(renderToStaticMarkup(createElement('i', null, title.icon))).toContain('font-size:16px')
    expect(CELL_STYLE_PRESETS.title![0]!.fontSize).toBe(18)
  })

  it('paints previews from the data the commands apply', () => {
    const markup = (options: MenuOption[], value: string): string =>
      renderToStaticMarkup(
        createElement('i', null, options.find((option) => option.value === value)?.icon),
      )
    expect(markup(ALL.cellStyles!, 'cell-style:good')).toContain(
      CELL_STYLE_PRESETS.good![0]!.fillColor!,
    )
    for (const color of CHART_PALETTES.warm!) {
      expect(markup(ALL.colors!, 'chart-colors:warm')).toContain(color)
    }
    // the colour each table style is named after, in the default theme
    for (const [style, color] of [
      ['TableStyleLight9', '#4472C4'],
      ['TableStyleMedium2', '#4472C4'],
      ['TableStyleMedium3', '#ED7D31'],
      ['TableStyleMedium7', '#70AD47'],
    ] as const) {
      expect(builtinTablePalette(style, undefined).headerFill).toBe(color)
      expect(markup(ALL.tableStyles!, `format-as-table:${style}`)).toContain(color)
    }
    const ember = COLOR_SCHEMES.find((scheme) => scheme.id === 'ember')!
    for (const color of ember.values.slice(4, 10)) {
      expect(markup(ALL.themeColors!, 'page-layout:theme-colors:ember')).toContain(color)
      expect(markup(ALL.themes!, 'page-layout:theme:ember')).toContain(color)
    }
  })
})

describe('current entry', () => {
  it('names the text rotation of the cell', () => {
    const choices = [45, 135, 255, 90, 180, 30, null].map(menus.rotationChoice)
    expect(choices).toEqual(['45', '-45', 'vertical', '90', '-90', '', ''])
  })

  it('names the margins by preset or by measure', () => {
    const measured = { ...MARGIN_PRESETS.narrow }
    expect(menus.marginChoice('wide', MARGIN_PRESETS.wide)).toBe('page-layout:margins:wide')
    expect(menus.marginChoice(undefined, measured)).toBe('page-layout:margins:narrow')
    expect(menus.marginChoice(undefined, { ...measured, left: 0.4 })).toBe(
      'page-layout:margins:custom',
    )
  })

  it('names the quick layout the chart amounts to', () => {
    expect(menus.chartLayoutChoice({ ...column, legend: 'top', dataLabels: 'value' })).toBe(
      'chart-layout:2',
    )
    expect(menus.chartLayoutChoice({ ...pie, legend: 'top', dataLabels: 'value' })).toBe('')
    expect(menus.chartLayoutChoice({ ...column, canLabel: false, legend: 'bottom' })).toBe(
      'chart-layout:3',
    )
    expect(menus.chartLayoutChoice(null)).toBe('')
  })

  it('names the palette only when every colour comes from it', () => {
    const series = (...colors: (string | undefined)[]) =>
      colors.map((color) => ({ name: '', categories: [], values: [], color }))
    const [first, second] = CHART_PALETTES.green!
    const chart = { ...column, series: series(first!.toUpperCase(), second) }
    expect(menus.chartColorChoice(chart)).toBe('chart-colors:green')
    expect(menus.chartColorChoice({ ...column, series: series(first, '#123456') })).toBe('')
    expect(menus.chartColorChoice({ ...column, series: series(undefined) })).toBe('')
    const slices = [first!, second!].map((color, index) => ({ index, color }))
    expect(
      menus.chartColorChoice({
        ...pie,
        series: [{ name: '', categories: [], values: [], pointColors: slices }],
      }),
    ).toBe('chart-colors:green')
  })
})

describe('MenuDrop', () => {
  afterEach(() => vi.unstubAllGlobals())

  it('marks the current row, keeps dividers out of the options and picks by value', () => {
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
    const host = document.createElement('div')
    const root = createRoot(host)
    const picked: string[] = []
    const options: MenuOption[] = [
      { value: 'a', label: 'A', head: 'Block' },
      { value: 'b', label: 'B', sep: true },
      { value: 'c', label: 'C', checked: true },
      { value: 'd', label: 'D', disabled: true },
    ]
    act(() =>
      root.render(
        createElement(MenuDrop, {
          label: 'Menu',
          value: 'b',
          options,
          onPick: (value: string) => picked.push(value),
        }),
      ),
    )
    const rows = [...host.querySelectorAll<HTMLButtonElement>('[role="option"]')]
    expect(rows.map((row) => row.textContent)).toEqual(['A', 'B', 'C', 'D'])
    expect(rows.map((row) => row.classList.contains('active'))).toEqual([false, true, true, false])
    expect(rows.map((row) => row.getAttribute('aria-selected'))).toEqual([
      'false',
      'true',
      'false',
      'false',
    ])
    expect(host.querySelectorAll('.rb-menu-sep')).toHaveLength(1)
    expect(host.querySelector('.layout-menu-head')?.textContent).toBe('Block')
    act(() => rows.forEach((row) => row.click()))
    expect(picked).toEqual(['a', 'b', 'c'])
    act(() => root.unmount())
  })

  it('lays galleries out as named tiles that keep the role, the mark and the click', () => {
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
    const host = document.createElement('div')
    document.body.append(host)
    const root = createRoot(host)
    const picked: string[] = []
    const show = (look: MenuLook, options: MenuOption[], value: string): HTMLButtonElement[] => {
      const onPick = (next: string) => picked.push(next)
      act(() =>
        root.render(createElement(MenuDrop, { label: 'Menu', look, options, value, onPick })),
      )
      expect(host.firstElementChild!.className).toContain(`menu-gallery menu-look-${look}`)
      return [...host.querySelectorAll<HTMLButtonElement>('[role="option"]')]
    }

    const current = 'format-as-table:TableStyleMedium3'
    const tables = show('tables', ALL.tableStyles!, current)
    expect(tables.map((tile) => tile.getAttribute('aria-label'))).toEqual(
      ALL.tableStyles!.map((option) => option.label),
    )
    expect(tables.every((tile) => tile.textContent === '' && tile.dataset.tip)).toBe(true)
    expect(tables.filter((tile) => tile.classList.contains('active'))).toEqual([tables[3]])
    expect(tables[3]!.getAttribute('aria-selected')).toBe('true')
    expect(host.querySelectorAll('.layout-menu-head')).toHaveLength(3)
    tables[0]!.focus()
    expect(document.activeElement).toBe(tables[0])
    act(() => tables[3]!.click())
    expect(picked).toEqual([current])

    const styles = show('cell-styles', ALL.cellStyles!, '')
    expect(styles.map((tile) => tile.textContent)).toEqual(
      ALL.cellStyles!.map((option) => option.label),
    )
    const charts = show('charts', ALL.pivotChart!, '')
    expect(charts.map((tile) => tile.getAttribute('aria-label'))).toEqual(
      ALL.pivotChart!.map((option) => option.label),
    )
    const themes = show('themes', ALL.themes!, '')
    const written = themes.map((tile) => tile.querySelector('.menu-tile-name')?.textContent)
    expect(written).toEqual(ALL.themes!.map((option) => option.label))
    act(() => root.unmount())
    host.remove()
  })
})
