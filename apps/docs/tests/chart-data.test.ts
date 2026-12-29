/**
 * Insert > Chart puts the chart on the page at once, and its data is edited in
 * a grid under it: what each edit does to the chart, to the undo steps and to
 * the saved file.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import {
  buildChartWorkbookXlsxBase64,
  parseChartPartXml,
  parseDocx,
  rebuildChartPart,
  saveDocx,
  type ChartDisplay,
} from '@genoffice/docx-engine'
import { buildChartDocx, buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { ChartDataPopover, placeChartData } from '../src/renderer/components/ChartDataPopover'
import { CHART_TYPES } from '../src/renderer/components/chart-types'
import {
  HEAD,
  MAX_CATEGORIES,
  addCategory,
  addSeries,
  canAddSeries,
  canRemoveSeries,
  chartDisplayAt,
  chartEditMode,
  displayOfSpec,
  insertNewChart,
  newChartSpec,
  openChartData,
  parseCells,
  parseNumber,
  pasteCells,
  removeCategory,
  removeSeries,
  seriesLimits,
  setCell,
} from '../src/renderer/editor/chart-data'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { MENU_COMMAND_HANDLERS, type CommandHost } from '../src/renderer/commands/menu-commands'
import { editorExtensions } from '../src/renderer/editor/extensions'

const fresh = (type: (typeof CHART_TYPES)[number] = 'bar') => displayOfSpec(newChartSpec(type))
const valuesOf = (d: ChartDisplay) => d.series.map((s) => s.values)

describe('chart data edits', () => {
  it('reads numbers as people write them', () => {
    for (const [text, n] of [
      ['1,234,567.5', 1234567.5],
      ['1.', 1],
      ['-0.5', -0.5],
      ['3,5', 3.5],
      ['1.234,5', 1234.5],
      ['$1,200', 1200],
      ['25%', 0.25],
      ['\uff11\uff12', 12],
    ] as const)
      expect(parseNumber(text), text).toBe(n)
    for (const text of ['', '-', 'abc', '1.2.3', '0x10', 'Infinity']) {
      expect(parseNumber(text), text).toBeNull()
    }
  })

  it('an emptied cell is a gap, a text that is no number changes nothing', () => {
    const chart = fresh()
    expect(setCell(chart, { row: 0, col: 0 }, '').series[0]!.values).toEqual([null, 6, 5])
    expect(setCell(chart, { row: 0, col: 0 }, '-')).toBe(chart)
    expect(setCell(chart, { row: 0, col: 1 }, '12').series[0]!.values).toEqual([4, 12, 5])
    expect(setCell(chart, { row: 1, col: HEAD }, 'East').series[1]!.name).toBe('East')
  })

  it('adds and removes categories and series, down to one of each', () => {
    let chart = addSeries(addCategory(fresh()))
    expect(chart.categories).toHaveLength(4)
    expect(valuesOf(chart)).toEqual([
      [4, 6, 5, null],
      [2, 5, 7, null],
      [null, null, null, null],
    ])
    chart = removeSeries(removeCategory(chart, 0), 0)
    expect(valuesOf(chart)).toEqual([
      [5, 7, null],
      [null, null, null],
    ])
    for (let i = 0; i < 9; i++) chart = removeSeries(removeCategory(chart, 0), 0)
    expect(chart.categories).toHaveLength(1)
    expect(chart.series).toHaveLength(1)
  })

  it('keeps to the series each type reads', () => {
    for (const type of CHART_TYPES) {
      const chart = fresh(type)
      const { min, max } = seriesLimits(chart)
      expect(chart.series.length, type).toBeGreaterThanOrEqual(min)
      expect(chart.series.length, type).toBeLessThanOrEqual(max)
      expect(canAddSeries(chart), type).toBe(max > chart.series.length)
    }
    const stock = addSeries(fresh('stock'))
    // the open goes in first
    expect(valuesOf(stock)[0]).toEqual([null, null, null])
    expect(valuesOf(stock)[1]).toEqual([55, 57, 57])
    expect(canAddSeries(stock)).toBe(false)
    expect(canRemoveSeries(fresh('stock'))).toBe(false)
  })

  it('a scatter chart takes its x from the categories', () => {
    const chart = setCell(fresh('scatter'), { row: HEAD, col: 1 }, '7.5')
    expect(chart.series.map((s) => s.xValues)).toEqual([
      [1, 7.5, 3],
      [1, 7.5, 3],
    ])
  })
})

describe('pasting cells', () => {
  it('reads quoted cells and drops the closing line break', () => {
    expect(parseCells('a\t"b\tc"\r\n"say ""hi"""\t"two\nlines"\r\n')).toEqual([
      ['a', 'b\tc'],
      ['say "hi"', 'two lines'],
    ])
    expect(parseCells('5\n')).toEqual([['5']])
  })

  it('a whole sheet on the corner replaces headers, names and values', () => {
    const chart = pasteCells(
      fresh(),
      { row: HEAD, col: HEAD },
      parseCells('\tQ1\tQ2\tQ3\tQ4\nEast\t1\t2\t3\t4\nWest\t5\t6\t7\t8\nNorth\t9\t\t11\t12\n'),
    )
    expect(chart.categories).toEqual(['Q1', 'Q2', 'Q3', 'Q4'])
    expect(chart.series.map((s) => s.name)).toEqual(['East', 'West', 'North'])
    expect(valuesOf(chart)[2]).toEqual([9, null, 11, 12])
    const smaller = pasteCells(chart, { row: HEAD, col: HEAD }, parseCells('\tA\nS\t1'))
    expect(smaller.categories).toEqual(['A'])
    expect(valuesOf(smaller)).toEqual([[1]])
  })

  it('a block grows the grid from its cell on, within the type and the cap', () => {
    const block = parseCells('10\t20\t30\n40\t50\t60')
    const grown = pasteCells(fresh(), { row: 1, col: 2 }, block)
    expect(grown.categories).toHaveLength(5)
    expect(valuesOf(grown)).toEqual([
      [4, 6, 5, null, null],
      [2, 5, 10, 20, 30],
      [null, null, 40, 50, 60],
    ])
    expect(valuesOf(pasteCells(fresh('pie'), { row: 0, col: 0 }, block))).toEqual([[10, 20, 30]])
    const wide = parseCells(Array.from({ length: 5000 }, (_, i) => i).join('\t'))
    expect(pasteCells(fresh(), { row: 0, col: 0 }, wide).categories).toHaveLength(MAX_CATEGORIES)
  })
})

describe('the grid beside the chart', () => {
  const port = { left: 8, top: 100, right: 992, bottom: 792 }
  const size = { width: 400, height: 200 }

  it('goes under the chart, over it without room, and stays on its side', () => {
    const chart = { left: 100, right: 660, top: 320, bottom: 540 }
    expect(placeChartData(chart, size, port, false, null)).toMatchObject({ left: 100, top: 550 })
    expect(placeChartData(chart, size, port, true, null).left).toBe(260)
    const low = { ...chart, top: 420, bottom: 640 }
    expect(placeChartData(low, size, port, false, null)).toMatchObject({ top: 210, side: 'above' })
    expect(placeChartData(chart, size, port, false, 'above')).toMatchObject({ side: 'above' })
  })

  it('stays in the window where it covers least when neither side has room', () => {
    const tall = { left: 20, right: 560, top: 60, bottom: 800 }
    const spot = placeChartData(tall, size, port, false, null)
    expect(spot).toMatchObject({ left: 570, side: null })
  })
})

describe('Insert > Chart and its data popover', () => {
  let editor: Editor
  let root: Root
  let host: HTMLElement

  const mount = async (blocks?: unknown) => {
    const element = document.createElement('div')
    document.body.append(element)
    editor = new Editor({
      element,
      extensions: editorExtensions,
      ...(blocks ? { content: blocks as never } : {}),
    })
    host = document.createElement('div')
    document.body.append(host)
    root = createRoot(host)
    act(() =>
      root.render(
        createElement(ChartDataPopover, { editor, onEditData: () => openChartData(at()) }),
      ),
    )
  }
  const at = () => {
    let pos = -1
    editor.state.doc.descendants((node, p) => {
      if (pos < 0 && node.attrs.chartDisplay) pos = p
    })
    return pos
  }
  const chart = () => chartDisplayAt(editor, at())!
  const pop = () => host.querySelector<HTMLElement>('.chart-data-pop')
  const cell = (row: number, col: number) =>
    host.querySelector<HTMLInputElement>(`[data-cell="${row}:${col}"]`)!
  const insert = (type: (typeof CHART_TYPES)[number] = 'bar') =>
    act(() => openChartData(insertNewChart(editor, type)!))
  const type = (input: HTMLInputElement, text: string) =>
    act(() => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, text)
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
  const key = (init: KeyboardEventInit) =>
    act(() => {
      document.activeElement!.dispatchEvent(
        new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init }),
      )
    })
  const paste = (input: HTMLInputElement, text: string) =>
    act(() => {
      const event = new Event('paste', { bubbles: true, cancelable: true })
      Object.assign(event, { clipboardData: { getData: () => text } })
      input.dispatchEvent(event)
    })

  beforeEach(() => vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true))
  afterEach(() => {
    act(() => root.unmount())
    editor.destroy()
    document.body.replaceChildren()
    vi.unstubAllGlobals()
  })

  it('selects the new chart, opens its data, and one undo takes it off', async () => {
    await mount()
    insert()
    expect(editor.state.selection).toBeInstanceOf(NodeSelection)
    expect(editor.state.selection.from).toBe(at())
    expect(document.activeElement).toBe(cell(0, 0))
    act(() => void editor.commands.undo())
    expect(at()).toBe(-1)
    expect(pop()).toBeNull()
  })

  it('typing updates the chart, keeps the cell focused and is one undo step', async () => {
    await mount()
    insert()
    for (const text of ['1', '1.', '1.5', '1.5x']) type(cell(0, 0), text)
    expect(cell(0, 0).value).toBe('1.5x')
    expect(chart().series[0]!.values[0]).toBe(1.5)
    expect(document.activeElement).toBe(cell(0, 0))
    expect(editor.state.selection.from).toBe(at())
    act(() => cell(0, 1).focus())
    expect(cell(0, 0).value).toBe('1.5')
    type(cell(0, 1), '9')
    key({ key: 'z', metaKey: true })
    expect(valuesOf(chart())[0]).toEqual([1.5, 6, 5])
    key({ key: 'z', metaKey: true })
    expect(valuesOf(chart())[0]).toEqual([4, 6, 5])
    expect(cell(0, 0).value).toBe('4')
    expect(pop()).not.toBeNull()
    const gen = editor.state.doc.nodeAt(at())!.attrs.genChart
    expect(gen.series[0].values).toEqual([4, 6, 5])
  })

  it('moves by Enter and the arrows, not while an input method composes', async () => {
    await mount()
    insert()
    key({ key: 'Enter' })
    expect(document.activeElement).toBe(cell(1, 0))
    key({ key: 'ArrowUp' })
    key({ key: 'ArrowUp' })
    expect(document.activeElement).toBe(cell(HEAD, 0))
    key({ key: 'Enter', isComposing: true })
    expect(document.activeElement).toBe(cell(HEAD, 0))
  })

  it('a pasted block is one step; Escape and a press outside close it', async () => {
    await mount()
    insert()
    paste(cell(HEAD, HEAD), '\tA\tB\nX\t1\t2\nY\t3\t4\nZ\t5\t6\n')
    expect(valuesOf(chart())).toEqual([
      [1, 2],
      [3, 4],
      [5, 6],
    ])
    key({ key: 'z', ctrlKey: true })
    expect(chart().categories).toHaveLength(3)
    key({ key: 'Escape' })
    expect(pop()).toBeNull()
    expect(editor.state.selection.from).toBe(at())
    act(() => openChartData(at()))
    expect(pop()).not.toBeNull()
    act(() => void document.body.dispatchEvent(new Event('pointerdown', { bubbles: true })))
    expect(pop()).toBeNull()
  })

  it('one pasted cell loses the quotes a spreadsheet put around it, and only those', async () => {
    await mount()
    insert()
    paste(cell(HEAD, 0), '"North\nEast"\n')
    expect(chart().categories[0]).toBe('North East')
    paste(cell(HEAD, 1), '"The ""big"" one"')
    expect(chart().categories[1]).toBe('The "big" one')
    const before = chart()
    // quotes that are the text itself are left to the field's own paste
    paste(cell(HEAD, 2), '"quoted"')
    expect(chart()).toBe(before)
  })

  it('Repeat redoes a chart edit and keeps the cell focused', async () => {
    await mount()
    insert()
    type(cell(0, 0), '9')
    key({ key: 'z', metaKey: true })
    expect(chart().series[0]!.values[0]).toBe(4)
    act(() => MENU_COMMAND_HANDLERS.repeat({ editor } as unknown as CommandHost))
    expect(chart().series[0]!.values[0]).toBe(9)
    expect(document.activeElement).toBe(cell(0, 0))
  })

  it('a chart of another program keeps its shape', async () => {
    const parsed = await parseDocx(await buildChartDocx())
    await mount(blocksToPmDoc(parsed.blocks))
    act(() => openChartData(at()))
    expect(chartEditMode(chart())).toBe('fixed')
    expect(host.querySelector('.chart-data-add, .chart-data-remove')).toBeNull()
    const gap = chart().series[1]!.values.indexOf(null)
    expect(cell(1, gap).readOnly).toBe(true)
    const before = valuesOf(chart())
    type(cell(0, 0), '')
    expect(valuesOf(chart())).toEqual(before)
    paste(cell(0, 1), '1\t2\t3\t4\n5\t6\t7\t8\n9\t9')
    expect(chart().series).toHaveLength(2)
    expect(valuesOf(chart())[0]).toEqual([before[0]![0], 1, 2])
    expect(valuesOf(chart())[1]![gap]).toBeNull()
  })

  it('shows nothing in a document that is not editable', async () => {
    await mount()
    insert()
    act(() => editor.setEditable(false))
    expect(host.children).toHaveLength(0)
  })
})

describe('saving a chart that grew', () => {
  for (const type of ['bar', 'barH', 'scatter', 'stock', 'pie', 'treemap', 'boxWhisker'] as const) {
    it(`${type}: saved, reopened, grown again and saved`, async () => {
      const parsed = await parseDocx(
        await buildDocx({ bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p>' }),
      )
      const editor = new Editor({
        element: document.createElement('div'),
        extensions: editorExtensions,
        content: blocksToPmDoc(parsed.blocks) as never,
      })
      const pos = insertNewChart(editor, type)!
      const grow = (e: Editor, p: number) => {
        const next = setCell(addCategory(chartDisplayAt(e, p)!), { row: 0, col: 0 }, '')
        const { attrs } = e.state.doc.nodeAt(p)!
        e.view.dispatch(e.state.tr.setNodeMarkup(p, undefined, { ...attrs, chartDisplay: next }))
        return next
      }
      const first = grow(editor, pos)
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
      const read = saved.blocks.find((b) => b.chartDisplay)!.chartDisplay!
      // a scatter chart is saved with numbers for its x
      const labels = (d: ChartDisplay) =>
        type === 'scatter' ? d.series[0]!.xValues!.map(String) : d.categories
      expect(read.categories).toEqual(labels(first))
      expect(read.rebuildable).toBe(true)
      editor.destroy()

      const reopened = new Editor({
        element: document.createElement('div'),
        extensions: editorExtensions,
        content: blocksToPmDoc(saved.blocks) as never,
      })
      let at = -1
      reopened.state.doc.descendants((node, p) => {
        if (node.attrs.chartDisplay) at = p
      })
      expect(pmDocToSavePlan(reopened.getJSON() as PmNode, saved.blocks).changedCount).toBe(0)
      const second = grow(reopened, at)
      const again = pmDocToSavePlan(reopened.getJSON() as PmNode, saved.blocks)
      const [edit] = again.chartPatches
      const part = saved.extras.chartParts[edit!.partPath]!
      const built = rebuildChartPart(
        part,
        parseChartPartXml(part, edit!.partPath)!,
        edit!.rebuild!,
      )!
      expect(
        await buildChartWorkbookXlsxBase64(built.chart.categories, built.chart.series),
      ).toBeTruthy()
      const last = await parseDocx(
        await saveDocx(saved, again.saveBlocks, { partXml: { [edit!.partPath]: built.xml } }),
      )
      const end = last.blocks.find((b) => b.chartDisplay)!.chartDisplay!
      expect(end.categories).toEqual(labels(second))
      expect(end.series.map((s) => s.name)).toEqual(second.series.map((s) => s.name))
      expect(end.rebuildable).toBe(true)
      reopened.destroy()
    })
  }

  it('a part with anything else in it is not rebuilt', async () => {
    const parsed = await parseDocx(await buildChartDocx())
    expect(parsed.blocks.find((b) => b.chartDisplay)!.chartDisplay!.rebuildable).toBeUndefined()
  })
})
