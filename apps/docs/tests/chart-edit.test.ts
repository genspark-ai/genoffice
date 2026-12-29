import { Editor } from '@tiptap/core'
import { parseDocx, patchChartPartXml, saveDocx } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildChartDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import {
  HEAD,
  chartDisplayAt,
  commitChartData,
  setCell,
  type GridCell,
} from '../src/renderer/editor/chart-data'
import { editorExtensions } from '../src/renderer/editor/extensions'

async function chartEditor() {
  const source = await buildChartDocx()
  const parsed = await parseDocx(source)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  return { source, parsed, editor }
}

function edit(editor: Editor, cell: GridCell, text: string) {
  let pos = -1
  editor.state.doc.descendants((node, at) => {
    if (node.attrs.chartDisplay) pos = at
  })
  commitChartData(editor, pos, setCell(chartDisplayAt(editor, pos)!, cell, text), { fresh: true })
}

describe('embedded chart editing', () => {
  it('renders an SVG preview for the chart block, and no data table on the page', async () => {
    const { editor } = await chartEditor()
    const chart = editor.view.dom.querySelector('.doc-protected-chart') as HTMLElement
    expect(chart).toBeTruthy()
    expect(chart.querySelector('.doc-chart-title')?.textContent).toBe('销售统计')
    // 6 slots - 1 gap; the part has no c:legend, so no legend swatches
    expect(chart.querySelectorAll('.doc-chart-svg rect').length).toBe(5)
    expect(chart.querySelector('table')).toBeNull()
    editor.destroy()
  })

  it('double-click edits the title, the grid the data, and both round-trip through a chart part patch', async () => {
    const { parsed, editor } = await chartEditor()
    const chart = editor.view.dom.querySelector('.doc-protected-chart') as HTMLElement
    const title = chart.querySelector('.doc-chart-title') as HTMLElement
    expect(title.getAttribute('contenteditable')).toBe('false')
    title.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 }))
    title.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, button: 0 }))
    expect(title.getAttribute('contenteditable')).toBe('true')
    title.textContent = 'Annual <Sales> Report'
    document.body.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 }))
    edit(editor, { row: 0, col: 0 }, '150.5')
    edit(editor, { row: 0, col: HEAD }, 'East Region 1')

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.chartPatches).toHaveLength(1)
    expect(plan.chartPatches[0]).toEqual({
      partPath: 'word/charts/chart1.xml',
      patch: {
        title: 'Annual <Sales> Report',
        series: [{ name: 'East Region 1', values: [150.5, null, null] }, null],
      },
    })

    const partXml = {
      'word/charts/chart1.xml': patchChartPartXml(
        parsed.extras.chartParts['word/charts/chart1.xml'],
        plan.chartPatches[0].patch,
      ),
    }
    const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks, { partXml }))
    const block = reparsed.blocks.find((b) => b.label === 'Chart')
    expect(block?.chartDisplay?.title).toBe('Annual <Sales> Report')
    expect(block?.chartDisplay?.series[0]).toEqual({
      name: 'East Region 1',
      values: [150.5, 88.5, 96],
    })
    expect(block?.chartDisplay?.series[1]).toEqual({ name: '华南', values: [70, null, 110] })
    editor.destroy()
  })

  it('keeps an untouched chart byte-stable', async () => {
    const { source, parsed, editor } = await chartEditor()
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.chartPatches).toHaveLength(0)
    expect(plan.changedCount).toBe(0)
    expect(await saveDocx(parsed, plan.saveBlocks)).toEqual(source)
    editor.destroy()
  })

  it('unparseable numbers keep the original cached value', async () => {
    const { parsed, editor } = await chartEditor()
    edit(editor, { row: 0, col: 0 }, 'abc')
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.chartPatches).toHaveLength(0)
    editor.destroy()
  })
})
