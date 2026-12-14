import { Editor } from '@tiptap/core'
import { parseDocx } from '@genoffice/docx-engine'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmTableToModel, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  draggedRowHeightTwips,
  rowChromePx,
  tableRowDragKey,
} from '../src/renderer/editor/table-row-drag'

const TABLE =
  '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
  '<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>' +
  '<w:tr><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'

const NESTED =
  '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="8000"/></w:tblGrid>' +
  '<w:tr><w:tc>' +
  '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
  '<w:tr><w:tc><w:p><w:r><w:t>inner</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
  '<w:p><w:r><w:t>outer</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'

const rect = (top: number, height: number, width = 500) =>
  ({
    top,
    bottom: top + height,
    height,
    left: 0,
    right: width,
    width,
    x: 0,
    y: top,
    toJSON: () => ({}),
  }) as DOMRect

async function openTable(
  bodyXml = TABLE,
): Promise<{ editor: Editor; rows: HTMLTableRowElement[] }> {
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  const element = document.createElement('div')
  document.body.appendChild(element)
  const editor = new Editor({
    element,
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const rows = Array.from(editor.view.dom.querySelectorAll<HTMLTableRowElement>('tbody > tr'))
  // jsdom has no layout: two 20px rows, drawn at 150% zoom
  rows.forEach((tr, i) => {
    vi.spyOn(tr, 'getBoundingClientRect').mockReturnValue(rect(i * 30, 30))
    Object.defineProperty(tr, 'offsetHeight', { value: 20, configurable: true })
  })
  return { editor, rows }
}

const rowHeights = (editor: Editor) =>
  pmTableToModel(editor.getJSON().content![0] as unknown as PmNode).rowHeightsTwips

function mouse(type: string, target: Element | null, clientY: number, buttons = 1): MouseEvent {
  const event = new MouseEvent(type, {
    clientY,
    buttons,
    button: 0,
    bubbles: true,
    cancelable: true,
  })
  if (target) Object.defineProperty(event, 'target', { value: target })
  return event
}

function press(editor: Editor, cell: Element, clientY: number): boolean {
  const plugin = tableRowDragKey.get(editor.state)!
  const mousedown = plugin.props.handleDOMEvents!.mousedown!
  return Boolean(mousedown.call(plugin, editor.view, mouse('mousedown', cell, clientY)))
}

describe('rowChromePx', () => {
  it('measures the chrome in the row’s coordinate scale', () => {
    const tr = document.createElement('tr')
    const td = document.createElement('td')
    tr.appendChild(td)
    tr.setAttribute('style', '--doc-row-chrome:calc(10px + 10px);height:310px')
    let probeExpr = ''
    const append = td.appendChild.bind(td)
    vi.spyOn(td, 'appendChild').mockImplementation((node) => {
      probeExpr = (node as HTMLElement).style.height
      vi.spyOn(node as HTMLElement, 'getBoundingClientRect').mockReturnValue(rect(0, 20))
      return append(node)
    })
    expect(rowChromePx(tr, 1)).toBe(20)
    expect(probeExpr).toContain('var(--doc-row-chrome)')
  })
})

describe('draggedRowHeightTwips', () => {
  it('adds the pointer delta to the drawn height and never goes below the floor', () => {
    expect(draggedRowHeightTwips(20, 10)).toBe(450)
    expect(draggedRowHeightTwips(20, -100)).toBe(60)
  })
})

describe('Word-style row border drag in the editor', () => {
  afterEach(() => {
    vi.restoreAllMocks()
    document.body.innerHTML = ''
  })

  it('previews with a guide and commits w:trHeight from the pointer travel at zoom', async () => {
    const { editor, rows } = await openTable()
    expect(rowHeights(editor)).toBeUndefined()
    const cell = rows[0].querySelector('td')!
    // 2px above the first row's bottom border (y=30)
    expect(press(editor, cell, 28)).toBe(true)
    window.dispatchEvent(mouse('mousemove', null, 58))
    // 30 screen px = 20 css px at 150%
    expect(rowHeights(editor)).toBeUndefined()
    expect(document.querySelector<HTMLElement>('.doc-drag-guide')?.style.transform).toContain(
      '60px',
    )
    window.dispatchEvent(mouse('mousemove', null, 58, 0))
    expect(rowHeights(editor)).toEqual([600, null])
    expect((editor.getJSON().content![0] as unknown as PmNode).content![0].attrs!.heightRule).toBe(
      'atLeast',
    )
    editor.destroy()
  })

  it('resizes the last row covered by a vertically merged cell from inside its bottom edge', async () => {
    const merged = TABLE.replace(
      '<w:tc><w:p><w:r><w:t>A',
      '<w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>A',
    ).replace('<w:tc><w:p><w:r><w:t>C', '<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>C')
    const { editor, rows } = await openTable(merged)
    const cell = rows[0].cells[0]
    expect(cell.rowSpan).toBe(2)
    vi.spyOn(cell, 'getBoundingClientRect').mockReturnValue(rect(0, 60))
    rows[1].classList.add('page-split-row')
    const paper = document.createElement('span')
    paper.className = 'page-gap-split-row'
    rows[1].cells[0].appendChild(paper)
    vi.spyOn(paper, 'getBoundingClientRect').mockReturnValue(rect(35, 15))
    cell.dispatchEvent(mouse('mousemove', null, 40, 0))
    expect(editor.view.dom.querySelector('.table-border-start')).toBeNull()
    cell.dispatchEvent(mouse('mousemove', null, 52, 0))
    expect(editor.view.dom.querySelector('.table-border-start')).not.toBeNull()
    expect(press(editor, cell, 29)).toBe(false)
    expect(press(editor, cell, 59)).toBe(true)
    window.dispatchEvent(mouse('mouseup', null, 74, 0))
    // The bottom row gains 15 screen px; its 15 px paper band is display-only.
    expect(rowHeights(editor)).toEqual([null, 300])
    editor.destroy()
  })

  it('leaves a nested table row alone (its border is not the outer row)', async () => {
    const { editor, rows } = await openTable(NESTED)
    const inner = rows.find((tr) => tr.closest('table') !== rows[0].closest('table'))!
    expect(inner).toBeTruthy()
    vi.spyOn(inner, 'getBoundingClientRect').mockReturnValue(rect(0, 10))
    expect(press(editor, inner.querySelector('td')!, 9)).toBe(false)
    expect(rowHeights(editor)).toBeUndefined()
    editor.destroy()
  })

  it('excludes all paper bands and fragment fill when sizing a continued row', async () => {
    const { editor, rows } = await openTable()
    const row = rows[0]
    Object.defineProperty(row, 'offsetHeight', { value: 320 })
    vi.spyOn(row, 'getBoundingClientRect').mockReturnValue(rect(0, 480))
    row.dataset.splitExtra = '5'
    for (const height of [180, 120]) {
      const gap = document.createElement('div')
      gap.className = 'page-gap page-gap-split-row'
      row.cells[0].appendChild(gap)
      vi.spyOn(gap, 'getBoundingClientRect').mockReturnValue(rect(0, height))
    }
    expect(press(editor, row.cells[0], 479)).toBe(true)
    window.dispatchEvent(mouse('mousemove', null, 488))
    window.dispatchEvent(mouse('mouseup', null, 488, 0))
    // The 320px screen-layout row includes 200 CSS px of paper and 5px of
    // fragment fill. Nine screen pixels of travel add six CSS pixels.
    expect(rowHeights(editor)).toEqual([1815, null])
    editor.destroy()
  })

  it('ignores presses away from a border and Escape restores the row', async () => {
    const { editor, rows } = await openTable()
    const cell = rows[1].querySelector('td')!
    expect(press(editor, cell, 45)).toBe(false)
    expect(press(editor, cell, 59)).toBe(true)
    window.dispatchEvent(mouse('mousemove', null, 90))
    expect(document.querySelector('.doc-drag-guide')).not.toBeNull()
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    expect(document.querySelector('.doc-drag-guide')).toBeNull()
    window.dispatchEvent(mouse('mouseup', null, 90, 0))
    expect(rowHeights(editor)).toBeUndefined()
    editor.destroy()
  })
})
