// @vitest-environment jsdom
import { Editor } from '@tiptap/core'
import { parseDocx } from '@genoffice/docx-engine'
import { columnResizingPluginKey } from '@tiptap/pm/tables'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  cellsAtColumnBorder,
  pointerForColumnBorder,
  stripResizeChrome,
  tableResizeCursorKey,
} from '../src/renderer/editor/table-resize-cursor'

const cell = (text: string, tcPr = '') =>
  `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`
// A spans both rows of the first column
const TABLE =
  '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  `<w:tr>${cell('A', '<w:vMerge w:val="restart"/>')}${cell('B')}${cell('C')}</w:tr>` +
  `<w:tr>${cell('', '<w:vMerge/>')}${cell('D')}${cell('E')}</w:tr></w:tbl>`

const live: Editor[] = []

async function openTable(): Promise<Editor> {
  const parsed = await parseDocx(await buildDocx({ bodyXml: TABLE }))
  const element = document.createElement('div')
  document.body.appendChild(element)
  const editor = new Editor({
    element,
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  live.push(editor)
  return editor
}

function cellPos(editor: Editor, text: string): number {
  let found = -1
  editor.state.doc.descendants((node, pos) => {
    const role = node.type.spec.tableRole
    if ((role === 'cell' || role === 'header_cell') && node.textContent === text) found = pos
    return found < 0
  })
  return found
}

const zoneTexts = (editor: Editor, cls: string) =>
  Array.from(editor.view.dom.querySelectorAll(`.${cls}`), (el) => el.textContent)

afterEach(() => {
  for (const editor of live.splice(0)) editor.destroy()
  document.body.innerHTML = ''
  vi.restoreAllMocks()
})

describe('table resize cursors', () => {
  it('an armed column border marks its own cell and the cells across it, nothing on the page', async () => {
    const editor = await openTable()
    const { view } = editor
    expect(cellsAtColumnBorder(view.state.doc, cellPos(editor, 'B'))).toEqual([
      cellPos(editor, 'B'),
      cellPos(editor, 'C'),
    ])
    view.dispatch(
      view.state.tr.setMeta(columnResizingPluginKey, { setHandle: cellPos(editor, 'A') }),
    )
    // the spanning cell faces one cell per row it spans
    expect(zoneTexts(editor, 'col-resize-zone')).toEqual(['A', 'B', 'D'])
    view.dispatch(
      view.state.tr.setMeta(columnResizingPluginKey, { setHandle: cellPos(editor, 'E') }),
    )
    expect(zoneTexts(editor, 'col-resize-zone')).toEqual(['E'])
    view.dispatch(view.state.tr.setMeta(columnResizingPluginKey, { setHandle: -1 }))
    expect(zoneTexts(editor, 'col-resize-zone')).toEqual([])
  })

  it('an armed row border marks the cell under the pointer and follows an edit above it', async () => {
    const editor = await openTable()
    const { view } = editor
    view.dispatch(view.state.tr.setMeta(tableResizeCursorKey, cellPos(editor, 'D')))
    expect(zoneTexts(editor, 'row-resize-zone')).toEqual(['D'])
    view.dispatch(view.state.tr.insertText('x', cellPos(editor, 'B') + 2))
    expect(zoneTexts(editor, 'row-resize-zone')).toEqual(['D'])
    view.dispatch(view.state.tr.setMeta(tableResizeCursorKey, null))
    expect(zoneTexts(editor, 'row-resize-zone')).toEqual([])
  })

  it('a border drag covers the window with its cursor until it ends', async () => {
    const editor = await openTable()
    const { view } = editor
    const drag = (setDragging: unknown) =>
      view.dispatch(view.state.tr.setMeta(columnResizingPluginKey, { setDragging }))
    view.dispatch(
      view.state.tr.setMeta(columnResizingPluginKey, { setHandle: cellPos(editor, 'B') }),
    )
    drag({ startX: 10, startWidth: 100 })
    expect(document.querySelectorAll('.table-resize-cover')).toHaveLength(1)
    drag(null)
    expect(document.querySelectorAll('.table-resize-cover')).toHaveLength(0)
  })

  it('a repeated copy of a row carries neither the live handle nor the cursor', async () => {
    const editor = await openTable()
    const { view } = editor
    view.dispatch(
      view.state.tr.setMeta(columnResizingPluginKey, { setHandle: cellPos(editor, 'B') }),
    )
    const row = view.dom.querySelector('tr')!
    expect(row.querySelector('.column-resize-handle')).not.toBeNull()
    const copy = row.cloneNode(true) as HTMLElement
    stripResizeChrome(copy)
    expect(copy.querySelector('.column-resize-handle, .col-resize-zone')).toBeNull()
    expect(copy.textContent).toBe(row.textContent)
  })
})

describe('the column border under the pointer in a right-to-left table', () => {
  const tableWith = (direction: string) => {
    const table = document.createElement('table')
    table.style.direction = direction
    table.innerHTML = '<tbody><tr><td><p>x</p></td></tr></tbody>'
    document.body.appendChild(table)
    const td = table.querySelector('td')!
    td.getBoundingClientRect = () => ({ left: 100, right: 300 }) as DOMRect
    return { table, target: td.querySelector('p')! }
  }
  const pointer = (target: Element, clientX: number) =>
    ({ target, clientX, clientY: 40 }) as unknown as MouseEvent

  it('mirrors the pointer across its cell, so the left edge reads as the far border', () => {
    const { table, target } = tableWith('rtl')
    const seen = pointerForColumnBorder(pointer(target, 103))
    expect(seen).toMatchObject({ target, clientX: 297, clientY: 40 })
    table.remove()
  })

  it('leaves a left-to-right table and a pointer outside any cell alone', () => {
    const { table, target } = tableWith('ltr')
    const inCell = pointer(target, 103)
    expect(pointerForColumnBorder(inCell)).toBe(inCell)
    const outside = pointer(document.body, 103)
    expect(pointerForColumnBorder(outside)).toBe(outside)
    table.remove()
  })
})
