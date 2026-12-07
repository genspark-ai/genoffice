import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { parseDocx } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { HEADING_COLLAPSE_KEEP } from '../src/renderer/editor/heading-collapse'
import { PERM_REGIONS_LOAD } from '../src/renderer/editor/perm-regions'
import {
  nearestSide,
  paintEdge,
  switchBorderPainter,
} from '../src/renderer/editor/table-border-painter'

const cell = (text: string) => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`
const TABLE =
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  `<w:tr>${cell('A')}${cell('B')}</w:tr><w:tr>${cell('C')}${cell('D')}</w:tr></w:tbl>`

const PARA = (text: string, pPr = '') =>
  `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`

async function open(bodyXml = TABLE): Promise<Editor> {
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
}

/** the caret into the cell at `cellPos` */
function caretIn(editor: Editor, cellPos: number) {
  const { state } = editor
  editor.view.dispatch(state.tr.setSelection(TextSelection.near(state.doc.resolve(cellPos + 2))))
}

/** the caret into the first top-level paragraph holding `text` */
function caretInText(editor: Editor, text: string) {
  let at = -1
  editor.state.doc.forEach((node, pos) => {
    if (at < 0 && node.isTextblock && node.textContent.includes(text)) at = pos + 1
  })
  expect(at).toBeGreaterThan(-1)
  editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, at)))
}

function cellPositions(editor: Editor): number[] {
  const out: number[] = []
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === 'docTableCell') out.push(pos)
  })
  return out
}

describe('Border Painter', () => {
  it('takes the cell edge nearest the pointer', () => {
    const box = { left: 0, top: 0, right: 100, bottom: 40 }
    expect(nearestSide(box, 50, 2)).toBe('top')
    expect(nearestSide(box, 50, 39)).toBe('bottom')
    expect(nearestSide(box, 1, 20)).toBe('left')
    expect(nearestSide(box, 97, 20)).toBe('right')
  })

  it('draws the pen on the edge and on the neighbour across it', async () => {
    const editor = await open()
    const pen = { style: 'double', szEighths: 12, color: 'C00000' }
    const [a, , c] = cellPositions(editor)
    paintEdge(editor.view, a, 'right', pen)
    paintEdge(editor.view, cellPositions(editor)[2], 'top', pen)
    const rows = (editor.getJSON().content![0] as unknown as PmNode).content!
    expect(rows[0].content![0].attrs!.borders).toMatchObject({ right: pen, bottom: pen })
    expect(rows[0].content![1].attrs!.borders).toMatchObject({ left: pen })
    expect(rows[1].content![0].attrs!.borders).toMatchObject({ top: pen })
    expect(c).toBeGreaterThan(a)
    editor.destroy()
  })

  it('undoes one drag as one step, whatever cells it crossed', async () => {
    const editor = await open()
    const pen = { style: 'single', szEighths: 12, color: '0070C0' }
    const [a, b, c, d] = cellPositions(editor)
    const before = editor.state.doc
    // a drag down the left column, then along the bottom row: edges that do not touch
    const stroke = paintEdge(editor.view, a!, 'left', pen)
    paintEdge(editor.view, c!, 'left', pen, stroke)
    paintEdge(editor.view, d!, 'bottom', pen, stroke)
    expect(b).toBeDefined()
    expect(editor.state.doc.eq(before)).toBe(false)
    editor.commands.undo()
    expect(editor.state.doc.eq(before)).toBe(true)
    editor.destroy()
  })

  it('starts off with a black half-point pen', async () => {
    const editor = await open()
    expect(editor.storage.tableBorderPainter).toMatchObject({
      active: false,
      pen: { style: 'single', szEighths: 4, color: '000000' },
    })
    editor.destroy()
  })

  it('turns off when the selection leaves the table', async () => {
    const editor = await open(PARA('before') + TABLE + PARA('after'))
    const painter = editor.storage.tableBorderPainter
    const told: boolean[] = []
    painter.onChange = (active) => told.push(active)
    const [a] = cellPositions(editor)
    caretIn(editor, a!)
    switchBorderPainter(painter, editor.view, true)
    expect(editor.view.dom.classList.contains('table-border-painting')).toBe(true)
    // moving within the table keeps it on
    caretIn(editor, cellPositions(editor)[3]!)
    expect(painter.active).toBe(true)
    caretInText(editor, 'after')
    expect(painter.active).toBe(false)
    expect(told).toEqual([true, false])
    expect(editor.view.dom.classList.contains('table-border-painting')).toBe(false)
    // a later press on a cell is the editor's again (it places the caret): it paints nothing
    const before = editor.state.doc
    const cell = editor.view.dom.querySelector('td')!
    const press = new MouseEvent('mousedown', { bubbles: true, cancelable: true, button: 0 })
    // jsdom has no hit testing for the editor's own caret placement
    const doc = document as { elementFromPoint?: unknown }
    const hitTest = doc.elementFromPoint
    doc.elementFromPoint = () => null
    try {
      cell.dispatchEvent(press)
    } finally {
      doc.elementFromPoint = hitTest
    }
    expect(editor.state.doc.eq(before)).toBe(true)
    editor.destroy()
  })

  it('turns off when another document is loaded, and stays on through the reload after a save', async () => {
    const editor = await open(TABLE + PARA('after'))
    const painter = editor.storage.tableBorderPainter
    const load = (keep: boolean) => {
      const { state } = editor
      const tr = state.tr.replaceWith(0, state.doc.content.size, state.doc.content)
      tr.setSelection(TextSelection.near(tr.doc.resolve(cellPositions(editor)[0]! + 2)))
      tr.setMeta(PERM_REGIONS_LOAD, true)
      if (keep) tr.setMeta(HEADING_COLLAPSE_KEEP, true)
      editor.view.dispatch(tr)
    }
    caretIn(editor, cellPositions(editor)[0]!)
    switchBorderPainter(painter, editor.view, true)
    // the same document shown again after a save, the caret still in the table
    load(true)
    expect(painter.active).toBe(true)
    // another document, the caret in its table
    load(false)
    expect(painter.active).toBe(false)
    await Promise.resolve()
    expect(editor.view.dom.classList.contains('table-border-painting')).toBe(false)
    editor.destroy()
  })
})
