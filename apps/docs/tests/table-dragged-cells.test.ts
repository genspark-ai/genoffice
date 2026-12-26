import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { TextSelection, type EditorState } from '@tiptap/pm/state'
import { CellSelection, mergeCells } from '@tiptap/pm/tables'
import { buildBlankDocx, parseDocx } from '@genoffice/docx-engine'
import { insertTableAt } from '../src/renderer/components/ribbon-tabs'
import {
  blocksToPmDoc,
  pmDocToSavePlan,
  type PmNode as JsonNode,
} from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { dragSelection } from '../src/renderer/editor/cross-cell-drag'
import { draggedCellsSelection, enterSelectedTable } from '../src/renderer/editor/table-ops'

async function openWithGrid() {
  const parsed = await parseDocx(await buildBlankDocx())
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  insertTableAt(editor, 3, 3)
  return { editor, parsed }
}

/** the position inside each cell's first paragraph, in reading order */
const cellCarets = (editor: Editor) => {
  const out: number[] = []
  editor.state.doc.descendants((n, pos) => {
    if (n.type.name === 'docTableCell') out.push(pos + 2)
  })
  return out
}

/** the state after a drag from inside one cell's text to inside another's */
const dragText = (editor: Editor, from: number, to: number): EditorState => {
  const carets = cellCarets(editor)
  return editor.state.apply(
    editor.state.tr.setSelection(
      TextSelection.create(editor.state.doc, carets[from] + 1, carets[to] + 2),
    ),
  )
}

const spans = (doc: PmNode) => {
  const out: Array<[number, number]> = []
  doc.descendants((n) => {
    if (n.type.name === 'docTableCell') out.push([n.attrs.rowspan, n.attrs.colspan])
  })
  return out
}

describe('a text selection running across table cells', () => {
  it('over empty cells is the block of cells itself, whichever way it was dragged', async () => {
    const { editor } = await openWithGrid()
    const { doc } = editor.state
    const carets = cellCarets(editor)
    const down = dragSelection(doc, carets[0], carets[6]) as CellSelection
    expect(down).toBeInstanceOf(CellSelection)
    expect(down.isColSelection()).toBe(true)
    expect(down.ranges).toHaveLength(3)
    expect((dragSelection(doc, carets[8], carets[4]) as CellSelection).ranges).toHaveLength(4)
    expect(dragSelection(doc, carets[0], doc.content.size - 1)).toBeInstanceOf(TextSelection)
  })

  it('ending at the start of a later paragraph of a cell stops at the end of the one before', async () => {
    const { editor } = await openWithGrid()
    for (const at of cellCarets(editor).reverse()) editor.commands.insertContentAt(at, 'word')
    const last = cellCarets(editor)[6]
    editor.view.dispatch(editor.state.tr.split(last + 4))
    const carets = cellCarets(editor)
    const second = carets[6] + 6
    expect(editor.state.doc.resolve(second).parentOffset).toBe(0)
    const sel = dragSelection(editor.state.doc, carets[0] + 1, second)
    expect(sel).toBeInstanceOf(TextSelection)
    expect([sel.from, sel.to]).toEqual([carets[0] + 1, carets[6] + 4])
    const back = dragSelection(editor.state.doc, second, carets[0] + 1)
    expect([back.from, back.to]).toEqual([carets[0] + 1, carets[6] + 4])
    // the range holds as the editor's selection: the table plugin does not pull it back
    const state = editor.state.apply(editor.state.tr.setSelection(sel))
    expect([state.selection.from, state.selection.to]).toEqual([sel.from, sel.to])
  })

  it('ending after an empty paragraph of a cell is the cells: no text end holds there', async () => {
    const { editor } = await openWithGrid()
    const last = cellCarets(editor)[6]
    editor.view.dispatch(editor.state.tr.split(last))
    const carets = cellCarets(editor)
    const sel = dragSelection(editor.state.doc, carets[0], carets[6] + 2)
    expect(sel).toBeInstanceOf(CellSelection)
    expect((sel as CellSelection).ranges).toHaveLength(3)
  })

  it('ending inside text stays a text selection that reads as the cells between its ends', async () => {
    const { editor } = await openWithGrid()
    for (const at of cellCarets(editor).reverse()) editor.commands.insertContentAt(at, 'word')
    const carets = cellCarets(editor)
    const { doc } = editor.state
    expect(dragSelection(doc, carets[0] + 1, carets[6] + 2)).toBeInstanceOf(TextSelection)
    expect(dragSelection(doc, carets[0] + 1, carets[6])).toBeInstanceOf(CellSelection)
    const state = editor.state.apply(
      editor.state.tr.setSelection(
        TextSelection.create(editor.state.doc, carets[0] + 1, carets[6] + 2),
      ),
    )
    expect(state.selection).toBeInstanceOf(TextSelection)
    const cells = draggedCellsSelection(state)!
    expect(cells.isColSelection()).toBe(true)
    expect(cells.ranges).toHaveLength(3)
  })

  it('is no block of cells as a caret, inside one cell, or when it starts outside the table', async () => {
    const { editor } = await openWithGrid()
    const [first] = cellCarets(editor)
    const select = (doc: PmNode, anchor: number, head = anchor) =>
      editor.state.apply(editor.state.tr.setSelection(TextSelection.create(doc, anchor, head)))
    expect(draggedCellsSelection(select(editor.state.doc, first))).toBeNull()
    expect(
      draggedCellsSelection(select(editor.state.doc, first, editor.state.doc.content.size - 1)),
    ).toBeNull()
    editor.commands.insertContentAt(first, 'word')
    expect(draggedCellsSelection(select(editor.state.doc, first, first + 4))).toBeNull()
  })

  it('merges the first column, which saves as one vertical merge', async () => {
    const { editor, parsed } = await openWithGrid()
    for (const at of cellCarets(editor).reverse()) editor.commands.insertContentAt(at, 'word')
    const dragged = dragText(editor, 0, 6)
    expect(mergeCells(dragged)).toBe(false)
    let entered = dragged
    expect(enterSelectedTable(dragged, (tr) => (entered = dragged.apply(tr)))).toBe(true)
    expect(entered.selection).toBeInstanceOf(CellSelection)
    let merged = entered
    expect(mergeCells(entered, (tr) => (merged = entered.apply(tr)))).toBe(true)
    expect(spans(merged.doc)).toEqual([[3, 1], ...Array(6).fill([1, 1])])

    const plan = pmDocToSavePlan(merged.doc.toJSON() as JsonNode, parsed.blocks)
    const table = plan.saveBlocks.find((b) => b.kind === 'xml' && b.xml.includes('<w:tbl>'))
    const xml = table?.kind === 'xml' ? table.xml : ''
    const rows = xml.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) ?? []
    expect(rows.map((row) => (row.match(/<w:tc>/g) ?? []).length)).toEqual([3, 3, 3])
    expect(rows.map((row) => /<w:vMerge( w:val="restart")?\/>/.exec(row)?.[0])).toEqual([
      '<w:vMerge w:val="restart"/>',
      '<w:vMerge/>',
      '<w:vMerge/>',
    ])
  })
})
