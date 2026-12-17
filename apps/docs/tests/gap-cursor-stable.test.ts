// @vitest-environment jsdom
import { Editor } from '@tiptap/core'
import { GapCursor } from '@tiptap/pm/gapcursor'
import { TextSelection } from '@tiptap/pm/state'
import { columnResizingPluginKey } from '@tiptap/pm/tables'
import { parseDocx } from '@genoffice/docx-engine'
import { afterEach, describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

const TABLE =
  '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
  '<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
  '<w:p><w:r><w:t>after</w:t></w:r></w:p>'

const live: Editor[] = []

afterEach(() => {
  for (const editor of live.splice(0)) editor.destroy()
  document.body.innerHTML = ''
})

async function openAtGap(): Promise<Editor> {
  const parsed = await parseDocx(await buildDocx({ bodyXml: TABLE }))
  const element = document.createElement('div')
  document.body.appendChild(element)
  const editor = new Editor({
    element,
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  live.push(editor)
  const { view } = editor
  view.dispatch(view.state.tr.setSelection(new GapCursor(view.state.doc.resolve(0))))
  return editor
}

const caret = (editor: Editor) => editor.view.dom.querySelector('.ProseMirror-gapcursor')

describe('gap cursor', () => {
  it('stays the same element through updates that leave it where it is', async () => {
    const editor = await openAtGap()
    const { view } = editor
    const first = caret(editor)
    expect(first).not.toBeNull()
    expect(first!.parentElement).toBe(view.dom)
    // a hovered column border, then an edit after the caret
    view.dispatch(view.state.tr.setMeta(columnResizingPluginKey, { setHandle: 2 }))
    view.dispatch(view.state.tr.setMeta(columnResizingPluginKey, { setHandle: -1 }))
    view.dispatch(view.state.tr.insertText('x', view.state.doc.content.size - 1))
    expect(caret(editor)).toBe(first)
    expect(view.dom.querySelectorAll('.ProseMirror-gapcursor')).toHaveLength(1)
  })

  it('goes away with the gap selection', async () => {
    const editor = await openAtGap()
    const { view } = editor
    const end = view.state.doc.content.size - 1
    view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, end)))
    expect(caret(editor)).toBeNull()
  })
})
