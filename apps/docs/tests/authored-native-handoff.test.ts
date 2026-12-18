import { expect, it, vi } from 'vitest'
import { AuthoredDocument, AuthoredEditor } from '../src/renderer/editor/authored-document'
import { editorExtensions } from '../src/renderer/editor/extensions'

it('mounts the current authored state with its cursor, marks, history and editor events', () => {
  const editor = new AuthoredEditor(editorExtensions)
  const source = editor.schema.nodeFromJSON({
    type: 'doc',
    content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'before' }] }],
  })
  const report = vi.fn()
  const owner = new AuthoredDocument(editor, source, report)
  const host = document.body.appendChild(document.createElement('div'))
  try {
    editor.commands.setTextSelection(4)
    editor.commands.insertContent('中文')
    editor.commands.setMark('bold')
    const before = editor.state
    const updates = vi.fn()
    editor.on('update', updates)
    editor.mountNative(host)
    expect(editor.view.state).toBe(before)
    expect(editor.state.selection.from).toBe(6)
    expect(editor.state.storedMarks?.some((mark) => mark.type.name === 'bold')).toBe(true)
    expect(host.querySelector('.ProseMirror')?.textContent).toBe('bef中文ore')
    expect(updates).not.toHaveBeenCalled()
    report.mockClear()
    expect(editor.commands.undo()).toBe(true)
    expect(editor.state.doc.eq(source)).toBe(true)
    expect(editor.commands.redo()).toBe(true)
    expect(editor.state.doc.eq(before.doc)).toBe(true)
    expect(updates).toHaveBeenCalledTimes(2)
    expect(report).not.toHaveBeenCalled()
  } finally {
    owner.destroy()
    host.remove()
  }
})
