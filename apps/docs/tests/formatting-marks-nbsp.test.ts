/**
 * Formatting marks show Word's ° on non-breaking spaces (genspark-ai/genoffice#2809):
 * each U+00A0 carries a `doc-fmt-nbsp` decoration while the marks are on,
 * kept up to date as the text is edited; ordinary spaces get the · instead
 * (formatting-marks-space.test.ts).
 */
import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { formattingMarksPluginKey } from '../src/renderer/editor/formatting-marks'

const live: Editor[] = []
afterEach(() => {
  for (const editor of live.splice(0)) editor.destroy()
})

function editorWith(...lines: string[]): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: lines.map((line) => ({
        type: 'docParagraph',
        attrs: { docxIndex: null },
        content: [{ type: 'text', text: line }],
      })),
    },
  })
  live.push(editor)
  return editor
}

const setMarks = (editor: Editor, on: boolean) =>
  editor.view.dispatch(editor.state.tr.setMeta(formattingMarksPluginKey, { on, breaks: new Map() }))

/** the characters under the nbsp marks */
const marked = (editor: Editor): string[] => {
  const decos = formattingMarksPluginKey.getState(editor.state)?.decos
  return (decos?.find() ?? [])
    .filter(
      (d) =>
        (d as unknown as { type: { attrs?: { class?: string } } }).type.attrs?.class ===
        'doc-fmt-nbsp',
    )
    .map((d) => editor.state.doc.textBetween(d.from, d.to))
}

describe('non-breaking space marks', () => {
  it('appear on every non-breaking space while the marks are on, and only then', () => {
    const editor = editorWith('10\u00a0km and 5\u00a0kg', 'plain spaces only')
    expect(marked(editor)).toEqual([])
    setMarks(editor, true)
    expect(marked(editor)).toEqual(['\u00a0', '\u00a0'])
    setMarks(editor, false)
    expect(marked(editor)).toEqual([])
  })

  it('follow edits: a typed non-breaking space gets a mark, a deleted one loses it', () => {
    const editor = editorWith('Page 3', 'Mr\u00a0Smith')
    setMarks(editor, true)
    expect(marked(editor)).toHaveLength(1)
    // "Page 3" becomes "Page<nbsp>3"
    editor.view.dispatch(editor.state.tr.insertText('\u00a0', 5, 6))
    expect(marked(editor)).toHaveLength(2)
    // delete the one in "Mr<nbsp>Smith"
    const at = editor.state.doc.child(0).nodeSize + 3
    editor.view.dispatch(editor.state.tr.delete(at, at + 1))
    expect(editor.state.doc.child(1).textContent).toBe('MrSmith')
    expect(marked(editor)).toHaveLength(1)
  })
})
