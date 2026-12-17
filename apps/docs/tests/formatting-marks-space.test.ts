/**
 * Formatting marks show Word's · on ordinary spaces (genspark-ai/genoffice#2809):
 * each U+0020 carries a `doc-fmt-space` decoration while the marks are on.
 * Typing redoes the marks of the edited paragraph only, and the result is the
 * same set a full rebuild gives.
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
        content: line ? [{ type: 'text', text: line }] : [],
      })),
    },
  })
  live.push(editor)
  return editor
}

const setMarks = (editor: Editor, on: boolean) =>
  editor.view.dispatch(editor.state.tr.setMeta(formattingMarksPluginKey, { on, breaks: new Map() }))

type Deco = { from: number; to: number; type: { attrs?: { class?: string } } }
const decos = (editor: Editor): Deco[] =>
  (formattingMarksPluginKey.getState(editor.state)?.decos.find() ?? []) as unknown as Deco[]

/** [position, class] of every space and non-breaking space mark, in document order */
const charMarks = (editor: Editor): Array<[number, string]> =>
  decos(editor)
    .filter((d) => /^doc-fmt-(space|nbsp)$/.test(d.type.attrs?.class ?? ''))
    .map((d): [number, string] => [d.from, d.type.attrs?.class ?? ''])
    .sort((a, b) => a[0] - b[0])

/** what a full rebuild of the current document gives */
const rebuilt = (editor: Editor): Array<[number, string]> => {
  setMarks(editor, true)
  return charMarks(editor)
}

const spaces = (editor: Editor) =>
  charMarks(editor)
    .filter(([, cls]) => cls === 'doc-fmt-space')
    .map(([pos]) => editor.state.doc.textBetween(pos, pos + 1))

describe('space marks', () => {
  it('appear on every ordinary space while the marks are on, and only then', () => {
    const editor = editorWith('one two  three', 'none', '10\u00a0km away')
    expect(charMarks(editor)).toEqual([])
    setMarks(editor, true)
    expect(spaces(editor)).toEqual([' ', ' ', ' ', ' '])
    // the non-breaking space keeps its own mark, not a dot
    expect(charMarks(editor).filter(([, cls]) => cls === 'doc-fmt-nbsp')).toHaveLength(1)
    setMarks(editor, false)
    expect(charMarks(editor)).toEqual([])
  })

  it('follow typing and deleting, matching a full rebuild', () => {
    const editor = editorWith('alpha beta', 'gamma', 'delta epsilon zeta')
    setMarks(editor, true)
    expect(spaces(editor)).toHaveLength(3)
    // type a space in "gamma", then two more words
    const inGamma = editor.state.doc.child(0).nodeSize + 3
    editor.view.dispatch(editor.state.tr.insertText(' ', inGamma))
    editor.view.dispatch(editor.state.tr.insertText('x y', inGamma + 1))
    expect(editor.state.doc.child(1).textContent).toBe('ga x ymma')
    expect(spaces(editor)).toHaveLength(5)
    // delete the space in "alpha beta"
    editor.view.dispatch(editor.state.tr.delete(6, 7))
    expect(editor.state.doc.child(0).textContent).toBe('alphabeta')
    expect(spaces(editor)).toHaveLength(4)
    const incremental = charMarks(editor)
    expect(incremental).toEqual(rebuilt(editor))
  })

  it('keep the other paragraphs’ marks as they were when one paragraph is edited', () => {
    const editor = editorWith('first line here', 'second', 'third line here')
    setMarks(editor, true)
    const before = decos(editor).filter((d) => d.from > editor.state.doc.child(0).nodeSize)
    const at = editor.state.doc.child(0).nodeSize + 2
    editor.view.dispatch(editor.state.tr.insertText('e c', at))
    const after = decos(editor)
    // the third paragraph's decorations are the same objects, moved by the edit
    const third = editor.state.doc.child(0).nodeSize + editor.state.doc.child(1).nodeSize
    const untouched = after.filter((d) => d.from > third)
    expect(untouched).toHaveLength(2)
    expect(untouched.every((d) => before.some((b) => b.type === d.type))).toBe(true)
    expect(charMarks(editor)).toEqual(rebuilt(editor))
  })

  it('follow a paste across paragraphs and an empty paragraph', () => {
    const editor = editorWith('a b', '', 'c d')
    setMarks(editor, true)
    editor.view.dispatch(editor.state.tr.insertText('new words here', 5))
    expect(editor.state.doc.child(1).textContent).toBe('new words here')
    expect(spaces(editor)).toHaveLength(4)
    expect(charMarks(editor)).toEqual(rebuilt(editor))
  })
})
