/** A key acts on a selection that the browser has not reported yet. */
import { afterEach, describe, expect, it } from 'vitest'
import { Editor, type AnyExtension } from '@tiptap/core'
import { editorExtensions, textboxSubExtensions } from '../src/renderer/editor/extensions'
import { hfSubExtensions } from '../src/renderer/editor/hf-editor'

let editor: Editor
let host: HTMLElement

function open(extensions: AnyExtension[] = editorExtensions): void {
  host = document.createElement('div')
  document.body.appendChild(host)
  editor = new Editor({
    element: host,
    extensions,
    content: {
      type: 'doc',
      content: ['first', 'second', 'third'].map((text) => ({
        type: 'docParagraph',
        content: [{ type: 'text', text }],
      })),
    },
  })
  editor.view.focus()
}

afterEach(() => {
  editor.destroy()
  host.remove()
})

const texts = (): string[] => {
  const out: string[] = []
  editor.state.doc.forEach((node) => out.push(node.textContent))
  return out
}

/** What a click does before `selectionchange` is dispatched. */
function clickInto(paragraph: number, offset: number): void {
  const block = editor.view.dom.children[paragraph]!
  const text = document.createTreeWalker(block, NodeFilter.SHOW_TEXT).nextNode()
  document.getSelection()!.collapse(text, offset)
}

const press = (key: string, keyCode: number, init: KeyboardEventInit = {}): boolean =>
  editor.view.dom.dispatchEvent(
    new KeyboardEvent('keydown', { key, keyCode, bubbles: true, cancelable: true, ...init }),
  )

describe('a key right after a click', () => {
  it.each([
    ['the document', editorExtensions],
    ['a text box', textboxSubExtensions],
    ['a header', hfSubExtensions],
  ])('splits the paragraph that was clicked in %s', (_where, extensions) => {
    open(extensions)
    editor.commands.setTextSelection(1 + 'first'.length)
    clickInto(2, 2)
    press('Enter', 13)
    expect(texts()).toEqual(['first', 'second', 'th', 'ird'])
  })

  it('does not delete the text that was selected before', () => {
    open()
    editor.commands.setTextSelection({ from: 1, to: 1 + 'first'.length })
    clickInto(2, 2)
    press('Delete', 46)
    expect(texts()[0]).toBe('first')
  })

  it('leaves a composition alone', () => {
    open()
    editor.commands.setTextSelection(3)
    clickInto(2, 2)
    press('a', 229, { isComposing: true })
    expect(editor.state.selection.head).toBe(3)
  })
})
