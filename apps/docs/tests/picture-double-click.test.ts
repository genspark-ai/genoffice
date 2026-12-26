import { Editor } from '@tiptap/core'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  doubleClickedPicture,
  watchDoubleClickOnAskButton,
} from '../src/renderer/editor/picture-double-click'

const PNG =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

function open(attrs: Record<string, unknown>) {
  const editor = new Editor({
    element: document.body.appendChild(document.createElement('div')),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        { type: 'docProtected', attrs },
        { type: 'docParagraph', content: [{ type: 'text', text: 'After' }] },
      ],
    } as never,
  })
  editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 0)))
  const dom = editor.view.nodeDOM(0) as HTMLElement
  const shown = dom.querySelector<HTMLElement>('.doc-img-wrap') ?? dom
  shown.getBoundingClientRect = () => new DOMRect(100, 100, 200, 150)
  return { editor, shown }
}

const picture = { blockType: 'image', imageDataUrl: PNG, imageWidthPx: 200, imageHeightPx: 150 }
const at = (target: Element, clientX = 150, clientY = 150) => ({ target, clientX, clientY })

afterEach(() => {
  document.body.className = ''
  document.body.replaceChildren()
})

describe('double-click on a picture', () => {
  it('is one on the selected picture, inside it', () => {
    const { editor, shown } = open(picture)
    expect(doubleClickedPicture(editor, null, at(shown))).toBe(true)
    // the empty rest of its line
    expect(doubleClickedPicture(editor, null, at(shown, 400))).toBe(false)
    // a header picture is not in this editor
    expect(doubleClickedPicture(editor, null, at(document.body))).toBe(false)
  })

  it('is none on text, a chart, a read-only document or while cropping', () => {
    const { editor, shown } = open(picture)
    document.body.className = 'docs-crop-active'
    expect(doubleClickedPicture(editor, null, at(shown))).toBe(false)
    document.body.className = ''
    editor.setEditable(false)
    expect(doubleClickedPicture(editor, null, at(shown))).toBe(false)
    editor.setEditable(true)
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 3)))
    expect(doubleClickedPicture(editor, null, at(shown))).toBe(false)

    const chart = open({ blockType: 'chart', label: 'Chart' })
    expect(doubleClickedPicture(chart.editor, null, at(chart.shown))).toBe(false)
  })

  it('counts a second press on the Ask AI button that came up under the pointer', () => {
    const { editor } = open(picture)
    const button = document.body.appendChild(document.createElement('button'))
    button.className = 'ai-ask-trigger'
    const pressed = vi.fn()
    button.addEventListener('click', pressed)
    const show = vi.fn()
    const stop = watchDoubleClickOnAskButton(editor, show)
    const click = (detail: number) =>
      button.dispatchEvent(
        new MouseEvent('click', { bubbles: true, detail, clientX: 250, clientY: 230 }),
      )
    click(1)
    expect([pressed.mock.calls.length, show.mock.calls.length]).toEqual([1, 0])
    click(2)
    expect([pressed.mock.calls.length, show.mock.calls.length]).toEqual([1, 1])
    stop()
  })
})
