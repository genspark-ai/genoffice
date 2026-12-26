import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { afterEach, describe, expect, it } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'

const PIXEL =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

const picture = (attrs: Record<string, unknown> = {}) => ({
  type: 'docInlineImage',
  attrs: { dataUrl: PIXEL, widthPx: 120, heightPx: 80, ...attrs },
})
const wrapped = picture({ wrap: 'square-left', offsetXEmu: 95250, offsetYEmu: 0 })
const block = {
  type: 'docProtected',
  attrs: { blockType: 'image', imageDataUrl: PIXEL, imageWidthPx: 120, imageHeightPx: 80 },
}
const words = (text: string) => ({ type: 'text', text })

let editor: Editor | null = null
afterEach(() => {
  editor?.destroy()
  editor = null
})

/** a document with the picture in it, selected */
function open(node: Record<string, unknown>): Editor {
  const inText = node.type === 'docInlineImage'
  const doc = {
    type: 'doc',
    content: [
      { type: 'docParagraph', content: [words('Before. '), ...(inText ? [node] : [])] },
      ...(inText ? [] : [node]),
      { type: 'docParagraph', content: [words('After.')] },
    ],
  }
  const made = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: doc as never,
  })
  editor = made
  let at = -1
  made.state.doc.descendants((n, pos) => {
    if (n.type.name === node.type) at = pos
  })
  made.view.dispatch(made.state.tr.setSelection(NodeSelection.create(made.state.doc, at)))
  return made
}

const press = (made: Editor, key: string, init: KeyboardEventInit = {}): KeyboardEvent => {
  const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...init })
  made.view.dom.dispatchEvent(event)
  return event
}

describe('Tab on a selected picture', () => {
  it.each([
    ['in a line of text', picture()],
    ['wrapped by text', wrapped],
    ['in a paragraph of its own', block],
  ])('does nothing: a picture %s', (_, node) => {
    const made = open(node)
    const before = made.state
    for (const init of [{}, { shiftKey: true }, { altKey: true }, { ctrlKey: true }])
      expect(press(made, 'Tab', init).defaultPrevented).toBe(true)
    expect(made.state.doc.eq(before.doc)).toBe(true)
    expect(made.state.selection.eq(before.selection)).toBe(true)
  })

  it('is left to the text when no picture is selected', () => {
    const made = open(wrapped)
    made.commands.setTextSelection(3)
    press(made, 'Tab')
    expect(made.state.doc.textContent).toContain('\t')
  })
})

describe('Escape during a drag of a picture', () => {
  const at = (type: string, x: number, y: number) =>
    new MouseEvent(type, { bubbles: true, cancelable: true, button: 0, clientX: x, clientY: y })

  it('puts a dragged picture back, selected, without an undo step', () => {
    const doc = document as unknown as Record<string, unknown>
    doc.caretRangeFromPoint ??= () => null
    doc.elementsFromPoint ??= () => []
    const made = open(wrapped)
    const before = made.state
    const img = made.view.nodeDOM(before.selection.from) as HTMLImageElement
    const style = img.getAttribute('style')
    img.dispatchEvent(at('mousedown', 100, 100))
    window.dispatchEvent(at('mousemove', 160, 140))
    expect(img.getAttribute('style')).not.toBe(style)
    const event = new KeyboardEvent('keydown', { key: 'Escape', cancelable: true })
    window.dispatchEvent(event)
    expect(event.defaultPrevented).toBe(true)
    // let go after the drag was given up: nothing is left to drop
    window.dispatchEvent(at('mousemove', 180, 150))
    window.dispatchEvent(at('mouseup', 180, 150))
    expect(img.style.transform).toBe('')
    expect(made.state.doc.eq(before.doc)).toBe(true)
    expect(made.state.selection.eq(before.selection)).toBe(true)
    expect(made.can().undo()).toBe(false)
  })
})

describe('the arrow keys on a selected picture', () => {
  const at = (made: Editor) => {
    const { attrs } = (made.state.selection as NodeSelection).node
    return [attrs.offsetXEmu ?? attrs.imageOffsetXEmu, attrs.offsetYEmu ?? attrs.imageOffsetYEmu]
  }
  const floating = {
    ...block,
    attrs: { ...block.attrs, imageWrap: 'front', imageOffsetXEmu: 95250, imageOffsetYEmu: 0 },
  }

  it.each([
    ['wrapped by text', wrapped],
    ['over the text', floating],
  ])('move it by a pixel: a picture %s', (_, node) => {
    const made = open(node)
    expect(press(made, 'ArrowRight').defaultPrevented).toBe(true)
    expect(at(made)).toEqual([95250 + 9525, 0])
    press(made, 'ArrowDown')
    press(made, 'ArrowLeft')
    expect(at(made)).toEqual([95250, 9525])
  })

  it('a key held down is one undo step, each press is its own', () => {
    const made = open(wrapped)
    press(made, 'ArrowRight')
    press(made, 'ArrowRight')
    for (let i = 0; i < 5; i++) press(made, 'ArrowRight', { repeat: true })
    expect(at(made)).toEqual([95250 + 7 * 9525, 0])
    made.commands.undo()
    expect(at(made)).toEqual([95250 + 9525, 0])
    made.commands.undo()
    expect(at(made)).toEqual([95250, 0])
  })

  it('leave a picture in a line of text, one that cannot be edited, and Shift alone', () => {
    const inline = open(picture())
    const doc = inline.state.doc
    press(inline, 'ArrowRight')
    expect(inline.state.doc.eq(doc)).toBe(true)
    inline.destroy()
    const made = open(wrapped)
    press(made, 'ArrowRight', { shiftKey: true })
    made.setEditable(false)
    press(made, 'ArrowRight')
    expect(at(made)).toEqual([95250, 0])
  })
})
