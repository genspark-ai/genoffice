import { Editor } from '@tiptap/core'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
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
/** two letters of a right-to-left run, which keeps the paragraph's own direction on its line */
const rtlWords = () => ({
  type: 'text',
  text: '\u05d0\u05d1',
  marks: [{ type: 'docTextStyle', attrs: { rtl: true } }],
})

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

/** a document of these blocks with the caret at `caret` */
function openAt(content: Array<Record<string, unknown>>, caret: number): Editor {
  const made = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content } as never,
  })
  editor = made
  made.commands.setTextSelection(caret)
  return made
}

const caretOf = (made: Editor) => {
  const { selection } = made.state
  expect(selection).toBeInstanceOf(TextSelection)
  expect(selection.empty).toBe(true)
  return selection.from
}

describe('Left and Right with the caret beside a picture in the line', () => {
  // the picture stands at 3, between "ab" and "cd"
  const line = (rtl = false) => {
    const text = rtl ? rtlWords : () => words('ab')
    return [
      {
        type: 'docParagraph',
        attrs: { bidi: rtl },
        content: [text(), picture(), text()],
      },
    ]
  }

  it('take the caret to its other side in one press, with no picture selected on the way', () => {
    const made = openAt(line(), 3)
    const doc = made.state.doc
    const seen: boolean[] = []
    made.on('transaction', ({ editor: at }) =>
      seen.push(at.state.selection instanceof NodeSelection),
    )
    expect(press(made, 'ArrowRight').defaultPrevented).toBe(true)
    expect(caretOf(made)).toBe(4)
    expect(press(made, 'ArrowLeft').defaultPrevented).toBe(true)
    expect(caretOf(made)).toBe(3)
    expect(seen).toEqual([false, false])
    expect(made.state.doc.eq(doc)).toBe(true)
    expect(made.can().undo()).toBe(false)
  })

  it('go the other way in a right-to-left paragraph', () => {
    const made = openAt(line(true), 3)
    expect(press(made, 'ArrowRight').defaultPrevented).toBe(false)
    expect(caretOf(made)).toBe(3)
    expect(press(made, 'ArrowLeft').defaultPrevented).toBe(true)
    expect(caretOf(made)).toBe(4)
    expect(press(made, 'ArrowLeft').defaultPrevented).toBe(false)
    expect(press(made, 'ArrowRight').defaultPrevented).toBe(true)
    expect(caretOf(made)).toBe(3)
  })

  it('are left to the text away from a picture, with a modifier, over a selection and read-only', () => {
    const made = openAt(line(), 2)
    expect(press(made, 'ArrowRight').defaultPrevented).toBe(false)
    made.commands.setTextSelection(3)
    expect(press(made, 'ArrowLeft').defaultPrevented).toBe(false)
    for (const init of [{ shiftKey: true }, { altKey: true }, { metaKey: true }, { ctrlKey: true }])
      expect(press(made, 'ArrowRight', init).defaultPrevented).toBe(false)
    made.commands.setTextSelection({ from: 2, to: 3 })
    expect(press(made, 'ArrowRight').defaultPrevented).toBe(false)
    made.commands.setTextSelection(3)
    made.setEditable(false)
    expect(press(made, 'ArrowRight').defaultPrevented).toBe(false)
    expect(made.state.selection.from).toBe(3)
  })

  it('step over a floating picture of the line as well, and stop at a rule', () => {
    const floats = openAt(
      [{ type: 'docParagraph', content: [words('ab'), wrapped, words('cd')] }],
      3,
    )
    expect(press(floats, 'ArrowRight').defaultPrevented).toBe(true)
    expect(caretOf(floats)).toBe(4)
    floats.destroy()
    const rule = openAt(
      [{ type: 'docParagraph', content: [words('ab'), picture({ rule: true }), words('cd')] }],
      3,
    )
    expect(press(rule, 'ArrowRight').defaultPrevented).toBe(false)
    expect(caretOf(rule)).toBe(3)
  })
})

describe('Left and Right at the edge of a paragraph', () => {
  const floating = {
    ...block,
    attrs: { ...block.attrs, imageWrap: 'square-left', imageOffsetXEmu: 0, imageOffsetYEmu: 0 },
  }
  const para = (text: string) => ({ type: 'docParagraph', content: [words(text)] })
  const rtlPara = () => ({ type: 'docParagraph', attrs: { bidi: true }, content: [rtlWords()] })

  it('pass the floating pictures between two paragraphs, however many', () => {
    // "One" ends at 4; the two blocks stand at 5 and 6; "Two" starts at 8
    const made = openAt([para('One'), floating, floating, para('Two')], 4)
    expect(press(made, 'ArrowRight').defaultPrevented).toBe(true)
    expect(caretOf(made)).toBe(8)
    expect(press(made, 'ArrowLeft').defaultPrevented).toBe(true)
    expect(caretOf(made)).toBe(4)
  })

  it('pass them the other way between right-to-left paragraphs', () => {
    // the first paragraph ends at 3; the block stands at 4; the second starts at 6
    const made = openAt([rtlPara(), floating, rtlPara()], 3)
    expect(press(made, 'ArrowRight').defaultPrevented).toBe(false)
    expect(press(made, 'ArrowLeft').defaultPrevented).toBe(true)
    expect(caretOf(made)).toBe(6)
    expect(press(made, 'ArrowRight').defaultPrevented).toBe(true)
    expect(caretOf(made)).toBe(3)
  })

  it('do nothing of their own when the neighbour is no floating picture', () => {
    for (const between of [[], [block], [floating, block]]) {
      const made = openAt([para('One'), ...between, para('Two')], 4)
      expect(press(made, 'ArrowRight').defaultPrevented).toBe(false)
      expect(caretOf(made)).toBe(4)
      made.destroy()
    }
    // a floating picture with no paragraph past it
    const last = openAt([floating, para('One'), floating], 5)
    expect(press(last, 'ArrowRight').defaultPrevented).toBe(false)
    last.commands.setTextSelection(2)
    expect(press(last, 'ArrowLeft').defaultPrevented).toBe(false)
    expect(caretOf(last)).toBe(2)
    // mid-paragraph the edge is not reached
    last.commands.setTextSelection(3)
    expect(press(last, 'ArrowRight').defaultPrevented).toBe(false)
  })
})

describe('Enter on a selected picture', () => {
  const texts = (made: Editor) => {
    const out: string[] = []
    made.state.doc.forEach((node) =>
      out.push(node.textContent + (node.firstChild?.type.name === 'docInlineImage' ? '[p]' : '')),
    )
    return out
  }
  const pictures = (made: Editor) => {
    let count = 0
    made.state.doc.descendants((node) => {
      if (node.type.name === 'docInlineImage') count++
    })
    return count
  }
  const select = (made: Editor, pos: number) =>
    made.view.dispatch(made.state.tr.setSelection(NodeSelection.create(made.state.doc, pos)))
  const line = (node: Record<string, unknown>) => [
    { type: 'docParagraph', attrs: { align: 'center' }, content: [words('ab'), node, words('cd')] },
  ]

  it('takes the place of one in a line of text: the paragraph splits where it stood', () => {
    const made = openAt(line(picture()), 1)
    const before = made.state.doc
    select(made, 3)
    press(made, 'Enter')
    expect(pictures(made)).toBe(0)
    expect(texts(made)).toEqual(['ab', 'cd'])
    expect(made.state.doc.child(1).attrs.align).toBe('center')
    expect(caretOf(made)).toBe(5)
    made.commands.undo()
    expect(made.state.doc.eq(before)).toBe(true)
  })

  it('leaves a floating one, a key combination and an input method alone', () => {
    const floats = openAt(line(wrapped), 1)
    select(floats, 3)
    press(floats, 'Enter')
    expect(pictures(floats)).toBe(1)
    expect(floats.state.doc.textContent).toBe('abcd')
    floats.destroy()

    const made = openAt(line(picture()), 1)
    select(made, 3)
    for (const init of [{ metaKey: true }, { isComposing: true }]) {
      press(made, 'Enter', init)
      expect(pictures(made)).toBe(1)
    }
  })
})
