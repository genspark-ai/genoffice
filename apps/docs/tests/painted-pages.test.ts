import { afterEach, describe, expect, it } from 'vitest'
import { Editor, type JSONContent } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { PAINTED_PAGE_CLASS, setPaintedPageSizes } from '../src/renderer/editor/painted-pages'

// a converted PDF page: its background is one picture behind the text, as
// large as the page and anchored to its corner (816x1056 px = US Letter)
const LETTER = { width: 816, height: 1056 }

const background = (attrs: Record<string, unknown> = {}): JSONContent => ({
  type: 'docProtected',
  attrs: {
    label: 'Picture',
    imageWrap: 'behind',
    imageRelH: 'page',
    imageRelV: 'page',
    imageOffsetXEmu: 0,
    imageOffsetYEmu: 0,
    imageWidthPx: 816,
    imageHeightPx: 1056,
    ...attrs,
  },
})

const para = (text: string, pageBreakBefore = false): JSONContent => ({
  type: 'docParagraph',
  attrs: { pageBreakBefore },
  content: [{ type: 'text', text }],
})

const liveEditors: Editor[] = []

function makeEditor(content: JSONContent[]): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content },
  })
  liveEditors.push(editor)
  return editor
}

afterEach(() => {
  for (const editor of liveEditors.splice(0)) editor.destroy()
})

/** the text of every top-level block, starred when it is marked painted */
const marked = (editor: Editor): string[] =>
  Array.from(editor.view.dom.children).map(
    (el) =>
      `${el.classList.contains(PAINTED_PAGE_CLASS) ? '*' : ''}${el.classList.contains('doc-protected') || el.querySelector('.doc-protected') ? '[pic]' : el.textContent?.trim()}`,
  )

describe('painted pages', () => {
  it('marks every block of a page whose background picture covers it, up to the next page', () => {
    const editor = makeEditor([
      background(),
      para('Director,'),
      para('Operational Test & Evaluation'),
      para('Contents', true),
      para('plain page'),
    ])
    setPaintedPageSizes(editor, [LETTER])
    expect(marked(editor)).toEqual([
      '*[pic]',
      '*Director,',
      '*Operational Test & Evaluation',
      'Contents',
      'plain page',
    ])
  })

  it('stays as it was until the page sizes are known, and follows edits', () => {
    const editor = makeEditor([background(), para('cover')])
    expect(marked(editor)).toEqual(['[pic]', 'cover'])
    setPaintedPageSizes(editor, [LETTER])
    expect(marked(editor)).toEqual(['*[pic]', '*cover'])
    editor.commands.insertContentAt(editor.state.doc.content.size, para('added'))
    expect(marked(editor)).toEqual(['*[pic]', '*cover', '*added'])
  })

  it('leaves pictures that do not paint the page alone', () => {
    const cases = [
      background({ imageWrap: 'front' }), // over the text: a card, not the paper
      background({ imageWidthPx: 400 }), // half the page
      background({ imageRelV: 'paragraph' }), // flows with the text
      background({ imageOffsetYEmu: 300 * 9525 }), // starts far down the page
    ]
    for (const pic of cases) {
      const editor = makeEditor([pic, para('text')])
      setPaintedPageSizes(editor, [LETTER])
      expect(marked(editor)).toEqual(['[pic]', 'text'])
    }
  })

  it('judges the picture against the page sizes the document uses', () => {
    const editor = makeEditor([background(), para('cover')])
    setPaintedPageSizes(editor, [{ width: 1123, height: 1587 }]) // A3: 816x1056 covers half
    expect(marked(editor)).toEqual(['[pic]', 'cover'])
    setPaintedPageSizes(editor, [{ width: 1123, height: 1587 }, LETTER])
    expect(marked(editor)).toEqual(['*[pic]', '*cover'])
  })
})
