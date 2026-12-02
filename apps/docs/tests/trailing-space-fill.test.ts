/**
 * Word paints no run shading or highlight on the spaces that end a line
 * (probe 2026-11-26).
 */
import { describe, expect, it } from 'vitest'
import { Editor, type JSONContent } from '@tiptap/core'
import { type Decoration, DecorationSet } from '@tiptap/pm/view'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { editorExtensions } from '../src/renderer/editor/extensions'

const shaded = (
  text: string,
  attrs: Record<string, unknown> = { shading: 'C6C6C6' },
): JSONContent => ({
  type: 'text',
  text,
  marks: [{ type: 'docTextStyle', attrs }],
})
const plain = (text: string): JSONContent => ({ type: 'text', text })
const BR: JSONContent = { type: 'hardBreak' }

function render(...paras: JSONContent[][]): { ps: HTMLElement[]; editor: Editor } {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: paras.map((content, i) => ({
        type: 'docParagraph',
        attrs: { docxIndex: i },
        content,
      })),
    },
  })
  return { ps: Array.from(editor.view.dom.querySelectorAll('p')) as HTMLElement[], editor }
}

const markedBR = (attrs: Record<string, unknown> = { shading: 'C6C6C6' }): JSONContent => ({
  type: 'hardBreak',
  marks: [{ type: 'docTextStyle', attrs }],
})

const decoClass = (d: Decoration): unknown =>
  (d as unknown as { type: { attrs?: { class?: string } } }).type.attrs?.class

const tagged = (p: HTMLElement) => p.querySelectorAll('.doc-trail-space').length

/** the stylesheet rule applied by hand: a run span holding a tagged space paints nothing */
function fillBehind(p: HTMLElement, text: string): string {
  const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
  let node = walker.nextNode()
  while (node && node.textContent !== text) node = walker.nextNode()
  for (let el = node?.parentElement; el && el !== p; el = el.parentElement) {
    const cleared = el.matches('span[data-doc-style]') && el.querySelector('.doc-trail-space')
    if (!cleared && el.style.backgroundColor) return el.style.backgroundColor
  }
  return ''
}

describe('run fill on the spaces that end a line', () => {
  it('tags a filled space run at the paragraph end, before a break and alone in the paragraph', () => {
    const { ps, editor } = render(
      [plain('Hello'), shaded(' ')],
      [plain('Hello'), shaded(' '), BR, plain('next')],
      [shaded(' ')],
      [plain('Hello'), shaded(' ', { highlight: 'yellow' })],
      [plain('Hello'), shaded(' '), plain(' ')],
    )
    expect(ps.map(tagged)).toEqual([1, 1, 1, 1, 1])
    const span = ps[0].querySelector('.doc-trail-space')!.closest('span[data-doc-style]')
    expect((span as HTMLElement).style.backgroundColor).not.toBe('')
    editor.destroy()
  })

  it('leaves a space between words, a filled word and an unfilled space alone', () => {
    const { ps, editor } = render(
      [plain('Hello'), shaded(' '), plain('world')],
      [plain('Hello '), shaded('abc')],
      [plain('Hello'), plain(' ')],
      [shaded('abc', { shading: 'C6C6C6', bold: true }), shaded(' ')],
    )
    expect(ps.slice(0, 3).map(tagged)).toEqual([0, 0, 0])
    // one text node: the word keeps its fill, so the span stays painted
    expect(ps[3].querySelector('.doc-trail-space')).toBeNull()
    editor.destroy()
  })

  it('keeps the fill of the text that shares a run span with the space across a marked break', () => {
    const { ps, editor } = render(
      [shaded('abc'), markedBR(), shaded(' ')],
      [plain('Hello'), shaded(' '), markedBR(), shaded('next')],
      [shaded('abc'), { ...shaded(' '), marks: [...shaded(' ').marks!, { type: 'bold' }] }],
      [
        shaded('abc', { highlight: 'yellow' }),
        markedBR({ highlight: 'yellow' }),
        shaded(' ', { highlight: 'yellow' }),
      ],
    )
    expect(ps.map(tagged)).toEqual([1, 1, 1, 1])
    expect(fillBehind(ps[0], 'abc')).toBe('rgb(198, 198, 198)')
    expect(fillBehind(ps[1], 'next')).toBe('rgb(198, 198, 198)')
    expect(fillBehind(ps[2], 'abc')).toBe('rgb(198, 198, 198)')
    expect(fillBehind(ps[3], 'abc')).not.toBe('')
    expect(ps.map((p) => fillBehind(p, ' '))).toEqual(['', '', '', ''])
    editor.destroy()
  })

  it('repaints a sibling once when several line-end spaces share its run span', () => {
    const { ps, editor } = render(
      [shaded('abc'), markedBR(), shaded(' '), markedBR(), shaded(' ')],
      [shaded(' '), markedBR(), shaded('abc'), markedBR(), shaded(' '), markedBR(), shaded(' ')],
    )
    expect(ps.map(tagged)).toEqual([2, 3])
    // the view folds equal decorations into one span, so count them in the plugin state
    const set = editor.state.plugins
      .map((p) => p.getState(editor.state) as unknown)
      .filter((v): v is DecorationSet => v instanceof DecorationSet)
      .find((v) => v.find().some((d) => decoClass(d) === 'doc-trail-space'))!
    expect(set.find().filter((d) => decoClass(d) === 'doc-run-fill')).toHaveLength(2)
    expect(ps.map((p) => fillBehind(p, 'abc'))).toEqual([
      'rgb(198, 198, 198)',
      'rgb(198, 198, 198)',
    ])
    editor.destroy()
  })

  it('drops the tag once text is typed after the space', () => {
    const { ps, editor } = render([plain('Hello'), shaded(' ')])
    expect(tagged(ps[0])).toBe(1)
    editor.commands.insertContentAt(editor.state.doc.content.size - 1, 'x')
    expect(tagged(editor.view.dom.querySelector('p') as HTMLElement)).toBe(0)
    editor.destroy()
  })

  it('the stylesheet clears the fill of the tagged run only', () => {
    const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')
    expect(css).toMatch(
      /\.doc-page span\[data-doc-style\]:has\(\.doc-trail-space\) \{\s*background-color: transparent !important;/,
    )
  })
})
