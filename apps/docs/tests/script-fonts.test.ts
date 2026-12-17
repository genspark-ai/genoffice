import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import type { Decoration, DecorationSet } from '@tiptap/pm/view'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { eastAsianSegments, scriptFontHtml } from '../src/renderer/editor/script-fonts'

const editors: Editor[] = []
afterEach(() => editors.splice(0).forEach((e) => e.destroy()))

const para = (text: string) => ({
  type: 'docParagraph',
  attrs: { docxIndex: null },
  content: text ? [{ type: 'text', text }] : [],
})

function open(paragraphs: string[]): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content: paragraphs.map(para) },
  })
  editors.push(editor)
  return editor
}

const decorated = (editor: Editor) =>
  [...editor.view.dom.querySelectorAll('.doc-east-asian-font')].map((el) => el.textContent)

describe('ScriptFonts decorations', () => {
  it('wraps only the East Asian runs', () => {
    const editor = open(['Report \u62a5\u544a 2026', 'plain', '\u4e2d\u6587'])
    expect(decorated(editor)).toEqual(['\u62a5\u544a', '\u4e2d\u6587'])
  })

  // Word probe 2026-10-22: under balanceSingleByteDoubleByteWidth halfwidth kana
  // take the single-byte grid delta, so they must not share the full-width span
  it('splits halfwidth kana off the full-width runs', () => {
    const editor = open(['\u30ab\u30bf\uff76\uff85\u6f22 x'])
    const spans = [...editor.view.dom.querySelectorAll('.doc-east-asian-font')]
    expect(
      spans.map((el) => [el.textContent, el.classList.contains('doc-east-asian-halfwidth')]),
    ).toEqual([
      ['\u30ab\u30bf', false],
      ['\uff76\uff85', true],
      ['\u6f22', false],
    ])
    expect(eastAsianSegments('a\uff76\u3002\uffa1b')).toEqual([
      { index: 1, text: '\uff76' },
      { index: 2, text: '\u3002' },
      { index: 3, text: '\uffa1' },
    ])
  })

  it('tracks an edit in one block without losing the others', () => {
    const editor = open(['a \u7532 b', 'x', 'c \u4e59 d'])
    // typing into the middle block: earlier ranges map through, later ones too
    editor.commands.insertContentAt(editor.state.doc.child(0).nodeSize + 2, '\u4e19')
    expect(decorated(editor)).toEqual(['\u7532', '\u4e19', '\u4e59'])
    // removing the character drops its decoration again
    const pos = editor.state.doc.child(0).nodeSize + 2
    editor.commands.deleteRange({ from: pos, to: pos + 1 })
    expect(decorated(editor)).toEqual(['\u7532', '\u4e59'])
  })

  it('matches a full rebuild after many-block edits', () => {
    const editor = open(Array.from({ length: 6 }, (_, i) => `p${i} \u6587`))
    editor.commands.selectAll()
    editor.commands.insertContent('\u65b0 new')
    expect(decorated(editor)).toEqual(['\u65b0'])
  })
})

describe('ScriptFonts and IME composition', () => {
  const textNodes = (dom: Node): string[] => {
    const walker = document.createTreeWalker(dom, NodeFilter.SHOW_TEXT)
    const out: string[] = []
    for (let n = walker.nextNode(); n; n = walker.nextNode()) out.push((n as Text).data)
    return out
  }

  const startComposition = (editor: Editor) => {
    const view = editor.view
    view.dom.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }))
    return view
  }

  // The decoration spans wrap every East Asian run, so the pinyin a CJK
  // IME keeps in the DOM splits the run in two. Rebuilding the decorations
  // while the composition runs rewrites the text node the composition lives
  // in: Chrome drops the selection with it, the composition is cancelled and
  // the caret lands past the next bracket.
  it('keeps the composing text node intact while a composition runs', () => {
    const editor = open(['\uff08\u770b\u5404\u79cd\u6587\u4ef6\uff09'])
    const caret = 1 + '\uff08\u770b\u5404\u79cd\u6587\u4ef6'.length
    editor.commands.setTextSelection(caret)
    const view = startComposition(editor)
    expect(view.composing).toBe(true)

    // the provisional pinyin reaches the document while the composition runs
    view.dispatch(view.state.tr.insertText('gezhong', caret))

    // the decoration set was not rebuilt: the run stayed one piece and the
    // composing text is still in the node the composition lives in
    expect(textNodes(view.dom)).toEqual(['\uff08\u770b\u5404\u79cd\u6587\u4ef6gezhong\uff09'])
    expect(decorated(editor)).toEqual(['\uff08\u770b\u5404\u79cd\u6587\u4ef6gezhong\uff09'])
  })

  it('picks the committed characters up once the composition is over', () => {
    const editor = open(['\uff08\u770b\u5404\u79cd\u6587\u4ef6\uff09'])
    const caret = 1 + '\uff08\u770b\u5404\u79cd\u6587\u4ef6'.length
    editor.commands.setTextSelection(caret)
    const view = startComposition(editor)
    view.dispatch(view.state.tr.insertText('gezhong', caret))

    view.dom.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }))
    expect(view.composing).toBe(false)
    // the commit replaces the pinyin with the chosen characters
    view.dispatch(view.state.tr.insertText('\u5404\u79cd', caret, caret + 'gezhong'.length))

    expect(decorated(editor)).toEqual(['\uff08\u770b\u5404\u79cd\u6587\u4ef6\u5404\u79cd\uff09'])
  })

  // A Japanese or Korean IME (and a raw-pinyin Enter commit) has the final
  // text in the DOM before compositionend, so ProseMirror dispatches nothing
  // and the mapped set stays: the characters appended at the end of the run
  // would keep the Latin face until the next non-IME edit touches the block.
  it('decorates a committed run that no transaction changed', async () => {
    const editor = open(['\u65e5\u672c\u8a9e'])
    const caret = 1 + '\u65e5\u672c\u8a9e'.length
    editor.commands.setTextSelection(caret)
    const view = startComposition(editor)
    view.dispatch(view.state.tr.insertText('にゅうりょく', caret))
    view.dispatch(
      view.state.tr.insertText(
        '\u5165\u529b',
        caret,
        caret + '\u306b\u3085\u3046\u308a\u3087\u304f'.length,
      ),
    )

    view.dom.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }))
    await new Promise((resolve) => setTimeout(resolve, 50))

    expect(decorated(editor)).toEqual(['\u65e5\u672c\u8a9e\u5165\u529b'])
  })

  const decoTypes = (editor: Editor, from: number, to: number): unknown[] => {
    const plugin = editor.state.plugins.find((p) =>
      String((p as unknown as { key: string }).key).startsWith('scriptFonts$'),
    )!
    return (plugin.getState(editor.state) as DecorationSet)
      .find(from, to)
      .map((d: Decoration) => (d as unknown as { type: unknown }).type)
  }

  // A rebuild of the whole set at every commit cost blocks x decorations on a
  // long document: the refresh covers the blocks the composition held back.
  it('refreshes the composed block and leaves the other blocks as they were', async () => {
    const editor = open(['a \u7532 b', '\u65e5\u672c\u8a9e', 'c \u4e59 d'])
    const first = editor.state.doc.child(0).nodeSize
    const caret = first + 1 + '\u65e5\u672c\u8a9e'.length
    const lastFrom = first + editor.state.doc.child(1).nodeSize
    const before = [...decoTypes(editor, 0, first), ...decoTypes(editor, lastFrom, lastFrom + 7)]
    expect(before).toHaveLength(2)
    editor.commands.setTextSelection(caret)
    const view = startComposition(editor)
    view.dispatch(view.state.tr.insertText('\u5165\u529b x', caret))

    view.dom.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }))
    await new Promise((resolve) => setTimeout(resolve, 50))

    expect(decorated(editor)).toEqual(['\u7532', '\u65e5\u672c\u8a9e\u5165\u529b', '\u4e59'])
    const end = editor.state.doc.content.size
    const after = [...decoTypes(editor, 0, first), ...decoTypes(editor, end - 7, end)]
    expect(after).toHaveLength(2)
    after.forEach((type, i) => expect(type).toBe(before[i]))
  })

  it('also refreshes another block edited while the composition ran', async () => {
    const editor = open(['\u65e5\u672c\u8a9e', 'plain', 'tail'])
    const caret = 1 + '\u65e5\u672c\u8a9e'.length
    editor.commands.setTextSelection(caret)
    const view = startComposition(editor)
    view.dispatch(view.state.tr.insertText('\u5165\u529b', caret))
    view.dispatch(view.state.tr.insertText('\u4e19', view.state.doc.content.size - 1))
    // a later edit before the composed block moves it
    view.dispatch(view.state.tr.insert(0, view.state.schema.nodeFromJSON(para('lead'))))

    view.dom.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }))
    await new Promise((resolve) => setTimeout(resolve, 50))

    expect(decorated(editor)).toEqual(['\u65e5\u672c\u8a9e\u5165\u529b', '\u4e19'])
  })

  it('skips the deferred rebuild when the next composition has already started', async () => {
    const editor = open(['\uff08\u770b\u6587\u4ef6\uff09'])
    const caret = 1 + '\uff08\u770b\u6587\u4ef6'.length
    editor.commands.setTextSelection(caret)
    let view = startComposition(editor)
    view.dom.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }))
    view = startComposition(editor)
    view.dispatch(view.state.tr.insertText('ge', caret))
    await new Promise((resolve) => setTimeout(resolve, 50))

    expect(view.composing).toBe(true)
    // the mapped set still covers the pinyin (a rebuild would drop it);
    // jsdom's composition handling may render the run as several spans
    expect(decorated(editor).join('')).toBe('\uff08\u770b\u6587\u4ef6ge\uff09')
  })
})

describe('ScriptFonts spans stay East-Asian-primary', () => {
  /**
   * The decoration span's first available font is what Chromium uses to place
   * the inline box, and the typed-grid strut is built on the spans sharing the
   * EA-primary half-leading geometry — so the rendered declaration must stay
   * `var(--doc-east-asian-font, inherit)` in both emitters, and nothing may
   * swap it while an IME composition is open: that moved every line in the
   * document on each keystroke. jsdom resolves neither var() nor font
   * fallback, so the declaration itself is the invariant under test.
   */
  const spanFamily = (editor: Editor): string =>
    (editor.view.dom.querySelector('.doc-east-asian-font') as HTMLElement).style.fontFamily

  const htmlSpanFamily = (html: string): string => {
    const out = document.createElement('div')
    out.innerHTML = scriptFontHtml(html)
    return (out.querySelector('.doc-east-asian-font') as HTMLElement).style.fontFamily
  }

  it('keeps the decoration on the East Asian chain', () => {
    const editor = open(['\u90fd\u4f1a'])
    expect(spanFamily(editor)).toBe('var(--doc-east-asian-font, inherit)')
  })

  it('keeps the serialized-HTML span on the East Asian chain too (no composition in a read-only pane)', () => {
    expect(htmlSpanFamily('<p><span>\u90fd\u4f1a</span></p>')).toBe(
      'var(--doc-east-asian-font, inherit)',
    )
  })
})
