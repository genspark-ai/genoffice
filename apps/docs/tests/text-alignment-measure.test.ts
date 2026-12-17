// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { PluginKey, TextSelection } from '@tiptap/pm/state'
import { columnResizingPluginKey } from '@tiptap/pm/tables'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { mayMoveGlyphs } from '../src/renderer/editor/text-alignment'

const para = (text: string, textAlignment: string | null = 'center') => ({
  type: 'docParagraph',
  attrs: { textAlignment },
  content: [{ type: 'text', text }],
})

describe('Text Alignment measuring', () => {
  let frames: FrameRequestCallback[] = []
  let editor: Editor
  const runFrames = () => {
    for (let i = 0; i < 5 && frames.length > 0; i++) for (const f of frames.splice(0)) f(0)
  }

  beforeEach(() => {
    frames = []
    vi.stubGlobal('requestAnimationFrame', (f: FrameRequestCallback) => frames.push(f))
    vi.stubGlobal('cancelAnimationFrame', () => {})
    // jsdom has no layout: every element stands 100 px wide
    vi.spyOn(HTMLElement.prototype, 'offsetWidth', 'get').mockReturnValue(100)
    vi.spyOn(HTMLElement.prototype, 'offsetHeight', 'get').mockReturnValue(20)
    const element = document.createElement('div')
    document.body.appendChild(element)
    editor = new Editor({
      element,
      extensions: editorExtensions,
      content: { type: 'doc', content: [para('one'), para('two'), para('three')] },
    })
  })

  afterEach(() => {
    editor.destroy()
    vi.restoreAllMocks()
    vi.unstubAllGlobals()
    document.body.innerHTML = ''
  })

  it('only a transaction that can move a glyph asks for a pass', () => {
    const { state } = editor
    expect(mayMoveGlyphs(state.tr.setSelection(TextSelection.create(state.doc, 2)))).toBe(false)
    expect(mayMoveGlyphs(state.tr.setMeta('pointer', true).setMeta('addToHistory', false))).toBe(
      false,
    )
    expect(mayMoveGlyphs(state.tr.setMeta(columnResizingPluginKey, { setHandle: 5 }))).toBe(false)
    expect(mayMoveGlyphs(state.tr.insertText('x', 2))).toBe(true)
    expect(mayMoveGlyphs(state.tr.setMeta(new PluginKey('anotherPass'), []))).toBe(true)
  })

  it('a caret move or a hovered column border measures nothing', () => {
    runFrames()
    const styled = vi.spyOn(window, 'getComputedStyle')
    const { view } = editor
    view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 7)))
    view.dispatch(view.state.tr.setMeta(columnResizingPluginKey, { setHandle: -1 }))
    runFrames()
    expect(styled).not.toHaveBeenCalled()
  })

  it('a paragraph in one font is read without a Range per character', () => {
    const made = vi.spyOn(document, 'createRange')
    const { view } = editor
    view.dispatch(view.state.tr.insertText('more text in the same run', 2))
    runFrames()
    expect(made).not.toHaveBeenCalled()
  })

  it('typing in one paragraph reads that paragraph only', () => {
    const { view } = editor
    // the first edit after the opening pass is told apart from a structural one
    view.dispatch(view.state.tr.insertText('a', 2))
    runFrames()
    const hosts = new Set<Element>()
    vi.spyOn(window, 'getComputedStyle').mockImplementation(((el: Element) => {
      const p = el.closest('p')
      if (p && view.dom.contains(p)) hosts.add(p)
      return {
        fontStyle: 'normal',
        fontWeight: '400',
        fontSize: '14px',
        fontFamily: 'serif',
        verticalAlign: 'baseline',
      }
    }) as unknown as typeof window.getComputedStyle)
    view.dispatch(view.state.tr.insertText('b', 2))
    runFrames()
    expect([...hosts].map((p) => p.textContent)).toEqual(['obane'])
  })
})
