import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { handleDocsControl, type DocsViewHost } from '../src/renderer/control'

const editors = new Set<Editor>()
afterEach(() => {
  for (const editor of editors) editor.destroy()
  editors.clear()
})

const para = (text: string) => ({ type: 'docParagraph', content: [{ type: 'text', text }] })

function createEditor(texts: string[]): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content: texts.map(para) },
  })
  editors.add(editor)
  return editor
}

describe('docs control hook', () => {
  it('waits for a document, then selects the requested block', () => {
    const editor = createEditor(['First paragraph.', 'Second paragraph.', 'Third.'])
    expect(handleDocsControl({ cmd: 'selection' }, editor, false)).toEqual({ status: 'not_ready' })
    expect(
      handleDocsControl({ cmd: 'goto', target: { kind: 'block', block: 1 } }, editor, true),
    ).toEqual({
      status: 'ok',
      result: { block: 1, type: 'docParagraph' },
    })
    const { from, to } = editor.state.selection
    expect(editor.state.doc.textBetween(from, to)).toBe('Second paragraph.')
    expect(
      handleDocsControl({ cmd: 'goto', target: { kind: 'block', block: 7 } }, editor, true),
    ).toMatchObject({
      status: 'error',
      error: { reason: 'out_of_range', detail: { valid_range: '0-2' } },
    })
  })

  it('reports the selected block range and text', () => {
    const editor = createEditor(['Alpha beta.', 'Gamma delta.', 'Epsilon.'])
    const block0 = editor.state.doc.child(0).nodeSize
    editor.commands.setTextSelection({ from: 3, to: block0 + 6 })
    expect(handleDocsControl({ cmd: 'selection' }, editor, true)).toEqual({
      status: 'ok',
      result: { blocks: [0, 1], text: 'pha beta.\nGamma', collapsed: false },
    })
    editor.commands.setTextSelection(block0 + 2)
    expect(handleDocsControl({ cmd: 'selection' }, editor, true)).toEqual({
      status: 'ok',
      result: { blocks: [1, 1], text: '', collapsed: true },
    })
    // a caret at the very end of the document still belongs to the last block
    editor.commands.setTextSelection(editor.state.doc.content.size)
    expect(handleDocsControl({ cmd: 'selection' }, editor, true)).toMatchObject({
      status: 'ok',
      result: { blocks: [2, 2], collapsed: true },
    })
    // a whole-paragraph selection ends on the next block's boundary and must not count it
    editor.commands.setTextSelection({ from: 1, to: block0 })
    expect(handleDocsControl({ cmd: 'selection' }, editor, true)).toEqual({
      status: 'ok',
      result: { blocks: [0, 0], text: 'Alpha beta.', collapsed: false },
    })
  })

  describe('view requests', () => {
    const scroller = (scrollTop = 0) => ({
      scrollTop,
      scrollLeft: 0,
      scrollHeight: 4000,
      clientHeight: 800,
      clientWidth: 600,
    })
    const host = (el: ReturnType<typeof scroller>, tops: number[] | null): DocsViewHost => ({
      scroller: () => el as unknown as HTMLElement,
      pageTops: () => tops,
      zoom: () => ({ percent: 110, changed: true }),
    })
    const view = (
      editor: Editor,
      h: DocsViewHost,
      request: Parameters<typeof handleDocsControl>[0],
    ) => handleDocsControl(request, editor, true, h)

    it('turns to the next paper from the page in the window, not from the caret', () => {
      const editor = createEditor(['One.'])
      const el = scroller(1100)
      const h = host(el, [0, 1000, 2000, 3000])
      expect(view(editor, h, { cmd: 'view', view: { step: 'next' } })).toEqual({
        status: 'ok',
        result: { moved: true, at: 'page 3 of 4' },
      })
      expect(el.scrollTop).toBe(2000)
      // zoomed out, three papers fit the window: the next one is still the one after the top
      const small = scroller(0)
      const many = host(small, [0, 250, 500, 750, 1000])
      view(editor, many, { cmd: 'view', view: { step: 'next' } })
      expect(small.scrollTop).toBe(250)
      view(editor, many, { cmd: 'view', view: { step: 'next' } })
      expect(small.scrollTop).toBe(500)
      expect(view(editor, h, { cmd: 'view', view: { page: 1 } })).toMatchObject({
        result: { moved: true, at: 'page 1 of 4' },
      })
      expect(view(editor, h, { cmd: 'view', view: { step: 'previous' } })).toMatchObject({
        result: { moved: false, at: 'page 1 of 4' },
      })
      expect(view(editor, h, { cmd: 'view', view: { page: 5 } })).toMatchObject({
        status: 'error',
        error: { reason: 'out_of_range' },
      })
      expect(editor.state.selection.from).toBe(1)
    })

    it('scrolls by the screen where the view draws no pages', () => {
      const editor = createEditor(['One.'])
      const el = scroller()
      const h = host(el, null)
      expect(view(editor, h, { cmd: 'view', view: { step: 'next' } })).toEqual({
        status: 'ok',
        result: { moved: true, at: '24% of the way down' },
      })
      expect(view(editor, h, { cmd: 'view', view: { page: 2 } })).toMatchObject({
        status: 'error',
        error: { reason: 'unsupported' },
      })
      expect(view(editor, h, { cmd: 'view', view: { zoom: 'in' } })).toEqual({
        status: 'ok',
        result: { moved: true, at: 'zoom 110%' },
      })
    })
  })
})
