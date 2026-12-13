import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import type { Decoration, DecorationSet } from '@tiptap/pm/view'
import { editorExtensions } from '../src/renderer/editor/extensions'

const editors: Editor[] = []
afterEach(() => {
  for (const e of editors.splice(0)) e.destroy()
})

const para = (text: string, attrs: Record<string, unknown> = {}) => ({
  type: 'docParagraph',
  attrs: { docxIndex: null, ...attrs },
  content: text ? [{ type: 'text', text }] : [],
})

function editorWith(content: unknown[]): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content } as never,
  })
  editors.push(editor)
  return editor
}

function liveSet(editor: Editor): DecorationSet {
  const plugin = editor.state.plugins.find((p) =>
    String((p as unknown as { key: string }).key).startsWith('lineFactorLive$'),
  )!
  return plugin.getState(editor.state) as DecorationSet
}

/** the live plugin's decoration set, flattened to a comparable list */
function liveDecos(editor: Editor): string[] {
  return liveSet(editor)
    .find()
    .map((d: Decoration) => {
      const type = (d as unknown as { type: { attrs?: unknown; spec?: unknown } }).type
      return JSON.stringify([d.from, d.to, type.attrs])
    })
    .sort()
}

/** a fresh editor on the same document builds its set from scratch (plugin init) */
function rebuiltDecos(editor: Editor): string[] {
  return liveDecos(editorWith(editor.getJSON().content as unknown[]))
}

const CJK = '中文 English 混排，句号。' // public-hygiene: fixture

describe('lineFactorLive incremental decorations', () => {
  it('matches a full rebuild after edits, appends, splits and deletions', () => {
    const editor = editorWith([
      para('Plain ascii paragraph one.'),
      para(CJK, { align: 'justify' }),
      para('Another line with symbols: 100% + 5 = x', { align: 'justify' }),
      para(''),
    ])
    expect(liveDecos(editor)).toEqual(rebuiltDecos(editor))
    expect(liveDecos(editor).length).toBeGreaterThan(0)

    // text typed into the CJK paragraph
    const p2 = editor.state.doc.child(0).nodeSize + 1
    editor.view.dispatch(editor.state.tr.insertText('新内容 new', p2 + 3)) // public-hygiene: fixture
    expect(liveDecos(editor)).toEqual(rebuiltDecos(editor))

    // streamed-style append at the end
    const tailText = '数字 123 年' // public-hygiene: fixture
    const tail = [para(CJK + ' tail'), para('ascii tail'), para(tailText)].map((n) =>
      editor.schema.nodeFromJSON(n),
    )
    editor.view.dispatch(editor.state.tr.insert(editor.state.doc.content.size, tail))
    expect(liveDecos(editor)).toEqual(rebuiltDecos(editor))

    // split the first paragraph
    editor.view.dispatch(editor.state.tr.split(8))
    expect(liveDecos(editor)).toEqual(rebuiltDecos(editor))

    // delete the (now third) block outright
    const third = editor.state.doc.child(0).nodeSize + editor.state.doc.child(1).nodeSize
    editor.view.dispatch(editor.state.tr.delete(third, third + editor.state.doc.child(2).nodeSize))
    expect(liveDecos(editor)).toEqual(rebuiltDecos(editor))

    // mark and attribute steps move no positions but change the block
    editor.commands.setTextSelection({ from: 3, to: 12 })
    editor.commands.setMark('docTextStyle', { sizeHalfPoints: 28 })
    expect(liveDecos(editor)).toEqual(rebuiltDecos(editor))
    editor.commands.unsetMark('docTextStyle')
    expect(liveDecos(editor)).toEqual(rebuiltDecos(editor))
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, {
        ...editor.state.doc.child(0).attrs,
        align: 'justify',
      }),
    )
    expect(liveDecos(editor)).toEqual(rebuiltDecos(editor))

    // replace everything (falls back to the full rebuild path)
    editor.commands.setContent({ type: 'doc', content: [para(CJK), para('x')] } as never)
    expect(liveDecos(editor)).toEqual(rebuiltDecos(editor))
  })

  // every IME commit used to rebuild the whole set, blocks x decorations on a long document
  it('refreshes the blocks an IME composition held back, not the document', async () => {
    const editor = editorWith([
      para(CJK, { align: 'justify' }),
      para(CJK, { align: 'justify' }),
      para('ascii tail'),
      para(CJK, { align: 'justify' }),
    ])
    const view = editor.view
    const typesIn = (from: number, to: number) =>
      liveSet(editor)
        .find(from, to)
        // find() also returns neighbours that merely touch the boundary
        .filter((d: Decoration) => d.from >= from && d.to <= to)
        .map((d: Decoration) => (d as unknown as { type: unknown }).type)
    const firstEnd = editor.state.doc.child(0).nodeSize
    const lastSize = editor.state.doc.child(3).nodeSize
    const before = [
      ...typesIn(0, firstEnd),
      ...typesIn(editor.state.doc.content.size - lastSize, editor.state.doc.content.size),
    ]
    expect(before.length).toBeGreaterThan(0)

    view.dom.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }))
    expect(view.composing).toBe(true)
    view.dispatch(view.state.tr.insertText('abc \u65b0', firstEnd + 3))
    // an edit elsewhere while the composition is open is held back too
    view.dispatch(
      view.state.tr.insertText('\u6587 100%', view.state.doc.content.size - lastSize - 2),
    )
    view.dom.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }))
    await new Promise((resolve) => setTimeout(resolve, 50))

    expect(liveDecos(editor)).toEqual(rebuiltDecos(editor))
    const size = editor.state.doc.content.size
    const after = [...typesIn(0, firstEnd), ...typesIn(size - lastSize, size)]
    expect(after).toHaveLength(before.length)
    after.forEach((type, i) => expect(type).toBe(before[i]))
  })
})
