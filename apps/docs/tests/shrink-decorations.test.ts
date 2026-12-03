import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { applyDecorations, planDecorations } from '../src/renderer/editor/shrink-decorations'

const liveEditors: Editor[] = []

function makeEditor(paragraphs: number): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: Array.from({ length: paragraphs }, () => ({
        type: 'docParagraph',
        content: [{ type: 'text', text: 'abcdefgh' }],
      })),
    },
  })
  liveEditors.push(editor)
  return editor
}

afterEach(() => {
  for (const editor of liveEditors.splice(0)) editor.destroy()
})

const shrink = (from: number, px: number) =>
  Decoration.inline(from, from + 1, { class: 'doc-cjkshrink', style: `letter-spacing:${-px}px` })
const listed = (set: DecorationSet) =>
  set
    .find()
    .map((d) => `${d.from}-${d.to}`)
    .sort()

const applied = (
  set: DecorationSet,
  doc: Parameters<typeof applyDecorations>[1],
  next: Decoration[],
) => {
  planDecorations(set, next)
  return applyDecorations(set, doc, next)
}

describe('shrink decorations', () => {
  it('keeps the tree of an unchanged list but hands back a set of its own', () => {
    const { state } = makeEditor(3)
    const set = DecorationSet.create(state.doc, [shrink(2, 1), shrink(13, 2)])
    const after = applied(set, state.doc, [shrink(2, 1), shrink(13, 2)])
    expect(after).not.toBe(set)
    expect(after.find()).toEqual(set.find())
    expect(listed(after)).toEqual(['13-14', '2-3'])
  })

  it('follows the text through an edit: the mapped set equals the re-measured list', () => {
    const editor = makeEditor(3)
    const set = DecorationSet.create(editor.state.doc, [shrink(2, 1), shrink(13, 2)])
    const tr = editor.state.tr.insertText('x', 5)
    const mapped = set.map(tr.mapping, tr.doc)
    const next = [shrink(2, 1), shrink(14, 2)]
    const after = applied(mapped, tr.doc, next)
    expect(after.find()).toEqual(mapped.find())
    expect(after.find()).toEqual(DecorationSet.create(tr.doc, [...next]).find())
  })

  it('patches a few changed decorations into the set', () => {
    const { state } = makeEditor(12)
    const all = Array.from({ length: 12 }, (_, i) => shrink(2 + i * 10, 1))
    const set = DecorationSet.create(state.doc, [...all])
    const next = [...all.slice(0, 11), shrink(2 + 110, 2), shrink(2 + 111, 2)]
    const after = applied(set, state.doc, next)
    expect(listed(after)).toEqual(listed(DecorationSet.create(state.doc, [...next])))
    expect(next.every(Boolean)).toBe(true)
  })

  it('rebuilds when most of the list changed or the set moved on since the plan', () => {
    const { state } = makeEditor(3)
    const set = DecorationSet.create(state.doc, [shrink(2, 1)])
    const next = [shrink(3, 1), shrink(13, 1)]
    expect(listed(applied(set, state.doc, next))).toEqual(['13-14', '3-4'])
    const other = DecorationSet.create(state.doc, [shrink(5, 1)])
    expect(listed(applyDecorations(other, state.doc, next))).toEqual(['13-14', '3-4'])
    expect(applyDecorations(set, state.doc, [])).toBe(DecorationSet.empty)
  })
})
