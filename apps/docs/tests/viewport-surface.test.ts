import type { Editor } from '@tiptap/core'
import { Schema } from '@tiptap/pm/model'
import { EditorState, TextSelection, type Plugin, type Transaction } from '@tiptap/pm/state'
import { Decoration } from '@tiptap/pm/view'
import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  createViewportSurface,
  type ViewportSurface,
} from '../src/renderer/editor/viewport-surface'
import { heldStreamingText } from '../src/renderer/editor/streaming-tail-guard'
import { beginContentHydration } from '../src/renderer/phased-content'
import type { ViewportContent } from '../src/renderer/editor/viewport-layout'

const schema = new Schema({
  marks: { inserted: { toDOM: () => ['ins', 0] } },
  nodes: {
    doc: { content: 'block+' },
    docTable: { group: 'block', content: 'docTableRow+', toDOM: () => ['table', ['tbody', 0]] },
    docTableRow: { content: 'docTableCell+', toDOM: () => ['tr', 0] },
    docTableCell: { content: 'docParagraph+', toDOM: () => ['td', 0] },
    docParagraph: {
      group: 'block',
      content: 'inline*',
      toDOM: () => ['p', 0],
    },
    docAnchor: { group: 'block', atom: true, toDOM: () => ['div'], toText: () => 'source atom' },
    docToc: {
      group: 'block',
      atom: true,
      toDOM: () => [
        'div',
        ['span', { class: 'doc-toc-tail' }],
        ['span', { class: 'doc-toc-tail' }],
      ],
    },
    docInlineImage: {
      inline: true,
      group: 'inline',
      atom: true,
      attrs: { name: {}, wrap: { default: null } },
      toDOM: (node) => ['img', { alt: node.attrs.name }],
    },
    text: { group: 'inline' },
  },
})

const paragraph = (text: string) => schema.nodes.docParagraph.create(null, schema.text(text))
const picture = (name: string) => schema.nodes.docInlineImage.create({ name })
const box = (left: number, top: number, width = 120, height = 22) => ({ left, top, width, height })
const canvas = box(0, 0, 500, 1600)

const mounted: ViewportSurface[] = []
afterEach(() => {
  for (const item of mounted.splice(0)) item.destroy()
  document.body.replaceChildren()
})

function fixture(isEditable = true, plugins: Plugin[] = [], withOwner = false) {
  const doc = schema.node('doc', null, [
    paragraph('abc'),
    paragraph('DEF'),
    schema.nodes.docParagraph.create(null, [picture('one'), picture('two'), picture('three')]),
    paragraph('xyz'),
  ])
  let state = EditorState.create({ doc, selection: TextSelection.create(doc, 7, 6), plugins })
  let revision = 0
  const requestRange = vi.fn()
  const dispatch = vi.fn<(tr: Transaction) => readonly Transaction[] | void>((tr) => {
    const applied = state.applyTransaction(tr)
    state = applied.state
    if (applied.transactions.some((transaction) => transaction.docChanged)) revision++
    return applied.transactions
  })
  const mount = document.createElement('div')
  document.body.appendChild(mount)
  const owner = withOwner
    ? ({
        get state() {
          return state
        },
      } as Editor)
    : undefined
  const surface = createViewportSurface(mount, {
    ownerEditor: owner,
    readSource: () => ({ state, revision }),
    editable: () => isEditable,
    dispatch,
    requestRange,
    documentBoundary: (edge) => (edge === 'end' ? state.doc.content.size - 1 : 1),
    decorations: (_source, editing) => [
      Decoration.node(0, editing.doc.firstChild!.nodeSize, {
        class: 'formatted',
        style: 'border-left:2px solid; border-top:3px solid',
      }),
    ],
    nodeViews: {
      docInlineImage(node, view) {
        const dom = view.dom.ownerDocument.createElement('img')
        dom.alt = node.attrs.name
        dom.dataset.view = 'image'
        return { dom }
      },
    },
  })
  mounted.push(surface)
  return {
    surface,
    owner,
    requestRange,
    dispatch,
    read: () => ({ state, revision }),
    setEditable: (value: boolean) => (isEditable = value),
  }
}

function placed(blocks: ViewportContent['blocks']): ViewportContent {
  return { canvas, blocks }
}

describe('model-backed editing surface', () => {
  it('queues input from the append boundary in source document coordinates', () => {
    const { surface, owner, read } = fixture(true, [], true)
    const doc = read().state.doc
    surface.publish({
      revision: 0,
      publication: 1,
      sequence: 1,
      content: placed([
        { from: doc.content.size - doc.lastChild!.nodeSize, to: doc.content.size, box: box(0, 0) },
      ]),
    })
    const view = surface.view!
    const pending = beginContentHydration()
    try {
      const input = view.props.handleTextInput!
      const local = view.state.doc.content.size - 1
      expect(input(view, local, local, '!', () => view.state.tr.insertText('!', local))).toBe(true)
      expect(heldStreamingText(owner!)).toEqual({ at: doc.content.size - 1, text: '!' })
      expect(read().state.doc).toBe(doc)
    } finally {
      pending.complete()
    }
  })
  it('types at the destination column after ArrowDown while the next sheet is still unmounted', () => {
    const { surface, read, dispatch, requestRange } = fixture()
    const { state } = read()
    dispatch(state.tr.setSelection(TextSelection.create(state.doc, 3)))
    surface.publish({
      revision: 0,
      publication: 1,
      sequence: 1,
      content: placed([{ from: 0, to: 5, box: box(0, 0) }]),
    })
    const view = surface.view!
    vi.spyOn(view, 'endOfTextblock').mockReturnValue(true)
    vi.spyOn(view, 'coordsAtPos').mockImplementation((pos) => ({
      left: (pos - 1) * 20,
      right: (pos - 1) * 20,
      top: 100,
      bottom: 116,
    }))
    expect(
      view.props.handleKeyDown!(view, new KeyboardEvent('keydown', { key: 'ArrowDown' })),
    ).toBe(true)
    expect(read().state.selection.head).toBe(8)
    expect(requestRange).toHaveBeenLastCalledWith(
      expect.objectContaining({ focus: true, caretX: 40 }),
    )
    view.dispatch(view.state.tr.insertText('!'))
    expect(read().state.doc.child(1).textContent).toBe('DE!F')
  })
  it.each([false, true])('extends during a page handoff after Shift=%s', (extendAtBreak) => {
    const { surface, read, dispatch } = fixture()
    const { state } = read()
    dispatch(state.tr.setSelection(TextSelection.create(state.doc, 4)))
    surface.publish({
      revision: 0,
      publication: 1,
      sequence: 1,
      content: placed([{ from: 0, to: 5, box: box(0, 0) }]),
    })
    const view = surface.view!
    view.focus()
    const press = (shiftKey = true) =>
      view.props.handleKeyDown!(view, new KeyboardEvent('keydown', { key: 'ArrowRight', shiftKey }))
    expect(press(extendAtBreak)).toBe(true)
    expect(view.state.doc.textContent).toBe('DEF')
    const native = document.getSelection()!
    const modify = vi.fn(() => native.extend(view.dom.querySelector('p')!.firstChild!, 1))
    Object.defineProperty(native, 'modify', { configurable: true, value: modify })
    try {
      expect(press()).toBe(true)
      expect(modify).toHaveBeenCalledWith('extend', 'right', 'character')
    } finally {
      Reflect.deleteProperty(native, 'modify')
    }
    const expected = { type: 'text', anchor: extendAtBreak ? 4 : 6, head: 7 }
    expect(read().state.selection.toJSON()).toEqual(expected)
    view.dom.blur()
    expect(view.state.doc.textContent).toBe('abc')
    expect(read().state.selection.toJSON()).toEqual(expected)
  })
  it.each([
    { key: 'ArrowRight', first: 0, start: 4, next: 6, inside: 2, head: 7 },
    { key: 'ArrowLeft', first: 5, start: 6, next: 4, inside: 3, head: 3 },
  ])(
    'moves across an unmounted paragraph with $key and extends from the original anchor',
    ({ key, first, start, next, inside, head }) => {
      const { surface, read, dispatch, requestRange } = fixture()
      const { state } = read()
      const publish = (from: number, sequence: number) =>
        surface.publish({
          publication: 1,
          revision: 0,
          sequence,
          content: placed([{ from, to: from + 5, box: box(0, 0) }]),
        })
      const press = (shiftKey: boolean) => {
        const view = surface.view!
        return view.props.handleKeyDown!(view, new KeyboardEvent('keydown', { key, shiftKey }))
      }
      dispatch(state.tr.setSelection(TextSelection.create(state.doc, start)))
      publish(first, 1)
      expect(press(false)).toBe(true)
      expect(read().state.selection.toJSON()).toEqual({ type: 'text', anchor: next, head: next })
      expect(requestRange).toHaveBeenLastCalledWith(
        expect.objectContaining({ reason: 'selection', focus: true }),
      )

      dispatch(read().state.tr.setSelection(TextSelection.create(state.doc, start)))
      publish(first, 2)
      expect(press(true)).toBe(true)
      expect(read().state.selection.toJSON()).toEqual({ type: 'text', anchor: start, head: next })
      publish(first === 0 ? 5 : 0, 3)
      const view = surface.view!
      expect(press(true)).toBe(false)
      // Chromium's next native Shift+arrow moves inside the new page. Its DOM
      // selection has a clipped anchor, while the document anchor is on the old page.
      view.dispatch(
        view.state.tr.setSelection(
          TextSelection.create(view.state.doc, view.state.selection.anchor, inside),
        ),
      )
      expect(read().state.selection.toJSON()).toEqual({ type: 'text', anchor: start, head })
    },
  )
  it.each(['before mouseup', 'after mouseup'])(
    'commits a plain click when the old drag sync runs %s',
    (timing) => {
      const { surface, read } = fixture()
      surface.publish({
        publication: 1,
        revision: 0,
        sequence: 1,
        content: placed([{ from: 5, to: 10, box: box(30, 400) }]),
      })
      const view = surface.view!
      const line = view.dom.querySelector('p')!
      vi.spyOn(view, 'posAtCoords').mockReturnValue({ pos: 3, inside: 0 })
      view.focus()
      expect(read().state.selection.empty).toBe(false)
      line.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 }))
      // The browser places its caret before reporting selectionchange. A pending
      // selectionToDOM from the drag may run immediately after mouseup.
      const native = window.getSelection()!
      native.collapse(line.firstChild!, 2)
      if (timing === 'before mouseup')
        native.setBaseAndExtent(line.firstChild!, 1, line.firstChild!, 0)
      line.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, button: 0 }))
      expect([read().state.selection.anchor, read().state.selection.head]).toEqual([8, 8])
      view.dispatch(view.state.tr.insertText('!'))
      expect(read().state.doc.child(1).textContent).toBe('DE!F')
    },
  )

  it('leaves modified clicks, inline atoms, existing carets and read-only text to the native view', () => {
    for (const editable of [true, false]) {
      const { surface, read } = fixture(editable)
      surface.publish({
        publication: 1,
        revision: 0,
        sequence: 1,
        content: placed([{ from: 5, to: 10, box: box(30, 400) }]),
      })
      const view = surface.view!
      const block = view.state.doc.firstChild!
      const click = (event: MouseEventInit, node = block) =>
        view.props.handleClickOn!(view, 3, node, 0, new MouseEvent('mouseup', event), true)
      // A 2px drag across a narrow character can still be classified as a click.
      const native = window.getSelection()!
      const line = view.dom.querySelector('p')!
      const text = line.firstChild!
      vi.spyOn(view, 'posAtCoords').mockReturnValue({ pos: 2, inside: 0 })
      line.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, clientX: 20, buttons: 1 }))
      line.dispatchEvent(new MouseEvent('mousemove', { bubbles: true, clientX: 18, buttons: 1 }))
      native.setBaseAndExtent(text, 1, text, 0)
      line.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, clientX: 18 }))
      expect(native.toString()).toBe('D')
      expect([read().state.selection.anchor, read().state.selection.head]).toEqual([7, 6])
      native.collapse(text, 2)
      for (const event of [
        { shiftKey: true },
        { metaKey: true },
        { ctrlKey: true },
        { altKey: true },
        { button: 1 },
      ])
        expect(click(event)).toBe(false)
      expect(click({}, picture('one'))).toBe(false)
      expect(read().state.selection.empty).toBe(false)
      if (!editable) expect(click({})).toBe(false)
      else {
        view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 3)))
        expect(click({})).toBe(false)
      }
    }
  })
  it('extends to the document end and deletes the entire selection beyond the mounted page', () => {
    const { surface, read } = fixture()
    surface.publish({
      publication: 1,
      revision: 0,
      sequence: 1,
      content: placed([{ from: 5, to: 10, box: box(30, 400) }]),
    })
    const view = surface.view!
    view.dom.dispatchEvent(
      new KeyboardEvent('keydown', { bubbles: true, key: 'End', ctrlKey: true, shiftKey: true }),
    )
    const selected = read().state
    expect(selected.selection.anchor).toBe(7)
    expect(selected.selection.head).toBe(selected.doc.content.size - 1)
    const expected = selected.tr.deleteSelection().doc
    view.dom.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Delete' }))
    expect(read().state.doc.eq(expected)).toBe(true)
  })

  it('replaces a selection spanning pages when the visible end receives typed text', () => {
    const { surface, read, dispatch } = fixture()
    const original = read().state
    dispatch(original.tr.setSelection(TextSelection.create(original.doc, 2, 8)))
    surface.publish({
      publication: 1,
      revision: 0,
      sequence: 1,
      content: placed([{ from: 5, to: 10, box: box(30, 400) }]),
    })
    const expected = read().state.tr.insertText('替换').doc
    const view = surface.view!
    view.dispatch(view.state.tr.insertText('替换'))
    expect(read().state.doc.eq(expected)).toBe(true)
    const afterFirst = read().state.tr.insertText('B').doc
    view.dispatch(view.state.tr.insertText('B'))
    expect(read().state.doc.eq(afterFirst)).toBe(true)
  })
  it('does not project fresh input from a retired layout before replacement', () => {
    const { surface, dispatch, requestRange } = fixture()
    const content = placed([{ from: 5, to: 10, box: box(33, 318) }])
    surface.publish({ publication: 1, revision: 0, sequence: 1, content })
    const view = surface.view!
    surface.invalidate(1)
    view.dispatch(view.state.tr.insertText('!'))
    expect(dispatch).not.toHaveBeenCalled()
    expect(requestRange).toHaveBeenLastCalledWith(expect.objectContaining({ reason: 'layout' }))
    surface.publish({ publication: 2, revision: 0, sequence: 2, content })
    view.dispatch(view.state.tr.insertText('!'))
    expect(dispatch).toHaveBeenCalledTimes(1)
  })

  it('replaces a window without replacing its editor root and keeps the native selection mapped', () => {
    const { surface } = fixture()
    const middle = { from: 5, to: 10, box: box(33, 318) }
    expect(
      surface.publish({ publication: 1, revision: 0, sequence: 1, content: placed([middle]) }),
    ).toBe('applied')
    const view = surface.view!
    const node = view.nodeDOM(0) as HTMLElement
    expect(node.style.top).toBe('318px')
    expect(node.style.left).toBe('33px')
    expect(node.style.width).toBe('120px')
    expect(node.style.height).toBe('22px')
    expect(node.classList.contains('formatted')).toBe(true)
    expect(view.dom.style.height).toBe('1600px')

    view.focus()
    expect(
      surface.publish({
        publication: 1,
        revision: 0,
        sequence: 2,
        content: placed([{ from: 0, to: 5, box: box(33, 280) }, middle]),
      }),
    ).toBe('applied')
    expect(surface.view).toBe(view)
    expect([view.state.selection.anchor, view.state.selection.head]).toEqual([7, 6])
    const native = document.getSelection()!
    expect(view.posAtDOM(native.anchorNode!, native.anchorOffset)).toBe(7)
    expect(view.posAtDOM(native.focusNode!, native.focusOffset)).toBe(6)
  })

  it('keeps mounted node views when the same content is published on new paper geometry', () => {
    const { surface } = fixture()
    const content = (top: number) => placed([{ from: 10, to: 15, box: box(30, top) }])
    expect(
      surface.publish({ publication: 1, revision: 0, sequence: 1, content: content(400) }),
    ).toBe('applied')
    const image = surface.view!.dom.querySelector<HTMLImageElement>('img[data-view="image"]')!
    expect(image.alt).toBe('one')

    expect(
      surface.publish({ publication: 2, revision: 0, sequence: 2, content: content(440) }),
    ).toBe('applied')
    expect(surface.view!.dom.querySelector('img[data-view="image"]')).toBe(image)
    expect(image.parentElement?.style.top).toBe('440px')
  })

  it('writes edits through to the current source and ignores old revisions and older geometry', () => {
    const { surface, dispatch, read } = fixture()
    const content = placed([{ from: 5, to: 10, box: box(30, 400) }])
    expect(surface.publish({ publication: 2, revision: 0, sequence: 2, content })).toBe('applied')
    expect(surface.publish({ publication: 1, revision: 0, sequence: 3, content })).toBe('stale')
    expect(surface.publish({ publication: 2, revision: 0, sequence: 1, content })).toBe('stale')

    const view = surface.view!
    view.dispatch(view.state.tr.insertText('中', 2))
    expect(read().state.doc.child(1).textContent).toBe('D中EF')
    expect(view.state.doc.textContent).toBe('D中EF')
    view.dispatch(view.state.tr.insertText('!', 3))
    expect(read().state.doc.child(1).textContent).toBe('D中!EF')
    expect(view.state.doc.textContent).toBe('D中!EF')
    expect(dispatch).toHaveBeenCalledTimes(2)
    expect(surface.publish({ publication: 3, revision: 0, sequence: 3, content })).toBe('stale')
  })

  it('gives composition its DOM and applies only the newest deferred window on completion', async () => {
    const { surface } = fixture()
    const content = placed([{ from: 5, to: 10, box: box(30, 400) }])
    expect(surface.publish({ publication: 1, revision: 0, sequence: 1, content })).toBe('applied')
    const view = surface.view!
    const node = view.nodeDOM(0) as HTMLElement
    view.dom.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }))
    expect(view.composing).toBe(true)
    expect(
      surface.publish({
        publication: 1,
        revision: 0,
        sequence: 3,
        content: placed([{ from: 5, to: 10, box: box(30, 440) }]),
      }),
    ).toBe('deferred')
    expect(
      surface.publish({
        publication: 1,
        revision: 0,
        sequence: 2,
        content: placed([{ from: 5, to: 10, box: box(30, 420) }]),
      }),
    ).toBe('stale')
    expect(view.nodeDOM(0)).toBe(node)
    expect(node.style.top).toBe('400px')
    view.dom.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }))
    await vi.waitFor(() => expect((view.nodeDOM(0) as HTMLElement).style.top).toBe('440px'))
    expect(surface.view).toBe(view)
  })
})
