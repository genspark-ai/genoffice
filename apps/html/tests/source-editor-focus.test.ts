/** The source editor taking the keyboard back from the preview: what happens to its selection. */
import { act, createElement, createRef } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { EditorSelection } from '@codemirror/state'
import { EditorView } from '@codemirror/view'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { SourceEditor, type SourceEditorHandle } from '../src/renderer/source/SourceEditor'

const DOC = '<body><p>One</p><p>Two</p></body>'
const P = [6, 16] as const

const clientRects = Range.prototype.getClientRects
let host: HTMLDivElement
let root: Root
const editor = createRef<SourceEditorHandle>()
const view = () => EditorView.findFromDOM(host.querySelector<HTMLElement>('.cm-editor')!)!

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  // jsdom lays nothing out; the editor measures its lines a frame after it is mounted
  Range.prototype.getClientRects = () => [] as unknown as DOMRectList
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
  act(() =>
    root.render(
      createElement(SourceEditor, {
        ref: editor,
        initialText: DOC,
        onChange: () => {},
        onCursor: () => {},
      }),
    ),
  )
})
afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
  Range.prototype.getClientRects = clientRects
})

describe('focusCaret', () => {
  it('leaves a caret in front of the element the preview picked', () => {
    editor.current!.revealRange(P[0], P[1], false)
    expect(editor.current!.getSelection()).toMatchObject({ text: '<p>One</p>', empty: false })
    editor.current!.focusCaret()
    expect(editor.current!.getSelection()).toMatchObject({ from: P[0], empty: true })
  })

  it('still knows the picked element after its source was patched, undone and redone', () => {
    const patch = () => {
      editor.current!.revealRange(P[0], P[1], false)
      editor.current!.applyPatches([{ from: 8, to: 8, text: ' class="a"' }], false)
    }
    patch()
    expect(editor.current!.getSelection()).toMatchObject({ text: '<p class="a">One</p>' })
    editor.current!.focusCaret()
    expect(editor.current!.getSelection()).toMatchObject({ from: P[0], empty: true })

    editor.current!.undo()
    patch()
    editor.current!.undo()
    expect(editor.current!.getSelection()).toMatchObject({ text: '<p>One</p>', empty: false })
    editor.current!.redo()
    editor.current!.focusCaret()
    expect(editor.current!.getSelection()).toMatchObject({ empty: true })
  })

  it("keeps the user's own selection, also after a pick in the preview", () => {
    editor.current!.revealRange(P[0], P[1], false)
    view().dispatch({ selection: { anchor: 19, head: 22 } })
    editor.current!.focusCaret()
    expect(editor.current!.getSelection()).toMatchObject({ text: 'Two', empty: false })
  })

  it("keeps the user's own selection through undo", () => {
    view().dispatch({ selection: { anchor: 19, head: 22 } })
    editor.current!.applyPatches([{ from: 8, to: 8, text: ' class="a"' }], false)
    editor.current!.undo()
    editor.current!.focusCaret()
    expect(editor.current!.getSelection()).toMatchObject({ text: 'Two', empty: false })
  })

  it("keeps the user's earlier selection when undo brings it back over a pick", () => {
    view().dispatch({ selection: { anchor: 19, head: 22 } })
    editor.current!.applyPatches([{ from: 8, to: 8, text: ' class="a"' }], false)
    editor.current!.revealRange(6, 26, false)
    editor.current!.undo()
    expect(editor.current!.getSelection()).toMatchObject({ text: 'Two', empty: false })
    editor.current!.focusCaret()
    expect(editor.current!.getSelection()).toMatchObject({ text: 'Two', empty: false })
  })

  it('knows the pick undo brings back after the whole element was replaced', () => {
    editor.current!.revealRange(P[0], P[1], false)
    editor.current!.applyPatches([{ from: P[0], to: P[1], text: '<b>x</b>' }], false)
    editor.current!.undo()
    expect(editor.current!.getSelection()).toMatchObject({ text: '<p>One</p>', empty: false })
    editor.current!.focusCaret()
    expect(editor.current!.getSelection()).toMatchObject({ from: P[0], empty: true })
  })

  it('keeps every range of a selection undo brings back, one of them equal to the pick', () => {
    view().dispatch({
      selection: EditorSelection.create(
        [EditorSelection.range(P[0], P[1]), EditorSelection.range(19, 22)],
        0,
      ),
    })
    expect(view().state.selection.ranges).toHaveLength(2)
    editor.current!.applyPatches([{ from: 8, to: 8, text: ' class="a"' }], false)
    editor.current!.revealRange(6, 26, false)
    editor.current!.undo()
    editor.current!.focusCaret()
    expect(view().state.selection.ranges.map((x) => [x.from, x.to])).toEqual([
      [6, 16],
      [19, 22],
    ])
  })

  it('keeps a range the user asked to see', () => {
    editor.current!.revealRange(P[0], P[1])
    editor.current!.focusCaret()
    expect(editor.current!.getSelection()).toMatchObject({ text: '<p>One</p>', empty: false })
  })
})
