/** What Word's own dialogs open with: the field that has the focus, the values already filled in. */
import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { FitTextDialog } from '../src/renderer/components/FitTextDialog'
import { IndexTablesDialog } from '../src/renderer/components/IndexTablesDialog'
import { LinkInsertModal } from '../src/renderer/components/LinkDialog'
import {
  ConvertTableToTextDialog,
  FormulaDialog,
} from '../src/renderer/components/TableConvertDialogs'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { selectedTextWidth } from '../src/renderer/editor/selected-text-width'

let root: Root
let host: HTMLElement
beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})
afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
})
const show = (dialog: ReactElement) => act(() => root.render(dialog))
const tab = (at: number) =>
  act(() => host.querySelectorAll<HTMLButtonElement>('[role="tab"]')[at]!.click())

const textEditor = () => {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'One two' }] }],
    },
  })
  editor.commands.setTextSelection({ from: 1, to: 4 })
  return editor
}

describe('Insert Hyperlink', () => {
  it('has the caret in the address, and in the email address on its tab', () => {
    const editor = textEditor()
    show(createElement(LinkInsertModal, { editor, onClose: () => {} }))
    expect(document.activeElement).toBe(host.querySelector('input[name="linkAddress"]'))
    tab(2)
    expect(document.activeElement).toBe(host.querySelector('input[name="linkEmail"]'))
    editor.destroy()
  })
})

describe('Fit Text', () => {
  const field = () => host.querySelector<HTMLInputElement>('.fit-text-dialog input')!
  const submit = () =>
    act(() => host.querySelector<HTMLButtonElement>('button[type="submit"]')!.click())

  it('opens on the width the text has, and OK fits the text to it', () => {
    const onApply = vi.fn()
    show(createElement(FitTextDialog, { width: 0, natural: 1440, onApply, onClose: () => {} }))
    expect(field().value).not.toBe('')
    submit()
    expect(onApply).toHaveBeenCalledWith(1440)
  })

  it('shows the width the text is fitted to before the one it would have', () => {
    const onApply = vi.fn()
    show(createElement(FitTextDialog, { width: 2880, natural: 1440, onApply, onClose: () => {} }))
    submit()
    expect(onApply).not.toHaveBeenCalled()
  })

  it('measures the selected text only', () => {
    const editor = textEditor()
    const seen: string[] = []
    const rects = vi.fn(function (this: Range) {
      seen.push(this.toString())
      return [{ width: 48 }] as unknown as DOMRectList
    })
    const had = Range.prototype.getClientRects
    Range.prototype.getClientRects = rects
    expect(selectedTextWidth(editor)).toBe(720)
    expect(seen).toEqual(['One'])
    // the same text set vertically: the boxes are as wide as a letter and as long as the text
    const style = vi
      .spyOn(window, 'getComputedStyle')
      .mockReturnValue({ writingMode: 'vertical-rl', zoom: '1' } as CSSStyleDeclaration)
    rects.mockImplementation(() => [{ width: 16, height: 48 }] as unknown as DOMRectList)
    expect(selectedTextWidth(editor)).toBe(720)
    style.mockRestore()
    Range.prototype.getClientRects = had
    editor.destroy()
  })
})

describe('Table of Figures', () => {
  const labels = () =>
    [...host.querySelectorAll('select[data-it="label"] option')].map((o) => o.textContent)
  const mount = (captionLabels: string[]) => {
    show(
      createElement(IndexTablesDialog, {
        captionLabels,
        existing: {},
        pendingStyles: {},
        onApply: () => {},
        onUpsertStyle: () => {},
        onAutoMark: () => {},
        onMarkCitation: () => {},
        onMarkEntry: () => {},
        onClose: () => {},
      }),
    )
    tab(2)
  }
  const picked = () => host.querySelector<HTMLSelectElement>('select[data-it="label"]')!

  it('lists the built-in labels in a document without captions, on Figure', () => {
    mount([])
    expect(labels()).toHaveLength(3)
    expect(picked().disabled).toBe(false)
    expect(picked().value).toBe(labels()[1])
  })

  it('opens on a label the document uses and lists its own ones too', () => {
    mount(['Plate'])
    expect(labels()).toHaveLength(4)
    expect(picked().value).toBe('Plate')
  })
})

describe('the table dialogs', () => {
  const para = (text: string) => ({ type: 'docParagraph', content: [{ type: 'text', text }] })
  const NESTED = {
    type: 'docNestedTable',
    attrs: { model: { rows: [[{ paras: ['n'] }]], colWidthsPct: [100] } },
  }
  const inTable = (...inside: unknown[]) => {
    const cell = { type: 'docTableCell', content: [para('a'), ...inside] }
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [{ type: 'docTable', content: [{ type: 'docTableRow', content: [cell] }] }],
      } as never,
    })
    editor.commands.setTextSelection(4)
    return editor
  }
  const input = (selector: string) => host.querySelector<HTMLInputElement>(selector)!

  it('Convert Table to Text opens on tabs and greys out nested tables when there are none', () => {
    for (const [editor, off] of [
      [inTable(), true],
      [inTable(NESTED), false],
    ] as const) {
      show(createElement(ConvertTableToTextDialog, { key: String(off), editor, onClose: () => {} }))
      expect(input('input[name="separator"][value="tab"]').checked).toBe(true)
      expect(input('input[name="nested"]').disabled).toBe(off)
      editor.destroy()
    }
  })

  it('Formula greys out Paste bookmark in a document without bookmarks', () => {
    const editor = inTable()
    show(createElement(FormulaDialog, { editor, onClose: () => {} }))
    expect(host.querySelector<HTMLSelectElement>('[name="pasteBookmark"]')!.disabled).toBe(true)
    expect(host.querySelector<HTMLSelectElement>('[name="pasteFunction"]')!.disabled).toBe(false)
    editor.destroy()
  })
})
