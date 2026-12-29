/** The format pane turns to what is selected, and what is typed in it stays with what it was typed for. */
import { act, createElement, useEffect, useReducer } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { FormatPane } from '../src/renderer/components/FormatPane'
import { turnTextPaneTo } from '../src/renderer/components/TextFormatPane'
import type { RibbonFormatState } from '../src/renderer/components/ribbon-format-state'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { changeTextFx, textFxShown } from '../src/renderer/editor/text-fx'
import { LocaleProvider } from '../src/renderer/i18n/locale'

Object.assign(window, { desktop: { onLanguageChanged: () => () => undefined } })
Object.assign(globalThis, { IS_REACT_ACT_ENVIRONMENT: true })

let editor: Editor
let root: Root
let host: HTMLElement

function Pane() {
  const [, redraw] = useReducer((n: number) => n + 1, 0)
  useEffect(() => {
    editor.on('transaction', redraw)
    return () => void editor.off('transaction', redraw)
  }, [])
  const { selection } = editor.state
  const fs = {
    editable: true,
    // a picture anywhere in the selection counts here, as in the ribbon's state
    imageSelected: !selection.empty && selection.to > 17,
    sub: null,
    inlinePicture: true,
    pictureEditable: true,
    pictureChangeable: true,
  } as unknown as RibbonFormatState
  return createElement(FormatPane, {
    editor,
    fs,
    theme: null,
    hfPicture: null,
    onHfPicture: vi.fn(),
    onCommand: vi.fn(),
    onClose: vi.fn(),
  })
}

const title = () => host.querySelector('h2')!.textContent
const section = (id: string) => host.querySelector<HTMLElement>(`[data-section="${id}"]`)
const selectText = (from: number, to: number) =>
  act(() => void editor.commands.setTextSelection({ from, to }))
const selectPicture = () =>
  act(() => {
    let at = -1
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === 'docInlineImage') at = pos
    })
    editor.commands.setNodeSelection(at)
  })

beforeEach(() => {
  editor = new Editor({
    element: document.body.appendChild(document.createElement('div')),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          content: [
            { type: 'text', text: 'plain fancy text' },
            {
              type: 'docInlineImage',
              attrs: { dataUrl: 'data:image/png;base64,AA==', widthPx: 40, heightPx: 30 },
            },
          ],
        },
      ],
    },
  })
  host = document.body.appendChild(document.createElement('div'))
  root = createRoot(host)
  selectText(7, 12)
  act(() =>
    root.render(createElement(LocaleProvider, { initial: 'en', children: createElement(Pane) })),
  )
})
afterEach(() => {
  act(() => root.unmount())
  editor.destroy()
  document.body.replaceChildren()
})

describe('the format pane', () => {
  it('turns from text to picture and back, and each keeps its tab', () => {
    expect(title()).toBe('Format Text Effects')
    act(() => host.querySelector<HTMLElement>('[data-tab="effects"]')!.click())
    expect(section('shadow')!.querySelector('.pfp-section-body')).toBeNull()
    act(() => turnTextPaneTo('glow'))
    expect(section('glow')!.querySelector('.pfp-section-body')).not.toBeNull()

    selectPicture()
    expect(title()).toBe('Format Picture')
    act(() => host.querySelector<HTMLElement>('[data-tab="picture"]')!.click())
    selectText(1, 3)
    expect(title()).toBe('Format Text Effects')
    expect(section('glow')!.querySelector('.pfp-section-body')).not.toBeNull()
    selectPicture()
    expect(host.querySelector('[data-tab="picture"]')!.getAttribute('aria-selected')).toBe('true')

    act(() => void editor.commands.selectAll())
    expect(title()).toBe('Format Text Effects')
  })

  it('puts a ready-made look on the text and shows which one it has', () => {
    act(() => turnTextPaneTo('presets'))
    const looks = () => [...section('presets')!.querySelectorAll<HTMLElement>('[role="radio"]')]
    const on = () => looks().map((look) => look.getAttribute('aria-checked') === 'true')
    expect(on()).toEqual([false, false, false, false, false, false])
    act(() => looks()[5]!.click())
    expect(on()).toEqual([false, false, false, false, false, true])
    act(() => looks()[3]!.click())
    expect(on()).toEqual([false, false, false, true, false, false])
    expect(textFxShown(editor)).toMatchObject({
      color: 'FFFFFF',
      outline: { color: '4472C4', widthPt: 0.75 },
      glow: { color: '4472C4', radiusPt: 5 },
      shadow: null,
      reflection: null,
    })
    // text beside it without the look: none of them is that of the whole
    selectText(1, 12)
    expect(on()).not.toContain(true)
    selectText(7, 12)
    act(() => void changeTextFx(editor, { glow: null }))
    expect(on()).not.toContain(true)
  })

  it('takes a value typed for one text to that text, never to the next', () => {
    act(() => turnTextPaneTo('outline'))
    const line = () => section('outline')!.querySelectorAll<HTMLInputElement>('[type="radio"]')[1]!
    act(() => line().click())
    expect(textFxShown(editor).outline).toEqual({ color: '000000', widthPt: 0.75 })
    const width = section('outline')!.querySelector<HTMLInputElement>(
      '.spin-field input[aria-label="Width"]',
    )!
    width.focus()
    width.value = '3 pt'
    // the press that selects other text comes first
    act(() => void document.body.dispatchEvent(new Event('pointerdown', { bubbles: true })))
    selectText(1, 3)
    expect(textFxShown(editor).outline).toBeNull()
    selectText(7, 12)
    expect(textFxShown(editor).outline).toEqual({ color: '000000', widthPt: 3 })

    // moved by a key instead, with the field still focused: the value is dropped
    const again = section('outline')!.querySelector<HTMLInputElement>(
      '.spin-field input[aria-label="Width"]',
    )!
    again.focus()
    again.value = '9 pt'
    selectPicture()
    expect(title()).toBe('Format Picture')
    selectText(1, 13)
    expect(JSON.stringify(editor.getJSON())).not.toContain('"widthPt\\":9')
  })
})
