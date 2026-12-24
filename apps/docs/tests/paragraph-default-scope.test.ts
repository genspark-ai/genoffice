/**
 * Paragraph > Set as Default asks where the default goes before anything is
 * applied: this document only (preselected), or new blank documents as well.
 */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { ParagraphDefaultScope } from '../src/renderer/components/ParagraphDefaultScope'
import { ParagraphDialog } from '../src/renderer/components/ParagraphDialog'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { LocaleProvider, setModuleLang } from '../src/renderer/i18n/locale'

Object.assign(window, { desktop: { onLanguageChanged: () => () => undefined } })
setModuleLang('en')

let host: HTMLDivElement
let root: Root
const onPick = vi.fn()
const onCancel = vi.fn()

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  onPick.mockReset()
  onCancel.mockReset()
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
  act(() => root.render(createElement(ParagraphDefaultScope, { onPick, onCancel })))
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
})

const radio = (value: string) =>
  host.querySelector<HTMLInputElement>(`input[name="para-default-scope"][value="${value}"]`)!
const submit = () =>
  act(() => {
    host
      .querySelector('form')!
      .dispatchEvent(new Event('submit', { bubbles: true, cancelable: true }))
  })

describe('the Set as Default question', () => {
  it('opens on this document only, and OK answers with it', () => {
    expect(radio('document').checked).toBe(true)
    expect(radio('newDocuments').checked).toBe(false)
    submit()
    expect(onPick).toHaveBeenCalledExactlyOnceWith('document')
    expect(onCancel).not.toHaveBeenCalled()
  })

  it('answers with new blank documents once that is picked', () => {
    act(() => radio('newDocuments').click())
    submit()
    expect(onPick).toHaveBeenCalledExactlyOnceWith('newDocuments')
  })

  it('Cancel and Escape answer nothing, and Escape stays inside the question', () => {
    act(() => host.querySelector<HTMLButtonElement>('button[name="cancel"]')!.click())
    expect(onCancel).toHaveBeenCalledTimes(1)
    const outer = vi.fn()
    document.body.addEventListener('keydown', outer)
    act(() => {
      radio('document').dispatchEvent(
        new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }),
      )
    })
    document.body.removeEventListener('keydown', outer)
    expect(onCancel).toHaveBeenCalledTimes(2)
    expect(outer).not.toHaveBeenCalled()
    expect(onPick).not.toHaveBeenCalled()
  })
})

describe('the question over the Paragraph dialog', () => {
  const key = (el: Element, init: KeyboardEventInit) =>
    act(() => {
      el.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init }))
    })

  it('keeps Tab inside itself and hands the focus back to Set as Default', () => {
    Element.prototype.scrollTo ??= () => {}
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: { type: 'doc', content: [{ type: 'docParagraph' }] },
    })
    const onSetDefault = vi.fn()
    const container = document.createElement('div')
    document.body.append(container)
    const dialogRoot = createRoot(container)
    act(() =>
      dialogRoot.render(
        createElement(LocaleProvider, {
          initial: 'en',
          children: createElement(ParagraphDialog, {
            editor,
            onClose: () => {},
            pageWidth: 12240,
            onSetDefault,
          }),
        }),
      ),
    )
    const setAsDefault = [...container.querySelectorAll('button')].find(
      (b) => b.textContent === 'Set as Default',
    )!
    setAsDefault.focus()
    act(() => setAsDefault.click())
    const question = container.querySelector<HTMLElement>('.para-default-scope')!
    const first = question.querySelector<HTMLInputElement>('input[value="document"]')!
    const last = question.querySelector<HTMLButtonElement>('button[type="submit"]')!
    expect(document.activeElement).toBe(first)

    last.focus()
    key(last, { key: 'Tab' })
    expect(document.activeElement).toBe(first)
    key(first, { key: 'Tab', shiftKey: true })
    expect(document.activeElement).toBe(last)

    key(last, { key: 'Escape' })
    expect(container.querySelector('.para-default-scope')).toBeNull()
    expect(document.activeElement).toBe(setAsDefault)
    expect(onSetDefault).not.toHaveBeenCalled()
    act(() => dialogRoot.unmount())
    container.remove()
    editor.destroy()
  })
})
