import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import { buildExtensions } from '../src/renderer/editor/extensions'
import { LinkDialog } from '../src/renderer/components/LinkDialog'
import { t } from '../src/renderer/i18n/locale'

let root: Root
let host: HTMLElement
const onSubmit = vi.fn(() => true)
const onCancel = vi.fn()

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  host = document.body.appendChild(document.createElement('div'))
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  onSubmit.mockReset().mockReturnValue(true)
  onCancel.mockReset()
  vi.unstubAllGlobals()
})

function open(): HTMLInputElement {
  act(() => root.render(createElement(LinkDialog, { onSubmit, onCancel })))
  return host.querySelector('input')!
}

function type(input: HTMLInputElement, value: string): void {
  act(() => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
}

const press = (target: HTMLElement, key: string) =>
  act(() => void target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true })))

describe('LinkDialog', () => {
  it('labels the field, and waits for an address before OK', () => {
    const input = open()
    const ok = host.querySelector<HTMLButtonElement>('.btn-primary')!
    expect([...input.labels!].map((label) => label.textContent)).toEqual([t('linkAddress')])
    expect(ok.textContent).toBe(t('linkOk'))
    expect(ok.disabled).toBe(true)
    type(input, 'https://example.com')
    expect(ok.disabled).toBe(false)
    act(() => ok.click())
    expect(onSubmit).toHaveBeenCalledWith('https://example.com')
  })

  it('takes the focus and confirms the trimmed address on Enter', () => {
    const input = open()
    expect(document.activeElement).toBe(input)
    press(input, 'Enter')
    expect(onSubmit).not.toHaveBeenCalled()
    type(input, '  https://example.com ')
    press(input, 'Enter')
    expect(onSubmit).toHaveBeenCalledWith('https://example.com')
  })

  it('cancels on Escape', () => {
    const input = open()
    type(input, 'https://example.com')
    press(input, 'Escape')
    expect(onCancel).toHaveBeenCalledTimes(1)
    expect(onSubmit).not.toHaveBeenCalled()
  })
})

describe('an address the link cannot take', () => {
  const message = () => host.querySelector('[role="alert"]')?.textContent ?? ''

  it('is told and kept, until it is changed', () => {
    onSubmit.mockReturnValue(false)
    const input = open()
    type(input, 'file:///a.pdf')
    press(input, 'Enter')
    expect(message()).toBe(t('addressInvalid'))
    expect(input.value).toBe('file:///a.pdf')
    expect(input.getAttribute('aria-invalid')).toBe('true')
    type(input, 'a.pdf')
    expect(message()).toBe('')
    expect(input.hasAttribute('aria-invalid')).toBe(false)
  })

  it('gives a host with a port its scheme and leaves every other address alone', () => {
    const input = open()
    const sent = (address: string) => {
      type(input, address)
      press(input, 'Enter')
      return (onSubmit.mock.lastCall as unknown as [string])[0]
    }
    for (const address of ['localhost:3000', 'example.com:8080/a', '10.0.0.1:80?q'])
      expect(sent(address)).toBe(`http://${address}`)
    for (const address of [
      './a.md',
      'notes/a.md',
      '#h',
      'mailto:a@b.c',
      'tel:123',
      'example.com',
      'http://localhost:3000',
      'obsidian://open',
      'a.b:c',
    ])
      expect(sent(address)).toBe(address)
  })

  it('is known before the edit, which leaves the selection as it was', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: buildExtensions({
        slashController: { onOpen() {}, onUpdate() {}, onKeyDown: () => false, onClose() {} },
        slashItems: () => [],
      }),
      content: '<p>word</p><pre><code>code</code></pre>',
    })
    const can = (href: string) => editor.can().setLink({ href })
    editor.commands.setTextSelection({ from: 1, to: 5 })
    for (const href of ['http://localhost:3000', './a.md', '#h', 'mailto:a@b.c'])
      expect(can(href), href).toBe(true)
    expect(can('file:///a.pdf')).toBe(false)
    expect(editor.isActive('link')).toBe(false)
    expect(editor.state.selection.to).toBe(5)
    editor.commands.setTextSelection({ from: 8, to: 10 })
    expect(can('https://example.com')).toBe(false)
    editor.destroy()
  })
})

describe('Mod-k', () => {
  it('asks for an address on plain text and removes the link on a linked one', () => {
    const onLink = vi.fn()
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: buildExtensions({
        slashController: { onOpen() {}, onUpdate() {}, onKeyDown: () => false, onClose() {} },
        slashItems: () => [],
        onLink,
      }),
      content: '<p>word</p>',
    })
    editor.commands.setTextSelection({ from: 1, to: 5 })
    editor.commands.keyboardShortcut('Mod-k')
    expect(onLink).toHaveBeenCalledTimes(1)
    editor.commands.setLink({ href: 'https://example.com' })
    editor.commands.keyboardShortcut('Mod-k')
    expect(onLink).toHaveBeenCalledTimes(1)
    expect(editor.isActive('link')).toBe(false)
    editor.destroy()
  })
})
