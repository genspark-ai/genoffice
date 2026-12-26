/** Properties, Password, Protection and Link: field order, buttons, keyboard and what they apply. */
import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import { LinkDialog } from '../src/renderer/LinkDialog'
import { PasswordDialog } from '../src/renderer/PasswordDialog'
import { PropertiesDialog } from '../src/renderer/PropertiesDialog'
import { ProtectionDialog } from '../src/renderer/ProtectionDialog'
import type { TFunc } from '../src/renderer/i18n/locale'

const t = ((key: string) => key) as unknown as TFunc

let root: Root | null = null
let host: HTMLDivElement

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

afterEach(async () => {
  await act(async () => root?.unmount())
  root = null
  host.remove()
})

async function render(element: ReactElement): Promise<void> {
  host = document.createElement('div')
  document.body.appendChild(host)
  root = createRoot(host)
  await act(async () => {
    root!.render(element)
    await Promise.resolve()
  })
}

const inputs = () => [...host.querySelectorAll<HTMLInputElement>('.dlg-body input')]
const labels = () => [...host.querySelectorAll('.dlg-label')].map((el) => el.textContent)
const buttons = () => [...host.querySelectorAll<HTMLButtonElement>('.modal-actions button')]
const primary = () => host.querySelector<HTMLButtonElement>('.modal-actions .btn-primary')!

async function type(input: HTMLInputElement, value: string): Promise<void> {
  const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
  await act(async () => {
    set.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
}

const press = (target: EventTarget, key: string) =>
  act(async () => {
    target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }))
  })

/** the error stands right after the wrong field, and the field names it */
const explains = (field: Element): string | null => {
  const line = field.closest('.dlg-field')!.nextElementSibling!
  expect(line.classList.contains('pdf-field-error')).toBe(true)
  expect(field.getAttribute('aria-invalid')).toBe('true')
  expect(field.getAttribute('aria-describedby')!.split(' ')).toContain(line.id)
  return line.querySelector('[role="alert"]')?.textContent ?? null
}

const clickBackdrop = () =>
  act(async () => host.querySelector<HTMLElement>('.modal-backdrop')!.click())

describe('PropertiesDialog', () => {
  const doc = {
    getMetadata: () =>
      Promise.resolve({ info: { Title: 'T', Author: 'A', Subject: 'S', Keywords: 'K' } }),
  } as unknown as PDFDocumentProxy
  const base = { doc, fileName: 'a.pdf', fileSize: 2048, pageCount: 3, pending: null, t }

  it('lists the editable fields in Word order and applies them', async () => {
    const onApply = vi.fn()
    const onCancel = vi.fn()
    await render(createElement(PropertiesDialog, { ...base, readOnly: false, onCancel, onApply }))
    expect(labels().slice(0, 4)).toEqual(['propTitle', 'propSubject', 'propAuthor', 'propKeywords'])
    expect(inputs().map((i) => i.value)).toEqual(['T', 'S', 'A', 'K'])
    expect(host.querySelector('[data-tip="a.pdf"]')!.textContent).toBe('a.pdf')
    await clickBackdrop()
    expect(onCancel).not.toHaveBeenCalled()
    await type(inputs()[1]!, 'S2')
    await press(inputs()[1]!, 'Enter')
    expect(onApply).toHaveBeenCalledTimes(1)
    expect(onApply).toHaveBeenCalledWith({ title: 'T', subject: 'S2', author: 'A', keywords: 'K' })
  })

  it('has one primary button when read-only, and it closes', async () => {
    const onCancel = vi.fn()
    await render(
      createElement(PropertiesDialog, { ...base, readOnly: true, onCancel, onApply: () => {} }),
    )
    expect(inputs().every((i) => i.disabled)).toBe(true)
    expect(buttons()).toEqual([primary()])
    await act(async () => primary().click())
    expect(onCancel).toHaveBeenCalledTimes(1)
  })
})

describe('PasswordDialog', () => {
  const props = (over: object) => ({
    fileName: 'a.pdf',
    value: '',
    wrong: false,
    onChange: () => {},
    onSubmit: () => {},
    onCancel: () => {},
    ...over,
  })

  it('does not submit an empty password', async () => {
    const onSubmit = vi.fn()
    await render(createElement(PasswordDialog, props({ onSubmit })))
    expect(document.activeElement).toBe(inputs()[0])
    expect(primary().disabled).toBe(true)
    await press(inputs()[0]!, 'Enter')
    expect(onSubmit).not.toHaveBeenCalled()
  })

  it('submits once on Enter and cancels on Escape', async () => {
    const onSubmit = vi.fn()
    const onCancel = vi.fn()
    await render(createElement(PasswordDialog, props({ value: 'x', onSubmit, onCancel })))
    await press(inputs()[0]!, 'Enter')
    expect(onSubmit).toHaveBeenCalledTimes(1)
    await press(inputs()[0]!, 'Escape')
    expect(onCancel).toHaveBeenCalledTimes(1)
  })

  it('marks a wrong password and reveals the text with the caret kept', async () => {
    await render(createElement(PasswordDialog, props({ value: 'secret', wrong: true })))
    const input = inputs()[0]!
    expect(input.className).toBe('invalid')
    expect(host.querySelector('.fld.has-error [role="alert"]')!.id).toBe(
      input.getAttribute('aria-describedby'),
    )
    expect(document.activeElement).toBe(input)
    input.setSelectionRange(2, 4)
    await act(async () => host.querySelector<HTMLButtonElement>('.pwd-eye')!.click())
    expect(input.type).toBe('text')
    expect([input.selectionStart, input.selectionEnd]).toEqual([2, 4])
  })
})

describe('ProtectionDialog', () => {
  const permissions = { printing: true, modifying: true, annotating: true, copying: true }

  it('asks for matching passwords, then applies them with the permissions', async () => {
    const onApply = vi.fn()
    await render(
      createElement(ProtectionDialog, {
        t,
        hasPassword: false,
        permissions,
        onApply,
        onRemove: () => {},
        onClose: () => {},
      }),
    )
    expect(buttons().map((b) => b.textContent)).toEqual(['cancel', 'protectApply'])
    const [password, confirm, printing] = inputs()
    expect(primary().disabled).toBe(true)
    await type(password!, 'pw')
    expect(primary().disabled).toBe(true)
    await act(async () => confirm!.focus())
    await type(confirm!, 'p')
    expect(host.querySelector('[role="alert"]')).toBeNull()
    expect(primary().disabled).toBe(true)
    await act(async () => password!.focus())
    expect(host.querySelector('[role="alert"]')).not.toBeNull()
    await act(async () => confirm!.focus())
    await type(confirm!, 'px')
    expect(primary().disabled).toBe(true)
    await press(password!, 'Enter')
    expect(onApply).not.toHaveBeenCalled()
    expect(explains(confirm!)).toBe('protectMismatch')
    expect(document.activeElement).toBe(confirm)
    expect(host.querySelector('.pdf-dlg-note')!.textContent).toBe('protectSetHint')
    await type(confirm!, 'pw')
    expect(host.querySelector('[role="alert"]')).toBeNull()
    await act(async () => printing!.click())
    await act(async () => primary().click())
    expect(onApply).toHaveBeenCalledWith({
      userPassword: 'pw',
      ownerPassword: 'pw',
      permissions: { ...permissions, printing: false },
    })
  })

  it('offers to remove an existing protection', async () => {
    const onRemove = vi.fn()
    await render(
      createElement(ProtectionDialog, {
        t,
        hasPassword: true,
        permissions,
        onApply: () => {},
        onRemove,
        onClose: () => {},
      }),
    )
    expect(buttons().map((b) => b.textContent)).toEqual(['protectRemove', 'cancel', 'protectApply'])
    await act(async () => buttons()[0]!.click())
    expect(onRemove).toHaveBeenCalledTimes(1)
  })
})

describe('LinkDialog', () => {
  it('takes an address on one tab and a page on the other', async () => {
    const onApply = vi.fn()
    await render(createElement(LinkDialog, { t, pageCount: 5, onCancel: () => {}, onApply }))
    const [url, page] = inputs()
    const [web, doc] = host.querySelectorAll<HTMLButtonElement>('[role="tab"]')
    const panels = [...host.querySelectorAll('.dlg-panel')]
    const hidden = () => panels.map((panel) => panel.hasAttribute('inert'))
    expect([web!.textContent, doc!.textContent]).toEqual(['linkTabWeb', 'linkTabDoc'])
    expect(hidden()).toEqual([false, true])
    expect(document.activeElement).toBe(url)
    expect(primary().disabled).toBe(true)
    await type(url!, 'www.example.com')
    await press(url!, 'Enter')
    expect(onApply).toHaveBeenLastCalledWith({ url: 'https://www.example.com' })
    await type(url!, 'http')
    expect(url!.getAttribute('aria-invalid')).toBe('false')
    await type(url!, 'example.com')
    expect(explains(url!)).toBe('linkUrlErr')
    expect(primary().disabled).toBe(true)
    // what the other tab holds does not count, and neither does its error
    await act(async () => doc!.click())
    expect(hidden()).toEqual([true, false])
    expect(doc!.getAttribute('aria-selected')).toBe('true')
    expect(host.querySelector('[role="alert"]')).toBeNull()
    expect(primary().disabled).toBe(true)
    await type(page!, '9')
    expect(explains(page!)).toBe('numberRangeErr')
    expect(primary().disabled).toBe(true)
    await type(page!, '4')
    await act(async () => primary().click())
    expect(onApply).toHaveBeenLastCalledWith({ destPage: 4 })
    await act(async () => web!.click())
    expect(url!.value).toBe('example.com')
    expect(primary().disabled).toBe(true)
  })
})
