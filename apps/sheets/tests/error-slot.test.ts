// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'

import { ConsolidateDialog } from '../src/renderer/ConsolidateDialog'
import { EncryptedWorkbookPasswordDialog } from '../src/renderer/EncryptedWorkbookPasswordDialog'
import { FieldError, fieldFailure } from '../src/renderer/error-text'
import { NameManagerDialog } from '../src/renderer/NameManagerDialog'
import { PageMarginsDialog } from '../src/renderer/PageMarginsDialog'

let root: Root | null = null

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

afterEach(async () => {
  await act(async () => root?.unmount())
  root = null
  document.body.innerHTML = ''
})

async function mount(element: React.ReactElement): Promise<void> {
  const container = document.body.appendChild(document.createElement('div'))
  root = createRoot(container)
  await act(async () => root!.render(element))
}

const press = (selector: string): Promise<void> =>
  act(async () => document.querySelector<HTMLButtonElement>(selector)!.click())

const type = (input: HTMLInputElement, value: string): Promise<void> =>
  act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })

/// The error stands right after the field's row, and the field names it.
function expectErrorUnder(input: HTMLInputElement): void {
  const alert = document.querySelector('[role="alert"]')!
  const slot = alert.closest('.dlg-error-slot')!
  expect(input.getAttribute('aria-invalid')).toBe('true')
  expect(document.getElementById(input.getAttribute('aria-describedby')!)).toBe(slot)
  expect(document.querySelectorAll('[aria-invalid="true"]')).toHaveLength(1)
}

describe('the place of a dialog error', () => {
  it('is kept before the error, and moves under the wrong field', async () => {
    const onCreate = vi.fn(() => null)
    await mount(
      createElement(ConsolidateDialog, {
        defaultReference: 'zz',
        targetLabel: 'A1',
        onCreate,
        onClose: () => {},
      }),
    )
    const input = document.querySelector<HTMLInputElement>('.consolidate-dlg input')!
    expect(document.querySelectorAll('.dlg-error-slot')).toHaveLength(1)
    expect(document.querySelector('[role="alert"]')).toBeNull()

    await press('.modal-actions .primary')
    expect(onCreate).not.toHaveBeenCalled()
    expectErrorUnder(input)
    expect(document.querySelectorAll('.dlg-error-slot')).toHaveLength(1)
    const ok = document.querySelector<HTMLButtonElement>('.modal-actions .primary')!
    expect(ok.disabled).toBe(true)

    await type(input, 'A1:C5')
    expect(ok.disabled).toBe(false)
    expect(document.querySelector('[role="alert"]')).toBeNull()
    expect(input.hasAttribute('aria-invalid')).toBe(false)
  })

  it('marks the one margin that is refused', async () => {
    const onCommand = vi.fn()
    const initial = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
    await mount(createElement(PageMarginsDialog, { initial, onCommand, onClose: () => {} }))
    const right = document.querySelector<HTMLInputElement>('[data-margin-edge="right"]')!
    await type(right, '999')
    await press('.modal-actions .primary')
    expect(onCommand).not.toHaveBeenCalled()
    expectErrorUnder(right)
  })

  it('stands under a name that is taken, and Add waits for another one', async () => {
    const onAction = vi.fn(() => ({ field: 'name' as const, text: 'Name already exists' }))
    await mount(
      createElement(NameManagerDialog, { names: [], sheets: [], onAction, onClose: () => {} }),
    )
    const [name, ref] = document.querySelectorAll<HTMLInputElement>('.name-manager-dlg input')
    await type(name!, 'Taken')
    await type(ref!, '=Sheet1!$A$1')
    await press('.name-manager-add')
    expectErrorUnder(name!)
    const add = document.querySelector<HTMLButtonElement>('.name-manager-add')!
    expect(add.disabled).toBe(true)
    await type(name!, 'Free')
    expect(add.disabled).toBe(false)
    expect(document.querySelector('[role="alert"]')).toBeNull()
  })

  it('leaves OK on where only the required value is missing', async () => {
    await mount(
      createElement(ConsolidateDialog, {
        defaultReference: '',
        targetLabel: 'A1',
        onCreate: () => null,
        onClose: () => {},
      }),
    )
    await press('.modal-actions .primary')
    expect(document.querySelector('[role="alert"]')).not.toBeNull()
    expect(document.querySelector<HTMLButtonElement>('.modal-actions .primary')!.disabled).toBe(
      false,
    )
  })

  it('marks a wrong password, but not the field of a damaged workbook', async () => {
    const dialog = (code: 'wrong-password' | 'damaged'): React.ReactElement =>
      createElement(EncryptedWorkbookPasswordDialog, {
        key: code,
        failure: { code, password: 'typed' },
        onSubmit: () => {},
        onClose: () => {},
      })
    await mount(dialog('wrong-password'))
    expectErrorUnder(document.querySelector('input')!)
    await act(async () => root!.render(dialog('damaged')))
    expect(document.querySelector('[role="alert"]')).not.toBeNull()
    expect(document.querySelector('[aria-invalid]')).toBeNull()
  })

  it('tells why a workbook did not open, and the general sentence without a reason', async () => {
    const dialog = (reason?: string): React.ReactElement =>
      createElement(EncryptedWorkbookPasswordDialog, {
        failure: { code: 'failed', reason, password: 'typed' },
        onSubmit: () => {},
        onClose: () => {},
      })
    const told = (): string => document.querySelector('[role="alert"]')!.textContent!
    await mount(dialog('Unable to read the workbook: no Workbook stream'))
    expect(told()).toBe('Unable to read the workbook: no Workbook stream')
    await act(async () => root!.render(dialog()))
    expect(told()).not.toBe('')
    expect(told()).not.toContain('stream')
  })
})

describe('fieldFailure', () => {
  it('keeps the field of a FieldError and has none for any other error', () => {
    expect(fieldFailure(new FieldError('range', 'Pick a range.'), 'Failed.')).toEqual({
      field: 'range',
      text: 'Pick a range.',
    })
    expect(fieldFailure('text', 'Failed.')).toEqual({ field: null, text: 'Failed.' })
  })
})
