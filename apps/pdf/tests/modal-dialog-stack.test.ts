/** A dialog over another dialog: the top one alone has the keys, wherever it stands in the document */
import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'
import { useModalDialog } from '../src/renderer/modal-dialog'

function Dialog({
  name,
  onCancel,
  onOk,
  children,
}: {
  name: string
  onCancel: () => void
  onOk: () => void
  children?: ReactElement | null
}) {
  const ref = useModalDialog(onCancel)
  return createElement(
    'div',
    { className: 'modal-backdrop' },
    createElement(
      'div',
      { ref, className: name },
      createElement('input', { id: `${name}-field` }),
      createElement(
        'div',
        { className: 'modal-actions' },
        createElement('button', { id: `${name}-ok`, className: 'btn-primary', onClick: onOk }),
      ),
      children,
    ),
  )
}

let root: Root
let host: HTMLDivElement
const cancel = { lower: vi.fn(), upper: vi.fn() }
const ok = { lower: vi.fn(), upper: vi.fn() }

const make = (name: 'lower' | 'upper', children?: ReactElement | null) =>
  createElement(Dialog, { key: name, name, onCancel: cancel[name], onOk: ok[name], children })
const render = (...dialogs: (ReactElement | null)[]) =>
  act(async () => root.render(createElement('div', null, dialogs)))
const el = (id: string) => document.getElementById(id)!
const press = (key: string, init: KeyboardEventInit = {}) =>
  act(async () => {
    document.activeElement!.dispatchEvent(
      new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...init }),
    )
  })

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

beforeEach(() => {
  vi.clearAllMocks()
  host = document.createElement('div')
  document.body.appendChild(host)
  root = createRoot(host)
})

afterEach(async () => {
  await act(async () => root.unmount())
  host.remove()
})

describe.each([
  ['after the lower one', async () => render(make('lower'), make('upper'))],
  ['before the lower one', async () => render(make('upper'), make('lower'))],
  ['inside the lower one', async () => render(make('lower', make('upper')))],
])('a dialog that stands %s', (_where, open) => {
  beforeEach(async () => {
    await render(make('lower'))
    el('lower-ok').focus()
    await open()
  })

  it('takes the focus and lies on top', () => {
    expect(document.activeElement).toBe(el('upper-field'))
    const z = (name: string) =>
      Number(host.querySelector<HTMLElement>(`.${name}`)!.parentElement!.style.zIndex) || 100
    expect(z('upper')).toBeGreaterThan(z('lower'))
  })

  it('keeps Tab and Shift+Tab', async () => {
    await press('Tab', { shiftKey: true })
    expect(document.activeElement).toBe(el('upper-ok'))
    await press('Tab')
    expect(document.activeElement).toBe(el('upper-field'))
  })

  it.each([
    ['the page', () => (document.activeElement as HTMLElement).blur()],
    ['the lower dialog', () => el('lower-field').focus()],
  ])('takes Tab back from %s', async (_from, lose) => {
    lose()
    await press('Tab')
    expect(document.activeElement).toBe(el('upper-field'))
    lose()
    await press('Tab', { shiftKey: true })
    expect(document.activeElement).toBe(el('upper-ok'))
  })

  it('has Enter and Escape for itself', async () => {
    await press('Enter')
    expect(ok.upper).toHaveBeenCalledTimes(1)
    expect(ok.lower).not.toHaveBeenCalled()
    await press('Escape')
    expect(cancel.upper).toHaveBeenCalledTimes(1)
    expect(cancel.lower).not.toHaveBeenCalled()
  })

  it('gives the focus and the keys back', async () => {
    await render(make('lower'))
    expect(document.activeElement).toBe(el('lower-ok'))
    await press('Tab')
    expect(document.activeElement).toBe(el('lower-field'))
    await press('Escape')
    expect(cancel.lower).toHaveBeenCalledTimes(1)
  })
})

it('keeps an Escape it refuses from the page', async () => {
  function Busy() {
    const ref = useModalDialog(cancel.lower, { escape: false })
    return createElement('div', { ref }, createElement('input'))
  }
  const page = vi.fn()
  window.addEventListener('keydown', page)
  await render(createElement(Busy, { key: 'busy' }))
  await press('Escape')
  window.removeEventListener('keydown', page)
  expect(cancel.lower).not.toHaveBeenCalled()
  expect(page).not.toHaveBeenCalled()
})

it('leaves Tab to the page once no dialog is open', async () => {
  await render(make('lower'))
  await render()
  const event = new KeyboardEvent('keydown', { key: 'Tab', bubbles: true, cancelable: true })
  document.body.dispatchEvent(event)
  expect(event.defaultPrevented).toBe(false)
})
