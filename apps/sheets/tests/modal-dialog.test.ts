// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'

import { AllowEditRangesDialog } from '../src/renderer/AllowEditRangesDialog'
import { GoToDialog } from '../src/renderer/GoToDialog'
import { SubtotalDialog } from '../src/renderer/SubtotalDialog'
import { RecoveryDialog } from '../src/renderer/RecoveryDialog'
import { trapTab, useModalDialog } from '../src/renderer/modal-dialog'

let root: Root | null = null
let container: HTMLDivElement | null = null

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

afterEach(async () => {
  if (root) await act(async () => root?.unmount())
  container?.remove()
  root = null
  container = null
  document.body.innerHTML = ''
})

async function mount(element: React.ReactElement): Promise<HTMLDivElement> {
  container = document.createElement('div')
  document.body.appendChild(container)
  root = createRoot(container)
  await act(async () => {
    root!.render(element)
    await Promise.resolve()
  })
  return container
}

const keydown = (target: EventTarget, init: KeyboardEventInit): boolean =>
  target.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init }))

describe('Sheets modal dialogs', () => {
  it('Go To: aria-modal, Escape closes from the input and from body, Tab stays inside', async () => {
    const opener = document.createElement('button')
    document.body.appendChild(opener)
    opener.focus()
    const onClose = vi.fn()
    const host = await mount(createElement(GoToDialog, { names: [], onGo: () => null, onClose }))
    const dialog = host.querySelector<HTMLElement>('[role="dialog"]')!
    expect(dialog.getAttribute('aria-modal')).toBe('true')

    const input = dialog.querySelector('input')!
    expect(document.activeElement).toBe(input)
    await act(async () => void keydown(input, { key: 'Escape' }))
    expect(onClose).toHaveBeenCalledTimes(1)

    ;(document.activeElement as HTMLElement).blur()
    await act(async () => void keydown(window, { key: 'Escape' }))
    expect(onClose).toHaveBeenCalledTimes(2)

    // Go is disabled while the reference is empty, so Cancel ends the Tab order
    expect(dialog.querySelector<HTMLButtonElement>('.modal-actions .primary')!.disabled).toBe(true)
    const last = dialog.querySelector<HTMLButtonElement>('.modal-actions button:not(.primary)')!
    last.focus()
    await act(async () => void keydown(last, { key: 'Tab' }))
    expect(document.activeElement).toBe(input)
    await act(async () => void keydown(input, { key: 'Tab', shiftKey: true }))
    expect(document.activeElement).toBe(last)

    await act(async () => root!.unmount())
    root = null
    expect(document.activeElement).toBe(opener)
  })

  it('Subtotal: focuses the first control on open and returns focus to the opener on close', async () => {
    const opener = document.createElement('button')
    document.body.appendChild(opener)
    opener.focus()
    const fields = [
      { colIndex: 0, label: 'Region' },
      { colIndex: 1, label: 'Sales' },
    ]
    const host = await mount(
      createElement(SubtotalDialog, { fields, onCreate: () => null, onClose: () => {} }),
    )
    const dialog = host.querySelector<HTMLElement>('[role="dialog"]')!
    expect(dialog.getAttribute('aria-modal')).toBe('true')
    expect(dialog.contains(document.activeElement)).toBe(true)
    await act(async () => root!.unmount())
    root = null
    expect(document.activeElement).toBe(opener)
  })

  it('keeps focus on an autoFocus child that is not the first control', async () => {
    const host = await mount(
      createElement(AllowEditRangesDialog, {
        ranges: [{ name: 'Range1', sqref: 'A1:B2' }],
        defaultRef: 'C3',
        onApply: () => null,
        onClose: () => {},
      }),
    )
    const dialog = host.querySelector<HTMLElement>('[role="dialog"]')!
    const first = dialog.querySelector<HTMLElement>('button, input')!
    const autoFocused = dialog.querySelectorAll('input')[1]!
    expect(document.activeElement).not.toBe(first)
    expect(document.activeElement).toBe(autoFocused)
  })

  it('Tab from body (after clicking non-focusable chrome) re-enters the card', async () => {
    const host = await mount(
      createElement(GoToDialog, { names: [], onGo: () => null, onClose: () => {} }),
    )
    const dialog = host.querySelector<HTMLElement>('[role="dialog"]')!
    const input = dialog.querySelector('input')!
    const cancel = dialog.querySelector<HTMLButtonElement>('.modal-actions button:not(.primary)')!
    input.blur()
    expect(document.activeElement).toBe(document.body)
    await act(async () => void keydown(window, { key: 'Tab' }))
    expect(document.activeElement).toBe(input)
    input.blur()
    await act(async () => void keydown(window, { key: 'Tab', shiftKey: true }))
    expect(document.activeElement).toBe(cancel)
  })

  it('trapTab swallows Tab when the card has no focusable control', () => {
    const card = document.createElement('div')
    const event = { shiftKey: false, preventDefault: vi.fn() }
    trapTab(card, event)
    expect(event.preventDefault).toHaveBeenCalled()
  })
})

describe('a dialog over another dialog', () => {
  const onLower = vi.fn()
  const onUpper = vi.fn()

  function Card({
    name,
    floating,
    onClose,
  }: {
    readonly name: string
    readonly floating?: boolean
    readonly onClose: () => void
  }): React.ReactElement {
    const modal = useModalDialog(onClose)
    return createElement(
      'div',
      { className: floating ? undefined : 'dialog-backdrop' },
      createElement(
        'div',
        { role: 'dialog', id: name, ...modal },
        ['first', 'middle', 'last'].map((id) =>
          createElement('button', { key: id, id: `${name}-${id}` }),
        ),
      ),
    )
  }

  const at = (id: string): HTMLElement => document.getElementById(id)!
  const press = async (key: string, shiftKey = false): Promise<boolean> => {
    let passed = true
    await act(async () => {
      passed = keydown(document.activeElement ?? document.body, { key, shiftKey })
    })
    return passed
  }

  async function mountStack(upper: React.ReactElement, floating = false): Promise<void> {
    onLower.mockClear()
    onUpper.mockClear()
    const lower = createElement(Card, { key: 'lower', name: 'lower', floating, onClose: onLower })
    await mount(createElement('div', null, lower))
    at('lower-middle').focus()
    await act(async () => root!.render(createElement('div', null, lower, upper)))
  }
  const upperCard = createElement(Card, { key: 'upper', name: 'upper', onClose: onUpper })

  it('leaves Tab between two controls of the upper one to the browser', async () => {
    await mountStack(upperCard)
    at('upper-first').focus()
    expect(await press('Tab')).toBe(true)
    expect(document.activeElement).toBe(at('upper-first'))
  })

  it('cycles inside the upper one, also when the focus is on the page', async () => {
    await mountStack(upperCard)
    at('upper-last').focus()
    await press('Tab')
    expect(document.activeElement).toBe(at('upper-first'))
    await press('Tab', true)
    expect(document.activeElement).toBe(at('upper-last'))
    at('upper-last').blur()
    await press('Tab')
    expect(document.activeElement).toBe(at('upper-first'))
  })

  it('Escape closes the upper one only and the focus goes back to its opener', async () => {
    await mountStack(upperCard)
    await press('Escape')
    ;(document.activeElement as HTMLElement).blur()
    await press('Escape')
    expect(onUpper).toHaveBeenCalledTimes(2)
    expect(onLower).not.toHaveBeenCalled()

    const lower = createElement(Card, { key: 'lower', name: 'lower', onClose: onLower })
    await act(async () => root!.render(createElement('div', null, lower)))
    expect(document.activeElement).toBe(at('lower-middle'))
    await press('Escape')
    expect(onLower).toHaveBeenCalledTimes(1)
  })

  it('the recovery question keeps the keys over an open dialog', async () => {
    const onChoose = vi.fn()
    const prompt = {
      title: 'Restore?',
      body: 'A newer copy was kept.',
      restoreLabel: 'Restore',
      discardLabel: 'Discard',
      fileName: 'a.xlsx',
      savedAtMs: 0,
    }
    await mountStack(createElement(RecoveryDialog, { key: 'upper', prompt, onChoose }))
    const [discard, restore] = document.querySelectorAll('.question-dialog button')
    expect(document.activeElement).toBe(restore)
    await press('Tab')
    expect(document.activeElement).toBe(discard)
    await press('Escape')
    expect(onChoose.mock.calls).toEqual([[false]])
    expect(onLower).not.toHaveBeenCalled()
  })

  it('a floating window does not take Tab or Escape from another window', async () => {
    const other = createElement(
      'div',
      { key: 'o', role: 'dialog' },
      createElement('button', { id: 'other' }),
    )
    await mountStack(other, true)
    at('other').focus()
    expect(await press('Tab')).toBe(true)
    await press('Escape')
    expect(document.activeElement).toBe(at('other'))
    expect(onLower).not.toHaveBeenCalled()
  })
})
