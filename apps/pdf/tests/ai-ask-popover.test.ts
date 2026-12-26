/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { AiAskPopover } from '../src/renderer/AiAskPopover'
import { t } from '../src/renderer/i18n/locale'

let host: HTMLDivElement
let root: Root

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

const field = () => host.querySelector<HTMLInputElement>('.ai-ask-pop-input')!
const items = () => [...host.querySelectorAll<HTMLButtonElement>('.ai-ask-item')]
const type = (value: string) =>
  act(() => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(field(), value)
    field().dispatchEvent(new Event('input', { bubbles: true }))
  })
const enter = () =>
  act(() => {
    field().dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
  })
const pressOutside = () =>
  act(() => {
    document.body.dispatchEvent(new Event('pointerdown', { bubbles: true }))
  })

function mount(readOnly = false) {
  const calls = { onSend: vi.fn(), onDraft: vi.fn(), onClose: vi.fn() }
  const rect = { left: 100, top: 100, right: 300, bottom: 140 }
  act(() =>
    root.render(
      createElement(AiAskPopover, { rect, excerpt: 'Hello', readOnly, draft: '', ...calls }),
    ),
  )
  return calls
}

it('runs a reading action with its full instruction under a short label', () => {
  const calls = mount()
  expect(items()[0]!.textContent).toBe(t('aiAskExplain'))
  act(() => items()[0]!.click())
  expect(calls.onSend).toHaveBeenCalledWith(t('aiChipExplain'))
})

it('leaves how to rewrite to the user, and hides it in a read-only document', () => {
  const calls = mount()
  act(() => items()[3]!.click())
  expect(calls.onSend).not.toHaveBeenCalled()
  expect(field().value).toBe(t('aiChipRewritePassage'))
  type('')
  mount(true)
  expect(items()).toHaveLength(3)
})

it('sends on Enter, offers no queue and keeps an unsent request', () => {
  const calls = mount()
  type('why?')
  expect(items()).toHaveLength(0)
  pressOutside()
  expect(calls.onDraft).toHaveBeenLastCalledWith('why?')
  expect(calls.onClose).toHaveBeenCalledTimes(1)
  enter()
  expect(calls.onSend).toHaveBeenCalledWith('why?')
})
