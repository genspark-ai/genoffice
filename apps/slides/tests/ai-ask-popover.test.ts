/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { AiAskPopover, type AskTarget } from '../src/renderer/components/AiAskPopover'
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

const target = (desc: AskTarget['desc']): AskTarget => ({ id: 'a', sourceId: 'a', desc })
const TEXT = target({ type: 'shape', text: 'Title' })

function mount(targets = [TEXT], queueFull = false, draft = '') {
  const calls = { onSendNow: vi.fn(), onQueueAdd: vi.fn(), onDraft: vi.fn(), onClose: vi.fn() }
  const getAnchorRect = () => ({
    left: 100,
    top: 100,
    right: 300,
    bottom: 140,
    viewTop: 0,
    viewBottom: 700,
  })
  act(() =>
    root.render(
      createElement(AiAskPopover, { targets, draft, getAnchorRect, queueFull, ...calls }),
    ),
  )
  return calls
}

it('names its target for screen readers only', () => {
  mount()
  const dialog = host.querySelector('[role="dialog"]')!
  expect(dialog.getAttribute('aria-label')).toBeTruthy()
  expect(host.textContent).not.toContain(dialog.getAttribute('aria-label'))
})

it('runs a text action at once', () => {
  const calls = mount()
  act(() => items()[0]!.click())
  expect(calls.onSendNow).toHaveBeenCalledWith(t('aiChipPolish'))
  expect(calls.onQueueAdd).not.toHaveBeenCalled()
})

it('puts an action that needs details into the field', () => {
  const calls = mount([target({ type: 'picture' })])
  act(() => items()[0]!.click())
  expect(calls.onSendNow).not.toHaveBeenCalled()
  expect(field().value).toBe(t('aiChipReplaceImage'))
})

it('sends on Enter and queues only when asked to', () => {
  const calls = mount()
  type('shorter')
  act(() => host.querySelector<HTMLButtonElement>('.ai-ask-queue')!.click())
  expect(calls.onQueueAdd).toHaveBeenCalledWith('shorter')
  expect(calls.onSendNow).not.toHaveBeenCalled()
  enter()
  expect(calls.onSendNow).toHaveBeenCalledWith('shorter')
})

it('still sends when the queue is full', () => {
  const calls = mount([TEXT], true)
  type('shorter')
  expect(host.querySelector<HTMLButtonElement>('.ai-ask-queue')!.disabled).toBe(true)
  enter()
  expect(calls.onSendNow).toHaveBeenCalledWith('shorter')
})

it('keeps an unsent request as a draft on an outside press', () => {
  const calls = mount()
  type('later')
  pressOutside()
  expect(calls.onDraft).toHaveBeenLastCalledWith('later')
  expect(calls.onClose).toHaveBeenCalledTimes(1)
  expect(calls.onQueueAdd).not.toHaveBeenCalled()
  act(() => root.render(null))
  mount([TEXT], false, 'later')
  expect(field().value).toBe('later')
})
