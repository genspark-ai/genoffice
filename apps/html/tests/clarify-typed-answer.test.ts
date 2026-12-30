/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { ClarifyCard } from '../src/renderer/components/ClarifyCard'

let host: HTMLDivElement
let root: Root
const onSubmit = vi.fn()

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  onSubmit.mockClear()
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
  act(() =>
    root.render(
      createElement(ClarifyCard, {
        questions: [
          { id: 'a', label: 'First', options: ['x', 'y'] },
          { id: 'b', label: 'Last', options: ['m', 'n'] },
        ],
        onSubmit,
        onSkip: vi.fn(),
      }),
    ),
  )
})
afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
})

const field = () => host.querySelector<HTMLInputElement>('.ai-clarify-other')!
const label = () => host.querySelector('.ai-clarify-label')!.textContent
const next = () => host.querySelector<HTMLButtonElement>('.ai-clarify-next')
const type = (value: string) =>
  act(() => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(field(), value)
    field().dispatchEvent(new Event('input', { bubbles: true }))
  })
const enter = (init: KeyboardEventInit = {}) =>
  act(() => {
    field().dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, ...init }))
  })

it('offers Next once a single-select question has a typed answer', () => {
  expect(next()).toBeNull()
  type('Cola site')
  act(() => next()!.click())
  expect(label()).toBe('Last')
})

it('Enter sends a typed answer on, and submits from the last question', () => {
  type('Cola site')
  enter()
  expect(label()).toBe('Last')
  expect(onSubmit).not.toHaveBeenCalled()
  type('Bold')
  enter()
  expect(onSubmit).toHaveBeenCalledTimes(1)
  expect(onSubmit.mock.calls[0]![0]).toBe('First: Cola site\nLast: Bold')
})

it('Enter does nothing on a blank field or while an input method is composing', () => {
  enter()
  type('  ')
  enter()
  type('kekou')
  enter({ isComposing: true })
  expect(label()).toBe('First')
})
