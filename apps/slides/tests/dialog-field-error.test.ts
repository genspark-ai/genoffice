import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { RenameDialog } from '../src/renderer/components/FileToolsDialogs'
import { EquationDialog } from '../src/renderer/components/InsertDialogs'
import { RecordAudioDialog } from '../src/renderer/components/RecordAudioDialog'
import { ScreenshotDialog } from '../src/renderer/components/ScreenshotDialog'
import { SlideSizeDialog } from '../src/renderer/components/SlideSizeDialog'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

let root: Root
let container: HTMLElement
beforeEach(() => {
  container = document.createElement('div')
  document.body.appendChild(container)
  root = createRoot(container)
})
afterEach(() => {
  act(() => root.unmount())
  container.remove()
})

const mount = (element: ReactElement) => act(async () => root.render(element))
const api = (methods: Record<string, unknown>) => {
  ;(window as unknown as { slidesApi: unknown }).slidesApi = methods
}
const type = (input: HTMLInputElement, value: string) =>
  act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
const click = (el: Element) => act(async () => (el as HTMLElement).click())
const alerts = () => [...container.querySelectorAll('[role="alert"]')]
const slots = () => container.querySelectorAll('.dlg-error-slot').length
/** the one error on show is the one `field` names */
const expectErrorOf = (field: Element) => {
  expect(alerts()).toHaveLength(1)
  expect(alerts()[0]!.id).not.toBe('')
  expect(field.getAttribute('aria-describedby')).toBe(alerts()[0]!.id)
}

describe('an error stands under its field, in a place kept for it', () => {
  it('Page Setup: under the side that is wrong, the first when both are', async () => {
    await mount(
      createElement(SlideSizeDialog, {
        initial: { cx: 12192000, cy: 6858000 },
        defaultUnit: 'cm' as const,
        onApply: vi.fn(),
        onClose: vi.fn(),
      }),
    )
    const [width, height] = container.querySelectorAll<HTMLInputElement>('.spin-field input')
    expect([slots(), alerts().length]).toEqual([1, 0])
    const under = (side: Element) =>
      alerts()[0]!.parentElement!.previousElementSibling!.contains(side)
    for (const side of [width!, height!]) {
      const good = side.value
      await type(side, '0')
      expectErrorOf(side)
      expect(slots()).toBe(1)
      expect(side.getAttribute('aria-invalid')).toBe('true')
      expect(alerts()[0]!.textContent).toMatch(/2\.54.*142\.24/)
      expect(under(side)).toBe(true)
      await type(side, good)
      expect([slots(), alerts().length]).toEqual([1, 0])
      expect(side.hasAttribute('aria-describedby')).toBe(false)
    }
    await type(height!, '0')
    await type(width!, '0')
    expectErrorOf(width!)
    expect(under(width!)).toBe(true)
    expect(height!.getAttribute('aria-invalid')).toBe('true')
  })

  it('Rename: the refused name', async () => {
    await mount(
      createElement(RenameDialog, {
        name: 'deck',
        onRename: async () => ({ ok: false as const, error: 'exists' as const }),
        onClose: vi.fn(),
      }),
    )
    const name = container.querySelector<HTMLInputElement>('input[name="file-name"]')!
    expect([slots(), alerts().length]).toEqual([1, 0])
    await click(container.querySelector('.primary')!)
    expectErrorOf(name)
    expect(name.getAttribute('aria-invalid')).toBe('true')
    await type(name, 'other')
    expect([slots(), alerts().length]).toEqual([1, 0])
  })

  it('Equation: the formula that cannot be read', async () => {
    await mount(createElement(EquationDialog, { onInsert: vi.fn(), onClose: vi.fn() }))
    const latex = container.querySelector<HTMLInputElement>('.eq-latex')!
    await type(latex, '\\frac{a}{b')
    expectErrorOf(latex)
    expect(latex.getAttribute('aria-invalid')).toBe('true')
    await type(latex, '\\frac{a}{b}')
    expect([slots(), alerts().length]).toEqual([1, 0])
    expect(container.querySelector('.eq-live math')).not.toBeNull()
  })

  it('Record Audio: the Record button when there is no microphone', async () => {
    api({ microphoneAccess: async () => false })
    await mount(createElement(RecordAudioDialog, { onInsert: vi.fn(), onClose: vi.fn() }))
    const record = container.querySelector('.record-audio-row button')!
    expect([slots(), alerts().length]).toEqual([1, 0])
    await click(record)
    expectErrorOf(record)
  })

  it('Screenshot: the message outlives the list being read again', async () => {
    const screenSources = vi.fn(async () => ({
      status: 'ok' as const,
      sources: ['1', '2'].map((n) => ({
        id: `window:${n}`,
        name: n,
        kind: 'window' as const,
        thumbnail: '',
      })),
    }))
    api({ screenSources, captureScreenSource: async () => null })
    await mount(createElement(ScreenshotDialog, { onInsert: vi.fn(), onClose: vi.fn() }))
    const second = () => container.querySelectorAll('.screenshot-grid button')[1]!
    await click(second())
    expect(screenSources).toHaveBeenCalledTimes(2)
    expectErrorOf(second())
    expect(alerts()[0]!.previousElementSibling).toBe(second())
    await click(container.querySelector('.modal-actions button')!)
    expect([slots(), alerts().length]).toEqual([1, 0])
  })
})
