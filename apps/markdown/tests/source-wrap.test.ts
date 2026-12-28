// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'

import { SourcePane } from '../src/renderer/components/SourcePane'
import { normalizeSourceWrap } from '../src/shared/source-wrap'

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

async function open(props: Record<string, unknown> = {}): Promise<HTMLDivElement> {
  container = document.createElement('div')
  document.body.appendChild(container)
  root = createRoot(container)
  await act(async () => {
    root!.render(
      createElement(SourcePane, {
        value: '# Title\n\nA paragraph',
        onChange: () => undefined,
        onFocusChange: () => undefined,
        ...props,
      }),
    )
    await Promise.resolve()
  })
  return container
}

const textareaOf = (container: HTMLElement) =>
  container.querySelector<HTMLTextAreaElement>('textarea.source-textarea')!
const toggleOf = (container: HTMLElement) =>
  container.querySelector<HTMLButtonElement>('button.source-wrap-toggle')

describe('normalizeSourceWrap', () => {
  it('is on for true only', () => {
    expect(normalizeSourceWrap(true)).toBe(true)
    expect(normalizeSourceWrap(false)).toBe(false)
    expect(normalizeSourceWrap(undefined)).toBe(false)
    expect(normalizeSourceWrap(null)).toBe(false)
    // a settings file that holds anything else reads as off
    expect(normalizeSourceWrap('true')).toBe(false)
    expect(normalizeSourceWrap(1)).toBe(false)
  })
})

describe('SourcePane line wrapping', () => {
  it('keeps lines intact by default, with the switch off', async () => {
    const container = await open({ wrap: false, onToggleWrap: () => undefined })
    const textarea = textareaOf(container)
    expect(textarea.getAttribute('wrap')).toBe('off')
    expect(textarea.classList.contains('wrap')).toBe(false)
    expect(toggleOf(container)?.getAttribute('aria-pressed')).toBe('false')
  })

  it('folds long lines once the switch is on', async () => {
    const container = await open({ wrap: true, onToggleWrap: () => undefined })
    const textarea = textareaOf(container)
    expect(textarea.getAttribute('wrap')).toBeNull()
    expect(textarea.classList.contains('wrap')).toBe(true)
    expect(toggleOf(container)?.getAttribute('aria-pressed')).toBe('true')
    // the switch changes how the text is shown, not the text
    expect(textarea.value).toBe('# Title\n\nA paragraph')
  })

  it('hands the switch to the owner without taking the caret out of the text', async () => {
    const onToggleWrap = vi.fn()
    const container = await open({ wrap: false, onToggleWrap })
    const toggle = toggleOf(container)!
    // the press is cancelled before it can move focus, so the caret stays
    const down = new MouseEvent('mousedown', { bubbles: true, cancelable: true })
    toggle.dispatchEvent(down)
    expect(down.defaultPrevented).toBe(true)
    await act(async () => toggle.click())
    expect(onToggleWrap).toHaveBeenCalledTimes(1)
  })

  it('shows no switch without an owner to hand it to', async () => {
    const container = await open()
    expect(toggleOf(container)).toBeNull()
    expect(textareaOf(container).getAttribute('wrap')).toBe('off')
  })
})
