// @vitest-environment jsdom
import { act, createElement, useState } from 'react'
import { createRoot } from 'react-dom/client'
import { describe, expect, it, vi } from 'vitest'
import { AiSelectionAsk } from '../src/renderer/ai/AiSelectionAsk'
import { t } from '../src/renderer/i18n/locale'
import {
  clipToViewport,
  isSelectionDrag,
  selectionAskPosition,
} from '../src/renderer/ai/selection-ask'

const viewport = { left: 100, top: 50, right: 900, bottom: 650 }

describe('selection Ask AI gesture', () => {
  it('ignores click jitter and accepts a deliberate drag', () => {
    expect(isSelectionDrag({ x: 20, y: 20 }, { x: 22, y: 21 })).toBe(false)
    expect(isSelectionDrag({ x: 20, y: 20 }, { x: 24, y: 20 })).toBe(true)
  })

  it('places the trigger after the drag endpoint when there is room', () => {
    expect(selectionAskPosition({ x: 300, y: 200 }, viewport, 92, 32)).toEqual({
      left: 308,
      top: 208,
    })
  })

  it('flips and clamps the trigger at the grid edges', () => {
    expect(selectionAskPosition({ x: 895, y: 645 }, viewport, 92, 32)).toEqual({
      left: 795,
      top: 605,
    })
  })

  it('uses the measured localized-label width when clamping', () => {
    const position = selectionAskPosition({ x: 895, y: 200 }, viewport, 220, 32)
    expect(position.left).toBe(667)
    expect(position.left + 220).toBeLessThanOrEqual(viewport.right - 4)
  })
})

it('dismisses the selection trigger without sending a prompt or changing the range', () => {
  const send = vi.fn()
  const container = document.body.appendChild(document.createElement('div'))
  const root = createRoot(container)
  const range = 'A1:A11'
  const anchor = { pointer: { x: 140, y: 250 }, bounds: viewport }
  const globals = globalThis as typeof globalThis & {
    IS_REACT_ACT_ENVIRONMENT: boolean | undefined
  }
  const previous = globals.IS_REACT_ACT_ENVIRONMENT
  globals.IS_REACT_ACT_ENVIRONMENT = true
  function SheetSelection() {
    const [visible, setVisible] = useState(true)
    return createElement(
      'section',
      { 'data-selection': range },
      visible
        ? createElement(AiSelectionAsk, {
            anchor,
            range,
            draft: { current: '' },
            onSend: send,
            onDismiss: () => setVisible(false),
          })
        : null,
    )
  }
  try {
    act(() => root.render(createElement(SheetSelection)))
    expect(container.querySelector('.ai-ask-trigger')).not.toBeNull()
    const close = container.querySelector<HTMLButtonElement>(
      `button[aria-label="${t('appClose')}"]`,
    )
    expect(close).not.toBeNull()
    act(() => close!.click())
    expect(container.querySelector('.ai-ask-trigger')).toBeNull()
    expect(container.firstElementChild?.getAttribute('data-selection')).toBe(range)
    expect(send).not.toHaveBeenCalled()
  } finally {
    act(() => root.unmount())
    container.remove()
    globals.IS_REACT_ACT_ENVIRONMENT = previous
  }
})

describe('selection Ask AI popover', () => {
  const selection = { left: 200, top: 100, right: 400, bottom: 160 }

  function withPopover(
    run: (ctx: {
      box: () => HTMLElement | null
      field: () => HTMLInputElement
      type: (value: string) => void
      open: () => void
      send: ReturnType<typeof vi.fn>
      draft: { current: string }
    }) => void,
  ) {
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
    const container = document.body.appendChild(document.createElement('div'))
    const root = createRoot(container)
    const send = vi.fn()
    const draft = { current: '' }
    const box = () => container.querySelector<HTMLElement>('.ai-ask-pop')
    const field = () => container.querySelector<HTMLInputElement>('.ai-ask-pop-input')!
    const open = () => {
      act(() => root.render(null))
      act(() =>
        root.render(
          createElement(AiSelectionAsk, {
            anchor: { pointer: { x: 390, y: 150 }, bounds: viewport, selection },
            range: 'A1:B3',
            draft,
            onSend: send,
            onDismiss: () => root.render(null),
          }),
        ),
      )
      act(() => container.querySelector<HTMLButtonElement>('.ai-ask-trigger')!.click())
    }
    const type = (value: string) =>
      act(() => {
        const proto = HTMLInputElement.prototype
        Object.getOwnPropertyDescriptor(proto, 'value')!.set!.call(field(), value)
        field().dispatchEvent(new Event('input', { bubbles: true }))
      })
    try {
      open()
      run({ box, field, type, open, send, draft })
    } finally {
      act(() => root.unmount())
      container.remove()
      vi.unstubAllGlobals()
    }
  }

  it('lines up with the selected cells and names the range', () => {
    withPopover(({ box }) => {
      expect(box()!.style.left).toBe('200px')
      expect(box()!.style.top).toBe('168px')
      expect(box()!.getAttribute('aria-label')).toContain('A1:B3')
    })
  })

  it('runs a quick action at once', () => {
    withPopover(({ box, send }) => {
      act(() => box()!.querySelector<HTMLButtonElement>('.ai-ask-item')!.click())
      expect(send).toHaveBeenCalledWith(t('aiAnalyzePrompt'))
      expect(box()).toBeNull()
    })
  })

  it('sends on Enter, has no queue and keeps an unsent request', () => {
    withPopover(({ box, field, type, open, send, draft }) => {
      type('sum it up')
      expect(box()!.querySelector('.ai-ask-item')).toBeNull()
      act(() => void document.body.dispatchEvent(new Event('pointerdown', { bubbles: true })))
      expect(box()).toBeNull()
      open()
      expect(field().value).toBe('sum it up')
      act(() => {
        field().dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
      })
      expect(send).toHaveBeenCalledWith('sum it up')
      expect(draft.current).toBe('')
    })
  })

  it('cuts the selection to the grid', () => {
    const tall = { left: 0, top: 0, right: 400, bottom: 9000 }
    expect(clipToViewport(tall, viewport)).toEqual({ left: 100, top: 50, right: 400, bottom: 650 })
    expect(clipToViewport({ left: 0, top: 0, right: 50, bottom: 9 }, viewport)).toBeNull()
  })
})
