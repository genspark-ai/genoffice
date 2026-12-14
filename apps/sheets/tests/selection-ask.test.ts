// @vitest-environment jsdom
import { act, createElement, useState } from 'react'
import { createRoot } from 'react-dom/client'
import { describe, expect, it, vi } from 'vitest'
import { AiSelectionAsk } from '../src/renderer/ai/AiSelectionAsk'
import { t } from '../src/renderer/i18n/locale'
import { isSelectionDrag, selectionAskPosition } from '../src/renderer/ai/selection-ask'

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
