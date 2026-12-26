import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

// drawing a slide needs a canvas
vi.mock('../src/renderer/SlideThumb', () => ({ SlideThumb: () => null }))

import { PasteSpecialDialog } from '../src/renderer/components/PasteSpecialDialog'
import { PickList } from '../src/renderer/components/PickList'
import { ZoomDialog } from '../src/renderer/components/ZoomDialog'
import { t } from '../src/renderer/i18n/locale'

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
const key = (el: Element, name: string) =>
  act(async () => void el.dispatchEvent(new KeyboardEvent('keydown', { key: name, bubbles: true })))

describe('dialogs laid out as in PowerPoint', () => {
  it('Paste Special explains the format chosen', async () => {
    await mount(
      createElement(PasteSpecialDialog, {
        formats: ['html', 'text', 'slide-theme'],
        onPaste: vi.fn(),
        onClose: vi.fn(),
      }),
    )
    const list = container.querySelector('[role="listbox"]')!
    const hint = () => document.getElementById(list.getAttribute('aria-describedby')!)!.textContent
    expect(hint()).toBe(t('ribbonPasteSpecialHint', { format: t('ribbonPasteFormatHtml') }))
    await key(list, 'ArrowDown')
    expect(hint()).toBe(t('ribbonPasteSpecialHint', { format: t('ribbonPasteFormatText') }))
    await key(list, 'ArrowDown')
    expect(hint()).toBe(t('ribbonPasteSpecialHintTheme'))
  })

  it('a list without a choice is entered at its first row and the arrows choose', async () => {
    const onPick = vi.fn()
    await mount(
      createElement(PickList, {
        label: 'Shows',
        items: ['One', 'Two'],
        picked: -1,
        autoFocus: true,
        onPick,
        onSubmit: vi.fn(),
      }),
    )
    const [first] = container.querySelectorAll('[role="option"]')
    expect(document.activeElement).toBe(first)
    expect(container.querySelector('[aria-selected="true"]')).toBeNull()
    await key(first!, 'ArrowDown')
    expect(onPick).toHaveBeenCalledWith(0)
  })

  it('each kind of zoom has its own sentence', async () => {
    const seen = new Set<string>()
    for (const mode of ['slide', 'section', 'summary'] as const) {
      await mount(
        createElement(ZoomDialog, {
          mode,
          slides: [],
          images: new Map(),
          sections: [],
          currentSlide: 0,
          onInsert: vi.fn(),
          onClose: vi.fn(),
        }),
      )
      seen.add(container.querySelector('.zoom-dlg > .modal-note')!.textContent!)
    }
    expect(seen.size).toBe(3)
  })
})
