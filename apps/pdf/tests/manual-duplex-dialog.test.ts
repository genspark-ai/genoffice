// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'

import { ManualDuplexDialog } from '../src/renderer/ManualDuplexDialog'
import { LocaleProvider } from '../src/renderer/i18n/locale'
import type { PrintJobApi } from '../src/renderer/usePrintJob'
import { DEFAULT_PRINT_LAYOUT, type PrintLayout } from '../src/shared/print-layout'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
;(window as unknown as { pdfApi: unknown }).pdfApi = { onLanguageChanged: () => () => undefined }

let root: Root | null = null
let host: HTMLElement | null = null

function mount(over: Partial<PrintJobApi>, layout: Partial<PrintLayout> = {}) {
  const print = {
    manualDuplexPrompt: { edge: 'short' },
    printLayout: { ...DEFAULT_PRINT_LAYOUT, ...layout },
    backReverse: false,
    setBackReverse: vi.fn(),
    printBackSides: vi.fn(async () => undefined),
    cancelBackSides: vi.fn(),
    ...over,
  } as unknown as PrintJobApi
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
  act(() =>
    root!.render(
      createElement(
        LocaleProvider,
        { initial: 'en' },
        createElement(ManualDuplexDialog, { print }),
      ),
    ),
  )
  return print
}

afterEach(() => {
  act(() => root?.unmount())
  host?.remove()
  root = null
  host = null
})

const button = (label: RegExp) =>
  [...document.querySelectorAll('button')].find((b) => label.test(b.textContent ?? ''))!

describe('ManualDuplexDialog', () => {
  it('tells how to turn a booklet stack (sideways, as a book page) and resumes with the backs', () => {
    const print = mount({}, { mode: 'booklet' })
    expect(document.body.textContent).toMatch(/as you turn a page of a book/)
    act(() => button(/Print the back sides/).click())
    expect(print.printBackSides).toHaveBeenCalledOnce()
  })

  it('turns an ordinary short-edge print top to bottom, and cancels', () => {
    const print = mount({})
    expect(document.body.textContent).toMatch(/page of a calendar/)
    act(() => button(/Cancel/).click())
    expect(print.cancelBackSides).toHaveBeenCalledOnce()
  })

  it('starts on the Continue button, and Escape cancels', () => {
    const print = mount({})
    expect(document.activeElement).toBe(button(/Print the back sides/))
    act(() => {
      document.activeElement!.dispatchEvent(
        new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }),
      )
    })
    expect(print.cancelBackSides).toHaveBeenCalledOnce()
  })

  it('shows nothing without a pass waiting', () => {
    mount({ manualDuplexPrompt: null })
    expect(document.querySelector('.pdf-duplex-dialog')).toBeNull()
  })
})
