/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'

import { PrintDialog } from '../src/renderer/PrintDialog'
import type { PrintOutputSettings, PrintPreviewHost } from '../src/renderer/page-layout-actions'

afterEach(() => {
  vi.useRealTimers()
  vi.unstubAllGlobals()
})

describe('PrintDialog double-sided', () => {
  it('leaves the sides to the printer until a mode is picked', async () => {
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
    vi.stubGlobal(
      'ResizeObserver',
      class {
        observe() {}
        disconnect() {}
      },
    )
    vi.useFakeTimers()
    const sent: PrintOutputSettings[] = []
    const host = {
      setup: {
        orientation: 'portrait',
        paperSize: 9,
        fitToPage: false,
        scale: 100,
        printGridlines: false,
        printHeadings: false,
      },
      marginsPreset: 'normal',
      customMarginsFromSession: false,
      hasSelection: false,
      sheetCount: 1,
      buildJob: async () => ({ documents: [], fileName: 'book.pdf', pageCount: 1 }),
      listPrinters: async () => [],
      print: async (_job: unknown, output: PrintOutputSettings) => {
        sent.push(output)
        return 'sent'
      },
      exportPdf: async () => 'saved',
      applySetting: () => {},
      setMessage: () => {},
    } as unknown as PrintPreviewHost
    const container = document.createElement('div')
    document.body.append(container)
    const root = createRoot(container)
    await act(async () => {
      root.render(
        createElement(PrintDialog, { host, onClose: () => {}, onPageSetup: () => {}, revision: 0 }),
      )
    })
    await act(async () => {
      await vi.advanceTimersByTimeAsync(200)
    })
    const printButton = container.querySelector<HTMLButtonElement>('button.primary-action')!
    expect(printButton.disabled).toBe(false)
    await act(async () => {
      printButton.click()
    })
    expect(sent.at(-1)?.duplex).toBeNull()

    const sides = [...container.querySelectorAll('select')].find((select) =>
      [...select.options].some((option) => option.value === 'longEdge'),
    )!
    await act(async () => {
      sides.value = 'longEdge'
      sides.dispatchEvent(new Event('change', { bubbles: true }))
    })
    await act(async () => {
      printButton.click()
    })
    expect(sent.at(-1)?.duplex).toBe('longEdge')
    act(() => root.unmount())
    container.remove()
  })
})
