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

/// The open dialog over a job of `pageCount` pages.
async function openPrint(pageCount: number): Promise<{
  container: HTMLElement
  sent: PrintOutputSettings[]
  written: string[]
  close: () => void
}> {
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
  const written: string[] = []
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
    buildJob: async () => ({ documents: [], fileName: 'book.pdf', pageCount }),
    listPrinters: async () => [],
    print: async (_job: unknown, output: PrintOutputSettings) => {
      sent.push(output)
      return 'sent'
    },
    exportPdf: async () => 'saved',
    applySetting: (command: string) => written.push(command),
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
  return {
    container,
    sent,
    written,
    close: () => {
      act(() => root.unmount())
      container.remove()
    },
  }
}

describe('PrintDialog double-sided', () => {
  it('leaves the sides to the printer until a mode is picked', async () => {
    const { container, sent, close } = await openPrint(1)
    const printButton = container.querySelector<HTMLButtonElement>('button.primary')!
    expect(printButton.disabled).toBe(false)
    await act(async () => {
      printButton.click()
    })
    expect(sent.at(-1)?.duplex).toBeNull()

    await act(async () => {
      container.querySelector<HTMLButtonElement>('[aria-label="\u53cc\u9762\u6253\u5370"]')!.click()
    })
    await act(async () => {
      container.querySelector<HTMLButtonElement>('[role="option"][data-value="longEdge"]')!.click()
    })
    await act(async () => {
      printButton.click()
    })
    expect(sent.at(-1)?.duplex).toBe('longEdge')
    close()
  })
})

describe('PrintDialog page range', () => {
  const sentence = async (pageCount: number, from: string, to: string): Promise<string | null> => {
    const { container, close } = await openPrint(pageCount)
    await act(async () => {
      container.querySelector<HTMLButtonElement>('[aria-label="\u9875\u7801"]')!.click()
    })
    await act(async () => {
      container.querySelector<HTMLButtonElement>('[role="option"][data-value="range"]')!.click()
    })
    const inputs = container.querySelectorAll<HTMLInputElement>('.print-from-to input')
    for (const [at, value] of [from, to].entries()) {
      await act(async () => {
        Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(
          inputs[at],
          value,
        )
        inputs[at]!.dispatchEvent(new Event('input', { bubbles: true }))
      })
    }
    const text = container.querySelector('[role="alert"]')?.textContent ?? null
    expect(container.querySelector<HTMLButtonElement>('button.primary')!.disabled).toBe(
      text !== null,
    )
    close()
    return text
  }

  it('says so when there is only one page', async () => {
    expect(await sentence(1, '1', '9')).toBe('\u53ea\u6709 1 \u9875\u3002')
    expect(await sentence(1, '2', '2')).toBe('\u53ea\u6709 1 \u9875\u3002')
    expect(await sentence(1, '1', '1')).toBeNull()
  })

  it('never names a range from a page to the same page', async () => {
    expect(await sentence(5, '9', '9')).toBe('1 \u5230 5 \u4e4b\u95f4')
    expect(await sentence(5, '3', '2')).toBe('3 \u5230 5 \u4e4b\u95f4')
    expect(await sentence(5, '5', '2')).toBe('\u81f3\u5c11\u4e3a 5')
    expect(await sentence(5, '5', '9')).toBe('1 \u5230 5 \u4e4b\u95f4')
  })
})

describe('PrintDialog page setup', () => {
  it('writes nothing when the shown entry of a list is picked again', async () => {
    const { container, written, close } = await openPrint(1)
    const click = (element: Element | null): Promise<void> =>
      act(async () => (element as HTMLElement).click())
    const lists = [...container.querySelectorAll<HTMLElement>('.dlg-panel .gs-dd-btn')]
    expect(lists.length).toBeGreaterThan(4)
    for (const list of lists) {
      await click(list)
      await click(container.querySelector('[role="option"][aria-selected="true"]'))
    }
    expect(written).toEqual([])

    const orientation = lists.find((list) => list.dataset['value'] === 'portrait')!
    await click(orientation)
    await click(container.querySelector('[role="option"][data-value="landscape"]'))
    expect(written).toEqual(['orientation:landscape'])
    close()
  })
})
