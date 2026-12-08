// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'

import type { PaperSize } from '../src/shared/ipc'
import type { PrintJobApi, usePrintJob as UsePrintJob } from '../src/renderer/usePrintJob'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
// the macOS route, where a named printer spools the file itself
Object.defineProperty(window.navigator, 'platform', { value: 'MacIntel', configurable: true })

let usePrintJob: typeof UsePrintJob
beforeAll(async () => {
  ;({ usePrintJob } = await import('../src/renderer/usePrintJob'))
})

const LETTER: PaperSize = { name: 'Letter', label: 'US Letter', width: 612, height: 792 }
const A4: PaperSize = { name: 'A4', label: 'A4', width: 595.28, height: 841.89 }

interface Deferred<T> {
  promise: Promise<T>
  resolve: (value: T) => void
}
function deferred<T>(): Deferred<T> {
  let resolve!: (value: T) => void
  const promise = new Promise<T>((r) => (resolve = r))
  return { promise, resolve }
}

let root: Root | null = null
let host: HTMLElement | null = null

afterEach(() => {
  act(() => root?.unmount())
  host?.remove()
  root = null
  host = null
})

/** Mounts the hook; `api()` reads its latest state */
function mount(pdfApi: Record<string, unknown>) {
  ;(window as unknown as { pdfApi: unknown }).pdfApi = {
    listPrinters: async () => [],
    printerOptions: async () => [],
    ...pdfApi,
  }
  let latest: PrintJobApi | null = null
  const Harness = () => {
    latest = usePrintJob({
      filePath: '/doc.pdf',
      pageCount: 3,
      currentPage: 1,
      flushThen: async (job) => {
        await job()
      },
      opFailed: vi.fn(),
      diskPasswordRef: { current: null },
    })
    return null
  }
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
  act(() => root!.render(createElement(Harness)))
  return () => latest!
}

const settle = () => act(async () => await new Promise((r) => setTimeout(r, 0)))

describe('print dialog paper', () => {
  it("shows the printer's default paper and still prints the file as it is", async () => {
    const printFile = vi.fn(async () => ({ ok: true }))
    const printImposed = vi.fn(async () => ({ ok: true }))
    const api = mount({
      paperSizes: async () => ({ sizes: [LETTER, A4], defaultName: 'A4' }),
      printerDuplex: async () => true,
      printFile,
      printImposed,
    })
    act(() => api().choosePrinter('Office'))
    act(() => api().openPrintDlg())
    await settle()
    expect(api().printLayout.paper).toBe('A4')
    expect(api().layoutIsPlain).toBe(true)

    act(() => api().confirmPrint())
    await settle()
    expect(printImposed).not.toHaveBeenCalled()
    expect(printFile).toHaveBeenCalledTimes(1)
    const job = (printFile.mock.calls[0] as unknown[])[0] as Record<string, unknown>
    expect(job).toMatchObject({ deviceName: 'Office', path: '/doc.pdf' })
    expect(job.media).toBeUndefined()

    // a paper the user picks lays the pages out on it
    act(() => api().openPrintDlg())
    await settle()
    act(() => api().choosePaper(LETTER))
    expect(api().layoutIsPlain).toBe(false)
    act(() => api().confirmPrint())
    await settle()
    expect(printFile).toHaveBeenCalledTimes(1)
    expect(printImposed).toHaveBeenCalledTimes(1)
    expect((printImposed.mock.calls[0] as unknown[])[0]).toMatchObject({
      media: 'Letter',
      layout: { paper: 'Letter' },
    })
  })

  it('sends a reversed two-sided print with its sheets paired', async () => {
    const printImposed = vi.fn(async () => ({ ok: true }))
    const api = mount({
      paperSizes: async () => ({ sizes: [A4], defaultName: 'A4' }),
      printerDuplex: async () => true,
      printImposed,
    })
    act(() => api().choosePrinter('Office'))
    act(() => api().openPrintDlg())
    await settle()
    act(() => {
      api().setPrintDuplex('longEdge')
      api().setPrintLayout((l) => ({ ...l, reverse: true }))
    })
    act(() => api().confirmPrint())
    await settle()
    expect((printImposed.mock.calls[0] as unknown[])[0]).toMatchObject({
      duplex: 'longEdge',
      layout: { reverse: true, twoSided: true },
    })
  })

  it('asks to turn the stack over only when a back side carries a page', async () => {
    const printImposed = vi.fn(async () => ({ ok: true }))
    const api = mount({
      paperSizes: async () => ({ sizes: [A4], defaultName: 'A4' }),
      printerDuplex: async () => false,
      printImposed,
    })
    act(() => api().choosePrinter('Office'))
    act(() => api().openPrintDlg())
    await settle()
    expect(api().manualDuplex).toBe(true)
    act(() => {
      api().setPrintDuplex('longEdge')
      api().setPrintMode('current')
    })
    act(() => api().confirmPrint())
    await settle()
    expect(printImposed).toHaveBeenCalledTimes(1)
    expect((printImposed.mock.calls[0] as unknown[])[0]).toMatchObject({
      layout: { sidePass: 'front' },
    })
    expect(api().manualDuplexPrompt).toBeNull()

    act(() => api().openPrintDlg())
    await settle()
    act(() => api().confirmPrint())
    await settle()
    expect(printImposed).toHaveBeenCalledTimes(2)
    expect(api().manualDuplexPrompt).toEqual({ edge: 'long' })
  })

  it('ignores the papers and duplex of a printer switched away from before they arrive', async () => {
    const papers = new Map<string, Deferred<{ sizes: PaperSize[]; defaultName?: string }>>()
    const duplex = new Map<string, Deferred<boolean | null>>()
    const api = mount({
      paperSizes: (queue: string) => {
        const d = deferred<{ sizes: PaperSize[]; defaultName?: string }>()
        papers.set(queue, d)
        return d.promise
      },
      printerDuplex: (queue: string) => {
        const d = deferred<boolean | null>()
        duplex.set(queue, d)
        return d.promise
      },
    })
    // the dialog opens on the system default printer ('' to the main process)
    act(() => api().openPrintDlg())
    const opened = { papers: papers.get('')!, duplex: duplex.get('')! }
    act(() => api().choosePrinter('Home'))
    papers.get('Home')!.resolve({ sizes: [LETTER], defaultName: 'Letter' })
    duplex.get('Home')!.resolve(false)
    await settle()
    // the first printer answers late
    opened.papers.resolve({ sizes: [A4], defaultName: 'A4' })
    opened.duplex.resolve(true)
    await settle()
    expect(api().paperSizes).toEqual([LETTER])
    expect(api().printLayout.paper).toBe('Letter')
    expect(api().printerCanDuplex).toBe(false)
  })
})
