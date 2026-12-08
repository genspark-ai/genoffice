// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'

import { LocaleProvider } from '../src/renderer/i18n/locale'
import type { PaperSize } from '../src/shared/ipc'
import type { PageSetupDialog as Dialog } from '../src/renderer/PageSetupDialog'
import type { PrintDialog as PrintDialogType } from '../src/renderer/PrintDialog'
import type { PrintJobApi, usePrintJob as UsePrintJob } from '../src/renderer/usePrintJob'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
Object.defineProperty(window.navigator, 'platform', { value: 'MacIntel', configurable: true })

let usePrintJob: typeof UsePrintJob
let PageSetupDialog: typeof Dialog
let PrintDialog: typeof PrintDialogType
beforeAll(async () => {
  ;({ usePrintJob } = await import('../src/renderer/usePrintJob'))
  ;({ PageSetupDialog } = await import('../src/renderer/PageSetupDialog'))
  ;({ PrintDialog } = await import('../src/renderer/PrintDialog'))
})

const LETTER: PaperSize = { name: 'Letter', label: 'US Letter', width: 612, height: 792 }
const A4: PaperSize = { name: 'A4', label: 'A4', width: 595.28, height: 841.89 }

let root: Root | null = null
let host: HTMLElement | null = null
let latest: PrintJobApi | null = null

afterEach(() => {
  act(() => root?.unmount())
  host?.remove()
  root = null
  host = null
  latest = null
})

function Harness({ setup }: { setup: boolean | 'print' }) {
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
  if (setup === 'print') return createElement(PrintDialog, { print: latest })
  return setup ? createElement(PageSetupDialog, { print: latest, onClose: () => undefined }) : null
}

const render = (setup: boolean | 'print') =>
  act(() =>
    root!.render(
      createElement(LocaleProvider, { initial: 'en' }, createElement(Harness, { setup })),
    ),
  )

const settle = () => act(async () => await new Promise((r) => setTimeout(r, 0)))

/** The print dialog open on the Office printer (A4 by default; Home has Letter) */
async function openPrint() {
  ;(window as unknown as { pdfApi: unknown }).pdfApi = {
    onLanguageChanged: () => () => undefined,
    listPrinters: async () => [
      { name: 'Office', displayName: 'Office' },
      { name: 'Home', displayName: 'Home' },
    ],
    printerOptions: async () => [],
    printerDuplex: async () => true,
    paperSizes: async (queue: string) =>
      queue === 'Home'
        ? { sizes: [LETTER, A4], defaultName: 'Letter' }
        : { sizes: [A4, LETTER], defaultName: 'A4' },
  }
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
  render(false)
  act(() => latest!.choosePrinter('Office'))
  act(() => latest!.openPrintDlg())
  await settle()
}

async function openSetup() {
  render(true)
  await settle()
}

const selects = () => [...document.querySelectorAll<HTMLSelectElement>('.pdf-page-setup select')]

function pick(select: HTMLSelectElement, value: string) {
  act(() => {
    select.value = value
    select.dispatchEvent(new Event('change', { bubbles: true }))
  })
}

async function ok() {
  const button = [...document.querySelectorAll('.pdf-page-setup button')].find(
    (b) => b.textContent === 'OK',
  ) as HTMLButtonElement
  act(() => button.click())
  await settle()
}

describe('PageSetupDialog', () => {
  it('closes alone on a click outside it, the print dialog staying open', async () => {
    await openPrint()
    render('print')
    await settle()
    const setup = [...document.querySelectorAll('button')].find((b) =>
      /^Page Setup/.test(b.textContent ?? ''),
    )!
    act(() => setup.click())
    expect(document.querySelector('.pdf-page-setup')).not.toBeNull()
    act(() => document.querySelector<HTMLElement>('.pdf-page-setup-mask')!.click())
    expect(document.querySelector('.pdf-page-setup')).toBeNull()
    expect(document.querySelector('.pdf-print-modal')).not.toBeNull()
    expect(latest!.printDlg).toBe(true)
  })

  it("leaves the document's own size as it was on OK without a change", async () => {
    await openPrint()
    act(() => latest!.choosePaper('document'))
    const before = latest!.printLayout
    await openSetup()
    await ok()
    expect(latest!.printLayout).toEqual(before)
    expect(latest!.layoutIsPlain).toBe(true)
  })

  it("leaves the printer's default paper unchosen on OK without a change", async () => {
    await openPrint()
    const before = latest!.printLayout
    expect(before.paper).toBe('A4')
    await openSetup()
    await ok()
    expect(latest!.printLayout).toEqual(before)
  })

  it('does not take a change of printer alone for a choice of paper', async () => {
    await openPrint()
    await openSetup()
    pick(selects()[0]!, 'Home')
    await settle()
    await ok()
    expect(latest!.printDevice).toBe('Home')
    expect(latest!.printLayout.paper).toBe('Letter')
    expect(latest!.printLayout.paperChosen).toBeUndefined()
    expect(latest!.layoutIsPlain).toBe(true)
  })

  it('keeps a paper chosen earlier, and takes one picked here', async () => {
    await openPrint()
    act(() => latest!.choosePaper(LETTER))
    const before = latest!.printLayout
    await openSetup()
    expect(selects()[1]!.value).toBe('Letter')
    await ok()
    expect(latest!.printLayout).toEqual(before)

    pick(selects()[1]!, 'A4')
    await ok()
    expect(latest!.printLayout).toMatchObject({ paper: 'A4', paperChosen: true })
    expect(latest!.layoutIsPlain).toBe(false)
  })
})
