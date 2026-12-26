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

const lists = () => [...document.querySelectorAll<HTMLElement>('.pdf-page-setup .gs-dd-btn')]

function pick(list: HTMLElement, value: string) {
  act(() => list.click())
  const option = list.parentElement!.querySelector<HTMLElement>(
    `[role="option"][data-value="${value}"]`,
  )!
  act(() => option.click())
}

const named = (label: RegExp) =>
  [...document.querySelectorAll('button')].find((b) => label.test(b.textContent ?? ''))!

const press = (target: Element, key: string) =>
  act(() => {
    target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }))
  })

/** The print dialog on screen with Page Setup open over it; returns the button that opened it */
async function openSetupOverPrint() {
  await openPrint()
  render('print')
  await settle()
  const opener = named(/^Page Setup/)
  opener.focus()
  act(() => opener.click())
  expect(document.querySelector('.pdf-page-setup')).not.toBeNull()
  return opener
}

async function ok() {
  const button = [...document.querySelectorAll('.pdf-page-setup button')].find(
    (b) => b.textContent === 'OK',
  ) as HTMLButtonElement
  act(() => button.click())
  await settle()
}

describe('PageSetupDialog', () => {
  it('stays open on a click outside it, above the print dialog', async () => {
    await openSetupOverPrint()
    const backdrops = [...document.querySelectorAll<HTMLElement>('.modal-backdrop')]
    expect(backdrops).toHaveLength(2)
    expect(backdrops[1]!.querySelector('.pdf-page-setup')).not.toBeNull()
    act(() => backdrops[1]!.click())
    expect(document.querySelector('.pdf-page-setup')).not.toBeNull()
    expect(document.querySelector('.pdf-print-dialog')).not.toBeNull()
    expect(latest!.printDlg).toBe(true)
  })

  it('closes alone on Escape and gives the focus back to its button', async () => {
    const opener = await openSetupOverPrint()
    press(document.activeElement!, 'Escape')
    expect(document.querySelector('.pdf-page-setup')).toBeNull()
    expect(document.querySelector('.pdf-print-dialog')).not.toBeNull()
    expect(latest!.printDlg).toBe(true)
    expect(document.activeElement).toBe(opener)
    press(opener, 'Escape')
    expect(latest!.printDlg).toBe(false)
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
    pick(lists()[0]!, 'Home')
    await settle()
    await ok()
    expect(latest!.printDevice).toBe('Home')
    expect(latest!.printLayout.paper).toBe('Letter')
    expect(latest!.printLayout.paperChosen).toBeUndefined()
    expect(latest!.layoutIsPlain).toBe(true)
  })

  it('takes the paper already shown for no choice', async () => {
    await openPrint()
    act(() => latest!.choosePaper('document'))
    await openSetup()
    pick(lists()[1]!, 'A4')
    await ok()
    expect(latest!.printLayout.paper).toBe('document')
  })

  it('keeps a paper chosen earlier, and takes one picked here', async () => {
    await openPrint()
    act(() => latest!.choosePaper(LETTER))
    const before = latest!.printLayout
    await openSetup()
    expect(lists()[1]!.dataset.value).toBe('Letter')
    await ok()
    expect(latest!.printLayout).toEqual(before)

    pick(lists()[1]!, 'A4')
    await ok()
    expect(latest!.printLayout).toMatchObject({ paper: 'A4', paperChosen: true })
    expect(latest!.layoutIsPlain).toBe(false)
  })
})

describe('PrintDialog', () => {
  const range = () => document.querySelector<HTMLInputElement>('.pdf-print-range')!

  function type(value: string) {
    act(() => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(
        range(),
        value,
      )
      range().dispatchEvent(new Event('input', { bubbles: true }))
    })
  }

  it('takes the printer and the paper already shown for no choice', async () => {
    await openPrint()
    render('print')
    await settle()
    act(() => latest!.setDriverChoices({ Quality: 'Best' }))
    act(() => latest!.setManualDuplex(true))
    const before = latest!.printLayout
    const list = (value: string) =>
      document.querySelector<HTMLElement>(`.pdf-print-dialog .gs-dd-btn[data-value="${value}"]`)!
    pick(list('Office'), 'Office')
    pick(list('A4'), 'A4')
    await settle()
    expect(latest!.driverChoices).toEqual({ Quality: 'Best' })
    expect(latest!.manualDuplex).toBe(true)
    expect(latest!.printLayout).toEqual(before)
    expect(latest!.layoutIsPlain).toBe(true)
    pick(list('A4'), 'Letter')
    expect(latest!.printLayout).toMatchObject({ paper: 'Letter', paperChosen: true })
  })

  it('prints once on Enter in the page range', async () => {
    await openPrint()
    const confirm = vi.fn()
    act(() =>
      root!.render(
        createElement(
          LocaleProvider,
          { initial: 'en' },
          createElement(PrintDialog, { print: { ...latest!, confirmPrint: confirm } }),
        ),
      ),
    )
    press(range(), 'Enter')
    expect(confirm).toHaveBeenCalledOnce()
  })

  it('marks a range without pages and stays open', async () => {
    await openPrint()
    render('print')
    await settle()
    type('9')
    press(range(), 'Enter')
    expect(latest!.printDlg).toBe(true)
    expect(range().getAttribute('aria-invalid')).toBe('true')
    const line = range().nextElementSibling!
    expect(line.id).toBe(range().getAttribute('aria-describedby'))
    expect(line.querySelector('[role="alert"]')).not.toBeNull()
    type('2')
    expect(range().getAttribute('aria-invalid')).toBe('false')
  })

  it('stays open on a click outside it', async () => {
    await openPrint()
    render('print')
    await settle()
    act(() => document.querySelector<HTMLElement>('.modal-backdrop')!.click())
    expect(latest!.printDlg).toBe(true)
  })
})
