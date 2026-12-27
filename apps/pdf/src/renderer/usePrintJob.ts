/** The print dialog's fields, the driver option groups a queue advertises, and the print path. */
import { useEffect, useRef, useState } from 'react'
import { filterPageParity, maySpoolOriginal, printPdf, type PageParity } from './print'
import { openPdfFile } from './open-document'
import { isWrongPageRange, parsePageRanges } from './view-config'
import type { PaperSize, PrintDuplex, PrinterInfo, PrinterOption } from '../shared/ipc'
import {
  DEFAULT_PRINT_LAYOUT,
  backPassPrints,
  bookletSheetCount,
  isPlainLayout,
  withChosenPaper,
  withPrinterPapers,
  type PrintLayout,
} from '../shared/print-layout'

/** the escape hatch: hand the job to the OS print dialog instead of printing here */
export const PRINT_SYSTEM_DIALOG = '\u0000system-dialog'
export const PRINT_DUPLEX_MODES: PrintDuplex[] = ['simplex', 'longEdge', 'shortEdge']

export const IS_MAC = navigator.platform.toLowerCase().includes('mac')

/** What the print preview shows: a file this view may read, and which of its
 *  pages in order (undefined = every page, as laid-out sheets come) */
export interface PrintPreviewSource {
  path: string
  pages?: number[]
  /** bumped on every rebuild */
  version: number
  /** laid-out sheets written for this preview, released when it moves on */
  sheets?: true
  /** the print goes out as one job on one paper: sheets lying the other way are turned onto it */
  onePaper?: true
}

export interface PrintJobInput {
  /** The flushed file on disk; the print re-reads it so the destroyed old doc never matters */
  filePath: string
  pageCount: number
  currentPage: number
  /** Saves pending edits first; undefined = the save failed and the job is off */
  flushThen: (job: () => Promise<void>) => Promise<void | undefined>
  opFailed: (error: string) => void
  /** The on-disk file's password; CUPS cannot open encrypted files, so those raster */
  diskPasswordRef: { current: string | null }
}

export function usePrintJob(input: PrintJobInput) {
  const { filePath, pageCount, currentPage, flushThen, opFailed, diskPasswordRef } = input
  const [printDlg, setPrintDlg] = useState(false)
  const [printMode, setPrintMode] = useState<'all' | 'current' | 'custom'>('all')
  const [printInput, setPrintInput] = useState('')
  const [printParity, setPrintParity] = useState<PageParity>('all')
  const [printers, setPrinters] = useState<PrinterInfo[]>([])
  // macOS's print sheet already carries copies/duplex, so it stays the default there
  const [printDevice, setPrintDevice] = useState(IS_MAC ? PRINT_SYSTEM_DIALOG : '')
  const [printCopies, setPrintCopies] = useState(1)
  const [printCollate, setPrintCollate] = useState(true)
  const [printDuplex, setPrintDuplex] = useState<PrintDuplex>('simplex')
  // the chosen printer's driver option groups (quality, color, media type) and
  // what the user picked from them; empty for the system dialog and on
  // platforms where the CUPS route does not run
  const [driverOptions, setDriverOptions] = useState<PrinterOption[]>([])
  // bumped on every printer switch: a slow printerOptions() answer from an
  // earlier queue must not overwrite the current queue's groups
  const driverOptionsRequest = useRef(0)
  const [driverChoices, setDriverChoices] = useState<Record<string, string>>({})
  // Page Sizing & Handling, orientation, paper, comments and forms; kept
  // between prints, the booklet sheet range aside
  const [printLayout, setPrintLayout] = useState<PrintLayout>(DEFAULT_PRINT_LAYOUT)
  const [printGrayscale, setPrintGrayscale] = useState(false)
  // the papers the chosen printer offers (the standard ones for the default
  // printer and the system dialog), for the Paper field and Page Setup
  const [paperSizes, setPaperSizes] = useState<PaperSize[]>([])
  // Manual two-sided printing: on by itself for a printer that cannot turn the
  // paper over (its driver offers no Duplex), and the user's own choice above that
  const [printerCanDuplex, setPrinterCanDuplex] = useState<boolean | null>(null)
  const [manualDuplexChoice, setManualDuplexChoice] = useState<boolean | null>(null)
  const manualDuplex = manualDuplexChoice ?? printerCanDuplex === false
  const [backReverse, setBackReverse] = useState(false)
  // the fronts are out: the prompt to turn the stack over, and the backs still to print
  const [manualDuplexPrompt, setManualDuplexPrompt] = useState<{ edge: 'short' | 'long' } | null>(
    null,
  )
  const printBacksRef = useRef<((reverse: boolean) => Promise<void>) | null>(null)
  /** Take a printer's papers; the paper shown follows its default unless the user
   *  picked one it has. The default alone leaves a plain print plain. */
  const takePapers = (r: { sizes: PaperSize[]; defaultName?: string }) => {
    setPaperSizes(r.sizes)
    setPrintLayout((l) => withPrinterPapers(l, r.sizes, r.defaultName))
  }
  /** The user's paper: a printer paper, or 'document' for each page's own size */
  const choosePaper = (paper: PaperSize | 'document') => {
    setPrintLayout((l) => withChosenPaper(l, paper))
  }
  // layouts are drawn from the file, which an on-disk password keeps unreadable here
  const layoutLocked = diskPasswordRef.current !== null
  const [printing, setPrinting] = useState(false)
  // currentPage only tracks scroll, so it can outlive a page deletion
  const printCurrentPage = Math.max(1, Math.min(currentPage, pageCount))

  /** The papers `queue` offers ('' = any printer), for Page Setup's Format For */
  const loadPaperSizes = (queue: string) =>
    window.pdfApi
      .paperSizes(queue === PRINT_SYSTEM_DIALOG ? '' : queue)
      .catch((): { sizes: PaperSize[]; defaultName?: string } => ({ sizes: [] }))

  /** Whether `queue` turns the paper over by itself; null when it cannot be told */
  const loadDuplex = (queue: string) =>
    window.pdfApi
      .printerDuplex(queue === PRINT_SYSTEM_DIALOG ? '' : queue)
      .catch((): boolean | null => null)

  /** Pick the printer: its driver option groups and its papers come with it */
  const choosePrinter = (name: string) => {
    const request = ++driverOptionsRequest.current
    setPrintDevice(name)
    setDriverChoices({})
    setDriverOptions([])
    void loadPaperSizes(name).then((r) => {
      if (request === driverOptionsRequest.current) takePapers(r)
    })
    setManualDuplexChoice(null)
    setPrinterCanDuplex(null)
    void loadDuplex(name).then((can) => {
      if (request === driverOptionsRequest.current) setPrinterCanDuplex(can)
    })
    if (name && name !== PRINT_SYSTEM_DIALOG && IS_MAC)
      void window.pdfApi
        .printerOptions(name)
        .then((options) => {
          if (request === driverOptionsRequest.current) setDriverOptions(options)
        })
        .catch(() => {
          if (request === driverOptionsRequest.current) setDriverOptions([])
        })
  }

  const openPrintDlg = () => {
    setPrintMode('all')
    // the page box starts filled with the whole range
    setPrintInput(pageCount > 1 ? `1-${pageCount}` : '1')
    setPrintParity('all')
    setPrintLayout((l) => {
      const { sheetFrom: _from, sheetTo: _to, ...rest } = l
      return rest
    })
    setPrintDlg(true)
    window.pdfApi
      .listPrinters()
      .then(setPrinters)
      .catch(() => undefined)
    // a printer picked before these answer has its own requests: these are then stale
    const request = driverOptionsRequest.current
    void loadPaperSizes(printDevice).then((r) => {
      if (request === driverOptionsRequest.current) takePapers(r)
    })
    void loadDuplex(printDevice).then((can) => {
      if (request === driverOptionsRequest.current) setPrinterCanDuplex(can)
    })
  }

  /** The layout as the chosen printer prints it: two-sided output pairs the sheets */
  const sheetLayoutFor = (layout: PrintLayout): PrintLayout =>
    layout.mode !== 'booklet' &&
    printDuplex !== 'simplex' &&
    (printDevice !== PRINT_SYSTEM_DIALOG || manualDuplex)
      ? { ...layout, twoSided: true }
      : layout

  /** Print: save first (markups/forms/page ops all into the file), then reload from the file to render, avoiding a destroyed old doc */
  // Synchronous re-entry guard: the menu accelerator and the renderer's own ⌘P can both
  // fire, and the `printing` state only updates after the async flush has started
  const printBusyRef = useRef(false)
  // `pages` are 1-based file pages; the flush compacts the file to the visible
  // order first, so visible page v prints as file page v.
  const printDoc = async (pages?: number[]) => {
    if (printBusyRef.current) return
    printBusyRef.current = true
    const job =
      printDevice === PRINT_SYSTEM_DIALOG
        ? undefined
        : {
            deviceName: printDevice,
            copies: printCopies,
            collate: printCollate,
            duplex: printDuplex,
            driverOptions: driverOptions
              .filter(
                (g) =>
                  driverChoices[g.name] !== undefined && driverChoices[g.name] !== g.defaultValue,
              )
              .map((g) => ({ name: g.name, value: driverChoices[g.name]! })),
            ...(printGrayscale ? { grayscale: true } : {}),
            // a plain print keeps to the file's own path, without a paper of ours
            ...(printLayout.paper !== 'document' && !isPlainLayout(printLayout) && !layoutLocked
              ? { media: printLayout.paper }
              : {}),
          }
    const layout = layoutLocked ? DEFAULT_PRINT_LAYOUT : sheetLayoutFor(printLayout)
    // a booklet's landscape sheets turn over on their short edge
    const sheetJob =
      job && layout.mode === 'booklet' && layout.bookletSubset === 'both'
        ? { ...job, duplex: 'shortEdge' as const }
        : job
    /** Prints the laid-out sheets of `sheetLayout`; true once they reached the printer */
    const printLaidOut = async (
      sheetLayout: PrintLayout,
      passJob: typeof job,
    ): Promise<boolean> => {
      // the sheets are laid out in the main process from the flushed file
      if (passJob && IS_MAC) {
        const r = await window.pdfApi.printImposed({
          ...passJob,
          path: filePath,
          ...(pages ? { pages } : {}),
          layout: sheetLayout,
        })
        if (!r.ok && r.error) opFailed(r.error)
        return r.ok
      }
      const imposed = await window.pdfApi.imposePrint({
        path: filePath,
        ...(pages ? { pages } : {}),
        layout: sheetLayout,
      })
      if (!imposed.ok) {
        opFailed(imposed.error)
        return false
      }
      try {
        const sheets = await openPdfFile(window.pdfApi, imposed.path)
        try {
          await Promise.race([
            printPdf(sheets.doc, undefined, passJob, {
              grayscale: printGrayscale,
              sheetPaper: true,
            }),
            sheets.replaced,
          ])
        } finally {
          sheets.close()
        }
      } finally {
        void window.pdfApi.releasePrintSheets(imposed.path)
      }
      return true
    }
    // two-sided by hand: the fronts now, the backs once the stack is turned over
    const twoSided =
      layout.mode === 'booklet' ? layout.bookletSubset === 'both' : printDuplex !== 'simplex'
    const manual = manualDuplex && twoSided && !layoutLocked
    try {
      await flushThen(async () => {
        setPrinting(true)
        try {
          if (manual) {
            const passJob = job ? { ...job, duplex: 'simplex' as const } : undefined
            if (!(await printLaidOut({ ...layout, sidePass: 'front' }, passJob))) return
            if (!backPassPrints(pages?.length ?? pageCount, layout)) return
            printBacksRef.current = async (reverse) => {
              await printLaidOut({ ...layout, sidePass: 'back', backReverse: reverse }, passJob)
            }
            setManualDuplexPrompt({
              edge: layout.mode === 'booklet' || printDuplex === 'shortEdge' ? 'short' : 'long',
            })
            return
          }
          if (!isPlainLayout(layout)) {
            await printLaidOut(layout, sheetJob)
            return
          }
          if (job && IS_MAC && maySpoolOriginal(diskPasswordRef.current)) {
            // macOS named printer: lp spools the flushed file itself — the
            // vector original reaches the driver untouched, instead of a
            // 150-200 DPI raster pass (genoffice#2347's route, quality half).
            // An encrypted file stays encrypted on disk, which CUPS' pdftopdf
            // cannot open, so those fall through to the raster path below.
            const r = await window.pdfApi.printFile({ ...job, pages, path: filePath })
            if (!r.ok && r.error) opFailed(r.error)
            return
          }
          const opened = await openPdfFile(window.pdfApi, filePath)
          try {
            await Promise.race([
              printPdf(opened.doc, pages, job, { grayscale: printGrayscale }),
              opened.replaced,
            ])
          } finally {
            opened.close()
          }
        } catch (err) {
          opFailed(err instanceof Error ? err.message : String(err))
        } finally {
          setPrinting(false)
        }
      })
    } finally {
      printBusyRef.current = false
    }
  }

  /** The turned-over stack is back in the tray: print the back sides */
  const printBackSides = async () => {
    const printBacks = printBacksRef.current
    setManualDuplexPrompt(null)
    printBacksRef.current = null
    if (!printBacks) return
    setPrinting(true)
    try {
      await printBacks(backReverse)
    } catch (err) {
      opFailed(err instanceof Error ? err.message : String(err))
    } finally {
      setPrinting(false)
    }
  }
  const cancelBackSides = () => {
    setManualDuplexPrompt(null)
    printBacksRef.current = null
  }

  /** The dialog's page selection as 1-based file pages; empty = nothing matches */
  const selectedPages = (): number[] => {
    const pages =
      printMode === 'all'
        ? Array.from({ length: pageCount }, (_x, i) => i + 1)
        : printMode === 'current'
          ? [printCurrentPage]
          : parsePageRanges(printInput, pageCount)
    return pages ? filterPageParity(pages, printParity) : []
  }
  /** what is the matter with the selection: nothing typed, pages that do not exist, none left */
  const printProblem: 'missing' | 'range' | 'empty' | null =
    selectedPages().length > 0
      ? null
      : printMode !== 'custom' || parsePageRanges(printInput, pageCount)
        ? 'empty'
        : isWrongPageRange(printInput, pageCount)
          ? 'range'
          : 'missing'
  const wholeDocument = printMode === 'all' && printParity === 'all'
  /** booklet sheets the current selection folds into, for the sheet range */
  const printBookletSheets = bookletSheetCount(selectedPages().length)

  // The dialog's preview: the file's own pages for a plain print, otherwise the
  // laid-out sheets the main process writes for this view (a file per layout,
  // this preview's until it lets go of it). Rebuilt a moment after the last change.
  const [printPreview, setPrintPreview] = useState<PrintPreviewSource | null>(null)
  // sheets written for a preview that has moved on (a newer layout, a plain print,
  // the dialog closed) are done with
  const previewSheets = printPreview?.sheets ? printPreview.path : null
  useEffect(() => {
    if (!previewSheets) return
    return () => void window.pdfApi.releasePrintSheets(previewSheets)
  }, [previewSheets])
  const previewLayout = sheetLayoutFor(printLayout)
  // a macOS queue is handed the pages themselves, each at its own size
  const onePaper = IS_MAC && printDevice !== PRINT_SYSTEM_DIALOG ? {} : { onePaper: true as const }
  const previewKey = printDlg
    ? JSON.stringify([
        filePath,
        previewLayout,
        printMode,
        printInput,
        printParity,
        layoutLocked,
        onePaper,
      ])
    : ''
  useEffect(() => {
    if (!previewKey) {
      setPrintPreview(null)
      return
    }
    let stale = false
    const timer = setTimeout(() => {
      const pages = selectedPages()
      if (pages.length === 0 || layoutLocked) {
        setPrintPreview(null)
        return
      }
      if (isPlainLayout(previewLayout)) {
        setPrintPreview({ path: filePath, pages, version: Date.now(), ...onePaper })
        return
      }
      void window.pdfApi
        .imposePrint({ path: filePath, ...(wholeDocument ? {} : { pages }), layout: previewLayout })
        .then((r) => {
          if (stale) {
            if (r.ok) void window.pdfApi.releasePrintSheets(r.path)
            return
          }
          setPrintPreview(
            r.ok ? { path: r.path, version: Date.now(), sheets: true, ...onePaper } : null,
          )
        })
        .catch(() => {
          if (!stale) setPrintPreview(null)
        })
    }, 300)
    return () => {
      stale = true
      clearTimeout(timer)
    }
  }, [previewKey])

  /** Print dialog confirm: visible page numbers → 1-based file pages */
  const confirmPrint = () => {
    const subset = selectedPages()
    if (subset.length === 0) return
    setPrintDlg(false)
    void printDoc(wholeDocument ? undefined : subset)
  }

  /** "Save as PDF": the laid-out sheets as a new file in the default save folder, opened in a tab */
  const saveLayoutAsPdf = async () => {
    const subset = selectedPages()
    if (subset.length === 0) return
    setPrintDlg(false)
    const base = (filePath.split(/[\\/]/).pop() ?? 'document').replace(/\.pdf$/i, '')
    await flushThen(async () => {
      const r = await window.pdfApi.saveImposedPdf({
        path: filePath,
        ...(wholeDocument ? {} : { pages: subset }),
        layout: sheetLayoutFor(printLayout),
        suggestedName: `${base}-${printLayout.mode}.pdf`,
      })
      if (!r.ok) opFailed(r.error)
    })
  }

  return {
    printing,
    printDlg,
    setPrintDlg,
    printMode,
    setPrintMode,
    printInput,
    setPrintInput,
    printProblem,
    printPageCount: pageCount,
    printParity,
    setPrintParity,
    printers,
    printDevice,
    setPrintDevice,
    printCopies,
    setPrintCopies,
    printCollate,
    setPrintCollate,
    printDuplex,
    setPrintDuplex,
    driverOptions,
    setDriverOptions,
    driverOptionsRequest,
    driverChoices,
    setDriverChoices,
    printCurrentPage,
    openPrintDlg,
    confirmPrint,
    printLayout,
    setPrintLayout,
    printGrayscale,
    setPrintGrayscale,
    layoutLocked,
    printBookletSheets,
    layoutIsPlain: isPlainLayout(printLayout),
    saveLayoutAsPdf,
    printPreview,
    paperSizes,
    choosePrinter,
    choosePaper,
    loadPaperSizes,
    manualDuplex,
    setManualDuplex: (on: boolean) => setManualDuplexChoice(on),
    printerCanDuplex,
    backReverse,
    setBackReverse,
    manualDuplexPrompt,
    printBackSides,
    cancelBackSides,
  }
}

export type PrintJobApi = ReturnType<typeof usePrintJob>
