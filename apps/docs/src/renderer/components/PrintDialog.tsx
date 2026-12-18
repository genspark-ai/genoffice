// Modified for ForaOffice from GenOffice v0.12.852.
import { getDocsHost, supportsPdfPartPrinting } from '../host/docs-host'
/**
 * Print dialog modeled on Word's print sheet (same pattern as the slides app):
 * live page preview on the left (a scaled clone of the pagination-preview page
 * that will actually print), printer/copies/duplex and range options on the
 * right (a chosen printer prints silently; "System print dialog" defers to the OS). "Print" hides the
 * unselected .pv-page sheets via pv-print-skip and hands the preview pages to
 * the system print dialog.
 *
 * The pagination preview must be mounted (the App opens it, visually hidden,
 * when the dialog opens): its .pv-page boxes are both the print source and the
 * preview source, so what the dialog shows is exactly what prints.
 */
import { useCallback, useEffect, useRef, useState } from 'react'
import type { PrintDuplex, PrintPaper, PrinterInfo } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'
import { parsePrintRange } from '../print-range'
import { clearPrintZoom, setPrintZoom } from '../print-zoom'
import {
  PDF_PRINT_GROUP_PAGES,
  activePrintCapture,
  beginPrintCapture,
  cancelGroupedPrint,
  commitGroupedPrint,
} from '../print-capture'
import {
  capturePrinterPages,
  type PreviewExportState,
  type RenderPrintPages,
} from '../file-actions'

type RangeMode = 'all' | 'current' | 'custom'

/// Printer option values that are not device names (Electron: '' = OS default).
const DEFAULT_PRINTER = ''
const SYSTEM_DIALOG = '\u0000system-dialog'
// macOS's print sheet already carries copies/duplex/paper, so it stays the
// default there; Windows 11's dialog buries them under "More settings".
const IS_MAC = navigator.platform.toLowerCase().includes('mac')
const DUPLEX_MODES: PrintDuplex[] = ['simplex', 'longEdge', 'shortEdge']

const pvPages = (): HTMLElement[] => [
  ...document.querySelectorAll<HTMLElement>('.pagination-preview .pv-page'),
]

/** The document's own paper in twips, read off the first selected sheet: the
 * pagination slices pages at the section geometry (96 px per inch), so the
 * sheet's layout box maps back 1:1. `offsetWidth`/`offsetHeight` ignore the
 * preview's visual zoom. Null when no sheet exists yet — the CUPS route then
 * keeps Chromium's default paper rather than printing a wrong size. */
function paperOfPreview(page: HTMLElement | undefined): PrintPaper | undefined {
  if (!page) return undefined
  const w = page.offsetWidth
  const h = page.offsetHeight
  if (!(w > 0) || !(h > 0)) return undefined
  return { widthTwips: Math.round(w * 15), heightTwips: Math.round(h * 15) }
}

export function PrintDialog({
  currentPage,
  pageCount,
  renderPages,
  exportState,
  onClose,
  setStatus,
  canPrint,
}: {
  currentPage: number
  pageCount: number
  renderPages?: RenderPrintPages
  exportState: PreviewExportState
  onClose: () => void
  setStatus: (s: string) => void
  canPrint: () => boolean
}) {
  const { t } = useI18n()
  const [page, setPage] = useState(currentPage - 1)
  const [rangeMode, setRangeMode] = useState<RangeMode>('all')
  const [customRange, setCustomRange] = useState('')
  const [printState, setPrintState] = useState<'idle' | 'preparing' | 'submitted'>('idle')
  const printing = printState !== 'idle'
  const busy = printing || exportState !== 'idle'
  const [printers, setPrinters] = useState<PrinterInfo[]>([])
  const [deviceName, setDeviceName] = useState(IS_MAC ? SYSTEM_DIALOG : DEFAULT_PRINTER)
  const [copies, setCopies] = useState(1)
  const [collate, setCollate] = useState(true)
  const [duplex, setDuplex] = useState<PrintDuplex>('simplex')
  const systemDialog = deviceName === SYSTEM_DIALOG
  const paneRef = useRef<HTMLDivElement | null>(null)
  const hostRef = useRef<HTMLDivElement | null>(null)
  const navigation = useRef<AbortController | null>(null)
  const preparing = useRef<AbortController | null>(null)
  const close = useCallback(() => {
    if (preparing.current) preparing.current.abort()
    else if (exportState === 'cancelable') cancelGroupedPrint()
    else if (!activePrintCapture()) onClose()
  }, [onClose, exportState])

  useEffect(() => {
    let alive = true
    getDocsHost()
      .listPrinters()
      .then((list) => {
        if (alive) setPrinters(list)
      })
      .catch(() => undefined)
    return () => {
      alive = false
    }
  }, [])

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation()
        close()
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [close])

  const current = Math.min(page, Math.max(0, pageCount - 1))
  const ready = pageCount > 0

  /** 0-based page indices selected by the range options (null = invalid custom range) */
  const selected: number[] | null =
    rangeMode === 'all'
      ? Array.from({ length: pageCount }, (_x, i) => i)
      : rangeMode === 'current'
        ? [current]
        : parsePrintRange(customRange, pageCount)
  const rangeInvalid = rangeMode === 'custom' && selected === null

  /** Scale the cloned page so the whole sheet fits the preview pane (Word-style single-page fit) */
  const applyZoom = useCallback(() => {
    const pane = paneRef.current
    const host = hostRef.current
    const pageEl = host?.firstElementChild as HTMLElement | null
    if (!pane || !host || !pageEl) return
    host.style.zoom = '1'
    const w = pageEl.offsetWidth
    const h = pageEl.offsetHeight
    if (w > 0 && h > 0) {
      host.style.zoom = String(Math.min((pane.clientWidth - 36) / w, (pane.clientHeight - 36) / h))
    }
  }, [])

  // Show one printed sheet at a time: clone the selected .pv-page (styles apply
  // in-document, so the clone renders identically) and fit it to the pane.
  useEffect(() => {
    const host = hostRef.current
    if (!host || busy || activePrintCapture()) return
    host.replaceChildren()
    const request = new AbortController()
    navigation.current = request
    const display = async () => {
      if (renderPages) await renderPages([current], request.signal)
      if (request.signal.aborted || activePrintCapture()) return
      const src = pvPages()[current]
      if (!src) return
      const clone = src.cloneNode(true) as HTMLElement
      clone.classList.remove('pv-print-skip')
      clone.querySelector('.pv-pageno')?.remove()
      host.replaceChildren(clone)
      applyZoom()
    }
    void display().catch((error) => {
      if (!request.signal.aborted && !activePrintCapture())
        setStatus(t('appPrintFailed', { error: String(error) }))
    })
    return () => request.abort()
    // t changes identity on every render.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [pageCount, current, busy, renderPages, applyZoom, setStatus])

  // `ready` in the deps: the pane only mounts once pages exist, so the observer
  // must (re)attach after the first pageCount update, not just on dialog mount
  useEffect(() => {
    const pane = paneRef.current
    if (!pane) return
    const ro = new ResizeObserver(applyZoom)
    ro.observe(pane)
    return () => ro.disconnect()
  }, [applyZoom, ready])

  const doPrint = async () => {
    if (!canPrint()) return
    const els = pvPages()
    if (!selected || selected.length === 0 || printing) return
    const job = new AbortController()
    const release = beginPrintCapture(job)
    if (!release) return
    preparing.current = job
    navigation.current?.abort()
    const sel = new Set(selected)
    setPrintState('preparing')
    // pv-print-skip only takes effect in the print stylesheet: the on-screen
    // (hidden) preview keeps its layout while unselected sheets don't print.
    const last = selected[selected.length - 1]
    els.forEach((el, i) => {
      el.classList.toggle('pv-print-skip', !sel.has(i))
      el.classList.toggle('pv-print-tail', i === last)
    })
    let printed = false
    try {
      const host = getDocsHost()
      const options = systemDialog ? { deviceName: null } : { deviceName, copies, collate, duplex }
      const paper =
        !systemDialog && selected.length > PDF_PRINT_GROUP_PAGES && supportsPdfPartPrinting()
          ? await host.getPrintPaper?.(options).catch(() => null)
          : undefined
      job.signal.throwIfAborted()
      const scale = setPrintZoom('printer')
      let parts: string[] | undefined
      if (paper && host.printPdfParts) {
        parts = await capturePrinterPages(els, selected, paper, scale, {
          mount: renderPages,
          signal: job.signal,
        })
      } else if (renderPages) {
        await renderPages(selected, job.signal, activePrintCapture())
      }
      job.signal.throwIfAborted()
      if (!canPrint()) return
      commitGroupedPrint(job.signal)
      preparing.current = null
      setPrintState('submitted')
      const r =
        parts && paper && host.printPdfParts
          ? await host.printPdfParts(parts, options, paper)
          : await host.print(scale, options, paperOfPreview(els[selected[0]]))
      printed = r.ok
      if (r.error) setStatus(t('appPrintFailed', { error: r.error }))
      // not ok without an error = canceled in the system dialog: keep the dialog open
    } catch (error) {
      if (!job.signal.aborted) setStatus(t('appPrintFailed', { error: String(error) }))
    } finally {
      clearPrintZoom()
      els.forEach((el) => el.classList.remove('pv-print-skip', 'pv-print-tail'))
      preparing.current = null
      setPrintState('idle')
      release()
    }
    if (printed || job.signal.aborted) onClose()
  }

  return (
    <div className="modal-backdrop" onClick={close}>
      <div className="modal print-dialog" onClick={(e) => e.stopPropagation()}>
        <h2>{t('appPrintTitle')}</h2>
        <div className="print-dialog-body">
          <div className="print-preview-pane">
            {ready ? (
              <>
                <div className="print-preview-page" ref={paneRef}>
                  <div className="print-preview-zoom" ref={hostRef} />
                </div>
                <div className="print-preview-nav">
                  <button
                    aria-label={t('appPrintPrevPage')}
                    title={t('appPrintPrevPage')}
                    disabled={busy || current <= 0}
                    onClick={() => {
                      if (!activePrintCapture()) setPage(current - 1)
                    }}
                  >
                    ‹
                  </button>
                  <span>
                    {current + 1} / {pageCount}
                  </span>
                  <button
                    aria-label={t('appPrintNextPage')}
                    title={t('appPrintNextPage')}
                    disabled={busy || current >= pageCount - 1}
                    onClick={() => {
                      if (!activePrintCapture()) setPage(current + 1)
                    }}
                  >
                    ›
                  </button>
                </div>
              </>
            ) : (
              <div className="print-preview-empty">{t('appPrintRendering')}</div>
            )}
          </div>
          <div className="print-options">
            <fieldset>
              <legend>{t('appPrintPrinter')}</legend>
              <select
                className="print-select"
                value={deviceName}
                onChange={(e) => setDeviceName(e.target.value)}
              >
                <option value={DEFAULT_PRINTER}>{t('appPrintDefaultPrinter')}</option>
                {printers.map((p) => (
                  <option key={p.name} value={p.name}>
                    {p.displayName}
                  </option>
                ))}
                <option value={SYSTEM_DIALOG}>{t('appPrintSystemDialog')}</option>
              </select>
              <label className="print-field">
                <span>{t('appPrintCopies')}</span>
                <input
                  type="number"
                  className="print-copies"
                  min={1}
                  max={999}
                  value={copies}
                  disabled={systemDialog}
                  onChange={(e) =>
                    setCopies(Math.min(999, Math.max(1, Math.round(Number(e.target.value)) || 1)))
                  }
                />
              </label>
              <label className="print-radio">
                <input
                  type="checkbox"
                  checked={collate}
                  disabled={systemDialog || copies < 2}
                  onChange={(e) => setCollate(e.target.checked)}
                />
                {t('appPrintCollate')}
              </label>
              <label className="print-field">
                <span>{t('appPrintDuplex')}</span>
                <select
                  className="print-select"
                  value={duplex}
                  disabled={systemDialog}
                  onChange={(e) => setDuplex(e.target.value as PrintDuplex)}
                >
                  {DUPLEX_MODES.map((m) => (
                    <option key={m} value={m}>
                      {t(
                        m === 'simplex'
                          ? 'appPrintDuplexOff'
                          : m === 'longEdge'
                            ? 'appPrintDuplexLong'
                            : 'appPrintDuplexShort',
                      )}
                    </option>
                  ))}
                </select>
              </label>
            </fieldset>
            <fieldset>
              <legend>{t('appPrintRange')}</legend>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'all'}
                  onChange={() => setRangeMode('all')}
                />
                {t('appPrintRangeAll')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'current'}
                  onChange={() => setRangeMode('current')}
                />
                {t('appPrintRangeCurrent')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'custom'}
                  onChange={() => setRangeMode('custom')}
                />
                {t('appPrintRangeCustom')}
              </label>
              <input
                type="text"
                className={`print-range-input ${rangeInvalid ? 'invalid' : ''}`}
                placeholder={t('appPrintRangeHint')}
                value={customRange}
                disabled={rangeMode !== 'custom'}
                onFocus={() => setRangeMode('custom')}
                onChange={(e) => setCustomRange(e.target.value)}
              />
            </fieldset>
            <div className="print-page-count">
              {ready && selected && selected.length > 0
                ? t('appPrintPageCount', { n: selected.length })
                : ''}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={close} disabled={exportState === 'locked' || printState === 'submitted'}>
            {t('appCancel')}
          </button>
          <button
            className="primary"
            disabled={!ready || !selected || selected.length === 0 || busy}
            onClick={() => void doPrint()}
          >
            {printing ? t('appPrintProgress') : t('appPrintTitle')}
          </button>
        </div>
      </div>
    </div>
  )
}
