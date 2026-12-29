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
import type { Editor } from '@tiptap/core'
import type { PrintDuplex, PrintPaper, PrinterInfo } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'
import { blockIdAtSelection, initialPrintPageIndex, pageBlockIds } from '../print-page-of-selection'
import { parsePrintRange } from '../print-range'
import { planPrintTurns, type SheetPx } from '../print-turn'
import { clearPrintZoom, setPrintZoom } from '../print-zoom'
import { NumberSpin } from '@genoffice/ui'
import { useModalKeys } from './modal-keys'

type RangeMode = 'all' | 'current' | 'custom'

/// Printer option values that are not device names (Electron: '' = OS default).
const DEFAULT_PRINTER = ''
const SYSTEM_DIALOG = '\u0000system-dialog'
// macOS's print sheet already carries copies/duplex/paper, so it stays the
// default there; Windows 11's dialog buries them under "More settings".
const IS_MAC = navigator.platform.toLowerCase().includes('mac')
const IS_WIN = navigator.platform.toLowerCase().includes('win')
const DUPLEX_MODES: PrintDuplex[] = ['simplex', 'longEdge', 'shortEdge']

const pvPages = (): HTMLElement[] => [
  ...document.querySelectorAll<HTMLElement>('.pagination-preview .pv-page'),
]

/** The job's paper in twips, from the preview sheets' layout boxes: the
 * pagination slices pages at the section geometry (96 px per inch), so a
 * sheet's box maps back 1:1. Undefined when no sheet exists yet — the CUPS
 * route then keeps Chromium's default paper rather than printing a wrong size. */
function paperTwips(paper: SheetPx | undefined): PrintPaper | undefined {
  if (!paper || !(paper.w > 0) || !(paper.h > 0)) return undefined
  return { widthTwips: Math.round(paper.w * 15), heightTwips: Math.round(paper.h * 15) }
}

export function PrintDialog({
  onClose,
  setStatus,
  editor,
}: {
  onClose: () => void
  setStatus: (s: string) => void
  editor: Editor | null
}) {
  const { t } = useI18n()
  const [pageCount, setPageCount] = useState(0)
  const [page, setPage] = useState(0)
  /** The initial preview page is resolved once the sheets exist; later navigation wins. */
  const initialPageRef = useRef(false)
  const [rangeMode, setRangeMode] = useState<RangeMode>('all')
  const [customRange, setCustomRange] = useState('')
  const [printing, setPrinting] = useState(false)
  const [printers, setPrinters] = useState<PrinterInfo[]>([])
  const [deviceName, setDeviceName] = useState(IS_MAC ? SYSTEM_DIALOG : DEFAULT_PRINTER)
  const [copies, setCopies] = useState(1)
  const [collate, setCollate] = useState(true)
  const [duplex, setDuplex] = useState<PrintDuplex>('simplex')
  const systemDialog = deviceName === SYSTEM_DIALOG
  const paneRef = useRef<HTMLDivElement | null>(null)
  const hostRef = useRef<HTMLDivElement | null>(null)

  // The pagination preview measures and slices asynchronously; poll until the
  // .pv-page count is stable (and keep tracking it, e.g. re-slices on resize).
  // Once the sheets exist, open the preview on the page holding the caret.
  useEffect(() => {
    let last = -1
    const timer = window.setInterval(() => {
      const sheets = pvPages()
      const n = sheets.length
      if (n > 0 && n === last) {
        setPageCount(n)
        if (!initialPageRef.current) {
          initialPageRef.current = true
          // Functional update: navigation the reader already did wins.
          setPage((shown) =>
            shown === 0
              ? initialPrintPageIndex(pageBlockIds(sheets), blockIdAtSelection(editor))
              : shown,
          )
        }
      }
      last = n
    }, 250)
    return () => window.clearInterval(timer)
  }, [editor])

  useEffect(() => {
    let alive = true
    window.desktop
      .listPrinters()
      .then((list) => {
        if (alive) setPrinters(list)
      })
      .catch(() => undefined)
    return () => {
      alive = false
    }
  }, [])

  const keys = useModalKeys(onClose)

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
    if (!host) return
    host.replaceChildren()
    const src = pvPages()[current]
    if (!src) return
    const clone = src.cloneNode(true) as HTMLElement
    clone.classList.remove('pv-print-skip')
    clone.querySelector('.pv-pageno')?.remove()
    host.appendChild(clone)
    applyZoom()
  }, [pageCount, current, applyZoom])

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
    const els = pvPages()
    if (!selected || selected.length === 0 || printing) return
    const sel = new Set(selected)
    const printedEls = els.filter((_, i) => sel.has(i))
    if (printedEls.length === 0) return
    setPrinting(true)
    // pv-print-skip only takes effect in the print stylesheet: the on-screen
    // (hidden) preview keeps its layout while unselected sheets don't print.
    els.forEach((el, i) => el.classList.toggle('pv-print-skip', !sel.has(i)))
    // Unselected sheets must not determine the print job's paper/orientation.
    // `offsetWidth`/`offsetHeight` ignore the preview's visual zoom.
    const plan = planPrintTurns(printedEls.map((el) => ({ w: el.offsetWidth, h: el.offsetHeight })))
    printedEls.forEach((el, i) => {
      const turn = plan?.turns[i] ?? null
      el.classList.toggle('pv-print-turn', turn !== null)
      if (turn !== null && turn < 1) el.style.setProperty('--pv-turn-scale', String(turn))
      if (turn !== null && plan) {
        const dx = (plan.paper.w - el.offsetHeight * turn) / 2
        if (dx > 0.01) el.style.setProperty('--pv-turn-dx', `${dx}px`)
      }
    })
    const scale = setPrintZoom('printer')
    try {
      const r = await window.desktop.print(
        scale,
        systemDialog ? { deviceName: null } : { deviceName, copies, collate, duplex },
        paperTwips(plan?.paper),
      )
      if (r.ok) {
        onClose()
        return
      }
      if (r.error) setStatus(t('appPrintFailed', { error: r.error }))
      // not ok without an error = canceled in the system dialog: keep the dialog open
    } finally {
      clearPrintZoom()
      els.forEach((el) => {
        el.classList.remove('pv-print-skip', 'pv-print-turn')
        el.style.removeProperty('--pv-turn-scale')
        el.style.removeProperty('--pv-turn-dx')
      })
      setPrinting(false)
    }
  }

  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <div
        className="modal print-dialog dlg pg-dlg"
        role="dialog"
        aria-label={t('appPrintTitle')}
        onClick={(e) => e.stopPropagation()}
      >
        <h2>{t('appPrintTitle')}</h2>
        <div className="print-dialog-body dlg-body">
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
                    disabled={current <= 0}
                    onClick={() => setPage(current - 1)}
                  >
                    ‹
                  </button>
                  <span>
                    {current + 1} / {pageCount}
                  </span>
                  <button
                    aria-label={t('appPrintNextPage')}
                    title={t('appPrintNextPage')}
                    disabled={current >= pageCount - 1}
                    onClick={() => setPage(current + 1)}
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
              {IS_WIN && !systemDialog && (
                <button
                  type="button"
                  className="print-preferences"
                  onClick={async () => {
                    const r = await window.desktop.printPreferences?.(
                      deviceName === DEFAULT_PRINTER ? undefined : deviceName,
                    )
                    if (r?.error) setStatus(t('appPrintFailed', { error: r.error }))
                  }}
                >
                  {t('appPrintPreferences')}
                </button>
              )}
              <label className="print-field dlg-field">
                <span className="dlg-label">{t('appPrintCopies')}</span>
                <NumberSpin disabled={systemDialog}>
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
                </NumberSpin>
              </label>
              <label className="print-radio dlg-check">
                <input
                  type="checkbox"
                  checked={collate}
                  disabled={systemDialog || copies < 2}
                  onChange={(e) => setCollate(e.target.checked)}
                />
                {t('appPrintCollate')}
              </label>
              <label className="print-field dlg-field">
                <span className="dlg-label">{t('appPrintDuplex')}</span>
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
              <label className="print-radio dlg-check">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'all'}
                  onChange={() => setRangeMode('all')}
                />
                {t('appPrintRangeAll')}
              </label>
              <label className="print-radio dlg-check">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'current'}
                  onChange={() => setRangeMode('current')}
                />
                {t('appPrintRangeCurrent')}
              </label>
              <label className="print-radio dlg-check">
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
                className={`print-range-input dlg-input ${rangeInvalid ? 'invalid' : ''}`}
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
          <button onClick={onClose}>{t('appCancel')}</button>
          <button
            className="primary"
            disabled={!ready || !selected || selected.length === 0 || printing}
            onClick={() => void doPrint()}
          >
            {printing ? t('appPrintProgress') : t('appPrintTitle')}
          </button>
        </div>
      </div>
    </div>
  )
}
