/**
 * Page Setup, as macOS shows it: which printer to format for, its paper sizes
 * with their dimensions, orientation and scaling, beside a picture of the
 * sheet. OK hands the choices to the print dialog (the printer, the layout's
 * paper, orientation and scale); Cancel leaves everything as it was.
 */
import { useEffect, useState } from 'react'
import { useI18n } from './i18n/locale'
import { PRINT_SYSTEM_DIALOG, type PrintJobApi } from './usePrintJob'
import type { PaperSize } from '../shared/ipc'

const MM_PER_POINT = 25.4 / 72
/** the picture of the sheet, CSS pixels */
const SHEET_BOX = 200

function mm(points: number): string {
  return String(Math.round(points * MM_PER_POINT))
}

/** A page outline with a figure on it, upright or turned (the Orientation buttons' icons) */
function OrientationIcon({ landscape }: { landscape: boolean }) {
  return (
    <svg
      width="18"
      height="18"
      viewBox="0 0 18 18"
      aria-hidden="true"
      fill="none"
      stroke="currentColor"
    >
      {landscape ? (
        <>
          <rect x="1.5" y="4" width="15" height="10" rx="1.5" />
          <circle cx="7" cy="9" r="1.6" />
          <path d="M10 6.5v5" />
        </>
      ) : (
        <>
          <rect x="4" y="1.5" width="10" height="15" rx="1.5" />
          <circle cx="9" cy="7" r="1.6" />
          <path d="M6.5 12h5" />
        </>
      )}
    </svg>
  )
}

export function PageSetupDialog({ print, onClose }: { print: PrintJobApi; onClose: () => void }) {
  const { t } = useI18n()
  const layout = print.printLayout
  const realPrinter = print.printDevice && print.printDevice !== PRINT_SYSTEM_DIALOG
  const [formatFor, setFormatFor] = useState(realPrinter ? print.printDevice : '')
  const [papers, setPapers] = useState<PaperSize[]>(print.paperSizes)
  const [paper, setPaper] = useState(layout.paper)
  // the paper the user picked here; the one merely shown is not a choice
  const [picked, setPicked] = useState<string | null>(null)
  const [landscape, setLandscape] = useState(layout.orientation === 'landscape')
  const [scaling, setScaling] = useState(layout.sizing === 'custom' ? layout.customScale : 100)

  // the paper list follows the printer being formatted for
  useEffect(() => {
    let stale = false
    void print.loadPaperSizes(formatFor || '*').then((r) => {
      if (stale) return
      setPapers(r.sizes)
      setPaper((current) =>
        r.sizes.some((p) => p.name === current)
          ? current
          : (r.defaultName ?? r.sizes[0]?.name ?? 'document'),
      )
      setPicked((current) => (r.sizes.some((p) => p.name === current) ? current : null))
    })
    return () => {
      stale = true
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps -- reload only when the printer changes
  }, [formatFor])

  // 'document' (the page's own size) is the print dialog's notion; Page Setup
  // always names a paper, the printer's default when none is chosen yet
  const chosen = papers.find((p) => p.name === (picked ?? paper)) ?? papers[0]
  const width = chosen ? (landscape ? chosen.height : chosen.width) : 595
  const height = chosen ? (landscape ? chosen.width : chosen.height) : 842
  const fit = SHEET_BOX / Math.max(width, height)
  const scaleApplies = layout.mode === 'size'

  const apply = () => {
    const printerChanged = Boolean(formatFor) && formatFor !== print.printDevice
    if (printerChanged) print.choosePrinter(formatFor)
    // OK without a change leaves the print as it was: the printer's default paper
    // shown here, or an untouched orientation, is not a choice of its own
    const pickedPaper = papers.find((p) => p.name === picked)
    if (pickedPaper && (pickedPaper.name !== layout.paper || printerChanged))
      print.choosePaper(pickedPaper)
    const turned = landscape !== (layout.orientation === 'landscape')
    print.setPrintLayout((l) => ({
      ...l,
      ...(turned
        ? { orientation: landscape ? ('landscape' as const) : ('portrait' as const) }
        : {}),
      ...(scaleApplies
        ? scaling === 100
          ? l.sizing === 'custom'
            ? { sizing: 'fit' as const, customScale: 100 }
            : {}
          : { sizing: 'custom' as const, customScale: scaling }
        : {}),
    }))
    onClose()
  }

  return (
    <div
      className="pdf-modal-mask pdf-page-setup-mask"
      onClick={(e) => {
        // rendered inside the print dialog's mask, which closes that dialog on a click
        e.stopPropagation()
        onClose()
      }}
    >
      <div
        className="pdf-modal pdf-page-setup"
        role="dialog"
        aria-label={t('printPageSetup').replace(/…$/, '')}
        onClick={(e) => e.stopPropagation()}
        onKeyDown={(e) => {
          if (e.key === 'Escape') {
            e.stopPropagation()
            onClose()
          } else if (e.key === 'Enter' && (e.target as HTMLElement).tagName !== 'SELECT') apply()
        }}
      >
        <div className="pdf-modal-title pdf-page-setup-title">
          {t('printPageSetup').replace(/…$/, '')}
        </div>
        <div className="pdf-page-setup-body">
          <div className="pdf-page-setup-picture">
            <div
              className="pdf-page-setup-sheet"
              style={{ width: `${width * fit}px`, height: `${height * fit}px` }}
            >
              <div className="pdf-page-setup-margin" />
              <span className="pdf-page-setup-sheet-name">{chosen?.label ?? ''}</span>
            </div>
          </div>
          <div className="pdf-print-section pdf-page-setup-fields">
            <label className="pdf-print-field">
              <span>{t('printFormatFor')}</span>
              <select
                className="pdf-modal-input"
                value={formatFor}
                onChange={(e) => setFormatFor(e.target.value)}
              >
                <option value="">{t('printAnyPrinter')}</option>
                {print.printers.map((p) => (
                  <option key={p.name} value={p.name}>
                    {p.displayName}
                  </option>
                ))}
              </select>
            </label>
            <label className="pdf-print-field">
              <span>{t('printPaperSize')}</span>
              <select
                className="pdf-modal-input"
                value={chosen?.name ?? ''}
                onChange={(e) => setPicked(e.target.value)}
              >
                {papers.map((p) => (
                  <option key={p.name} value={p.name}>
                    {p.label} · {mm(p.width)} × {mm(p.height)} mm
                  </option>
                ))}
              </select>
            </label>
            <div className="pdf-print-field">
              <span>{t('printOrientation')}</span>
              <span className="pdf-print-row">
                <label className="pdf-print-inline">
                  <input
                    type="radio"
                    name="page-setup-orientation"
                    checked={!landscape}
                    onChange={() => setLandscape(false)}
                  />
                  <OrientationIcon landscape={false} />
                  <span>{t('printOrientationPortrait')}</span>
                </label>
                <label className="pdf-print-inline">
                  <input
                    type="radio"
                    name="page-setup-orientation"
                    checked={landscape}
                    onChange={() => setLandscape(true)}
                  />
                  <OrientationIcon landscape />
                  <span>{t('printOrientationLandscape')}</span>
                </label>
              </span>
            </div>
            <label className="pdf-print-field">
              <span>{t('printScaling')}</span>
              <span className="pdf-print-inline">
                <input
                  className="pdf-modal-input pdf-print-number"
                  type="number"
                  min={1}
                  max={1000}
                  value={scaling}
                  disabled={!scaleApplies}
                  onChange={(e) => {
                    const n = Math.round(Number(e.target.value))
                    if (Number.isFinite(n)) setScaling(Math.min(1000, Math.max(1, n)))
                  }}
                />
                <span className="pdf-print-unit">%</span>
              </span>
            </label>
          </div>
        </div>
        <div className="pdf-modal-actions">
          <button type="button" className="pdf-modal-btn" onClick={onClose}>
            {t('cancel')}
          </button>
          <button type="button" className="pdf-modal-btn primary" onClick={apply}>
            {t('ok')}
          </button>
        </div>
      </div>
    </div>
  )
}
