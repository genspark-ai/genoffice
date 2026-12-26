/**
 * Page Setup, as macOS shows it: which printer to format for, its paper sizes
 * with their dimensions, orientation and scaling, beside a picture of the
 * sheet. OK hands the choices to the print dialog (the printer, the layout's
 * paper, orientation and scale); Cancel leaves everything as it was.
 */
import { useEffect, useState } from 'react'
import { Dropdown, NumberSpin, dialogTitle, fieldLabel } from '@genoffice/ui'
import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'
import { PRINT_SYSTEM_DIALOG, type PrintJobApi } from './usePrintJob'
import type { PaperSize } from '../shared/ipc'

const MM_PER_POINT = 25.4 / 72
/** the picture of the sheet, CSS pixels */
const SHEET_BOX = 200

function mm(points: number): string {
  return String(Math.round(points * MM_PER_POINT))
}

export function PageSetupDialog({ print, onClose }: { print: PrintJobApi; onClose: () => void }) {
  const { t } = useI18n()
  const dialogRef = useModalDialog(onClose)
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

  const title = dialogTitle(t('printPageSetup'))
  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-one pdf-page-setup"
        role="dialog"
        aria-modal="true"
        aria-label={title}
      >
        <h2>{title}</h2>
        <div className="dlg-body">
          <div className="dlg-page pdf-setup-picture">
            <div
              className="pdf-setup-sheet"
              style={{ width: `${width * fit}px`, height: `${height * fit}px` }}
            >
              <span>{chosen?.label ?? ''}</span>
            </div>
          </div>
          <div className="dlg-panel">
            <div className="dlg-group">
              <div className="dlg-grid">
                <label className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('printFormatFor'))}</span>
                  <Dropdown
                    value={formatFor}
                    ariaLabel={fieldLabel(t('printFormatFor'))}
                    options={[
                      { value: '', label: t('printAnyPrinter') },
                      ...print.printers.map((p) => ({ value: p.name, label: p.displayName })),
                    ]}
                    onPick={setFormatFor}
                  />
                </label>
                <label className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('printPaperSize'))}</span>
                  <Dropdown
                    value={chosen?.name ?? ''}
                    ariaLabel={fieldLabel(t('printPaperSize'))}
                    options={papers.map((p) => ({
                      value: p.name,
                      label: `${p.label} · ${mm(p.width)} × ${mm(p.height)} mm`,
                    }))}
                    onPick={(name) => {
                      if (name !== chosen?.name) setPicked(name)
                    }}
                  />
                </label>
                <div className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('printOrientation'))}</span>
                  <div
                    className="dlg-check-list pdf-setup-turn"
                    role="radiogroup"
                    aria-label={fieldLabel(t('printOrientation'))}
                  >
                    <label className="dlg-check">
                      <input
                        type="radio"
                        name="page-setup-orientation"
                        checked={!landscape}
                        onChange={() => setLandscape(false)}
                      />
                      {t('printOrientationPortrait')}
                    </label>
                    <label className="dlg-check">
                      <input
                        type="radio"
                        name="page-setup-orientation"
                        checked={landscape}
                        onChange={() => setLandscape(true)}
                      />
                      {t('printOrientationLandscape')}
                    </label>
                  </div>
                </div>
                <label className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('printScaling'))}</span>
                  <NumberSpin unit="%" disabled={!scaleApplies}>
                    <input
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
                  </NumberSpin>
                </label>
              </div>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('cancel')}
          </button>
          <button type="button" className="btn-primary" onClick={apply}>
            {t('ok')}
          </button>
        </div>
      </div>
    </div>
  )
}
