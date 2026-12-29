/**
 * Two-sided printing by hand, between the passes: the fronts are out, so the
 * user is told how to turn the stack over (pictured the way the sheet turns),
 * may ask for the backs in reverse order, and resumes or stops.
 */
import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'
import type { PrintJobApi } from './usePrintJob'

/** A sheet with a curved arrow showing which way it turns over */
function TurnPicture({ sideways }: { sideways: boolean }) {
  return (
    <div className="dlg-page pdf-turn-picture">
      <svg width="200" height="110" viewBox="0 0 200 110" aria-hidden="true">
        {sideways ? (
          <>
            {/* a page turning over its side edge, like a book page */}
            <rect x="22" y="22" width="70" height="66" rx="2" />
            <text x="57" y="61">
              1
            </text>
            <rect x="112" y="22" width="70" height="66" rx="2" strokeDasharray="4 3" />
            <text x="147" y="61">
              2
            </text>
            <path d="M72 16 C 92 2, 112 2, 132 16" />
            <path d="M126 10 L132 16 L124 18" />
          </>
        ) : (
          <>
            {/* a page turning over its top edge, like a calendar page */}
            <rect x="40" y="58" width="48" height="46" rx="2" />
            <text x="64" y="87">
              1
            </text>
            <rect x="112" y="58" width="48" height="46" rx="2" strokeDasharray="4 3" />
            <text x="136" y="87">
              2
            </text>
            <path d="M64 52 C 64 14, 136 14, 136 52" />
            <path d="M130 46 L136 52 L141 45" />
          </>
        )}
      </svg>
    </div>
  )
}

function DuplexWindow({ print, edge }: { print: PrintJobApi; edge: 'short' | 'long' }) {
  const { t } = useI18n()
  const dialogRef = useModalDialog(print.cancelBackSides)
  // a booklet's landscape sheet turns over its short (side) edge; an ordinary
  // portrait page turns sideways over its long edge, up over its short one
  const sideways = print.printLayout.mode === 'booklet' ? edge === 'short' : edge === 'long'
  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-one pdf-duplex-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={t('printManualTitle')}
      >
        <h2>{t('printManualTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-group">
              <p>{t('printManualDone')}</p>
              <TurnPicture sideways={sideways} />
              <ol>
                <li>{t('printManualStep1')}</li>
                <li>{t(sideways ? 'printManualStepBook' : 'printManualStepCalendar')}</li>
                <li>{t('printManualStep3')}</li>
              </ol>
              <div className="dlg-check-list">
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={print.backReverse}
                    onChange={(e) => print.setBackReverse(e.target.checked)}
                  />
                  {t('printManualReverse')}
                </label>
              </div>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={print.cancelBackSides}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="btn-primary"
            autoFocus
            onClick={() => void print.printBackSides()}
          >
            {t('printManualContinue')}
          </button>
        </div>
      </div>
    </div>
  )
}

export function ManualDuplexDialog({ print }: { print: PrintJobApi }) {
  const prompt = print.manualDuplexPrompt
  return prompt && <DuplexWindow print={print} edge={prompt.edge} />
}
