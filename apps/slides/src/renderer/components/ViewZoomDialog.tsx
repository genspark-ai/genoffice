/**
 * View › Zoom…: the view's zoom as a list of fixed percents, Fit, or a typed
 * percent. Not the Insert › Zoom dialog (ZoomDialog), which makes slide zooms.
 */
import { useId, useState } from 'react'
import { SpinField, fieldLabel, stepOnGrid } from '@genoffice/ui'
import { FieldError } from './FieldError'
import { useModalDialog } from './modal-dialog'
import { confirmOnEnter } from './TextDialogs'
import { fieldReason, fieldReasons, typedNumber } from '../field-reason'
import { useI18n } from '../i18n/locale'
import { VIEW_ZOOM_PERCENTS, parseZoomPercent, type ViewZoomChoice } from '../view-zoom'
import { ZOOM_MAX, ZOOM_MIN } from '../zoom-steps'

const PERCENT_STEP = { step: 1, min: ZOOM_MIN * 100, max: ZOOM_MAX * 100 }

export function ViewZoomDialog({
  zoom,
  fitted,
  onApply,
  onClose,
}: {
  zoom: number
  fitted: boolean
  onApply: (choice: ViewZoomChoice) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [fit, setFit] = useState(fitted)
  const [text, setText] = useState(() => String(Math.round(zoom * 100)))
  const percent = parseZoomPercent(text, ZOOM_MIN, ZOOM_MAX)
  const wrong = !fit && percent === null
  const errorId = useId()

  const type = (next: string) => {
    setFit(false)
    setText(next)
  }
  const apply = () => {
    if (fit) onApply('fit')
    else if (percent !== null) onApply(percent)
  }

  return (
    <div className="modal-backdrop">
      <div className="modal dlg txt-dlg txt-one view-zoom-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonGroupZoom')}</h2>
        <div className="dlg-body" onKeyDown={confirmOnEnter(apply)}>
          <div className="dlg-panel">
            <div
              className="dlg-check-list view-zoom-list"
              role="radiogroup"
              aria-labelledby={titleId}
            >
              <label className="dlg-check">
                <input type="radio" name="view-zoom" checked={fit} onChange={() => setFit(true)} />
                {t('ribbonZoomFit')}
              </label>
              {VIEW_ZOOM_PERCENTS.map((p) => (
                <label key={p} className="dlg-check">
                  <input
                    type="radio"
                    name="view-zoom"
                    checked={!fit && percent === p}
                    onChange={() => type(String(p))}
                  />
                  {p}%
                </label>
              ))}
            </div>
            <div className="dlg-grid">
              <label className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('ribbonZoomPercent'))}</span>
                <SpinField
                  onStep={(d) => {
                    const shown = Math.round(zoom * 100)
                    const from = fit ? shown : (percent ?? shown)
                    type(String(stepOnGrid(from, d, PERCENT_STEP)))
                  }}
                >
                  <input
                    type="text"
                    inputMode="decimal"
                    value={fit ? String(Math.round(zoom * 100)) : text}
                    aria-invalid={wrong}
                    aria-describedby={wrong ? errorId : undefined}
                    onChange={(e) => type(e.target.value)}
                  />
                </SpinField>
              </label>
              <FieldError
                id={errorId}
                error={
                  wrong ? fieldReason(t, typedNumber(text.replace('%', '')), PERCENT_STEP) : null
                }
                sentences={fieldReasons(t, PERCENT_STEP)}
                place="last"
              />
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={wrong} onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
