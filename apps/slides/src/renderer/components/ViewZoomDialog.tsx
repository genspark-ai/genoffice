/**
 * View › Zoom…: the view's zoom as a list of fixed percents, Fit, or a typed
 * percent. Not the Insert › Zoom dialog (ZoomDialog), which makes slide zooms.
 */
import { useState } from 'react'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import { VIEW_ZOOM_PERCENTS, parseZoomPercent, type ViewZoomChoice } from '../view-zoom'
import { ZOOM_MAX, ZOOM_MIN } from '../zoom-steps'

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

  const apply = () => {
    if (fit) onApply('fit')
    else if (percent !== null) onApply(percent)
  }

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal view-zoom-dlg" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonGroupZoom')}</h2>
        <div className="view-zoom-list" role="radiogroup" aria-labelledby={titleId}>
          <label className="dlg-radio">
            <input type="radio" name="view-zoom" checked={fit} onChange={() => setFit(true)} />
            {t('ribbonZoomFit')}
          </label>
          {VIEW_ZOOM_PERCENTS.map((p) => (
            <label key={p} className="dlg-radio">
              <input
                type="radio"
                name="view-zoom"
                checked={!fit && percent === p}
                onChange={() => {
                  setFit(false)
                  setText(String(p))
                }}
              />
              {p}%
            </label>
          ))}
        </div>
        <label>
          {t('ribbonZoomPercent')}
          <input
            type="text"
            inputMode="decimal"
            value={fit ? '' : text}
            aria-invalid={!fit && percent === null}
            onChange={(e) => {
              setFit(false)
              setText(e.target.value)
            }}
            onKeyDown={(e) => e.key === 'Enter' && apply()}
          />
        </label>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={!fit && percent === null} onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
