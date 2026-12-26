import { useState } from 'react'

import { dialogTitle, NumberSpin } from '@genoffice/ui'

import { useI18n } from './i18n/locale'
import { useErrorSlot } from './error-slot'
import { useModalDialog } from './modal-dialog'
import { clampZoomPercent, SHEET_ZOOM_MAX, SHEET_ZOOM_MIN } from './zoom-range'

const PRESETS = [200, 100, 75, 50, 25] as const
type Choice = (typeof PRESETS)[number] | 'fit' | 'custom'

export function ZoomDialog({
  zoomPercent,
  onCommand,
  onClose,
}: {
  readonly zoomPercent: number
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const preset = PRESETS.find((value) => value === zoomPercent)
  const [choice, setChoice] = useState<Choice>(preset ?? 'custom')
  const [custom, setCustom] = useState(String(zoomPercent))
  const [error, setError] = useState(false)
  const rangeText = t('dlgZoomRangeError', { min: SHEET_ZOOM_MIN, max: SHEET_ZOOM_MAX })
  const { slot, invalid } = useErrorSlot(error ? { field: 'custom', text: rangeText } : null)
  const modal = useModalDialog(onClose)
  const choose = (next: Choice): void => {
    setChoice(next)
    setError(false)
  }

  const apply = (): void => {
    if (choice === 'fit') {
      onCommand('zoom-to-selection')
    } else if (choice === 'custom') {
      const value = Number(custom.trim().replace(/%$/, ''))
      if (!Number.isFinite(value) || value !== clampZoomPercent(value)) {
        setError(true)
        return
      }
      onCommand(`zoom:${value}`)
    } else {
      onCommand(`zoom:${choice}`)
    }
    onClose()
  }

  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        {...modal}
        className="modal dlg zoom-dialog"
        role="dialog"
        aria-label={t('dlgZoomTitle')}
        onKeyDown={(event) => {
          modal.onKeyDown(event)
          // A focused button (Cancel) keeps its own Enter activation.
          if (event.key === 'Enter' && !(event.target instanceof HTMLButtonElement)) {
            event.preventDefault()
            apply()
          }
        }}
      >
        <h2>{dialogTitle(t('dlgZoomTitle'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel dlg-one">
            <section className="dlg-group">
              <h3>{t('dlgZoomMagnification')}</h3>
              <div
                className="dlg-check-list"
                role="radiogroup"
                aria-label={t('dlgZoomMagnification')}
              >
                {PRESETS.map((value) => (
                  <label key={value} className="dlg-check">
                    <input
                      type="radio"
                      name="zoom-choice"
                      autoFocus={choice === value}
                      checked={choice === value}
                      onChange={() => choose(value)}
                    />
                    {value}%
                  </label>
                ))}
                <label className="dlg-check">
                  <input
                    type="radio"
                    name="zoom-choice"
                    checked={choice === 'fit'}
                    onChange={() => choose('fit')}
                  />
                  {t('dlgZoomFitSelection')}
                </label>
                <div className="zoom-custom-row">
                  <label className="dlg-check">
                    <input
                      type="radio"
                      name="zoom-choice"
                      checked={choice === 'custom'}
                      onChange={() => choose('custom')}
                    />
                    {t('dlgZoomCustom')}
                  </label>
                  <NumberSpin unit="%">
                    <input
                      type="number"
                      aria-label={t('dlgZoomCustom')}
                      min={SHEET_ZOOM_MIN}
                      max={SHEET_ZOOM_MAX}
                      autoFocus={choice === 'custom'}
                      value={custom}
                      {...invalid('custom')}
                      onFocus={() => setChoice('custom')}
                      onChange={(event) => {
                        setCustom(event.target.value)
                        setError(false)
                      }}
                    />
                  </NumberSpin>
                  {slot(error ? 'custom' : 'end')}
                </div>
              </div>
            </section>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button type="button" className="primary" disabled={error} onClick={apply}>
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
