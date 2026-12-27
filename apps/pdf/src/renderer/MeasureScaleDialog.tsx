import { useState } from 'react'
import { dialogTitle, fieldLabel } from '@genoffice/ui'
import { parseCalibration } from './measure'
import type { TFunc } from './i18n/locale'
import { errorSlot } from './field-error'
import { useModalDialog } from './modal-dialog'

/**
 * First-run calibration for the measure tool: the user draws a line over a
 * distance they know (a doorway, a scale bar) and types what it is in the real
 * world. The scale lives in the session only — the file stays geometry-only,
 * and every measurement recomputes from it at commit time.
 */
export function MeasureScaleDialog({
  t,
  drawnPts,
  onApply,
  onClose,
}: {
  t: TFunc
  /** the reference line's PDF length: the ruler the real length is measured against */
  drawnPts: number
  onApply: (unitsPerPt: number, unit: string) => void
  onClose: () => void
}): React.JSX.Element {
  const dialogRef = useModalDialog(onClose)
  const [value, setValue] = useState('')
  const [unit, setUnit] = useState('m')
  const scale = parseCalibration(value, unit, drawnPts)
  const wrong = value !== '' && !(Number(value) > 0)
  // it starts filled in, so an empty one is marked
  const unitMissing = unit.trim() === ''

  const apply = (): void => {
    if (scale) onApply(scale.unitsPerPt, scale.unit)
  }

  const lengthErr = t('measureScaleErr')
  const errorLine = errorSlot<'length' | 'unit'>(
    'pdf-measure-length-error',
    'unit',
    [lengthErr],
    wrong ? { field: 'length', text: lengthErr } : null,
  )

  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-measure-dialog pdf-one"
        role="dialog"
        aria-modal="true"
        aria-label={dialogTitle(t('measureScaleTitle'))}
      >
        <h2>{dialogTitle(t('measureScaleTitle'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-group">
              <p className="pdf-dlg-note">{t('measureScalePrompt')}</p>
              <div className="dlg-grid">
                <label className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('measureScaleValue'))}</span>
                  {/* no NumberSpin: stepUp() throws on an input whose step is "any" */}
                  <input
                    type="number"
                    value={value}
                    step="any"
                    min="0"
                    aria-invalid={wrong}
                    aria-describedby={wrong ? 'pdf-measure-length-error' : undefined}
                    onChange={(e) => setValue(e.target.value)}
                  />
                </label>
                {errorLine('length')}
                <label className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('measureScaleUnit'))}</span>
                  <input
                    type="text"
                    value={unit}
                    maxLength={12}
                    aria-invalid={unitMissing}
                    onChange={(e) => setUnit(e.target.value)}
                  />
                </label>
                {errorLine('unit')}
              </div>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('cancel')}
          </button>
          <button type="button" className="btn-primary" disabled={!scale} onClick={apply}>
            {t('measureScaleApply')}
          </button>
        </div>
      </div>
    </div>
  )
}
