/** Word ▸ Preferences: measurement units (General) and the style area width (View). */
import { useI18n } from '../i18n/locale'
import { setStyleAreaTwips, STYLE_AREA_MAX_TWIPS } from '../style-area'
import {
  MEASUREMENT_UNITS,
  UNIT_STEP,
  UNIT_SUFFIX,
  fromUnit,
  isMeasurementUnit,
  setMeasurementUnit,
  toUnit,
} from '../units'
import { UNIT_NAME_KEYS, useMeasurementUnit, useStyleAreaTwips } from '../use-measurement'
import { useModalKeys } from './modal-keys'
import { SpinField, stepOnGrid } from '@genoffice/ui'

export function PreferencesDialog({ onClose }: { onClose: () => void }) {
  const { t } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const unit = useMeasurementUnit()
  const styleArea = useStyleAreaTwips()

  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div
        className="modal dlg review-dlg protect-dialog preferences-dialog"
        role="dialog"
        aria-label={t('appPrefsTitle')}
      >
        <h2>{t('appPrefsTitle')}</h2>
        <div className="dlg-body review-fields">
          <label className="fld prefs-field dlg-field">
            <span className="dlg-label">{t('appPrefsUnitsLabel')}</span>
            <select
              value={unit}
              aria-label={t('appPrefsUnitsLabel')}
              onChange={(e) => {
                if (isMeasurementUnit(e.target.value)) setMeasurementUnit(e.target.value)
              }}
            >
              {MEASUREMENT_UNITS.map((u) => (
                <option key={u} value={u}>
                  {t(UNIT_NAME_KEYS[u])}
                </option>
              ))}
            </select>
          </label>
          <label className="fld prefs-field dlg-field">
            <span className="dlg-label">{t('appPrefsStyleArea')}</span>
            <span className="prefs-length">
              <SpinField
                unit={UNIT_SUFFIX[unit]}
                onStep={(d) =>
                  setStyleAreaTwips(
                    fromUnit(
                      stepOnGrid(toUnit(styleArea, unit), d, {
                        step: UNIT_STEP[unit],
                        min: 0,
                        max: toUnit(STYLE_AREA_MAX_TWIPS, unit),
                      }),
                      unit,
                    ),
                  )
                }
              >
                <input
                  type="number"
                  className="len-input"
                  min={0}
                  max={toUnit(STYLE_AREA_MAX_TWIPS, unit)}
                  step={UNIT_STEP[unit]}
                  value={toUnit(styleArea, unit)}
                  aria-label={t('appPrefsStyleArea')}
                  onChange={(e) => {
                    const value = Number(e.target.value)
                    if (Number.isFinite(value)) setStyleAreaTwips(fromUnit(value, unit))
                  }}
                />
              </SpinField>
            </span>
          </label>
        </div>
        <div className="modal-actions">
          <button className="btn-primary" onClick={onClose}>
            {t('appClose')}
          </button>
        </div>
      </div>
    </div>
  )
}
