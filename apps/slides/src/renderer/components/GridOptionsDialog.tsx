/** View › Grid and Guides › Grid Options…: snap to grid, the grid spacing, what shows on screen, and Set as Default */
import { useId, useState } from 'react'
import { Dropdown, fieldLabel, SpinField, stepOnGrid } from '@genoffice/ui'
import { UNIT_STEP, type MeasurementUnit } from '@genoffice/ui/measurement'
import { FieldError } from './FieldError'
import { useModalDialog } from './modal-dialog'
import { onEnter } from './PickList'
import { fieldReason, fieldReasons, typedNumber } from '../field-reason'
import { useI18n } from '../i18n/locale'
import { unitSuffixes, useMeasurementUnit, withUnit } from '../measurement-unit'
import { saveDefaultNewGrid, type GridOptions } from '../use-grid-guides'

const EMU_PER_UNIT: Record<MeasurementUnit, number> = {
  in: 914400,
  cm: 360000,
  mm: 36000,
  pt: 12700,
  pi: 152400,
}
/** PowerPoint's own range for the spacing: a hundredth of an inch to two inches */
const MIN_EMU = 9144
const MAX_EMU = 1828800

/** the spacing typed in the app's unit as EMU, or null when it is not a usable length */
export function parseGridSpacing(text: string, unit: MeasurementUnit): number | null {
  const value = Number(text.trim().replace(',', '.'))
  if (!text.trim() || !Number.isFinite(value)) return null
  const emu = Math.round(value * EMU_PER_UNIT[unit])
  if (emu >= MIN_EMU && emu <= MAX_EMU) return emu
  // a limit as the message shows it, rounded: 0.25 mm stands for 0.254
  return [MIN_EMU, MAX_EMU].find((end) => Number(formatGridSpacing(end, unit)) === value) ?? null
}

const CM = EMU_PER_UNIT.cm
/**
 * PowerPoint's Spacing pop-up in metric units: so many grids to the centimetre, then whole
 * centimetres; anything else is Custom. The list for inches is not known, so in inches
 * there is the field alone.
 */
export const GRID_SPACING_CHOICES: ReadonlyArray<{ key: string; perCm?: number; cm?: number }> = [
  ...[8, 6, 5, 4, 3, 2].map((perCm) => ({ key: `per-${perCm}`, perCm })),
  ...[1, 2, 3, 4, 5].map((cm) => ({ key: `cm-${cm}`, cm })),
]
const choiceEmu = (c: { perCm?: number; cm?: number }) =>
  Math.round(c.perCm ? CM / c.perCm : CM * (c.cm ?? 1))
/** the pop-up entry a spacing is, 'custom' when it is none of them */
export const gridSpacingChoice = (emu: number | null): string =>
  GRID_SPACING_CHOICES.find((c) => emu !== null && Math.abs(choiceEmu(c) - emu) <= 1)?.key ??
  'custom'

export function formatGridSpacing(emu: number, unit: MeasurementUnit): string {
  return String(Number((emu / EMU_PER_UNIT[unit]).toFixed(unit === 'in' ? 3 : 2)))
}

export function GridOptionsDialog({
  options,
  onApply,
  onClose,
}: {
  options: GridOptions
  onApply: (options: GridOptions) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const unit = useMeasurementUnit()
  const [snap, setSnap] = useState(options.snapToGrid)
  const [show, setShow] = useState(options.showGrid)
  const [guides, setGuides] = useState(options.showGuides)
  const [smart, setSmart] = useState(options.smartGuides)
  const [savedDefault, setSavedDefault] = useState(false)
  const shown = formatGridSpacing(options.gridSpacingEmu, unit)
  const [text, setText] = useState(shown)
  // the exact value behind the text while the field shows it: the file's own, then a pop-up
  // pick's. The field rounds what it displays; only typing replaces the value with the text.
  const [exact, setExact] = useState({ text: shown, emu: options.gridSpacingEmu })
  const spacing = text === exact.text ? exact.emu : parseGridSpacing(text, unit)
  const errorId = useId()
  const range = { min: MIN_EMU, max: MAX_EMU }
  const limit = (emu: number) => withUnit(t, formatGridSpacing(emu, unit), unit)
  const reason = () => {
    const n = typedNumber(text)
    return fieldReason(t, n === null ? null : n * EMU_PER_UNIT[unit], range, limit)
  }
  const setSpacing = (emu: number) => {
    const display = formatGridSpacing(emu, unit)
    setExact({ text: display, emu })
    setText(display)
    setSavedDefault(false)
  }

  const apply = () => {
    if (spacing !== null)
      onApply({
        snapToGrid: snap,
        showGrid: show,
        showGuides: guides,
        smartGuides: smart,
        gridSpacingEmu: spacing,
      })
  }

  const check = (label: string, on: boolean, set: (v: boolean) => void) => (
    <label className="dlg-check">
      <input type="checkbox" checked={on} onChange={(e) => set(e.target.checked)} />
      {label}
    </label>
  )
  const spacingLabel = fieldLabel(t('appGridDlgSpacing'))

  return (
    <div className="modal-backdrop">
      <div className="modal dlg grid-options-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('appGridDlgTitle')}</h2>
        <div className="dlg-body" onKeyDown={onEnter(apply)}>
          <div className="dlg-panel">
            <section className="dlg-group">
              <h3>{t('appGridDlgSnapTo')}</h3>
              <div className="dlg-check-list">
                {check(t('appGridDlgSnap'), snap, (on) => {
                  setSnap(on)
                  setSavedDefault(false)
                })}
              </div>
            </section>
            <section className="dlg-group">
              <h3>{t('appGridDlgGridSettings')}</h3>
              <div className="dlg-grid">
                <div className="dlg-field">
                  <span className="dlg-label">{spacingLabel}</span>
                  <span className="grid-options-spacing">
                    {(unit === 'cm' || unit === 'mm') && (
                      <Dropdown
                        className="grid-spacing-choice"
                        ariaLabel={spacingLabel}
                        value={gridSpacingChoice(spacing)}
                        options={[
                          ...GRID_SPACING_CHOICES.map((c) => ({
                            value: c.key,
                            label: c.perCm
                              ? t('appGridDlgPerCm', { n: c.perCm })
                              : `${c.cm}${unitSuffixes(t).cm}`,
                          })),
                          { value: 'custom', label: t('appPropsCustom') },
                        ]}
                        onPick={(key) => {
                          const pick = GRID_SPACING_CHOICES.find((c) => c.key === key)
                          // Custom leaves the field as it is, for a value to be typed
                          if (pick) setSpacing(choiceEmu(pick))
                          setSavedDefault(false)
                        }}
                      />
                    )}
                    <SpinField
                      unit={unitSuffixes(t)[unit]}
                      onStep={(direction) => {
                        if (spacing === null) return
                        const per = EMU_PER_UNIT[unit]
                        const next = stepOnGrid(spacing / per, direction, {
                          step: UNIT_STEP[unit],
                          min: MIN_EMU / per,
                          max: MAX_EMU / per,
                        })
                        setSpacing(Math.round(next * per))
                      }}
                    >
                      <input
                        type="text"
                        inputMode="decimal"
                        aria-label={spacingLabel}
                        value={text}
                        aria-invalid={spacing === null}
                        aria-describedby={spacing === null ? errorId : undefined}
                        onChange={(e) => {
                          setText(e.target.value)
                          setSavedDefault(false)
                        }}
                      />
                    </SpinField>
                  </span>
                </div>
                <FieldError
                  id={errorId}
                  error={spacing === null ? reason() : null}
                  sentences={fieldReasons(t, range, limit)}
                  place="row"
                />
              </div>
              <div className="dlg-check-list">{check(t('appGridDlgShow'), show, setShow)}</div>
              <FieldError
                id={errorId}
                error={null}
                sentences={fieldReasons(t, range, limit)}
                place="end"
                moved={spacing === null}
              />
            </section>
            <section className="dlg-group">
              <h3>{t('appGridDlgGuideSettings')}</h3>
              <div className="dlg-check-list">
                {check(t('appGridDlgShowGuides'), guides, setGuides)}
                {check(t('appGridDlgShowSmart'), smart, setSmart)}
              </div>
            </section>
          </div>
        </div>
        <div className="modal-actions">
          {/* new blank presentations start with this snap and spacing; what shows is the app's already */}
          <button
            name="grid-set-default"
            disabled={spacing === null || savedDefault}
            onClick={() => {
              if (spacing === null) return
              saveDefaultNewGrid({ snapToGrid: snap, gridSpacingEmu: spacing })
              setSavedDefault(true)
            }}
          >
            {t('appGridDlgSetDefault')}
          </button>
          <span className="dlg-actions-gap" />
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={spacing === null} onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
