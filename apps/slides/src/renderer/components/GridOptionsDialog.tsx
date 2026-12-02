/** View › Grid and Guides › Grid Options…: snap to grid, the grid spacing, what shows on screen, and Set as Default */
import { useState } from 'react'
import type { MeasurementUnit } from '@genoffice/ui/measurement'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import { unitSuffixes, useMeasurementUnit } from '../measurement-unit'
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
  return emu >= MIN_EMU && emu <= MAX_EMU ? emu : null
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

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal grid-options-dlg" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('appGridDlgTitle')}</h2>
        <label className="dlg-check">
          <input
            type="checkbox"
            checked={snap}
            onChange={(e) => (setSnap(e.target.checked), setSavedDefault(false))}
          />
          {t('appGridDlgSnap')}
        </label>
        <label>
          {t('appGridDlgSpacing')}
          <span className="grid-options-spacing">
            {(unit === 'cm' || unit === 'mm') && (
              <select
                name="grid-spacing-choice"
                value={gridSpacingChoice(spacing)}
                onChange={(e) => {
                  const pick = GRID_SPACING_CHOICES.find((c) => c.key === e.target.value)
                  // Custom leaves the field as it is, for a value to be typed
                  if (pick) {
                    const emu = choiceEmu(pick)
                    const display = formatGridSpacing(emu, unit)
                    setExact({ text: display, emu })
                    setText(display)
                  }
                  setSavedDefault(false)
                }}
              >
                {GRID_SPACING_CHOICES.map((c) => (
                  <option key={c.key} value={c.key}>
                    {c.perCm
                      ? t('appGridDlgPerCm', { n: c.perCm })
                      : `${c.cm}${unitSuffixes(t).cm}`}
                  </option>
                ))}
                <option value="custom">{t('appPropsCustom')}</option>
              </select>
            )}
            <input
              type="text"
              inputMode="decimal"
              value={text}
              aria-invalid={spacing === null}
              onChange={(e) => (setText(e.target.value), setSavedDefault(false))}
              onKeyDown={(e) => e.key === 'Enter' && apply()}
            />
            {unitSuffixes(t)[unit]}
          </span>
        </label>
        <label className="dlg-check">
          <input type="checkbox" checked={show} onChange={(e) => setShow(e.target.checked)} />
          {t('appGridDlgShow')}
        </label>
        <label className="dlg-check">
          <input type="checkbox" checked={guides} onChange={(e) => setGuides(e.target.checked)} />
          {t('appGridDlgShowGuides')}
        </label>
        <label className="dlg-check">
          <input type="checkbox" checked={smart} onChange={(e) => setSmart(e.target.checked)} />
          {t('appGridDlgShowSmart')}
        </label>
        <div className="modal-actions">
          {/* new blank presentations start with this snap and spacing; what shows is the app's already */}
          <button
            className="modal-action-start"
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
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={spacing === null} onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
