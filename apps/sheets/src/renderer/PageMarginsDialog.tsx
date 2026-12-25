import { useState } from 'react'

import { MAX_PAGE_MARGIN_INCHES } from '@genoffice/xlsx-gateway/shared/edit-schemas'
import { DECIMALS, fromUnit, toUnit, type MeasurementUnit } from '@genoffice/ui/measurement'
import { useMeasurementUnit } from '@genoffice/ui/use-measurement-unit'

import { useI18n, type StringKey } from './i18n/locale'
import { useModalDialog } from './modal-dialog'
import { encodeMargins, type PrintMargins } from './print-settings'

const TWIPS_PER_INCH = 1440

/// Excel's Page Setup ▸ Margins layout: top and header, the two sides, bottom and footer.
const FIELDS: readonly { readonly edge: keyof PrintMargins; readonly labelKey: StringKey }[] = [
  { edge: 'top', labelKey: 'appLegendTop' },
  { edge: 'header', labelKey: 'dlgMarginsHeader' },
  { edge: 'left', labelKey: 'appLegendLeft' },
  { edge: 'right', labelKey: 'appLegendRight' },
  { edge: 'bottom', labelKey: 'appLegendBottom' },
  { edge: 'footer', labelKey: 'dlgMarginsFooter' },
]

export function marginFieldText(inches: number, unit: MeasurementUnit): string {
  return String(toUnit(inches * TWIPS_PER_INCH, unit))
}

/// The typed length in inches, or null when it is not a margin the page can
/// take. A field left as it was shown keeps `original` exactly: the shown
/// text is rounded to the unit, and a round trip through it would drift.
export function parseMarginField(
  text: string,
  unit: MeasurementUnit,
  original: number,
): number | null {
  const trimmed = text.trim().replace(',', '.')
  if (trimmed === marginFieldText(original, unit)) return original
  const value = trimmed === '' ? Number.NaN : Number(trimmed)
  if (!Number.isFinite(value) || value < 0) return null
  const inches = fromUnit(value, unit) / TWIPS_PER_INCH
  return inches <= MAX_PAGE_MARGIN_INCHES ? inches : null
}

export function PageMarginsDialog({
  initial,
  onCommand,
  onClose,
}: {
  readonly initial: PrintMargins
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  // the unit the dialog opened in; a change in Settings while it is open would reinterpret typed numbers
  const openedUnit = useMeasurementUnit()
  const [unit] = useState(openedUnit)
  const [values, setValues] = useState<Record<keyof PrintMargins, string>>(() => ({
    left: marginFieldText(initial.left, unit),
    right: marginFieldText(initial.right, unit),
    top: marginFieldText(initial.top, unit),
    bottom: marginFieldText(initial.bottom, unit),
    header: marginFieldText(initial.header, unit),
    footer: marginFieldText(initial.footer, unit),
  }))
  const [error, setError] = useState(false)
  const modal = useModalDialog(onClose)

  const apply = (): void => {
    const parsed = FIELDS.map(({ edge }) => parseMarginField(values[edge], unit, initial[edge]))
    if (parsed.some((value) => value === null)) {
      setError(true)
      return
    }
    const margins = Object.fromEntries(
      FIELDS.map(({ edge }, index) => [edge, parsed[index] ?? 0]),
    ) as Record<keyof PrintMargins, number>
    onCommand(`page-layout:margins:custom:${encodeMargins(margins)}`)
    onClose()
  }

  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        {...modal}
        className="format-cells-dialog"
        role="dialog"
        aria-label={t('appMargins')}
        onClick={(event) => event.stopPropagation()}
        onKeyDown={(event) => {
          modal.onKeyDown(event)
          // A focused button (Cancel) keeps its own Enter activation.
          if (event.key === 'Enter' && !(event.target instanceof HTMLButtonElement)) {
            event.preventDefault()
            apply()
          }
        }}
      >
        <header>{t('appMargins')}</header>
        <div className="dialog-grid">
          {FIELDS.map(({ edge, labelKey }, index) => (
            <label key={edge}>
              {t(labelKey)} ({unit})
              <input
                type="number"
                min="0"
                max={marginFieldText(MAX_PAGE_MARGIN_INCHES, unit)}
                step={String(10 ** -DECIMALS[unit])}
                autoFocus={index === 0}
                data-margin-edge={edge}
                value={values[edge]}
                onChange={(event) => {
                  const next = event.target.value
                  setValues((prev) => ({ ...prev, [edge]: next }))
                  setError(false)
                }}
              />
            </label>
          ))}
        </div>
        {error && (
          <p className="dialog-note" role="alert">
            {t('dlgZoomRangeError', {
              min: 0,
              max: marginFieldText(MAX_PAGE_MARGIN_INCHES, unit),
            })}
          </p>
        )}
        <div className="dialog-actions">
          <button className="secondary" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button className="primary-action" onClick={apply}>
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
