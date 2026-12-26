import { useState } from 'react'

import { MAX_PAGE_MARGIN_INCHES } from '@genoffice/xlsx-gateway/shared/edit-schemas'
import { DECIMALS, fromUnit, toUnit, type MeasurementUnit } from '@genoffice/ui/measurement'
import { NumberSpin, dialogTitle, fieldLabel } from '@genoffice/ui'
import { useMeasurementUnit } from '@genoffice/ui/use-measurement-unit'

import { useI18n, type StringKey } from './i18n/locale'
import { useErrorSlot } from './error-slot'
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

/// A letter page in tenths of an inch, with the sheet inside its margins.
const PAGE = { width: 85, height: 110 }

function MarginsPreview({ margins }: { readonly margins: PrintMargins }): React.JSX.Element {
  const left = margins.left * 10
  const right = PAGE.width - margins.right * 10
  const top = margins.top * 10
  const bottom = PAGE.height - margins.bottom * 10
  const columns = [0, 1, 2, 3, 4].map((index) => left + ((right - left) * index) / 4)
  const rows = Array.from({ length: 11 }, (_, index) => top + ((bottom - top) * index) / 10)
  const text = { x: (left + right) / 2 - 8, width: 16, height: 1.5 }
  return (
    <div className="dlg-page page-margins-preview" aria-hidden="true">
      <svg width="102" height="132" viewBox={`-0.5 -0.5 ${PAGE.width + 1} ${PAGE.height + 1}`}>
        <rect className="dlg-page-paper" width={PAGE.width} height={PAGE.height} />
        <path
          className="page-margins-guides"
          d={
            `M${left} 0V${PAGE.height}M${right} 0V${PAGE.height}` +
            `M0 ${top}H${PAGE.width}M0 ${bottom}H${PAGE.width}`
          }
        />
        <path
          className="page-margins-cells"
          d={
            columns.map((x) => `M${x} ${top}V${bottom}`).join('') +
            rows.map((y) => `M${left} ${y}H${right}`).join('')
          }
        />
        <rect className="dlg-page-line" {...text} y={margins.header * 10} />
        <rect
          className="dlg-page-line"
          {...text}
          y={PAGE.height - margins.footer * 10 - text.height}
        />
      </svg>
    </div>
  )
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
  const [wrong, setWrong] = useState<keyof PrintMargins | null>(null)
  const rangeText = t('dlgZoomRangeError', {
    min: 0,
    max: marginFieldText(MAX_PAGE_MARGIN_INCHES, unit),
  })
  const { slot, invalid } = useErrorSlot(wrong && { field: wrong, text: rangeText })
  const modal = useModalDialog(onClose)

  const apply = (): void => {
    const parsed = FIELDS.map(({ edge }) => parseMarginField(values[edge], unit, initial[edge]))
    const refused = FIELDS[parsed.indexOf(null)]
    if (refused) {
      setWrong(refused.edge)
      return
    }
    const margins = Object.fromEntries(
      FIELDS.map(({ edge }, index) => [edge, parsed[index] ?? 0]),
    ) as Record<keyof PrintMargins, number>
    onCommand(`page-layout:margins:custom:${encodeMargins(margins)}`)
    onClose()
  }

  // a half-typed or refused length leaves its line where the dialog found it
  const shown = Object.fromEntries(
    FIELDS.map(({ edge }) => [
      edge,
      parseMarginField(values[edge], unit, initial[edge]) ?? initial[edge],
    ]),
  ) as Record<keyof PrintMargins, number>

  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        {...modal}
        className="modal dlg page-margins-dialog"
        role="dialog"
        aria-label={t('appMargins')}
        onKeyDown={(event) => {
          modal.onKeyDown(event)
          // A focused button (Cancel) keeps its own Enter activation.
          if (event.key === 'Enter' && !(event.target instanceof HTMLButtonElement)) {
            event.preventDefault()
            apply()
          }
        }}
      >
        <h2>{dialogTitle(t('appMargins'))}</h2>
        <div className="dlg-body">
          <div className="page-margins-fields">
            {FIELDS.map(({ edge, labelKey }, index) => (
              <label key={edge} className="dlg-field dlg-above" style={{ gridArea: edge }}>
                <span className="dlg-label">{fieldLabel(t(labelKey))}</span>
                <NumberSpin unit={unit}>
                  <input
                    type="number"
                    aria-label={`${t(labelKey)} (${unit})`}
                    min="0"
                    max={marginFieldText(MAX_PAGE_MARGIN_INCHES, unit)}
                    step={String(10 ** -DECIMALS[unit])}
                    autoFocus={index === 0}
                    data-margin-edge={edge}
                    value={values[edge]}
                    {...invalid(edge)}
                    onChange={(event) => {
                      const next = event.target.value
                      setValues((prev) => ({ ...prev, [edge]: next }))
                      setWrong(null)
                    }}
                  />
                </NumberSpin>
                {slot(edge)}
              </label>
            ))}
            <MarginsPreview margins={shown} />
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button type="button" className="primary" disabled={wrong !== null} onClick={apply}>
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
