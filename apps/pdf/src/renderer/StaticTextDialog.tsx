import { useEffect } from 'react'
import { ColorDropdown, Dropdown, NumberSpin, dialogTitle, fieldLabel } from '@genoffice/ui'
import type { TFunc } from './i18n/locale'
import { FieldError } from './field-error'
import { focusWrongField, useModalDialog } from './modal-dialog'

export type StaticTextAlign = 'left' | 'center' | 'right'

/** Text to place on a page: inserted text, or text typed onto a flat form */
export function StaticTextDialog({
  t,
  title,
  text,
  undrawable,
  size,
  color,
  align,
  onText,
  onSize,
  onColor,
  onAlign,
  onConfirm,
  onCancel,
}: {
  t: TFunc
  title: string
  text: string
  /** this very text was refused: no font can draw it */
  undrawable: boolean
  size: number
  /** #rrggbb */
  color: string
  align: StaticTextAlign
  onText: (text: string) => void
  onSize: (size: number) => void
  onColor: (color: string) => void
  onAlign: (align: StaticTextAlign) => void
  onConfirm: () => void
  onCancel: () => void
}): React.JSX.Element {
  const dialogRef = useModalDialog(onCancel)
  const heading = dialogTitle(title)
  useEffect(() => {
    if (undrawable) focusWrongField(dialogRef.current)
  }, [undrawable, dialogRef])
  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-static-text-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={heading}
      >
        <h2>{heading}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-group">
              <textarea
                className="dlg-input"
                rows={4}
                value={text}
                placeholder={t('formAddTextPlaceholder')}
                aria-invalid={undrawable}
                aria-describedby={undrawable ? 'pdf-static-text-error' : undefined}
                onChange={(e) => onText(e.target.value)}
              />
              <FieldError
                id="pdf-static-text-error"
                error={undrawable ? t('textNoFontErr') : null}
                reserve={[t('textNoFontErr')]}
              />
              <div className="dlg-grid">
                <label className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('formTextSize'))}</span>
                  <NumberSpin>
                    <input
                      type="number"
                      min={6}
                      max={72}
                      value={size}
                      onChange={(e) =>
                        onSize(Math.min(72, Math.max(6, Number(e.target.value) || 14)))
                      }
                    />
                  </NumberSpin>
                </label>
                <div className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('formTextColor'))}</span>
                  <ColorDropdown
                    value={color.slice(1).toUpperCase()}
                    ariaLabel={t('formTextColor')}
                    strings={{
                      themeColors: t('themeColors'),
                      standardColors: t('standardColors'),
                      moreColors: t('moreColors'),
                    }}
                    onPick={(hex) => hex && onColor(`#${hex.toLowerCase()}`)}
                  />
                </div>
                <label className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('formTextAlign'))}</span>
                  <Dropdown
                    ariaLabel={t('formTextAlign')}
                    value={align}
                    options={[
                      { value: 'left', label: t('formAlignLeft') },
                      { value: 'center', label: t('formAlignCenter') },
                      { value: 'right', label: t('formAlignRight') },
                    ]}
                    onPick={onAlign}
                  />
                </label>
              </div>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="btn-primary"
            disabled={!text.trim() || undrawable}
            onClick={onConfirm}
          >
            {t('ok')}
          </button>
        </div>
      </div>
    </div>
  )
}
