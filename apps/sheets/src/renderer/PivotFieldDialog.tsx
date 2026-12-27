import { useState } from 'react'

import { dialogTitle } from '@genoffice/ui'

import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'

/// The field list Insert Slicer and Insert Timeline share.
export function PivotFieldDialog({
  title,
  note,
  fields,
  onPick,
  onClose,
}: {
  readonly title: string
  readonly note: string
  readonly fields: readonly { readonly field: number; readonly name: string }[]
  /// Returns an error message; null = created, and the dialog closes.
  readonly onPick: (field: number) => string | null
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const modal = useModalDialog(onClose)
  const [picked, setPicked] = useState(fields[0]?.field)
  const confirm = (): void => {
    if (picked !== undefined && onPick(picked) === null) onClose()
  }
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div className="modal dlg slicer-picker" role="dialog" {...modal} aria-label={title}>
        <h2>{dialogTitle(title)}</h2>
        <div className="dlg-body">
          <div className="slicer-picker-fields" role="radiogroup" aria-label={title}>
            {fields.map((entry) => (
              <label className="dlg-check" key={entry.field}>
                <input
                  type="radio"
                  name="pivot-field"
                  checked={picked === entry.field}
                  onChange={() => setPicked(entry.field)}
                  onKeyDown={(event) => {
                    if (event.key !== 'Enter') return
                    event.preventDefault()
                    confirm()
                  }}
                />
                {entry.name}
              </label>
            ))}
          </div>
          <p className="dlg-note">{note}</p>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button
            type="button"
            className="primary"
            disabled={picked === undefined}
            onClick={confirm}
          >
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
