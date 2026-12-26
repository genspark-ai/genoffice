import { useState } from 'react'

import { useI18n } from './i18n/locale'

import type { GoToNameEntry } from './goto'
import { useErrorSlot, type FieldFailure } from './error-slot'
import { onEnter, useModalDialog } from './modal-dialog'

/// Excel's Go To (⌘G / Ctrl+G), minimal: a reference input plus the
/// workbook's defined names. Go (or Enter, or double-clicking a name) hands
/// the reference to App, which resolves and selects it; failures show
/// inline and keep the dialog open.
export function GoToDialog({
  names,
  onGo,
  onClose,
}: {
  readonly names: readonly GoToNameEntry[]
  /// Returns an error message, or null on success.
  readonly onGo: (ref: string) => string | null
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [reference, setReference] = useState('')
  const [error, setError] = useState<FieldFailure<'reference'> | null>(null)

  const go = (ref: string): void => {
    const failure = onGo(ref)
    setError(failure === null ? null : { field: 'reference', text: t('dlgGoToNotFound') })
    if (failure === null) onClose()
  }

  const { slot, invalid } = useErrorSlot(error)
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div className="modal dlg goto-dlg" role="dialog" {...modal} aria-label={t('dlgGoToTitle')}>
        <h2>{t('dlgGoToTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-above">
              <span className="dlg-label">{t('dlgGoToList')}</span>
              <div className="dlg-list" role="group" aria-label={t('dlgGoToList')}>
                {names.map((entry) => (
                  <button
                    key={entry.name}
                    type="button"
                    className={reference === entry.name ? 'active' : undefined}
                    data-tip={t('dlgGoToNameHint', { ref: entry.ref })}
                    onClick={() => {
                      setReference(entry.name)
                      setError(null)
                    }}
                    onDoubleClick={() => go(entry.name)}
                  >
                    <span>{entry.name}</span>
                    <span className="goto-dlg-ref">{entry.ref}</span>
                  </button>
                ))}
              </div>
            </div>
            <label className="dlg-above">
              <span className="dlg-label">{t('dlgGoToRef')}</span>
              <input
                className="dlg-input"
                autoFocus
                value={reference}
                placeholder={t('dlgGoToRefPlaceholder')}
                {...invalid('reference')}
                onChange={(event) => {
                  setReference(event.target.value)
                  setError(null)
                }}
                onKeyDown={onEnter(() => {
                  if (reference.trim() !== '' && !error) go(reference)
                })}
              />
            </label>
            {slot(error?.field ?? 'end')}
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button
            type="button"
            className="primary"
            disabled={reference.trim() === '' || error !== null}
            onClick={() => go(reference)}
          >
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
