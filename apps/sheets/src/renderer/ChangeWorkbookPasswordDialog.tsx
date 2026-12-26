import { useState } from 'react'

import { dialogTitle, fieldLabel } from '@genoffice/ui'

import { useI18n } from './i18n/locale'
import { errorText } from './error-text'
import { useErrorSlot, type FieldFailure } from './error-slot'
import { onEnter, useModalDialog } from './modal-dialog'

export function ChangeWorkbookPasswordDialog({
  onSubmit,
  onClose,
}: {
  readonly onSubmit: (password: string) => Promise<string | null>
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [password, setPassword] = useState('')
  const [confirmation, setConfirmation] = useState('')
  const [error, setError] = useState<FieldFailure<'confirmation'> | null>(null)
  const [busy, setBusy] = useState(false)
  const { slot, invalid } = useErrorSlot(error)
  const modal = useModalDialog(() => {
    if (!busy) onClose()
  })

  const submit = async (): Promise<void> => {
    if (busy || !password || !confirmation) return
    if (password !== confirmation) {
      setError({ field: 'confirmation', text: t('appPasswordsMismatch') })
      return
    }
    setBusy(true)
    setError(null)
    try {
      const failure = await onSubmit(password)
      if (failure) setError({ field: null, text: failure })
      else onClose()
    } catch (reason: unknown) {
      setError({ field: null, text: errorText(reason, t('appPasswordUpdateFailed')) })
    } finally {
      setBusy(false)
    }
  }

  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg workbook-password-dialog"
        role="dialog"
        aria-labelledby="change-workbook-password-title"
        aria-describedby="change-workbook-password-copy"
        {...modal}
      >
        <h2 id="change-workbook-password-title">{dialogTitle(t('appChangePasswordTitle'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <p className="dlg-message" id="change-workbook-password-copy">
              {t('appChangePasswordCopy')}
            </p>
            <div className="dlg-grid dlg-one">
              <label className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('appNewPasswordLabel'))}</span>
                <input
                  autoFocus
                  autoComplete="new-password"
                  maxLength={1024}
                  type="password"
                  value={password}
                  disabled={busy}
                  onChange={(event) => {
                    setPassword(event.target.value)
                    setError(null)
                  }}
                  onKeyDown={onEnter(() => void submit())}
                />
              </label>
              <label className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('appConfirmPasswordLabel'))}</span>
                <input
                  autoComplete="new-password"
                  maxLength={1024}
                  type="password"
                  value={confirmation}
                  disabled={busy}
                  {...invalid('confirmation')}
                  onChange={(event) => {
                    setConfirmation(event.target.value)
                    setError(null)
                  }}
                  onKeyDown={onEnter(() => void submit())}
                />
              </label>
              {slot(error?.field ?? 'end')}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" disabled={busy} onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button
            type="button"
            className="primary"
            disabled={busy || !password || !confirmation || error?.field === 'confirmation'}
            onClick={() => void submit()}
          >
            {busy ? t('appPasswordUpdating') : t('appUpdatePassword')}
          </button>
        </div>
      </div>
    </div>
  )
}
