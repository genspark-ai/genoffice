import { useState } from 'react'

import { dialogTitle, fieldLabel } from '@genoffice/ui'

import type { EncryptedOpenFailure } from '../shared/encrypted-open'
import { useErrorSlot } from './error-slot'
import { ENCRYPTED_OPEN_MESSAGES } from './error-text'
import { useI18n } from './i18n/locale'
import { onEnter, useModalDialog } from './modal-dialog'

/// The last try: why it failed and what was typed, to be corrected or typed over.
export interface EncryptedPasswordFailure {
  readonly code: EncryptedOpenFailure
  /// told instead of the general sentence of a 'failed' one
  readonly reason?: string | undefined
  readonly password: string
}

export function EncryptedWorkbookPasswordDialog({
  failure,
  onSubmit,
  onClose,
}: {
  readonly failure: EncryptedPasswordFailure | null
  readonly onSubmit: (password: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [password, setPassword] = useState(failure?.password ?? '')
  const modal = useModalDialog(onClose)
  // typing over a wrong password takes its error away; any other failure stays
  const shown = failure?.code === 'wrong-password' && password !== failure.password ? null : failure
  const error = shown && {
    field: shown.code === 'wrong-password' ? ('password' as const) : null,
    text: (shown.code === 'failed' && shown.reason) || t(ENCRYPTED_OPEN_MESSAGES[shown.code]),
  }
  const { slot, invalid } = useErrorSlot(error)
  const canOpen = password !== '' && error?.field !== 'password'
  const submit = (): void => {
    if (canOpen) onSubmit(password)
  }

  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg workbook-password-dialog"
        role="dialog"
        aria-labelledby="encrypted-workbook-password-title"
        aria-describedby="encrypted-workbook-password-copy"
        {...modal}
      >
        <h2 id="encrypted-workbook-password-title">{dialogTitle(t('appEncryptedOpenTitle'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <p className="dlg-message" id="encrypted-workbook-password-copy">
              {t('appEncryptedOpenCopy')}
            </p>
            <div className="dlg-grid dlg-one">
              <label className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('appEncryptedPasswordLabel'))}</span>
                <input
                  autoFocus
                  autoComplete="current-password"
                  type="password"
                  value={password}
                  {...invalid('password')}
                  onFocus={(event) => {
                    if (failure && password === failure.password) event.currentTarget.select()
                  }}
                  onChange={(event) => setPassword(event.target.value)}
                  onKeyDown={onEnter(submit)}
                  // the grid is still starting underneath and takes the focus for its hidden editor
                  onBlur={(event) => {
                    const field = event.currentTarget
                    if (modal.ref.current?.contains(event.relatedTarget)) return
                    requestAnimationFrame(() => {
                      if (field.isConnected && !modal.ref.current?.contains(document.activeElement))
                        field.focus()
                    })
                  }}
                />
              </label>
              {slot(error?.field ?? 'end')}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button type="button" className="primary" disabled={!canOpen} onClick={submit}>
            {t('appEncryptedOpen')}
          </button>
        </div>
      </div>
    </div>
  )
}
