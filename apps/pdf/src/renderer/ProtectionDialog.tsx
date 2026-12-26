import { useState } from 'react'
import { fieldLabel } from '@genoffice/ui'
import type { TFunc } from './i18n/locale'
import type { PdfPermissions } from '../shared/ipc'
import { FieldError } from './field-error'
import { useModalDialog } from './modal-dialog'

/**
 * Review → Protection: set, change or lift the password the document is saved
 * under, and the limits a reader has once it is open. Applying only updates the
 * session — the next save writes the file with this configuration.
 */
export function ProtectionDialog({
  t,
  hasPassword,
  permissions,
  onApply,
  onRemove,
  onClose,
}: {
  t: TFunc
  /** whether the document on disk is currently password-protected */
  hasPassword: boolean
  permissions: PdfPermissions
  onApply: (result: {
    userPassword: string
    ownerPassword: string
    permissions: PdfPermissions
  }) => void
  onRemove: () => void
  onClose: () => void
}): React.JSX.Element {
  const dialogRef = useModalDialog(onClose)
  const [password, setPassword] = useState('')
  const [confirm, setConfirm] = useState('')
  const [owner, setOwner] = useState('')
  const [perms, setPerms] = useState<PdfPermissions>(permissions)
  const [confirming, setConfirming] = useState(false)
  // the matching beginning of the password is not wrong while the rest is being typed
  const differs =
    confirm !== '' && password !== confirm && !(confirming && password.startsWith(confirm))

  const apply = (): void => {
    onApply({
      userPassword: password,
      ownerPassword: owner.length > 0 ? owner : password,
      permissions: perms,
    })
  }

  const toggle = (key: keyof PdfPermissions): void => {
    setPerms((current) => ({ ...current, [key]: !current[key] }))
  }

  const checkbox = (key: keyof PdfPermissions, label: string): React.JSX.Element => (
    <label className="dlg-check">
      <input type="checkbox" checked={perms[key]} onChange={() => toggle(key)} />
      {label}
    </label>
  )

  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-protect-dialog pdf-one"
        role="dialog"
        aria-modal="true"
        aria-label={t('protectTitle')}
      >
        <h2>{t('protectTitle')}</h2>
        <div className="dlg-body">
          <p className="pdf-dlg-note">
            {hasPassword ? t('protectChangeHint') : t('protectSetHint')}
          </p>
          <div className="dlg-panel">
            <div className="dlg-group">
              <div className="dlg-grid">
                <label className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('protectPasswordLabel'))}</span>
                  <input
                    type="password"
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
                    autoFocus
                  />
                </label>
                <label className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('protectConfirmLabel'))}</span>
                  <input
                    type="password"
                    aria-invalid={differs}
                    aria-describedby={differs ? 'pdf-protect-confirm-error' : undefined}
                    value={confirm}
                    onFocus={() => setConfirming(true)}
                    onBlur={() => setConfirming(false)}
                    onChange={(e) => setConfirm(e.target.value)}
                  />
                </label>
                <FieldError
                  id="pdf-protect-confirm-error"
                  error={differs ? t('protectMismatch') : null}
                  reserve={[t('protectMismatch')]}
                />
              </div>
            </div>
            <div className="dlg-group">
              <h3>{fieldLabel(t('protectPermsLabel'))}</h3>
              <div className="dlg-check-list">
                {checkbox('printing', t('permPrint'))}
                {checkbox('modifying', t('permModify'))}
                {checkbox('annotating', t('permAnnotate'))}
                {checkbox('copying', t('permCopy'))}
              </div>
              <div className="dlg-grid">
                <label className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('protectOwnerLabel'))}</span>
                  <input type="password" value={owner} onChange={(e) => setOwner(e.target.value)} />
                </label>
              </div>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          {hasPassword && <button onClick={() => onRemove()}>{t('protectRemove')}</button>}
          <span className="dlg-actions-gap" />
          <button onClick={onClose}>{t('cancel')}</button>
          <button
            className="btn-primary"
            disabled={!password || password !== confirm}
            onClick={apply}
          >
            {t('protectApply')}
          </button>
        </div>
      </div>
    </div>
  )
}
