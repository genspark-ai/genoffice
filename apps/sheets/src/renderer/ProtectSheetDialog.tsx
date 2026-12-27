/**
 * Review > Protect Sheet / Unprotect Sheet (Excel's dialogs): an optional
 * password plus the list of actions that stay allowed while protected, or
 * the password prompt that lifts a password-protected sheet.
 */
import { useState } from 'react'

import { dialogTitle, fieldLabel } from '@genoffice/ui'
import {
  DEFAULT_SHEET_PROTECTION_ALLOW,
  SHEET_PROTECTION_PERMISSIONS,
  type SheetProtectionAllow,
  type SheetProtectionPermission,
} from '@genoffice/xlsx-gateway/gateway/xlsx-protection'

import { useI18n } from './i18n/locale'
import type { zh } from './i18n/dialogs/zh'
import { errorText } from './error-text'
import { useErrorSlot, type FieldFailure } from './error-slot'
import { onEnter, useModalDialog } from './modal-dialog'

const PERMISSION_LABELS: Record<SheetProtectionPermission, keyof typeof zh> = {
  selectLockedCells: 'dlgProtAllowSelectLockedCells',
  selectUnlockedCells: 'dlgProtAllowSelectUnlockedCells',
  formatCells: 'dlgProtAllowFormatCells',
  formatColumns: 'dlgProtAllowFormatColumns',
  formatRows: 'dlgProtAllowFormatRows',
  insertColumns: 'dlgProtAllowInsertColumns',
  insertRows: 'dlgProtAllowInsertRows',
  insertHyperlinks: 'dlgProtAllowInsertHyperlinks',
  deleteColumns: 'dlgProtAllowDeleteColumns',
  deleteRows: 'dlgProtAllowDeleteRows',
  sort: 'dlgProtAllowSort',
  autoFilter: 'dlgProtAllowAutoFilter',
  pivotTables: 'dlgProtAllowPivotTables',
  objects: 'dlgProtAllowObjects',
  scenarios: 'dlgProtAllowScenarios',
}

export function ProtectSheetDialog({
  mode,
  onProtect,
  onUnprotect,
  onClose,
}: {
  readonly mode: 'protect' | 'unprotect'
  readonly onProtect: (request: {
    password: string | null
    allow: SheetProtectionAllow
  }) => Promise<string | null>
  readonly onUnprotect: (password: string) => Promise<string | null>
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [password, setPassword] = useState('')
  const [confirm, setConfirm] = useState('')
  const [allow, setAllow] = useState<SheetProtectionAllow>(DEFAULT_SHEET_PROTECTION_ALLOW)
  const [error, setError] = useState<FieldFailure<'password' | 'confirm'> | null>(null)
  const [busy, setBusy] = useState(false)
  const modal = useModalDialog(onClose)
  const { slot, invalid } = useErrorSlot(error)
  const title = t(mode === 'protect' ? 'dlgProtectSheetTitle' : 'dlgUnprotectSheetTitle')

  const apply = (): void => {
    if (busy || error?.field) return
    if (mode === 'protect' && password !== confirm) {
      setError({ field: 'confirm', text: t('dlgProtectSheetMismatch') })
      return
    }
    setBusy(true)
    const run =
      mode === 'protect'
        ? onProtect({ password: password === '' ? null : password, allow })
        : onUnprotect(password)
    void run
      .then((failed) => {
        if (failed === null) {
          onClose()
          return
        }
        // only a wrong password is the field's fault and waits for another one
        const wrongPassword = failed.includes(t('appProtectionWrongPassword'))
        setError({ field: wrongPassword ? 'password' : null, text: failed })
      })
      .catch((reason: unknown) => {
        setError({ field: null, text: errorText(reason, t('appApplyTxFailed')) })
      })
      .finally(() => setBusy(false))
  }

  return (
    <div className="modal-backdrop dialog-backdrop">
      <div className="modal dlg protect-sheet-dialog" role="dialog" {...modal} aria-label={title}>
        <h2>{dialogTitle(title)}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <section className="dlg-group">
              <div className="dlg-grid dlg-one">
                <label className="dlg-field">
                  <span className="dlg-label">
                    {fieldLabel(
                      t(mode === 'protect' ? 'dlgProtectSheetPassword' : 'dlgUnprotectSheetPrompt'),
                    )}
                  </span>
                  <input
                    autoFocus
                    type="password"
                    value={password}
                    {...invalid('password')}
                    onChange={(event) => {
                      setPassword(event.target.value)
                      setError(null)
                    }}
                    onKeyDown={onEnter(apply)}
                  />
                </label>
                {slot('password')}
                {mode === 'protect' && (
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('dlgProtectSheetConfirm'))}</span>
                    <input
                      type="password"
                      value={confirm}
                      {...invalid('confirm')}
                      onChange={(event) => {
                        setConfirm(event.target.value)
                        setError(null)
                      }}
                      onKeyDown={onEnter(apply)}
                    />
                  </label>
                )}
                {slot('confirm')}
                {slot('end')}
              </div>
            </section>
            {mode === 'protect' && (
              <section className="dlg-group">
                <h3>{fieldLabel(t('dlgProtectSheetAllow'))}</h3>
                <div
                  className="dlg-check-list protect-sheet-permissions"
                  role="group"
                  aria-label={fieldLabel(t('dlgProtectSheetAllow'))}
                >
                  {SHEET_PROTECTION_PERMISSIONS.map((permission) => (
                    <label key={permission} className="dlg-check">
                      <input
                        type="checkbox"
                        checked={allow[permission]}
                        onChange={(event) =>
                          setAllow({ ...allow, [permission]: event.target.checked })
                        }
                      />
                      {t(PERMISSION_LABELS[permission])}
                    </label>
                  ))}
                </div>
              </section>
            )}
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button
            type="button"
            className="primary"
            disabled={busy || !!error?.field}
            onClick={apply}
          >
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
