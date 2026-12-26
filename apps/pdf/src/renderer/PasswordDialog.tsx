/**
 * Password prompt shown when opening an encrypted PDF, laid out like the docs
 * PasswordDialog.
 *
 * Value / wrong state live in App's retry loop (status === 'password').
 */
import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { fieldLabel } from '@genoffice/ui'
import { FluentIcon } from './ribbon/fluent-icon'
import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'

export function PasswordDialog({
  fileName,
  value,
  wrong,
  onChange,
  onSubmit,
  onCancel,
}: {
  fileName: string
  value: string
  /** the previous attempt failed: styles the field and shakes it */
  wrong: boolean
  onChange: (value: string) => void
  onSubmit: () => void
  onCancel: () => void
}) {
  const { t } = useI18n()
  const dialogRef = useModalDialog(onCancel)
  const [show, setShow] = useState(false)
  const inputRef = useRef<HTMLInputElement>(null)
  /** caret to restore after the type=password/text swap resets it to 0 */
  const caretRef = useRef<[number, number] | null>(null)

  // the Open button had the focus and is disabled with the emptied field
  useEffect(() => {
    if (wrong) inputRef.current?.focus()
  }, [wrong])

  const toggleShow = () => {
    const el = inputRef.current
    caretRef.current = el
      ? [el.selectionStart ?? value.length, el.selectionEnd ?? value.length]
      : null
    setShow((s) => !s)
  }

  useLayoutEffect(() => {
    const el = inputRef.current
    const caret = caretRef.current
    caretRef.current = null
    if (!el || !caret) return
    const restore = () => {
      if (document.activeElement === el) el.setSelectionRange(caret[0], caret[1])
    }
    restore()
    // Chromium resets the caret again asynchronously after the type swap
    const raf = requestAnimationFrame(restore)
    return () => cancelAnimationFrame(raf)
  }, [show])

  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg gs-form pdf-pwd-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={t('pwTitle')}
      >
        <h2>{t('pwTitle')}</h2>
        <p className="modal-desc">{t('pwBody', { name: fileName })}</p>
        <div className="dlg-body">
          <label className={`fld${wrong ? ' has-error' : ''}`}>
            {fieldLabel(t('pwLabel'))}
            <span className="pwd-wrap">
              <input
                ref={inputRef}
                type={show ? 'text' : 'password'}
                className={wrong ? 'invalid' : undefined}
                aria-invalid={wrong}
                aria-describedby={wrong ? 'pdf-pwd-error' : undefined}
                autoFocus
                placeholder={t('pwPlaceholder')}
                value={value}
                onChange={(e) => onChange(e.target.value)}
              />
              <button
                type="button"
                className="pwd-eye"
                tabIndex={-1}
                aria-label={t(show ? 'pwHide' : 'pwShow')}
                // keep the caret in the password field: without this, clicking the
                // toggle focuses the button and further typing goes nowhere
                onMouseDown={(e) => e.preventDefault()}
                onClick={toggleShow}
              >
                <FluentIcon name={show ? 'hidePassword' : 'preview'} size={16} />
              </button>
            </span>
            {/* laid out unseen while all is well, so the dialog keeps its height */}
            <span
              className="fld-error"
              id="pdf-pwd-error"
              role={wrong ? 'alert' : undefined}
              aria-hidden={!wrong}
            >
              <FluentIcon name="alert" size={14} />
              {t('pwWrong')}
            </span>
          </label>
        </div>
        <div className="modal-actions">
          <button onClick={onCancel}>{t('cancel')}</button>
          <button className="btn-primary" disabled={!value} onClick={onSubmit}>
            {t('pwOpen')}
          </button>
        </div>
      </div>
    </div>
  )
}
