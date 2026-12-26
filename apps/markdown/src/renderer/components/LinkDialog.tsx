import { useId, useState } from 'react'
import { useModalKeys } from '@genoffice/ui'
import { useI18n } from '../i18n/locale'

/** `localhost:3000` reads as a scheme of its own, so a host with a port gets the one it lacks */
const withScheme = (address: string): string =>
  /^(?:localhost|[a-z\d-]+(?:\.[a-z\d-]+)+):\d{1,5}(?:[/?#]|$)/i.test(address)
    ? `http://${address}`
    : address

/** Asks for the address of a link: what ⌘K opens, since the ribbon's own field can be folded away. */
export function LinkDialog({
  onSubmit,
  onCancel,
}: {
  /** makes the link; false when it could not */
  onSubmit: (href: string) => boolean
  onCancel: () => void
}) {
  const { t } = useI18n()
  const [url, setUrl] = useState('')
  const modalKeys = useModalKeys(onCancel, { restoreFocus: true })
  const [refused, setRefused] = useState(false)
  const errorId = useId()
  const href = withScheme(url.trim())
  const submit = () => setRefused(!onSubmit(href))

  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div className="modal dlg link-dialog" role="dialog" aria-modal="true" aria-label={t('link')}>
        <h2>{t('link')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-grid">
              <label className="dlg-field">
                <span className="dlg-label">{t('linkAddress')}</span>
                <input
                  type="text"
                  value={url}
                  placeholder="https://…"
                  autoComplete="off"
                  spellCheck={false}
                  aria-invalid={refused || undefined}
                  aria-describedby={refused ? errorId : undefined}
                  onChange={(e) => {
                    setUrl(e.target.value)
                    setRefused(false)
                  }}
                  onKeyDown={(e) => {
                    if (e.key !== 'Enter' || e.nativeEvent.isComposing || !href) return
                    e.preventDefault()
                    submit()
                  }}
                />
              </label>
              {/* always there, so that a message does not resize the dialog */}
              <p className="fld-error" id={errorId} role={refused ? 'alert' : undefined}>
                {refused && t('addressInvalid')}
              </p>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onCancel}>
            {t('aiCancel')}
          </button>
          <button type="button" className="btn-primary" disabled={!href} onClick={submit}>
            {t('linkOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
