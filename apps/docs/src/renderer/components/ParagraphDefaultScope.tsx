import { useState } from 'react'
import { useI18n } from '../i18n/locale'
import { useModalKeys } from './modal-keys'

export type ParagraphDefaultScopeChoice = 'document' | 'newDocuments'

/** Word's question after Paragraph > Set As Default: where the default goes */
export function ParagraphDefaultScope({
  onPick,
  onCancel,
}: {
  onPick: (scope: ParagraphDefaultScopeChoice) => void
  onCancel: () => void
}) {
  const { t } = useI18n()
  const [scope, setScope] = useState<ParagraphDefaultScopeChoice>('document')
  const keys = useModalKeys(onCancel)
  return (
    <div
      className="modal-backdrop"
      ref={keys.ref}
      onKeyDown={(e) => {
        // the Paragraph dialog behind has its own Escape and Tab handling
        e.stopPropagation()
        keys.onKeyDown(e)
      }}
    >
      <form
        className="modal dlg fmt-dlg gs-form tco-dialog hlc-dialog para-default-scope"
        role="dialog"
        aria-label={t('ribbonSetAsDefault')}
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          onPick(scope)
        }}
      >
        <h2>{t('ribbonSetAsDefault')}</h2>
        <div className="dlg-body">
          <p className="modal-desc">{t('appParaDefaultAsk')}</p>
          <div className="fmt-checks">
            <label className="tco-check dlg-check">
              <input
                type="radio"
                name="para-default-scope"
                value="document"
                autoFocus
                checked={scope === 'document'}
                onChange={() => setScope('document')}
              />
              {t('appParaDefaultThisDoc')}
            </label>
            <label className="tco-check dlg-check">
              <input
                type="radio"
                name="para-default-scope"
                value="newDocuments"
                checked={scope === 'newDocuments'}
                onChange={() => setScope('newDocuments')}
              />
              {t('appParaDefaultAllNew')}
            </label>
          </div>
        </div>
        <div className="modal-actions">
          <span />
          <div className="tco-actions-right">
            <button type="button" name="cancel" onClick={onCancel}>
              {t('ribbonCancel')}
            </button>
            <button type="submit" className="primary">
              {t('ribbonOk')}
            </button>
          </div>
        </div>
      </form>
    </div>
  )
}
