import { useState } from 'react'
import { useI18n } from '../i18n/locale'
import { useMeasurement } from '../use-measurement'
import { useModalKeys } from './modal-keys'
import { dialogTitle } from '@genoffice/ui'

/** Word's Format > Asian Layout > Fit Text: the width the selected text is spread across */
export function FitTextDialog({
  width,
  natural,
  onApply,
  onClose,
}: {
  /** the width the text is fitted into now, in twips; 0 when it is not fitted */
  width: number
  /** the width the text has by itself, in twips: what Word's field opens on */
  natural: number
  /** 0 takes the fitting off */
  onApply: (twips: number) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const measure = useMeasurement()
  const keys = useModalKeys(onClose)
  const [text, setText] = useState(width || natural ? measure.format(width || natural) : '')
  const [edited, setEdited] = useState(false)
  const typed = edited ? measure.parse(text) : width || natural
  const twips = typed !== null && typed > 0 ? Math.round(typed) : null
  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <form
        className="modal dlg fmt-dlg gs-form tco-dialog hlc-dialog fit-text-dialog"
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          if (twips === null) return
          onClose()
          if (twips !== width) onApply(twips)
        }}
      >
        <h2>{dialogTitle(t('ribbonFitText'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel fmt-one">
            <div className="dlg-grid">
              <label className="dlg-field">
                <span className="dlg-label">{t('ribbonFitWidth')}</span>
                <input
                  type="text"
                  value={text}
                  autoFocus
                  spellCheck={false}
                  onChange={(e) => {
                    setText(e.target.value)
                    setEdited(true)
                  }}
                />
              </label>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button
            type="button"
            disabled={width <= 0}
            onClick={() => {
              onClose()
              onApply(0)
            }}
          >
            {t('ribbonFitRemove')}
          </button>
          <div className="tco-actions-right">
            <button type="button" onClick={onClose}>
              {t('ribbonCancel')}
            </button>
            <button type="submit" className="primary" disabled={twips === null}>
              {t('ribbonOk')}
            </button>
          </div>
        </div>
      </form>
    </div>
  )
}
