import { useState } from 'react'
import { flushSync } from 'react-dom'

import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'

/**
 * Excel's Sort Warning: asked before a sort of part of a block of data, which
 * would leave the columns next to the selection where they are. Expanding the
 * selection is the answer it opens with; Cancel answers nothing.
 */
export function SortWarningDialog({
  onAnswer,
  onClose,
}: {
  /// true = take in the data next to the selection, false = sort the selection alone.
  readonly onAnswer: (expand: boolean) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const modal = useModalDialog(onClose)
  const [expand, setExpand] = useState(true)
  const title = t('dlgSortWarningTitle')

  const apply = (): void => {
    // Gone before the answer is acted on: a dialog the answer opens (Custom Sort) then takes the
    // focus over from the control this one was opened from, not from a button that is going away.
    flushSync(onClose)
    onAnswer(expand)
  }

  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        {...modal}
        className="modal dlg question-dialog sort-warning-dialog"
        role="dialog"
        aria-label={title}
        aria-describedby="sort-warning-text"
        onKeyDown={(event) => {
          // Buttons keep their own Enter (Cancel must not sort)
          if (event.key === 'Enter' && !(event.target instanceof HTMLButtonElement)) {
            event.preventDefault()
            apply()
            return
          }
          modal.onKeyDown(event)
        }}
      >
        <h2>{title}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <p className="dlg-message" id="sort-warning-text">
              {t('dlgSortWarningText')}
            </p>
            <div className="dlg-check-list" role="radiogroup" aria-label={title}>
              <label className="dlg-check">
                <input
                  type="radio"
                  name="sort-warning"
                  autoFocus
                  checked={expand}
                  onChange={() => setExpand(true)}
                />
                {t('dlgSortWarningExpand')}
              </label>
              <label className="dlg-check">
                <input
                  type="radio"
                  name="sort-warning"
                  checked={!expand}
                  onChange={() => setExpand(false)}
                />
                {t('dlgSortWarningKeep')}
              </label>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button type="button" className="primary" onClick={apply}>
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
