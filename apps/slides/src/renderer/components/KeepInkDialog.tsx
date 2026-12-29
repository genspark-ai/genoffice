import React from 'react'
import { useI18n } from '../i18n/locale'
import { useModalDialog } from './modal-dialog'

/** Asked when a show that was drawn on ends: keep the ink on the slides, or drop it. */
export function KeepInkDialog({
  onKeep,
  onDiscard,
}: {
  onKeep: () => void
  onDiscard: () => void
}) {
  const { t } = useI18n()
  const { titleId, dialogProps } = useModalDialog(onDiscard)
  return (
    <div className="modal-backdrop">
      <div className="modal dlg keep-ink-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('paneShowKeepInk')}</h2>
        <div className="modal-actions">
          <button onClick={onDiscard}>{t('paneShowKeepInkDiscard')}</button>
          <button className="primary" autoFocus onClick={onKeep}>
            {t('paneShowKeepInkKeep')}
          </button>
        </div>
      </div>
    </div>
  )
}
