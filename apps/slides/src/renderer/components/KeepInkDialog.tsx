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
      <div className="modal keep-ink-dlg" {...dialogProps}>
        <p id={titleId}>{t('paneShowKeepInk')}</p>
        <div className="modal-actions">
          <button onClick={onDiscard}>{t('paneShowKeepInkDiscard')}</button>
          <button className="primary" onClick={onKeep}>
            {t('paneShowKeepInkKeep')}
          </button>
        </div>
      </div>
    </div>
  )
}
