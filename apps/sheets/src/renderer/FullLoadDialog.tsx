import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'

/// The filter needs the whole workbook: offers to load it, or says it is too large.
export function FullLoadDialog({
  kind,
  onLoad,
  onClose,
}: {
  readonly kind: 'ask' | 'tooLarge'
  readonly onLoad: () => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg question-dialog"
        role="dialog"
        {...modal}
        aria-label={t('appFullLoadFilterTitle')}
      >
        <h2>{t('appFullLoadFilterTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <p className="dlg-message">
              {t(kind === 'ask' ? 'appFullLoadFilterBody' : 'appFullLoadTooLarge')}
            </p>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('appDialogCancel')}
          </button>
          {kind === 'ask' && (
            <button type="button" className="primary" autoFocus onClick={onLoad}>
              {t('appFullLoadStart')}
            </button>
          )}
        </div>
      </div>
    </div>
  )
}
