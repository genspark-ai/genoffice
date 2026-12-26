import { dialogTitle } from '@genoffice/ui'

import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'

import type { RecoveryPromptPayload } from '../shared/desktop-api'

/// Styled replacement for the native "Recovered version found" message box
/// raised by main while opening a workbook whose autosaved recovery copy is
/// newer than the file. Strings arrive pre-localized in the payload; the
/// dialog adds what the native box could not show — the file name and when
/// the unsaved work was last autosaved.
export function RecoveryDialog({
  prompt,
  onChoose,
}: {
  readonly prompt: RecoveryPromptPayload
  /// true = restore the autosaved copy, false = discard it and open the file.
  readonly onChoose: (restore: boolean) => void
}): React.JSX.Element {
  const { dateLocale } = useI18n()

  // Esc mirrors the native dialog's cancelId (Discard). No backdrop-click
  // dismissal: the choice deletes or resurrects unsaved work, so it must be
  // explicit.
  const modal = useModalDialog(() => onChoose(false))

  const savedAt = new Date(prompt.savedAtMs).toLocaleString(dateLocale, {
    month: 'short',
    day: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  })

  return (
    <div className="modal-backdrop dialog-backdrop">
      <div className="modal dlg question-dialog" role="dialog" {...modal} aria-label={prompt.title}>
        <h2>{dialogTitle(prompt.title)}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <p className="dlg-message">{prompt.body}</p>
            <p className="question-file">
              <strong title={prompt.fileName}>{prompt.fileName}</strong>
              <span>{savedAt}</span>
            </p>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={() => onChoose(false)}>
            {prompt.discardLabel}
          </button>
          <button type="button" className="primary" autoFocus onClick={() => onChoose(true)}>
            {prompt.restoreLabel}
          </button>
        </div>
      </div>
    </div>
  )
}
