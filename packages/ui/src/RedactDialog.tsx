import { useId, useState } from 'react'
import { nextDefaultLabel } from '@genoffice/agent-core/redact-core'
import type { Lang } from '@genoffice/i18n'
import { dialogTitle } from './dialog-labels'
import { useModalKeys } from './modal-keys'
import { REDACT_LABELS } from './strings-redact'
import { useRedactLabelField } from './use-redact-label'

/** the texts each editor words for itself: words, cells or shapes stay in its file */
export type RedactDialogText =
  | 'redactMenuLabel'
  | 'redactDialogDesc'
  | 'redactDialogScope'
  | 'redactDialogPlaceholder'
  | 'redactCancel'
  | 'redactInsert'

export interface RedactDialogProps {
  /** what is about to be hidden, shown to the reader and to nobody else */
  selection: string
  /** every name hidden content already has, in the whole file */
  usedLabels: readonly string[]
  /** the name the selection is already hidden under, when it is being renamed */
  storedLabel?: string | null
  onSubmit: (label: string) => void
  onCancel: () => void
}

const DEFAULT_NAMES = Object.values(REDACT_LABELS).map((labels) => labels.defaultName)

/**
 * Asks what hidden content is called, in all five editors.
 *
 * The name is the only part the model ever sees, so the marker is shown as it
 * is typed. It is also why the dialog makes the default itself and takes no
 * starting text: an editor that could offer one would offer the very words that
 * are being hidden, and pressing Enter would hand them over.
 */
export function RedactDialog({
  selection,
  usedLabels,
  storedLabel,
  onSubmit,
  onCancel,
  lang,
  t,
}: RedactDialogProps & { lang: Lang; t: (key: RedactDialogText) => string }) {
  const labels = REDACT_LABELS[lang]
  const [seed] = useState(
    () => storedLabel || nextDefaultLabel(labels.defaultName, DEFAULT_NAMES, usedLabels),
  )
  // before the field hook: it notes the opener, then the hook takes the focus
  const modalKeys = useModalKeys(onCancel, { restoreFocus: true })
  const field = useRedactLabelField(seed, onSubmit)
  const titleId = useId()

  return (
    // data-keep-edit: in Slides, opening over a live text edit must not commit it
    <div
      className="modal-backdrop"
      data-keep-edit=""
      ref={modalKeys.ref}
      onKeyDown={modalKeys.onKeyDown}
    >
      <div
        className="modal dlg redact-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
      >
        <h2 id={titleId}>{dialogTitle(t('redactMenuLabel'))}</h2>
        <div className="dlg-body">
          <p className="redact-dialog-note">{t('redactDialogDesc')}</p>
          {/* the claim above is about this app's AI; the file still has the words */}
          <p className="redact-dialog-note">{t('redactDialogScope')}</p>
          <div className="dlg-panel">
            <div className="dlg-grid">
              {selection && (
                <>
                  <div className="dlg-field">
                    <span className="dlg-label">{labels.selection}</span>
                    <div className="redact-dialog-selection">{selection}</div>
                  </div>
                  <p className="redact-dialog-note">{labels.selectionNote}</p>
                </>
              )}
              <label className="dlg-field">
                <span className="dlg-label">{labels.name}</span>
                <input
                  ref={field.inputRef}
                  type="text"
                  value={field.value}
                  maxLength={field.maxLength}
                  placeholder={t('redactDialogPlaceholder')}
                  onChange={(e) => field.setValue(e.target.value)}
                  onKeyDown={field.onKeyDown}
                  onCompositionStart={field.onCompositionStart}
                  onCompositionEnd={field.onCompositionEnd}
                />
              </label>
              <div className="redact-dialog-preview" aria-live="polite">
                {field.marker}
              </div>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onCancel}>
            {t('redactCancel')}
          </button>
          <button
            type="button"
            className="btn-primary"
            disabled={field.empty}
            onClick={() => onSubmit(field.label)}
          >
            {t('redactInsert')}
          </button>
        </div>
      </div>
    </div>
  )
}
