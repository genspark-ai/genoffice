import { useEffect, useRef, useState } from 'react'
import { fieldLabel } from '@genoffice/ui'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import { PASTE_FORMAT_HINT, PASTE_FORMAT_LABEL, type PasteFormat } from '../paste-special'

/**
 * Edit › Paste Special…: the formats the clipboard can be pasted as, the plain
 * paste's own first. `data-keep-edit` leaves a text edit open under the dialog,
 * so a text format still lands at the caret.
 */
export function PasteSpecialDialog({
  formats,
  onPaste,
  onClose,
}: {
  formats: PasteFormat[]
  onPaste: (format: PasteFormat) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [picked, setPicked] = useState(formats[0])
  const list = useRef<HTMLDivElement>(null)
  useEffect(() => list.current?.focus(), [])
  const hint = (format: PasteFormat) =>
    t(PASTE_FORMAT_HINT[format] ?? 'ribbonPasteSpecialHint', {
      format: t(PASTE_FORMAT_LABEL[format]),
    })

  return (
    <div className="modal-backdrop" data-keep-edit="">
      <div className="modal dlg txt-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonPasteSpecialTitle')}</h2>
        <div className="dlg-body">
          <div className="paste-special-as" id={`${titleId}-as`}>
            {fieldLabel(t('ribbonPasteSpecialAs'))}
          </div>
          <div
            className="dlg-list paste-special-list"
            role="listbox"
            aria-labelledby={`${titleId}-as`}
            aria-describedby={`${titleId}-hint`}
            tabIndex={0}
            ref={list}
            onKeyDown={(e) => {
              const step = e.key === 'ArrowDown' ? 1 : e.key === 'ArrowUp' ? -1 : 0
              if (step) {
                e.preventDefault()
                const next = formats[formats.indexOf(picked!) + step]
                if (next) setPicked(next)
              } else if (e.key === 'Enter' && picked) {
                // the focus is back on the opener or the slide by the time the key gets there
                e.preventDefault()
                onPaste(picked)
              }
            }}
          >
            {formats.map((format) => (
              <div
                key={format}
                role="option"
                aria-selected={format === picked}
                className={format === picked ? 'picked' : undefined}
                onClick={() => setPicked(format)}
                onDoubleClick={() => onPaste(format)}
              >
                {t(PASTE_FORMAT_LABEL[format])}
              </div>
            ))}
          </div>
          <div className="paste-special-hint">
            {formats.map((format) => (
              <p key={format} aria-hidden="true">
                {hint(format)}
              </p>
            ))}
            <p id={`${titleId}-hint`} aria-live="polite">
              {picked && hint(picked)}
            </p>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={!picked} onClick={() => picked && onPaste(picked)}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
