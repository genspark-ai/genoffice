import { useEffect, useRef, useState } from 'react'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import { PASTE_FORMAT_LABEL, type PasteFormat } from '../paste-special'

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

  return (
    <div className="modal-backdrop" data-keep-edit="" onClick={onClose}>
      <div className="modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonPasteSpecialTitle')}</h2>
        <div className="paste-special-as" id={`${titleId}-as`}>
          {t('ribbonPasteSpecialAs')}
        </div>
        <div
          className="paste-special-list"
          role="listbox"
          aria-labelledby={`${titleId}-as`}
          tabIndex={0}
          ref={list}
          onKeyDown={(e) => {
            const step = e.key === 'ArrowDown' ? 1 : e.key === 'ArrowUp' ? -1 : 0
            if (step) {
              e.preventDefault()
              const next = formats[formats.indexOf(picked!) + step]
              if (next) setPicked(next)
            } else if (e.key === 'Enter' && picked) onPaste(picked)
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
