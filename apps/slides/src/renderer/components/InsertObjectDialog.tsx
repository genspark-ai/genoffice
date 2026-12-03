/** Insert › Object…: a new, empty object of one of the listed kinds, or one made from a file */
import { useState } from 'react'
import { useI18n } from '../i18n/locale'
import { useModalDialog } from './modal-dialog'

export type NewObjectExt = 'docx' | 'xlsx' | 'pptx'

/** The kinds the dialog makes from nothing, under the names PowerPoint lists them by */
export const NEW_OBJECT_TYPES: ReadonlyArray<{ ext: NewObjectExt; label: string }> = [
  { ext: 'xlsx', label: 'Microsoft Excel Worksheet' },
  { ext: 'pptx', label: 'Microsoft PowerPoint Presentation' },
  { ext: 'docx', label: 'Microsoft Word Document' },
]

export function InsertObjectDialog({
  onCreate,
  onFromFile,
  onClose,
}: {
  onCreate: (type: { ext: NewObjectExt; label: string }, displayAsIcon: boolean) => void
  onFromFile: (displayAsIcon: boolean) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const { titleId, dialogProps } = useModalDialog(onClose)
  const [picked, setPicked] = useState(0)
  const [asIcon, setAsIcon] = useState(false)
  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div
        className="modal action-show-dlg insert-object-dlg"
        {...dialogProps}
        onClick={(e) => e.stopPropagation()}
      >
        <h2 id={titleId}>{t('ribbonObjectDlgTitle')}</h2>
        <div className="action-slide-label">{t('ribbonObjectType')}</div>
        <div
          className="csd-list action-show-list"
          role="listbox"
          aria-label={t('ribbonObjectType')}
        >
          {NEW_OBJECT_TYPES.map((type, i) => (
            <button
              key={type.ext}
              role="option"
              aria-selected={i === picked}
              className={`csd-item${i === picked ? ' active' : ''}`}
              onClick={() => setPicked(i)}
              onDoubleClick={() => onCreate(type, asIcon)}
            >
              {type.label}
            </button>
          ))}
        </div>
        <label className="dlg-check">
          <input type="checkbox" checked={asIcon} onChange={(e) => setAsIcon(e.target.checked)} />
          {t('ribbonObjectDisplayAsIcon')}
        </label>
        <div className="modal-actions">
          <button className="insert-object-file" onClick={() => onFromFile(asIcon)}>
            {t('ribbonObjectFromFile')}
          </button>
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button
            className="primary"
            autoFocus
            onClick={() => onCreate(NEW_OBJECT_TYPES[picked]!, asIcon)}
          >
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
