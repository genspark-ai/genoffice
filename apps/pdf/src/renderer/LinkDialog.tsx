import { useState } from 'react'
import type { ReactElement } from 'react'
import { NumberSpin, fieldLabel } from '@genoffice/ui'
import type { TFunc } from './i18n/locale'
import { FieldError } from './field-error'
import { useModalDialog } from './modal-dialog'
import { isWrongInteger } from './view-config'

/** Pending link box drawn on a page (PDF user space), waiting for its target */
export interface LinkDraft {
  pageIndex: number
  rect: [number, number, number, number]
}

/**
 * Target picker for a drawn link box, with Word's tabs: a web address or a page in this
 * document. The tab in front says which one counts; OK waits until its field is valid.
 */
export function LinkDialog({
  t,
  pageCount,
  onCancel,
  onApply,
}: {
  t: TFunc
  pageCount: number
  onCancel: () => void
  onApply: (target: { url: string } | { destPage: number }) => void
}): ReactElement {
  const [tab, setTab] = useState<'web' | 'doc'>('web')
  const [url, setUrl] = useState('')
  const [page, setPage] = useState('')
  const dialogRef = useModalDialog(onCancel)

  const address = url.trim()
  const urlValid = /^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(address) || address.startsWith('www.')
  // "http" and "ww" may still become an address
  const urlWrong =
    tab === 'web' && address !== '' && !urlValid && !/^[a-z][a-z0-9+-]*$/i.test(address)
  const pageOutside = isWrongInteger(page, 1, pageCount)
  const pageWrong = tab === 'doc' && pageOutside
  const pageErr = t('numberRangeErr', { min: 1, max: pageCount })
  const webTarget = urlValid
    ? { url: address.startsWith('www.') ? `https://${address}` : address }
    : null
  const pageTarget = page.trim() !== '' && !pageOutside ? { destPage: Number(page) } : null
  const target = tab === 'web' ? webTarget : pageTarget

  const tabs = [
    ['web', t('linkTabWeb')],
    ['doc', t('linkTabDoc')],
  ] as const

  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-link-dialog pdf-one"
        role="dialog"
        aria-modal="true"
        aria-label={t('linkDialogTitle')}
      >
        <h2>{t('linkDialogTitle')}</h2>
        <div className="dlg-tabs" role="tablist">
          {tabs.map(([id, label]) => (
            <button
              key={id}
              type="button"
              role="tab"
              aria-selected={tab === id}
              className={tab === id ? 'active' : ''}
              onClick={() => setTab(id)}
            >
              {label}
            </button>
          ))}
        </div>
        <div className="dlg-body pdf-tabs">
          <div className="dlg-panel" inert={tab !== 'web'}>
            <div className="dlg-grid">
              <label className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('linkUrlLabel'))}</span>
                <input
                  autoFocus
                  placeholder="https://…"
                  value={url}
                  aria-invalid={urlWrong}
                  aria-describedby={urlWrong ? 'pdf-link-url-error' : undefined}
                  onChange={(e) => setUrl(e.target.value)}
                />
              </label>
              <FieldError
                id="pdf-link-url-error"
                error={urlWrong ? t('linkUrlErr') : null}
                reserve={[t('linkUrlErr')]}
              />
            </div>
          </div>
          <div className="dlg-panel" inert={tab !== 'doc'}>
            <div className="dlg-grid">
              <label className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('linkPageLabel'))}</span>
                <span className="pdf-number-row">
                  <NumberSpin>
                    <input
                      type="number"
                      min={1}
                      max={pageCount}
                      value={page}
                      aria-invalid={pageWrong}
                      aria-describedby={`pdf-link-page-hint${pageWrong ? ' pdf-link-page-error' : ''}`}
                      onChange={(e) => setPage(e.target.value)}
                    />
                  </NumberSpin>
                  <span id="pdf-link-page-hint" aria-hidden="true">
                    {pageCount > 1 ? `1–${pageCount}` : '1'}
                  </span>
                </span>
              </label>
              <FieldError
                id="pdf-link-page-error"
                error={pageWrong ? pageErr : null}
                reserve={[pageErr]}
              />
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onCancel}>{t('cancel')}</button>
          <button
            className="btn-primary"
            disabled={!target}
            onClick={() => target && onApply(target)}
          >
            {t('ok')}
          </button>
        </div>
      </div>
    </div>
  )
}
