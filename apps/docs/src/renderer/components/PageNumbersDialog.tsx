import { useState } from 'react'
import type { SectionSettings } from '@genoffice/docx-engine'
import { useI18n } from '../i18n/locale'
import { PagePreview } from './DialogPreviews'
import { useModalKeys } from './modal-keys'

export type PageNumberPlace = 'header' | 'footer'
export type PageNumberAlign = 'left' | 'center' | 'right' | 'inside' | 'outside'

/** the page the sample shows: Letter, with room for a number that can be read */
const SAMPLE_PAGE: SectionSettings = {
  pageWidth: 12240,
  pageHeight: 15840,
  orientation: 'portrait',
  marginTop: 2400,
  marginRight: 1440,
  marginBottom: 2400,
  marginLeft: 1440,
  pageBorder: false,
  columns: 1,
}

/** Word's Insert > Page Numbers: where on the page the number goes */
export function PageNumbersDialog({
  showOnFirst,
  firstLocked,
  onApply,
  onFormat,
  onClose,
}: {
  /** the first page shows the number: false when the section has a first page of its own */
  showOnFirst: boolean
  /** the first-page choice cannot be changed from here for this section */
  firstLocked: boolean
  onApply: (place: PageNumberPlace, align: PageNumberAlign, showOnFirst: boolean) => void
  /** opens Format Page Numbers in this dialog's place */
  onFormat: () => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  // Word's own defaults
  const [place, setPlace] = useState<PageNumberPlace>('footer')
  const [align, setAlign] = useState<PageNumberAlign>('right')
  const [first, setFirst] = useState(showOnFirst)
  // one page, as in Word, unless the choice shows only against the page that follows
  const pages = align === 'inside' || align === 'outside' || !first ? [1, 2] : [1]
  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <form
        className="modal gs-form tco-dialog hlc-dialog page-numbers-dialog dlg pg-dlg pg-one"
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          onClose()
          onApply(place, align, first)
        }}
      >
        <h2>{t('ribbonPnDialogTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-grid pg-above">
              <label className="dlg-field">
                <span className="dlg-label">{t('ribbonPosition')}</span>
                <select value={place} onChange={(e) => setPlace(e.target.value as PageNumberPlace)}>
                  <option value="header">{t('ribbonPnTopOfPage')}</option>
                  <option value="footer">{t('ribbonPnBottomOfPage')}</option>
                </select>
              </label>
              <label className="dlg-field">
                <span className="dlg-label">{t('appAlignment')}</span>
                <select
                  name="align"
                  value={align}
                  onChange={(e) => setAlign(e.target.value as PageNumberAlign)}
                >
                  <option value="left">{t('appAlignLeft')}</option>
                  <option value="center">{t('appTabCenter')}</option>
                  <option value="right">{t('appAlignRight')}</option>
                  <option value="inside">{t('ribbonMarginInside')}</option>
                  <option value="outside">{t('ribbonMarginOutside')}</option>
                </select>
              </label>
            </div>
            <div className="dlg-check-list pg-wide">
              <label className="tco-check dlg-check">
                <input
                  type="checkbox"
                  name="showFirst"
                  checked={first}
                  disabled={firstLocked}
                  onChange={(e) => setFirst(e.target.checked)}
                />
                {t('ribbonPnShowFirst')}
              </label>
            </div>
            <PagePreview
              section={SAMPLE_PAGE}
              pages={pages}
              width={156}
              height={124}
              numbers={{ place, align, onFirst: first }}
            />
          </div>
        </div>
        <div className="modal-actions">
          <button
            type="button"
            onClick={() => {
              onClose()
              onFormat()
            }}
          >
            {t('ribbonCaptionNumberingFormat')}
          </button>
          <div className="tco-actions-right">
            <button type="button" onClick={onClose}>
              {t('ribbonCancel')}
            </button>
            <button type="submit" className="primary">
              {t('ribbonOk')}
            </button>
          </div>
        </div>
      </form>
    </div>
  )
}
