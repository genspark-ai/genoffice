import { useRef, useState } from 'react'

import { dialogTitle, fieldLabel } from '@genoffice/ui'

import { useI18n, type StringKey } from './i18n/locale'

import type { HeaderFooterParts } from './edit-journal'
import { useErrorSlot, useInputError } from './error-slot'
import { useModalDialog } from './modal-dialog'
import { expandHeaderFooterCodes } from './print-hf-codes'

/// Excel's Insert → Header & Footer as a dialog (the app has no Page Layout
/// view): three sections each for the printed header and footer. Field codes
/// travel verbatim — the quick-insert row types them into the focused
/// section. OK hands both halves to App, which journals them as page-setup
/// state; all-empty sections clear that half (null).

export interface HeaderFooterResult {
  readonly header: HeaderFooterParts | null
  readonly footer: HeaderFooterParts | null
}

type SectionKey =
  | 'header-left'
  | 'header-center'
  | 'header-right'
  | 'footer-left'
  | 'footer-center'
  | 'footer-right'

const HALVES: readonly {
  readonly half: 'header' | 'footer'
  readonly titleKey: StringKey
  readonly sections: readonly { readonly key: SectionKey; readonly labelKey: StringKey }[]
}[] = [
  {
    half: 'header',
    titleKey: 'dlgMarginsHeader',
    sections: [
      { key: 'header-left', labelKey: 'dlgFcAlignLeft' },
      { key: 'header-center', labelKey: 'dlgFcAlignCenter' },
      { key: 'header-right', labelKey: 'dlgFcAlignRight' },
    ],
  },
  {
    half: 'footer',
    titleKey: 'dlgMarginsFooter',
    sections: [
      { key: 'footer-left', labelKey: 'dlgFcAlignLeft' },
      { key: 'footer-center', labelKey: 'dlgFcAlignCenter' },
      { key: 'footer-right', labelKey: 'dlgFcAlignRight' },
    ],
  },
]

const SECTION_LABELS: Record<SectionKey, StringKey> = {
  'header-left': 'dlgHfHeaderLeft',
  'header-center': 'dlgHfHeaderCenter',
  'header-right': 'dlgHfHeaderRight',
  'footer-left': 'dlgHfFooterLeft',
  'footer-center': 'dlgHfFooterCenter',
  'footer-right': 'dlgHfFooterRight',
}

const FIELD_CODES: readonly { readonly code: string; readonly labelKey: StringKey }[] = [
  { code: '&P', labelKey: 'dlgHfPageNumber' },
  { code: '&N', labelKey: 'dlgHfPageCount' },
  { code: '&D', labelKey: 'dlgHfDate' },
  { code: '&T', labelKey: 'dlgHfTime' },
  { code: '&F', labelKey: 'dlgHfFileName' },
  { code: '&A', labelKey: 'dlgHfSheetName' },
]

/// Non-empty sections only; all empty means "clear this half" (null).
function toParts(left: string, center: string, right: string): HeaderFooterParts | null {
  if (left === '' && center === '' && right === '') return null
  return {
    ...(left === '' ? {} : { left }),
    ...(center === '' ? {} : { center }),
    ...(right === '' ? {} : { right }),
  }
}

export function HeaderFooterDialog({
  initialHeader,
  initialFooter,
  onApply,
  onClose,
}: {
  readonly initialHeader: HeaderFooterParts | null
  readonly initialFooter: HeaderFooterParts | null
  /// Returns an error message, or null on success.
  readonly onApply: (result: HeaderFooterResult) => string | null
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [values, setValues] = useState<Record<SectionKey, string>>({
    'header-left': initialHeader?.left ?? '',
    'header-center': initialHeader?.center ?? '',
    'header-right': initialHeader?.right ?? '',
    'footer-left': initialFooter?.left ?? '',
    'footer-center': initialFooter?.center ?? '',
    'footer-right': initialFooter?.right ?? '',
  })
  const [error, setError] = useInputError<string>([values])
  const [openedAt] = useState(() => new Date())
  const focusedKey = useRef<SectionKey>('header-center')
  const inputs = useRef(new Map<SectionKey, HTMLInputElement>())

  const insertCode = (code: string): void => {
    const key = focusedKey.current
    const input = inputs.current.get(key)
    const value = values[key]
    const start = input?.selectionStart ?? value.length
    const end = input?.selectionEnd ?? value.length
    setValues((prev) => ({ ...prev, [key]: value.slice(0, start) + code + value.slice(end) }))
    // Refocus so consecutive quick-inserts land in the same section.
    requestAnimationFrame(() => {
      input?.focus()
      input?.setSelectionRange(start + code.length, start + code.length)
    })
  }

  const sample = (key: SectionKey): string =>
    expandHeaderFooterCodes(values[key], {
      page: 1,
      total: 1,
      date: openedAt,
      fileName: t('dlgHfFileName'),
      sheetName: t('dlgHfSheetName'),
      picture: '&[Picture]',
    })

  const { slot } = useErrorSlot(error === null ? null : { field: null, text: error })
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg header-footer-dialog"
        role="dialog"
        {...modal}
        aria-label={t('dlgHfTitle')}
      >
        <h2>{dialogTitle(t('dlgHfTitle'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <section className="dlg-group">
              <p className="dlg-note">{t('dlgHfNote')}</p>
              <div className="hf-codes">
                {FIELD_CODES.map((field) => (
                  <button
                    key={field.code}
                    type="button"
                    className="dlg-btn"
                    data-tip={t('dlgHfInsertCode', { code: field.code })}
                    onMouseDown={(event) => event.preventDefault()}
                    onClick={() => insertCode(field.code)}
                  >
                    {t(field.labelKey)} {field.code}
                  </button>
                ))}
              </div>
            </section>
            {HALVES.map(({ half, titleKey, sections }) => (
              <section key={half} className="dlg-group">
                <h3>{t(titleKey)}</h3>
                <div className="hf-sections">
                  {sections.map(({ key, labelKey }) => (
                    <label key={key} className="dlg-field dlg-above">
                      <span className="dlg-label">{fieldLabel(t(labelKey))}</span>
                      <input
                        aria-label={t(SECTION_LABELS[key])}
                        autoFocus={key === 'header-left'}
                        value={values[key]}
                        ref={(element) => {
                          if (element) inputs.current.set(key, element)
                          else inputs.current.delete(key)
                        }}
                        onFocus={() => {
                          focusedKey.current = key
                        }}
                        onChange={(event) => {
                          const next = event.target.value
                          setValues((prev) => ({ ...prev, [key]: next }))
                        }}
                      />
                    </label>
                  ))}
                </div>
                <div className="dlg-sheet hf-sample" aria-hidden="true">
                  {sections.map(({ key }) => (
                    <span key={key}>{sample(key)}</span>
                  ))}
                </div>
              </section>
            ))}
            {slot('end')}
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button
            type="button"
            className="primary"
            disabled={error !== null}
            onClick={() => {
              const failure = onApply({
                header: toParts(
                  values['header-left'],
                  values['header-center'],
                  values['header-right'],
                ),
                footer: toParts(
                  values['footer-left'],
                  values['footer-center'],
                  values['footer-right'],
                ),
              })
              setError(failure)
              if (failure === null) onClose()
            }}
          >
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
