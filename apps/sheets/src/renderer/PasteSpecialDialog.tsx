import { useState } from 'react'

import { dialogTitle } from '@genoffice/ui'

import { useI18n, type StringKey } from './i18n/locale'
import { useErrorSlot, useInputError } from './error-slot'
import { useModalDialog } from './modal-dialog'
import {
  PASTE_SPECIAL_OPERATIONS,
  PASTE_SPECIAL_TYPES,
  pasteSpecialAvailability,
  type PasteSpecialOperation,
  type PasteSpecialOptions,
  type PasteSpecialSource,
  type PasteSpecialType,
} from './paste-special'

const TYPE_LABELS: Readonly<Record<PasteSpecialType, StringKey>> = {
  all: 'dlgPasteSpecialAll',
  formulas: 'dlgPasteSpecialFormulas',
  values: 'dlgPasteSpecialValues',
  formats: 'dlgPasteSpecialFormats',
  comments: 'dlgPasteSpecialComments',
  validation: 'dlgPasteSpecialValidation',
  'all-source-theme': 'dlgPasteSpecialAllSourceTheme',
  'all-except-borders': 'dlgPasteSpecialAllExceptBorders',
  'col-widths': 'dlgPasteSpecialColWidths',
  'formulas-numfmt': 'dlgPasteSpecialFormulasNumfmt',
  'values-numfmt': 'dlgPasteSpecialValuesNumfmt',
  'all-merge-cf': 'dlgPasteSpecialAllMergeCf',
}

const OPERATION_LABELS: Readonly<Record<PasteSpecialOperation, StringKey>> = {
  none: 'dlgPasteSpecialOpNone',
  add: 'dlgPasteSpecialOpAdd',
  subtract: 'dlgPasteSpecialOpSubtract',
  multiply: 'dlgPasteSpecialOpMultiply',
  divide: 'dlgPasteSpecialOpDivide',
}

/// Excel's Paste Special (Ctrl+Alt+V): paste type, arithmetic operation,
/// skip blanks / transpose, and Paste Link. Choices the copy source cannot
/// serve (a cut, text from another app) are disabled rather than hidden.
export function PasteSpecialDialog({
  source,
  onApply,
  onClose,
}: {
  readonly source: PasteSpecialSource
  /// Resolves to an error message, or null on success.
  readonly onApply: (options: PasteSpecialOptions) => Promise<string | null>
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const modal = useModalDialog(onClose)
  const availability = pasteSpecialAvailability(source)
  const [type, setType] = useState<PasteSpecialType>('all')
  const [operation, setOperation] = useState<PasteSpecialOperation>('none')
  const [skipBlanks, setSkipBlanks] = useState(false)
  const [transpose, setTranspose] = useState(false)
  const [error, setError] = useInputError<{ readonly text: string; readonly link: boolean }>([
    type,
    operation,
    skipBlanks,
    transpose,
  ])
  const [busy, setBusy] = useState(false)

  const { slot } = useErrorSlot(error && { field: null, text: error.text })
  const canPaste = availability.types.has(type) && !busy && error?.link !== false
  const run = (link: boolean): void => {
    setBusy(true)
    void onApply({ type, operation, skipBlanks, transpose, link }).then((failure) => {
      setBusy(false)
      setError(failure === null ? null : { text: failure, link })
      if (failure === null) onClose()
    })
  }

  const radio = (
    name: string,
    value: string,
    checked: boolean,
    enabled: boolean,
    label: string,
    onPick: () => void,
  ): React.JSX.Element => (
    <label key={value} className="dlg-check">
      <input type="radio" name={name} checked={checked} disabled={!enabled} onChange={onPick} />
      {label}
    </label>
  )

  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        {...modal}
        className="modal dlg paste-special-dialog"
        role="dialog"
        aria-label={t('dlgPasteSpecialTitle')}
        onKeyDown={(event) => {
          if (event.key === 'Enter' && !(event.target instanceof HTMLButtonElement)) {
            event.preventDefault()
            if (canPaste) run(false)
            return
          }
          modal.onKeyDown(event)
        }}
      >
        <h2>{dialogTitle(t('dlgPasteSpecialTitle'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <section className="dlg-group">
              <h3>{t('dlgPasteSpecialPaste')}</h3>
              <div
                className="dlg-check-list paste-special-what"
                role="radiogroup"
                aria-label={t('dlgPasteSpecialPaste')}
              >
                {PASTE_SPECIAL_TYPES.map((option) =>
                  radio(
                    'paste-special-type',
                    option,
                    type === option,
                    availability.types.has(option),
                    t(TYPE_LABELS[option]),
                    () => setType(option),
                  ),
                )}
              </div>
            </section>
            <section className="dlg-group">
              <h3>{t('dlgPasteSpecialOperation')}</h3>
              <div
                className="dlg-check-list paste-special-operations"
                role="radiogroup"
                aria-label={t('dlgPasteSpecialOperation')}
              >
                {PASTE_SPECIAL_OPERATIONS.map((option) =>
                  radio(
                    'paste-special-operation',
                    option,
                    operation === option,
                    availability.operation || option === 'none',
                    t(OPERATION_LABELS[option]),
                    () => setOperation(option),
                  ),
                )}
              </div>
            </section>
            <section className="dlg-group">
              <div className="dlg-check-list paste-special-switches">
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={skipBlanks}
                    disabled={!availability.skipBlanks}
                    onChange={(event) => setSkipBlanks(event.target.checked)}
                  />
                  {t('dlgPasteSpecialSkipBlanks')}
                </label>
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={transpose}
                    disabled={!availability.transpose}
                    onChange={(event) => setTranspose(event.target.checked)}
                  />
                  {t('dlgPasteSpecialTranspose')}
                </label>
              </div>
            </section>
            {source.kind === 'none' && <p className="dlg-note">{t('dlgPasteSpecialNothing')}</p>}
            {source.kind === 'text' && <p className="dlg-note">{t('dlgPasteSpecialExternal')}</p>}
            {source.kind === 'internal' && source.cut && (
              <p className="dlg-note">{t('dlgPasteSpecialCut')}</p>
            )}
            {slot('end')}
          </div>
        </div>
        <div className="modal-actions">
          <button
            type="button"
            disabled={!availability.link || busy || error?.link === true}
            onClick={() => run(true)}
          >
            {t('dlgPasteSpecialLink')}
          </button>
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button type="button" className="primary" disabled={!canPaste} onClick={() => run(false)}>
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
