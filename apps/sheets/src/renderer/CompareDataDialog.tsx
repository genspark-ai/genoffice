import { useState } from 'react'

import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'
import type { CompareMode, DataCompareConfig } from './compare-actions'

/** WPS-style data comparison: highlight duplicates/differences or filter out matches. */
export function CompareDataDialog({
  defaultRangeA,
  onApply,
  onClose,
}: {
  readonly defaultRangeA: string
  readonly onApply: (config: DataCompareConfig) => Promise<string | null>
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [rangeA, setRangeA] = useState(defaultRangeA)
  const [rangeB, setRangeB] = useState('')
  const [caseSensitive, setCaseSensitive] = useState(false)
  const [hasHeaders, setHasHeaders] = useState(true)
  const [mode, setMode] = useState<CompareMode>('highlight')
  const [error, setError] = useState<string | null>(null)
  const modal = useModalDialog(onClose)

  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg compare-dlg"
        role="dialog"
        {...modal}
        aria-label={t('dlgCompareTitle')}
      >
        <h2>{t('dlgCompareTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-grid dlg-one">
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgCompareRangeA')}</span>
                <input
                  type="text"
                  value={rangeA}
                  onChange={(event) => setRangeA(event.target.value)}
                  placeholder="Sheet1!A1:A100"
                />
              </label>
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgCompareRangeB')}</span>
                <input
                  type="text"
                  value={rangeB}
                  onChange={(event) => setRangeB(event.target.value)}
                  placeholder="Sheet1!B1:B100"
                />
              </label>
            </div>
            <div className="dlg-check-list">
              <label className="dlg-check">
                <input
                  type="checkbox"
                  checked={hasHeaders}
                  onChange={(event) => setHasHeaders(event.target.checked)}
                />
                {t('appMyDataHasHeaders')}
              </label>
              <label className="dlg-check">
                <input
                  type="checkbox"
                  checked={caseSensitive}
                  onChange={(event) => setCaseSensitive(event.target.checked)}
                />
                {t('dlgCompareCaseSensitive')}
              </label>
            </div>
            <div className="dlg-field">
              <span className="dlg-label">{t('dlgCompareAction')}</span>
              <div className="dlg-check-list">
                {(
                  [
                    ['highlight', 'dlgCompareHighlight'],
                    ['filterDiff', 'dlgCompareFilterDiff'],
                    ['filterCommon', 'dlgCompareFilterCommon'],
                  ] as const
                ).map(([value, labelKey]) => (
                  <label className="dlg-check" key={value}>
                    <input
                      type="radio"
                      name="compare-mode"
                      checked={mode === value}
                      onChange={() => setMode(value)}
                    />
                    {t(labelKey)}
                  </label>
                ))}
              </div>
            </div>
            <p className="dlg-note">{t('dlgCompareNote')}</p>
            {error && <p className="dlg-error">{error}</p>}
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button
            type="button"
            className="primary"
            onClick={() => {
              void onApply({ rangeA, rangeB, caseSensitive, hasHeaders, mode }).then((err) => {
                if (err) setError(err)
                else onClose()
              })
            }}
          >
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
