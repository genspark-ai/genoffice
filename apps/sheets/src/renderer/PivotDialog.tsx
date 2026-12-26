import { useState } from 'react'

import { useI18n } from './i18n/locale'
import { useErrorSlot, type FieldFailure } from './error-slot'
import { useModalDialog } from './modal-dialog'
import { cellRefProblem, pivotTargetCell } from './pivot-target'

/// Create PivotTable: source range (from the selection) and destination cell.
/// The layout itself is edited in the PivotTable Fields pane that opens once
/// the pivot exists, like Excel.

export type {
  OoXmlPivotConfig,
  PivotField,
  PivotGroupingOption,
  PivotLabelFilterOption,
  PivotValueFilterOption,
  PivotValueSpec,
} from './pivot-field-model'

export interface PivotCreateRequest {
  readonly sourceRange: string
  readonly targetCell: string
}

export function PivotDialog({
  hasFields,
  sourceRange,
  onCreate,
  onClose,
}: {
  readonly hasFields: boolean
  readonly sourceRange: string
  /// Returns what is wrong, or null on success.
  readonly onCreate: (request: PivotCreateRequest) => FieldFailure<'target'> | null
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [targetCell, setTargetCell] = useState('')
  const [error, setError] = useState<FieldFailure<'target'> | null>(null)
  const { slot, invalid } = useErrorSlot(error)
  const modal = useModalDialog(onClose)
  const create = (): void => {
    const target = pivotTargetCell(targetCell)
    const failure =
      target === null
        ? { field: 'target' as const, text: cellRefProblem(targetCell) }
        : onCreate({ sourceRange, targetCell: target })
    if (failure !== null) setError(failure)
    else onClose()
  }
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg create-pivot-dlg"
        role="dialog"
        {...modal}
        aria-label={t('dlgPivotCreateTitle')}
      >
        <h2>{t('dlgPivotCreateTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            {!hasFields ? (
              <p className="dlg-note">{t('dlgPivotNoFields')}</p>
            ) : (
              <>
                <section className="dlg-group">
                  <h3>{t('dlgPivotChooseData')}</h3>
                  <div className="dlg-grid">
                    <label className="dlg-field">
                      <span className="dlg-label">{t('dlgPivotSourceRange')}</span>
                      <input type="text" value={sourceRange} readOnly />
                    </label>
                  </div>
                </section>
                <section className="dlg-group">
                  <h3>{t('dlgPivotChoosePlace')}</h3>
                  <div className="dlg-grid">
                    <label className="dlg-field">
                      <span className="dlg-label">{t('dlgPivotTargetCell')}</span>
                      <input
                        type="text"
                        placeholder={t('dlgPivotTargetPlaceholder')}
                        value={targetCell}
                        {...invalid('target')}
                        onChange={(event) => {
                          setTargetCell(event.target.value.toUpperCase())
                          setError(null)
                        }}
                      />
                    </label>
                    {slot(error?.field ?? 'end')}
                  </div>
                  <p className="dlg-note">{t('dlgPivotCreateHint')}</p>
                </section>
              </>
            )}
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          {hasFields && (
            <button type="button" className="primary" disabled={error !== null} onClick={create}>
              {t('dlgCreate')}
            </button>
          )}
        </div>
      </div>
    </div>
  )
}
