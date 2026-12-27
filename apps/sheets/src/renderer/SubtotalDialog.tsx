import { useState } from 'react'
import { Dropdown } from '@genoffice/ui'
import type { PivotField } from './PivotDialog'
import { useI18n } from './i18n/locale'
import { useErrorSlot, useInputError, type FieldFailure } from './error-slot'
import { useModalDialog } from './modal-dialog'
import { defaultSubtotalColumn } from './subtotal-column'

/// Excel's Data → Subtotal, minimal: one "at each change in" column, one
/// aggregated column, SUBTOTAL rows inserted per group plus a grand total.

export interface SubtotalConfig {
  readonly groupCol: number
  readonly valueCol: number
  readonly agg: 'sum' | 'count' | 'average'
}

export function SubtotalDialog({
  fields,
  onCreate,
  onClose,
}: {
  readonly fields: readonly PivotField[]
  /// Returns an error message, or null on success.
  readonly onCreate: (config: SubtotalConfig) => string | null
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [groupCol, setGroupCol] = useState(fields[0]?.colIndex ?? 0)
  const [valueCol, setValueCol] = useState(() => defaultSubtotalColumn(fields))
  const [agg, setAgg] = useState<SubtotalConfig['agg']>('sum')
  const [error, setError] = useInputError<FieldFailure<'value'>>([groupCol, valueCol, agg])

  const { slot, invalid } = useErrorSlot(error)
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg subtotal-dlg"
        role="dialog"
        {...modal}
        aria-label={t('dlgSubtotalTitle')}
      >
        <h2>{t('dlgSubtotalTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            {fields.length === 0 ? (
              <p className="dlg-note">{t('dlgSubtotalNoFields')}</p>
            ) : (
              <>
                <label className="dlg-field dlg-above">
                  <span className="dlg-label">{t('dlgSubtotalGroupBy')}</span>
                  <Dropdown
                    ariaLabel={t('dlgSubtotalGroupBy')}
                    value={String(groupCol)}
                    options={fields.map((field) => ({
                      value: String(field.colIndex),
                      label: field.label,
                    }))}
                    onPick={(v) => setGroupCol(Number(v))}
                  />
                </label>
                <label className="dlg-field dlg-above">
                  <span className="dlg-label">{t('dlgSubtotalFunction')}</span>
                  <Dropdown
                    ariaLabel={t('dlgSubtotalFunction')}
                    value={agg}
                    options={[
                      { value: 'sum', label: t('dlgPivotAggSum') },
                      { value: 'count', label: t('dlgPivotAggCount') },
                      { value: 'average', label: t('dlgPivotAggAverage') },
                    ]}
                    onPick={(v) => setAgg(v as SubtotalConfig['agg'])}
                  />
                </label>
                <div className="dlg-above">
                  <span className="dlg-label">{t('dlgSubtotalAddTo')}</span>
                  {/* Excel's check list, with radios: one column gets the subtotal */}
                  <div
                    className="dlg-list"
                    role="radiogroup"
                    aria-label={t('dlgSubtotalAddTo')}
                    {...invalid('value')}
                  >
                    {fields.map((field) => (
                      <label className="dlg-check" key={field.colIndex}>
                        <input
                          type="radio"
                          name="subtotal-value"
                          checked={valueCol === field.colIndex}
                          onChange={() => setValueCol(field.colIndex)}
                        />
                        {field.label}
                      </label>
                    ))}
                  </div>
                </div>
                {slot('value')}
                <p className="dlg-note">{t('dlgSubtotalNote')}</p>
              </>
            )}
            {slot('end')}
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          {fields.length > 0 && (
            <button
              type="button"
              className="primary"
              disabled={error !== null}
              onClick={() => {
                const failure = onCreate({ groupCol, valueCol, agg })
                setError(
                  failure === null
                    ? null
                    : { field: groupCol === valueCol ? 'value' : null, text: failure },
                )
                if (failure === null) onClose()
              }}
            >
              {t('dlgOk')}
            </button>
          )}
        </div>
      </div>
    </div>
  )
}
