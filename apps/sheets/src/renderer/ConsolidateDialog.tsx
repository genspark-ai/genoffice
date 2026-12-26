import { useState } from 'react'

import { Dropdown } from '@genoffice/ui'

import {
  isValidConsolidateReference,
  type ConsolidateConfig,
  type ConsolidateFn,
} from './consolidate'
import { useI18n } from './i18n/locale'
import { useErrorSlot, useInputError, type FieldFailure } from './error-slot'
import { useModalDialog } from './modal-dialog'

/// Excel's Data → Consolidate: a function, a list of source references, and
/// an optional "use labels in left column" mode. Output lands at the active
/// cell as live formulas over the sources.

export function ConsolidateDialog({
  defaultReference,
  targetLabel,
  onCreate,
  onClose,
}: {
  /// Prefill for the reference input, usually the current selection.
  readonly defaultReference: string
  readonly targetLabel: string
  /// Returns an error message, or null on success.
  readonly onCreate: (config: ConsolidateConfig) => string | null
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [fn, setFn] = useState<ConsolidateFn>('sum')
  const [references, setReferences] = useState<string[]>([])
  const [picked, setPicked] = useState<string | null>(null)
  const [input, setInput] = useState(defaultReference)
  const [leftLabels, setLeftLabels] = useState(false)
  const [error, setError] = useInputError<FieldFailure<'reference'>>([
    fn,
    references,
    input,
    leftLabels,
  ])
  const wrongReference = (text: string | null): void =>
    setError(text === null ? null : { field: 'reference', text })

  const addReference = (): string | null => {
    const trimmed = input.trim()
    if (trimmed === '') return null
    if (!isValidConsolidateReference(trimmed)) {
      return t('dlgConsBadRef', { ref: trimmed })
    }
    if (references.includes(trimmed)) {
      setInput('')
      return null
    }
    setReferences([...references, trimmed])
    setInput('')
    return null
  }

  const { slot, invalid } = useErrorSlot(error)
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg consolidate-dlg"
        role="dialog"
        {...modal}
        aria-label={t('dlgConsTitle')}
      >
        <h2>{t('dlgConsTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-grid dlg-one">
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgConsFunction')}</span>
                {/* max/min were disabled options in label mode; the shared Dropdown
                    has no per-option disabling, so they drop out of the list */}
                <Dropdown
                  ariaLabel={t('dlgConsFunction')}
                  value={fn}
                  options={[
                    { value: 'sum', label: t('dlgPivotAggSum') },
                    { value: 'count', label: t('dlgPivotAggCount') },
                    { value: 'average', label: t('dlgPivotAggAverage') },
                    ...(leftLabels
                      ? []
                      : [
                          { value: 'max', label: t('dlgPivotAggMax') },
                          { value: 'min', label: t('dlgPivotAggMin') },
                        ]),
                  ]}
                  onPick={(v) => setFn(v as ConsolidateFn)}
                />
              </label>
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgConsReference')}</span>
                <input
                  value={input}
                  placeholder="Sheet2!A1:C5"
                  {...invalid('reference')}
                  onChange={(event) => setInput(event.target.value)}
                  onKeyDown={(event) => {
                    if (event.key === 'Enter') {
                      event.preventDefault()
                      wrongReference(addReference())
                    }
                  }}
                />
              </label>
              {slot('reference')}
            </div>
            <div className="dlg-above">
              <span className="dlg-label">{t('dlgConsAllRefs')}</span>
              <div className="dlg-list" role="group" aria-label={t('dlgConsAllRefs')}>
                {references.map((reference) => (
                  <button
                    key={reference}
                    type="button"
                    className={picked === reference ? 'active' : undefined}
                    aria-pressed={picked === reference}
                    onClick={() => setPicked(reference)}
                  >
                    {reference}
                  </button>
                ))}
              </div>
            </div>
            <div className="consolidate-tools">
              <button
                type="button"
                className="dlg-btn dlg-btn-small"
                disabled={picked === null}
                aria-label={
                  picked === null ? t('dlgConsDelete') : t('dlgConsDeleteRef', { ref: picked })
                }
                data-tip={t('dlgConsDelete')}
                onClick={() => {
                  setReferences(references.filter((entry) => entry !== picked))
                  setPicked(null)
                }}
              >
                −
              </button>
              <button
                type="button"
                className="dlg-btn dlg-btn-small"
                aria-label={t('dlgConsAdd')}
                data-tip={t('dlgConsAdd')}
                disabled={input.trim() === '' || error?.field === 'reference'}
                onClick={() => wrongReference(addReference())}
              >
                +
              </button>
            </div>
            <div className="dlg-check-list">
              <label className="dlg-check">
                <input
                  type="checkbox"
                  checked={leftLabels}
                  onChange={(event) => {
                    setLeftLabels(event.target.checked)
                    if (event.target.checked && (fn === 'max' || fn === 'min')) setFn('sum')
                  }}
                />
                {t('dlgConsLeftLabels')}
              </label>
            </div>
            <p className="dlg-note">
              {leftLabels
                ? t('dlgConsNoteLabels', { target: targetLabel })
                : t('dlgConsNotePosition', { target: targetLabel })}
            </p>
            {slot('end')}
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button
            type="button"
            className="primary"
            // an empty list is only checked here, so OK stays on for it
            disabled={error !== null && (input.trim() !== '' || references.length > 0)}
            onClick={() => {
              // A typed-but-not-added reference still counts on OK.
              const pending = input.trim()
              let all = references
              if (pending !== '') {
                if (!isValidConsolidateReference(pending)) {
                  wrongReference(t('dlgConsBadRef', { ref: pending }))
                  return
                }
                if (!references.includes(pending)) all = [...references, pending]
              }
              if (all.length === 0) {
                wrongReference(t('dlgConsNeedOneRef'))
                return
              }
              const failure = onCreate({ fn, references: all, leftLabels })
              setError(
                failure === null
                  ? null
                  : {
                      field: all.length === 1 && pending !== '' ? 'reference' : null,
                      text: failure,
                    },
              )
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
