import { useState } from 'react'

import type { GoalSeekResult } from './goal-seek'
import { useI18n } from './i18n/locale'
import { fieldFailure } from './error-text'
import { TextStack, useErrorSlot, type FieldFailure } from './error-slot'
import { useModalDialog } from './modal-dialog'
import { cellRefProblem, pivotTargetCell } from './pivot-target'

type GoalSeekField = 'setCell' | 'toValue' | 'byCell'

/// Excel's Goal Seek: three fields, then an async solve whose guesses are
/// journaled edits (undo restores everything). The dialog stays open to show
/// the outcome; Cancel mid-solve is not offered (runs are a few seconds).
export function GoalSeekDialog({
  initialSetCell,
  onSolve,
  onClose,
}: {
  readonly initialSetCell: string
  /// Rejects with an Error whose message is user-facing.
  readonly onSolve: (setCell: string, toValue: number, byCell: string) => Promise<GoalSeekResult>
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [setCell, setSetCell] = useState(initialSetCell)
  const [toValue, setToValue] = useState('')
  const [byCell, setByCell] = useState('')
  const [busy, setBusy] = useState(false)
  const [outcome, setOutcome] = useState<string | null>(null)
  const [error, setError] = useState<FieldFailure<GoalSeekField> | null>(null)

  const solve = async (): Promise<void> => {
    const formula = pivotTargetCell(setCell)
    if (formula === null) {
      setError({ field: 'setCell', text: cellRefProblem(setCell) })
      return
    }
    const target = Number(toValue)
    if (toValue.trim() === '' || !Number.isFinite(target)) {
      setError({ field: 'toValue', text: t('dlgGoalSeekNeedNumber') })
      return
    }
    const changing = pivotTargetCell(byCell)
    if (changing === null) {
      setError({ field: 'byCell', text: cellRefProblem(byCell) })
      return
    }
    setBusy(true)
    setError(null)
    setOutcome(null)
    try {
      const result = await onSolve(formula, target, changing)
      // A failed run can end on a guess whose formula errored (NaN reached).
      const round = (value: number): string =>
        Number.isFinite(value) ? String(Number(value.toFixed(6))) : '—'
      setOutcome(
        t(result.found ? 'dlgGoalSeekFound' : 'dlgGoalSeekNotFound', {
          value: round(result.solution),
          reached: round(result.reached),
        }),
      )
    } catch (failure) {
      setError(fieldFailure(failure, t('appCommandFailed')))
    } finally {
      setBusy(false)
    }
  }

  const { slot, invalid } = useErrorSlot(error)
  const modal = useModalDialog(() => {
    if (!busy) onClose()
  })
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg goal-seek-dlg"
        role="dialog"
        {...modal}
        aria-label={t('dlgGoalSeekTitle')}
      >
        <h2>{t('dlgGoalSeekTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-grid dlg-one">
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgGoalSeekSetCell')}</span>
                <input
                  autoFocus
                  value={setCell}
                  placeholder="B5"
                  disabled={busy}
                  {...invalid('setCell')}
                  onChange={(event) => {
                    setSetCell(event.target.value)
                    setError(null)
                  }}
                />
              </label>
              {slot('setCell')}
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgGoalSeekToValue')}</span>
                <input
                  value={toValue}
                  placeholder="0"
                  disabled={busy}
                  {...invalid('toValue')}
                  onChange={(event) => {
                    setToValue(event.target.value)
                    setError(null)
                  }}
                />
              </label>
              {slot('toValue')}
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgGoalSeekByCell')}</span>
                <input
                  value={byCell}
                  placeholder="B2"
                  disabled={busy}
                  {...invalid('byCell')}
                  onChange={(event) => {
                    setByCell(event.target.value)
                    setError(null)
                  }}
                />
              </label>
              {slot('byCell')}
              {slot('end')}
            </div>
            {/* the result takes the place of the note */}
            <TextStack
              texts={[
                t('dlgGoalSeekNote'),
                t('dlgGoalSeekFound', { value: '0.000000', reached: '0.000000' }),
              ]}
              shown={outcome ?? t('dlgGoalSeekNote')}
            />
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" disabled={busy} onClick={onClose}>
            {t('dlgClose')}
          </button>
          <button
            type="button"
            className="primary"
            disabled={busy || !!error?.field}
            onClick={() => void solve()}
          >
            {busy ? t('dlgGoalSeekSolving') : t('dlgGoalSeekSolve')}
          </button>
        </div>
      </div>
    </div>
  )
}
