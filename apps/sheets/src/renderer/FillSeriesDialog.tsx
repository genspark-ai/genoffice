import { useState } from 'react'

import {
  type FillSeriesDateUnit,
  type FillSeriesDirection,
  type FillSeriesOptions,
  type FillSeriesType,
  parseSeriesNumber,
} from './fill-series'
import type { FillSeriesContext } from './fill-series-apply'
import { type StringKey, useI18n } from './i18n/locale'
import { type FieldFailure, useErrorSlot, useInputError } from './error-slot'
import { useModalDialog } from './modal-dialog'

const DIRECTIONS: readonly [FillSeriesDirection, string][] = [
  ['rows', 'dlgFsRows'],
  ['columns', 'dlgFsColumns'],
]
const TYPES: readonly [FillSeriesType, string][] = [
  ['linear', 'dlgFsLinear'],
  ['growth', 'dlgFsGrowth'],
  ['date', 'dlgFsDate'],
  ['autofill', 'dlgFsAutoFill'],
]
const DATE_UNITS: readonly [FillSeriesDateUnit, string][] = [
  ['day', 'dlgFsDay'],
  ['weekday', 'dlgFsWeekday'],
  ['month', 'dlgFsMonth'],
  ['year', 'dlgFsYear'],
]

/// Excel's Home > Fill > Series… dialog.
export function FillSeriesDialog({
  context,
  defaultType,
  onApply,
  onClose,
}: {
  readonly context: FillSeriesContext
  readonly defaultType: FillSeriesType
  /// Returns a user-facing error, or null when the fill was applied.
  readonly onApply: (options: FillSeriesOptions) => string | null
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [direction, setDirection] = useState<FillSeriesDirection>(context.direction)
  const [type, setType] = useState<FillSeriesType>(defaultType)
  const [dateUnit, setDateUnit] = useState<FillSeriesDateUnit>('day')
  const [trend, setTrend] = useState(false)
  const [step, setStep] = useState('1')
  const [stop, setStop] = useState('')
  const [error, setError] = useInputError<FieldFailure<'step' | 'stop'>>([
    direction,
    type,
    dateUnit,
    trend,
    step,
    stop,
  ])

  const stepValue = parseSeriesNumber(step, false)
  const stopValue = parseSeriesNumber(stop, type === 'date', context.date1904)
  const trendable = type === 'linear' || type === 'growth'

  const apply = (): void => {
    if (!(trend && trendable)) {
      if (stepValue === null) {
        setError({ field: 'step', text: t('dlgSizeNumber') })
        return
      }
      if (stop.trim() !== '' && stopValue === null) {
        // the stop of a date series may be a date
        const text = t(type === 'date' ? 'dlgAdvFilterNeedValue1' : 'dlgSizeNumber')
        setError({ field: 'stop', text })
        return
      }
    }
    const failure = onApply({
      direction,
      type,
      dateUnit,
      trend: trend && trendable,
      step: stepValue ?? 1,
      stop: trend && trendable ? null : stopValue,
      date1904: context.date1904,
    })
    if (failure) setError({ field: null, text: failure })
    else onClose()
  }

  const { slot, invalid } = useErrorSlot(error)
  const modal = useModalDialog(onClose)
  const radioGroup = <T extends string>(
    name: string,
    label: string,
    choices: readonly [T, string][],
    value: T,
    onChange: (next: T) => void,
    disabled = false,
    after: React.ReactNode = null,
  ): React.JSX.Element => (
    <section className="dlg-group" role="radiogroup" aria-label={label}>
      <h3>{label}</h3>
      <div className="dlg-check-list">
        {choices.map(([choice, key]) => (
          <label key={choice} className="dlg-check">
            <input
              type="radio"
              name={name}
              checked={value === choice}
              disabled={disabled}
              onChange={() => onChange(choice)}
            />
            {t(key as StringKey)}
          </label>
        ))}
      </div>
      {after}
    </section>
  )

  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg series-dlg"
        role="dialog"
        {...modal}
        aria-label={t('dlgFillSeriesTitle')}
      >
        <h2>{t('dlgFillSeriesTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-columns">
              {radioGroup(
                'fs-direction',
                t('dlgFsSeriesIn'),
                DIRECTIONS,
                direction,
                setDirection,
                false,
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={trend && trendable}
                    disabled={!trendable}
                    onChange={(event) => setTrend(event.target.checked)}
                  />
                  {t('dlgFsTrend')}
                </label>,
              )}
              {radioGroup('fs-type', t('dlgFsType'), TYPES, type, setType)}
              {radioGroup(
                'fs-unit',
                t('dlgFsDateUnit'),
                DATE_UNITS,
                dateUnit,
                setDateUnit,
                type !== 'date',
              )}
            </div>
            <div className="dlg-grid dlg-one series-values">
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgFsStepValue')}</span>
                <input
                  autoFocus
                  value={step}
                  disabled={trend && trendable}
                  {...invalid('step')}
                  onChange={(event) => setStep(event.target.value)}
                />
              </label>
              {slot('step')}
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgFsStopValue')}</span>
                <input
                  value={stop}
                  disabled={trend && trendable}
                  {...invalid('stop')}
                  onChange={(event) => setStop(event.target.value)}
                />
              </label>
              {slot('stop')}
            </div>
            {slot('end')}
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button type="button" className="primary" disabled={error !== null} onClick={apply}>
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
