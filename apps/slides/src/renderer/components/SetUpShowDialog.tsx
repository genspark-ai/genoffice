/**
 * Slide Show › Set Up Show…: the show options the deck stores and the app's own
 * show follows.
 */
import { useId, useState } from 'react'
import { Dropdown, fieldLabel, NumberSpin } from '@genoffice/ui'
import { FieldError } from './FieldError'
import { useModalDialog } from './modal-dialog'
import { onEnter } from './PickList'
import { useI18n } from '../i18n/locale'
import type { ShowSetup } from '../../shared/ipc'
import { parseSlideRange, slideRangeErrors, slideRangeReason } from '../show-setup'
import type { CustomShow } from '../slideshow-utils'

export function SetUpShowDialog({
  initial,
  slideCount,
  customShows,
  onApply,
  onClose,
}: {
  initial: ShowSetup
  slideCount: number
  /** the deck's custom shows; the ones the file has carry a numeric id */
  customShows: CustomShow[]
  onApply: (setup: ShowSetup) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [loop, setLoop] = useState(initial.loop)
  const [narration, setNarration] = useState(initial.showNarration)
  const [animation, setAnimation] = useState(initial.showAnimation)
  const [timings, setTimings] = useState(initial.useTimings)
  const [type, setType] = useState(initial.type)
  const stored = customShows.filter((s) => /^\d+$/.test(s.id))
  const named = stored.find((s) => s.id === String(initial.customShow))
  const [slides, setSlides] = useState<'all' | 'range' | 'custom'>(
    named ? 'custom' : initial.range === null ? 'all' : 'range',
  )
  const [show, setShow] = useState(named?.id ?? stored[0]?.id ?? '')
  const all = slides !== 'range'
  const [from, setFrom] = useState(String(initial.range?.start ?? 1))
  const [to, setTo] = useState(String(initial.range?.end ?? slideCount))
  const range = slides === 'range' ? parseSlideRange(from, to, slideCount) : null
  const valid = slides !== 'range' || range !== null
  const wrong = slides === 'range' ? slideRangeErrors(from, to, slideCount) : null
  const error = slides === 'range' ? slideRangeReason(t, from, to, slideCount) : null
  const errorId = useId()

  const apply = () => {
    if (!valid) return
    onApply({
      loop,
      showNarration: narration,
      showAnimation: animation,
      useTimings: timings,
      range,
      customShow: slides === 'custom' ? Number(show) : null,
      type,
    })
  }
  const check = (label: string, on: boolean, set: (v: boolean) => void, locked = false) => (
    <label className="dlg-check">
      <input
        type="checkbox"
        checked={on}
        disabled={locked}
        onChange={(e) => set(e.target.checked)}
      />
      {label}
    </label>
  )
  const radio = (name: string, label: string, on: boolean, pick: () => void, locked = false) => (
    <label className="dlg-check">
      <input type="radio" name={name} checked={on} disabled={locked} onChange={pick} />
      {label}
    </label>
  )
  const slideNumber = (
    label: string,
    value: string,
    set: (v: string) => void,
    invalid = false,
    described = false,
  ) => (
    <NumberSpin disabled={all}>
      <input
        type="number"
        min={1}
        max={slideCount}
        aria-label={label}
        value={value}
        disabled={all}
        aria-invalid={invalid}
        aria-describedby={described ? errorId : undefined}
        onChange={(e) => set(e.target.value)}
      />
    </NumberSpin>
  )
  const customLabel = fieldLabel(t('ribbonSetupShowCustom'))

  return (
    <div className="modal-backdrop">
      <div className="modal dlg setup-show-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonSetupShowTitle')}</h2>
        <div className="dlg-body" onKeyDown={onEnter(apply)}>
          <div className="dlg-panel">
            <section className="dlg-group">
              <h3>{t('ribbonSetupShowType')}</h3>
              <div className="dlg-check-list">
                {radio('setup-type', t('ribbonSetupShowSpeaker'), type === 'speaker', () =>
                  setType('speaker'),
                )}
                {radio('setup-type', t('ribbonSetupShowWindow'), type === 'window', () =>
                  setType('window'),
                )}
                {radio('setup-type', t('ribbonSetupShowKiosk'), type === 'kiosk', () =>
                  setType('kiosk'),
                )}
              </div>
            </section>
            <section className="dlg-group">
              <h3>{t('ribbonSetupShowOptions')}</h3>
              <div className="dlg-check-list">
                {/* a kiosk show always loops */}
                {check(
                  t('ribbonSetupShowLoop'),
                  loop || type === 'kiosk',
                  setLoop,
                  type === 'kiosk',
                )}
                {check(t('ribbonSetupShowNoNarration'), !narration, (v) => setNarration(!v))}
                {check(t('ribbonSetupShowNoAnimation'), !animation, (v) => setAnimation(!v))}
              </div>
            </section>
            <section className="dlg-group">
              <h3>{t('ribbonSetupShowSlides')}</h3>
              <div className="dlg-check-list">
                {radio('setup-slides', t('ribbonSetupShowAll'), slides === 'all', () =>
                  setSlides('all'),
                )}
                <div className="setup-show-range">
                  {radio('setup-slides', t('ribbonSetupShowFrom'), slides === 'range', () =>
                    setSlides('range'),
                  )}
                  {slideNumber(
                    t('ribbonSetupShowFrom'),
                    from,
                    setFrom,
                    wrong?.from,
                    error?.end === 'from',
                  )}
                  <span>{t('ribbonSetupShowTo')}</span>
                  {slideNumber(t('ribbonSetupShowTo'), to, setTo, wrong?.to, error?.end === 'to')}
                </div>
                <FieldError id={errorId} error={error?.reason ?? null} place="row" along />
                <div className="setup-show-range">
                  {radio(
                    'setup-slides',
                    customLabel,
                    slides === 'custom',
                    () => setSlides('custom'),
                    stored.length === 0,
                  )}
                  <span className="dlg-field">
                    <Dropdown
                      ariaLabel={customLabel}
                      value={show}
                      disabled={slides !== 'custom'}
                      options={stored.map((s) => ({ value: s.id, label: s.name }))}
                      onPick={setShow}
                    />
                  </span>
                </div>
                <FieldError id={errorId} error={null} place="end" moved={!!error} />
              </div>
            </section>
            <section className="dlg-group">
              <h3>{t('ribbonSetupShowAdvance')}</h3>
              <div className="dlg-check-list">
                {radio('setup-advance', t('ribbonSetupShowManually'), !timings, () =>
                  setTimings(false),
                )}
                {radio('setup-advance', t('ribbonSetupShowUseTimings'), timings, () =>
                  setTimings(true),
                )}
              </div>
            </section>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={!valid} onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
