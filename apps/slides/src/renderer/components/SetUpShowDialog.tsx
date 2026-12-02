/**
 * Slide Show › Set Up Show…: the show options the deck stores and the app's own
 * show follows.
 */
import { useState } from 'react'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import type { ShowSetup } from '../../shared/ipc'
import { parseSlideRange } from '../show-setup'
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
  const slideNumber = (label: string, value: string, set: (v: string) => void) => (
    <input
      type="text"
      inputMode="numeric"
      aria-label={label}
      value={value}
      disabled={all}
      aria-invalid={!valid}
      onChange={(e) => set(e.target.value)}
      onKeyDown={(e) => e.key === 'Enter' && apply()}
    />
  )

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal setup-show-dlg" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonSetupShowTitle')}</h2>
        <fieldset>
          <legend>{t('ribbonSetupShowType')}</legend>
          {(
            [
              ['speaker', 'ribbonSetupShowSpeaker'],
              ['window', 'ribbonSetupShowWindow'],
              ['kiosk', 'ribbonSetupShowKiosk'],
            ] as const
          ).map(([value, label]) => (
            <label key={value} className="dlg-radio">
              <input
                type="radio"
                name="setup-type"
                checked={type === value}
                onChange={() => setType(value)}
              />
              {t(label)}
            </label>
          ))}
        </fieldset>
        <fieldset>
          <legend>{t('ribbonSetupShowOptions')}</legend>
          {/* a kiosk show always loops */}
          {check(t('ribbonSetupShowLoop'), loop || type === 'kiosk', setLoop, type === 'kiosk')}
          {check(t('ribbonSetupShowNoNarration'), !narration, (v) => setNarration(!v))}
          {check(t('ribbonSetupShowNoAnimation'), !animation, (v) => setAnimation(!v))}
        </fieldset>
        <fieldset>
          <legend>{t('ribbonSetupShowSlides')}</legend>
          <label className="dlg-radio">
            <input
              type="radio"
              name="setup-slides"
              checked={slides === 'all'}
              onChange={() => setSlides('all')}
            />
            {t('ribbonSetupShowAll')}
          </label>
          <div className="setup-show-range">
            <label className="dlg-radio">
              <input
                type="radio"
                name="setup-slides"
                checked={slides === 'range'}
                onChange={() => setSlides('range')}
              />
              {t('ribbonSetupShowFrom')}
            </label>
            {slideNumber(t('ribbonSetupShowFrom'), from, setFrom)}
            <span>{t('ribbonSetupShowTo')}</span>
            {slideNumber(t('ribbonSetupShowTo'), to, setTo)}
          </div>
          <div className="setup-show-range">
            <label className="dlg-radio">
              <input
                type="radio"
                name="setup-slides"
                checked={slides === 'custom'}
                disabled={stored.length === 0}
                onChange={() => setSlides('custom')}
              />
              {t('ribbonSetupShowCustom')}
            </label>
            <select
              aria-label={t('ribbonSetupShowCustom')}
              value={show}
              disabled={slides !== 'custom'}
              onChange={(e) => setShow(e.target.value)}
            >
              {stored.map((s) => (
                <option key={s.id} value={s.id}>
                  {s.name}
                </option>
              ))}
            </select>
          </div>
        </fieldset>
        <fieldset>
          <legend>{t('ribbonSetupShowAdvance')}</legend>
          <label className="dlg-radio">
            <input
              type="radio"
              name="setup-advance"
              checked={!timings}
              onChange={() => setTimings(false)}
            />
            {t('ribbonSetupShowManually')}
          </label>
          <label className="dlg-radio">
            <input
              type="radio"
              name="setup-advance"
              checked={timings}
              onChange={() => setTimings(true)}
            />
            {t('ribbonSetupShowUseTimings')}
          </label>
        </fieldset>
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
