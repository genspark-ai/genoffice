/**
 * File › Page Setup… and Design › Slide Size › Custom Size…: a preset or a width and
 * height in the picked unit, and the orientation
 * (genoffice#2191). The deck rescales through the same setSlideSize op as the
 * presets; each side is held to the 1–56 inch range a .pptx can store.
 */
import { useId, useState } from 'react'
import { Dropdown, SpinField, dialogTitle, stepOnGrid, type StepDirection } from '@genoffice/ui'
import { UNIT_STEP } from '@genoffice/ui/measurement'
import { FieldError } from './FieldError'
import { useModalDialog } from './modal-dialog'
import { onEnter } from './PickList'
import { fieldReason, fieldReasons, typedNumber } from '../field-reason'
import { useI18n, type StringKey } from '../i18n/locale'
import { unitSuffixes, withUnit } from '../measurement-unit'
import {
  EMU_PER_UNIT,
  emuToLength,
  isPortrait,
  lengthToEmu,
  matchSlideSizePreset,
  MAX_SLIDE_EMU,
  MIN_SLIDE_EMU,
  presetSize,
  type SizeUnit,
  type SlideSizePreset,
} from '../slide-size'

const UNITS = Object.keys(EMU_PER_UNIT) as SizeUnit[]
const PRESETS: ReadonlyArray<[SlideSizePreset, StringKey]> = [
  ['16:9', 'ribbonSlideSize169'],
  ['4:3', 'ribbonSlideSize43'],
  ['A4', 'ribbonSlideSizeA4'],
  ['A3', 'ribbonSlideSizeA3'],
]

export function SlideSizeDialog({
  initial,
  defaultUnit,
  onApply,
  onClose,
}: {
  initial: { cx: number; cy: number }
  defaultUnit: SizeUnit
  onApply: (cx: number, cy: number) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [unit, setUnit] = useState<SizeUnit>(defaultUnit)
  // `emu` is the exact size behind an untouched field, so unit switches never compound rounding
  const field = (emu: number) => ({
    text: emuToLength(emu, defaultUnit),
    emu: emu as number | null,
  })
  const [width, setWidth] = useState(() => field(initial.cx))
  const [height, setHeight] = useState(() => field(initial.cy))
  const toEmu = (f: { text: string; emu: number | null }) => f.emu ?? lengthToEmu(f.text, unit)
  const cx = toEmu(width)
  const cy = toEmu(height)

  const size = cx !== null && cy !== null ? { cx, cy } : null
  const portrait = !!size && isPortrait(size)
  const preset = (size && matchSlideSizePreset(size)) ?? 'custom'
  const errorId = useId()
  // under the side that is wrong, the first when both are; in the unit picked
  const limit = (emu: number) => withUnit(t, emuToLength(emu, unit), unit)
  const range = { min: MIN_SLIDE_EMU, max: MAX_SLIDE_EMU }
  const reason = (text: string) => {
    const n = typedNumber(text)
    return fieldReason(t, n === null ? null : n * EMU_PER_UNIT[unit], range, limit)
  }

  const wrong = cx === null ? 'width' : cy === null ? 'height' : null
  const errorUnder = (side: 'width' | 'height') => (
    <FieldError
      id={errorId}
      error={wrong === side ? reason((side === 'width' ? width : height).text) : null}
      sentences={fieldReasons(t, range, limit)}
      place="row"
    />
  )

  const apply = () => {
    if (size) onApply(size.cx, size.cy)
  }
  const show = (next: { cx: number; cy: number }) => {
    setWidth({ text: emuToLength(next.cx, unit), emu: next.cx })
    setHeight({ text: emuToLength(next.cy, unit), emu: next.cy })
  }
  const orientation = (value: boolean, label: string) => (
    <label className="dlg-check">
      <input
        type="radio"
        name="slide-orientation"
        checked={!!size && portrait === value}
        disabled={!size}
        onChange={() => size && show({ cx: size.cy, cy: size.cx })}
        onKeyDown={onEnter(apply)}
      />
      {label}
    </label>
  )
  // switching units converts what is typed instead of reinterpreting the numbers
  const changeUnit = (next: SizeUnit) => {
    const convert = (f: { text: string; emu: number | null }) => {
      const emu = toEmu(f)
      return emu === null ? f : { text: emuToLength(emu, next), emu }
    }
    setWidth(convert(width))
    setHeight(convert(height))
    setUnit(next)
  }

  const lengthInput = (
    label: string,
    value: { text: string; emu: number | null },
    set: (v: { text: string; emu: number | null }) => void,
    focus = false,
  ) => {
    const step = (direction: StepDirection) => {
      const emu = toEmu(value)
      if (emu === null) return
      const per = EMU_PER_UNIT[unit]
      const next = stepOnGrid(emu / per, direction, {
        step: UNIT_STEP[unit],
        min: MIN_SLIDE_EMU / per,
        max: MAX_SLIDE_EMU / per,
      })
      const stepped = Math.round(next * per)
      set({ text: emuToLength(stepped, unit), emu: stepped })
    }
    return (
      <label className="dlg-field">
        <span className="dlg-label">{label}</span>
        <SpinField unit={unitSuffixes(t)[unit]} onStep={step}>
          <input
            type="text"
            inputMode="decimal"
            aria-label={label}
            value={value.text}
            autoFocus={focus}
            aria-invalid={toEmu(value) === null}
            aria-describedby={toEmu(value) === null ? errorId : undefined}
            onChange={(e) => set({ text: e.target.value, emu: null })}
            onKeyDown={onEnter(apply)}
          />
        </SpinField>
      </label>
    )
  }

  return (
    <div className="modal-backdrop">
      <div className="modal dlg slide-size-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonPageSetup')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <section className="dlg-group">
              <h3>{t('paneSizeSection')}</h3>
              <div className="dlg-grid">
                <label className="dlg-field">
                  <span className="dlg-label">{t('ribbonSlideSizedFor')}</span>
                  <Dropdown<SlideSizePreset | 'custom'>
                    value={preset}
                    ariaLabel={t('ribbonSlideSizedFor')}
                    options={[
                      ...PRESETS.map(([value, key]) => ({ value, label: t(key) })),
                      { value: 'custom' as const, label: dialogTitle(t('ribbonSlideSizeCustom')) },
                    ]}
                    // a size within the preset's tolerance keeps its exact value
                    onPick={(key) =>
                      key !== 'custom' && key !== preset && show(presetSize(key, portrait))
                    }
                  />
                </label>
                {lengthInput(t('ribbonSlideSizeWidth'), width, setWidth, true)}
                {errorUnder('width')}
                {lengthInput(t('ribbonSlideSizeHeight'), height, setHeight)}
                {errorUnder('height')}
                <label className="dlg-field">
                  <span className="dlg-label">{t('ribbonSlideSizeUnits')}</span>
                  <Dropdown
                    value={unit}
                    ariaLabel={t('ribbonSlideSizeUnits')}
                    options={UNITS.map((u) => ({ value: u, label: u }))}
                    onPick={changeUnit}
                  />
                </label>
                <FieldError
                  id={errorId}
                  error={null}
                  sentences={fieldReasons(t, range, limit)}
                  place="end"
                  moved={wrong !== null}
                />
              </div>
            </section>
            <section className="dlg-group">
              <h3>{t('appPrintOrientation')}</h3>
              <div className="dlg-grid">
                <div className="dlg-field">
                  <span className="dlg-label">{t('ribbonSetupShowSlides')}</span>
                  <div
                    className="slide-orientation"
                    role="radiogroup"
                    aria-label={t('appPrintOrientation')}
                  >
                    {orientation(true, t('ribbonSlideSizePortrait'))}
                    {orientation(false, t('ribbonSlideSizeLandscape'))}
                  </div>
                </div>
              </div>
            </section>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={!size} onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
