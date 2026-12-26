/** Format ▸ Font…, Paragraph… and Columns… */
import { useEffect, useId, useRef, useState, type KeyboardEvent, type ReactNode } from 'react'
import { flushSync } from 'react-dom'
import {
  Dropdown,
  NumberSpin,
  SpinField,
  fieldLabel,
  stepOnGrid,
  type DropdownOption,
  type StepDirection,
} from '@genoffice/ui'
import {
  EMU_PER,
  TWIPS_PER,
  UNIT_STEP,
  formatLength,
  parseLengthEmu,
} from '@genoffice/ui/measurement'
import { ColorDropdown } from './ColorDropdown'
import { FieldError } from './FieldError'
import { useModalDialog } from './modal-dialog'
import { fieldReason, fieldReasons, typedNumber, type FieldRange } from '../field-reason'
import { useI18n } from '../i18n/locale'
import { unitSuffixes, useMeasurementUnit } from '../measurement-unit'
import { useSystemFontFamilies } from '../system-fonts'
import type { TextVert } from '../../shared/ipc'
import type { TextAnchor } from '../text-direction'
import {
  FONT_LIMITS,
  fontDialogPatch,
  fontFieldsWrong,
  indentRange,
  lineAtRange,
  PARA_SPACE,
  paragraphFieldsWrong,
  lengthEntry,
  lineAtFor,
  paragraphDialogPatch,
  DEFAULT_KERN_PT,
  SCRIPT_OFFSET,
  scriptOf,
  type ColumnsValues,
  type FontCap,
  type FontDialogPatch,
  type FontDialogValues,
  type FontScript,
  type FontSpacing,
  type FontStrike,
  type FontStyle,
  type LineSpacingRule,
  type ParaAlign,
  type ParagraphDialogPatch,
  type ParagraphDialogValues,
  type ParagraphField,
  type SpecialIndent,
} from '../text-dialogs'

const FONT_STYLES: FontStyle[] = ['regular', 'bold', 'italic', 'boldItalic']
const FONT_SPACINGS: FontSpacing[] = ['normal', 'expanded', 'condensed']
interface UnderlineLine {
  heavy?: boolean
  double?: boolean
  wave?: boolean
  /** stroke-dasharray */
  dash?: string
}
// PowerPoint lists its underline styles as line samples, without names
const UNDERLINES: Array<[style: string, sample: string, line: UnderlineLine]> = [
  ['sng', '\u2500'.repeat(10), {}],
  ['dbl', '\u2550'.repeat(10), { double: true }],
  ['heavy', '\u2501'.repeat(10), { heavy: true }],
  ['dotted', '\u2508'.repeat(10), { dash: '1.5 2.5' }],
  ['dottedHeavy', '\u2509'.repeat(10), { dash: '2.5 2.5', heavy: true }],
  ['dash', '\u254c'.repeat(10), { dash: '5 3' }],
  ['dashHeavy', '\u254d'.repeat(10), { dash: '5 3', heavy: true }],
  ['dashLong', '\u2500\u2500 '.repeat(4).trim(), { dash: '11 4' }],
  ['dashLongHeavy', '\u2501\u2501 '.repeat(4).trim(), { dash: '11 4', heavy: true }],
  ['dotDash', '\u2500\u00b7'.repeat(5), { dash: '7 3 1.5 3' }],
  ['dotDashHeavy', '\u2501\u2022'.repeat(5), { dash: '7 3 2.5 3', heavy: true }],
  ['dotDotDash', '\u2500\u00b7\u00b7'.repeat(4), { dash: '7 3 1.5 3 1.5 3' }],
  ['dotDotDashHeavy', '\u2501\u2022\u2022'.repeat(4), { dash: '7 3 2.5 3 2.5 3', heavy: true }],
  ['wavy', '\u223f'.repeat(10), { wave: true }],
  ['wavyHeavy', '\u3030'.repeat(5), { wave: true, heavy: true }],
  ['wavyDbl', '\u2248'.repeat(10), { wave: true, double: true }],
]
const ALIGNS: ParaAlign[] = ['left', 'center', 'right', 'justify']
const SPECIALS: SpecialIndent[] = ['none', 'firstLine', 'hanging']
const LINE_RULES: LineSpacingRule[] = ['single', 'onePointFive', 'double', 'exactly', 'multiple']
const TWIPS_PER_EMU = 1 / 635

/** what one press of a field's arrows adds */
const SIZE_STEP = { step: 1, min: 1, max: 4000 }
const OFFSET_STEP = { step: 1, min: -100, max: 100 }
const SPACING_BY_STEP = { step: 0.1, min: 0, max: 4000 }
const KERN_STEP = { step: 1, min: 1, max: 1000 }
const PARA_SPACE_STEP = { step: 6, min: 0, max: 1584 }
const LINE_AT_STEP = {
  multiple: { step: 0.1, min: 0.1, max: 9.99 },
  exactly: { step: 1, min: 1, max: 1584 },
}

/** The typed number one step on; `start` when the field is blank or unreadable */
function stepNumber(
  text: string,
  direction: StepDirection,
  grid: { step: number; min: number; max: number },
  start: number,
): string {
  const n = Number(text.trim().replace(',', '.'))
  return String(text.trim() && Number.isFinite(n) ? stepOnGrid(n, direction, grid) : start)
}

/** Lengths typed in the app's measurement unit */
function useLengthText() {
  const { t } = useI18n()
  const unit = useMeasurementUnit()
  const suffixes = unitSuffixes(t)
  const parse = (text: string) => parseLengthEmu(text, unit, suffixes)
  return {
    show: (emu: number | null) =>
      emu === null ? '' : formatLength(emu * TWIPS_PER_EMU, unit, suffixes[unit]),
    parse,
    step: (text: string, direction: StepDirection) => {
      const emu = parse(text)
      const grid = { step: UNIT_STEP[unit], min: 0, max: Infinity }
      const next = emu === null ? 0 : stepOnGrid(emu / EMU_PER[unit], direction, grid)
      return formatLength(next * TWIPS_PER[unit], unit, suffixes[unit])
    },
  }
}

/** For the dialog's body: Enter in a field or on a check box is OK. A list opens with it instead. */
export const confirmOnEnter = (confirm: () => void) => (e: KeyboardEvent) => {
  const field = e.target as HTMLElement
  if (e.key !== 'Enter' || e.nativeEvent.isComposing || field.tagName !== 'INPUT') return
  if (field.closest('.gcp-palette')) return
  e.preventDefault()
  confirm()
}

function Field({
  label,
  className = 'dlg-field',
  children,
}: {
  label: string
  className?: string
  children: ReactNode
}) {
  return (
    <label className={className}>
      <span className="dlg-label">{fieldLabel(label)}</span>
      {children}
    </label>
  )
}

/** A text field with arrows: what is typed stays text, the arrows write the next value into it */
function StepField({
  label,
  className,
  name,
  unit,
  value,
  disabled,
  invalid,
  errorId,
  onChange,
  onStep,
}: {
  label: string
  className?: string
  name?: string
  unit?: string
  value: string
  disabled?: boolean
  invalid?: boolean
  /** the sentence on show is about this field */
  errorId?: string
  onChange: (text: string) => void
  onStep: (direction: StepDirection) => void
}) {
  return (
    <Field label={label} className={className}>
      <SpinField unit={unit} disabled={disabled} onStep={onStep}>
        <input
          type="text"
          inputMode="decimal"
          name={name}
          aria-label={fieldLabel(label)}
          aria-invalid={invalid}
          aria-describedby={errorId}
          disabled={disabled}
          value={value}
          onChange={(e) => onChange(e.target.value)}
        />
      </SpinField>
    </Field>
  )
}

/** A list; the value '' (mixed or unknown) shows blank and stays untouched unless one is picked */
function PickField<K extends string>({
  label,
  className,
  value,
  options,
  onPick,
}: {
  label: string
  className?: string
  value: K | ''
  options: ReadonlyArray<DropdownOption<K>>
  onPick: (value: K) => void
}) {
  return (
    <Field label={label} className={className}>
      <Dropdown<K | ''>
        value={value}
        ariaLabel={fieldLabel(label)}
        options={options}
        // the entry it already shows changes nothing
        onPick={(picked) => picked && picked !== value && onPick(picked)}
      />
    </Field>
  )
}

const ABOVE = 'dlg-field txt-above'
const SAMPLE_WIDTH = 84

function UnderlineSample({ heavy, double, wave, dash }: UnderlineLine) {
  return (
    <svg
      className="underline-sample"
      width={SAMPLE_WIDTH}
      height="11"
      viewBox={`0 0 ${SAMPLE_WIDTH} 11`}
      fill="none"
      stroke="currentColor"
      strokeWidth={heavy ? 2.5 : 1}
      strokeDasharray={dash}
      aria-hidden="true"
    >
      {(double ? [3.5, 7.5] : [5.5]).map((y) => (
        <path
          key={y}
          d={
            wave
              ? `M0 ${y}q1.5 -3 3 0${'t3 0'.repeat(SAMPLE_WIDTH / 3 - 1)}`
              : `M0 ${y}H${SAMPLE_WIDTH}`
          }
        />
      ))}
    </svg>
  )
}

export function FontDialog({
  initial,
  onApply,
  onClose,
}: {
  initial: FontDialogValues
  onApply: (patch: FontDialogPatch) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const listId = useId()
  const asianListId = useId()
  const { families, load } = useSystemFontFamilies()
  useEffect(load, [load])
  const [v, setV] = useState(initial)
  const set = (part: Partial<FontDialogValues>) => setV((cur) => ({ ...cur, ...part }))
  const styleLabel: Record<FontStyle, string> = {
    regular: t('ribbonTdRegular'),
    bold: t('ribbonBold'),
    italic: t('ribbonItalic'),
    boldItalic: t('ribbonTdBoldItalic'),
  }
  const [tab, setTab] = useState<'font' | 'spacing'>('font')
  const wrong = fontFieldsWrong(initial, v)
  const wrongTab =
    wrong.size || wrong.offset ? 'font' : wrong.spacingBy || wrong.kernFrom ? 'spacing' : null
  const wrongHere = tab === 'font' ? wrong.size || wrong.offset : wrong.spacingBy || wrong.kernFrom
  const panels = useRef<HTMLDivElement>(null)
  const apply = () => {
    if (wrongHere) return
    if (!wrongTab) return onApply(fontDialogPatch(initial, v))
    // what stops OK is on the other tab: OK leads to it
    flushSync(() => setTab(wrongTab))
    panels.current
      ?.querySelector<HTMLElement>('.dlg-panel:not([hidden]) [aria-invalid="true"]')
      ?.focus()
  }
  const errorId = useId()
  type NumberField = keyof typeof FONT_LIMITS
  const reason = (key: NumberField) =>
    fieldReason(
      t,
      typedNumber(v[key]),
      FONT_LIMITS[key],
      key === 'offset'
        ? (n) => `${n}%`
        : key === 'spacingBy'
          ? (n) => `${n} ${t('paneFormatPt')}`
          : undefined,
    )
  // Spacing and Kerning are one group: one sentence at a time
  const spacingWrong = wrong.spacingBy ? 'spacingBy' : wrong.kernFrom ? 'kernFrom' : null
  const mark = (key: NumberField, on = wrong[key]) => ({
    invalid: wrong[key],
    errorId: on ? `${errorId}-${key}` : undefined,
  })
  const spacingLabel: Record<FontSpacing, string> = {
    normal: t('ribbonTdSpacingNormal'),
    expanded: t('ribbonTdSpacingExpanded'),
    condensed: t('ribbonTdSpacingCondensed'),
  }
  const cap = (kind: Exclude<FontCap, 'none'>, label: string) => (
    <label className="dlg-check">
      <input
        type="checkbox"
        checked={v.cap === kind}
        ref={(el) => {
          if (el) el.indeterminate = v.cap === ''
        }}
        onChange={(e) => set({ cap: e.target.checked ? kind : 'none' })}
      />
      {label}
    </label>
  )
  const shownScript = scriptOf(v.offset)
  const script = (kind: Exclude<FontScript, 'none'>, label: string) => (
    <label className="dlg-check">
      <input
        type="checkbox"
        checked={shownScript === kind}
        ref={(el) => {
          if (el) el.indeterminate = shownScript === ''
        }}
        onChange={(e) => set({ offset: String(SCRIPT_OFFSET[e.target.checked ? kind : 'none']) })}
      />
      {label}
    </label>
  )
  const strike = (kind: Exclude<FontStrike, 'none'>, label: string) => (
    <label className="dlg-check">
      <input
        type="checkbox"
        checked={v.strike === kind}
        ref={(el) => {
          if (el) el.indeterminate = v.strike === ''
        }}
        onChange={(e) => set({ strike: e.target.checked ? kind : 'none' })}
      />
      {label}
    </label>
  )
  const listed = v.underlineStyle === 'none' || UNDERLINES.some(([u]) => u === v.underlineStyle)
  const noUnderline = v.underlineStyle === 'none'
  const bare = (color: string) => color.replace('#', '').toUpperCase()
  const familyField = (label: string, key: 'family' | 'asianFamily', list: string) => (
    <Field label={label} className={ABOVE}>
      <input
        type="text"
        list={list}
        value={v[key]}
        autoFocus={key === 'family'}
        onChange={(e) => set({ [key]: e.target.value })}
      />
      {/* the arrow of the shared Dropdown; a press goes through it to the browser's own */}
      <svg
        className="font-list-caret"
        width="11"
        height="11"
        viewBox="0 0 24 24"
        fill="none"
        aria-hidden="true"
      >
        <path
          d="M5.5 9.25 12 15.75l6.5-6.5"
          stroke="currentColor"
          strokeWidth="2.6"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      </svg>
      <datalist id={list}>
        {families.map((f) => (
          <option key={f} value={f} />
        ))}
      </datalist>
    </Field>
  )
  const tabButton = (key: typeof tab, label: string) => (
    <button
      type="button"
      role="tab"
      aria-selected={tab === key}
      className={tab === key ? 'active' : undefined}
      onClick={() => setTab(key)}
    >
      {label}
    </button>
  )

  return (
    // data-keep-edit: over a text edit the dialog acts on the saved selection, which a commit would lose
    <div className="modal-backdrop" data-keep-edit="">
      <div className="modal dlg txt-dlg font-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonTdFontTitle')}</h2>
        <div className="dlg-tabs" role="tablist">
          {tabButton('font', t('ribbonTdFontTitle'))}
          {tabButton('spacing', t('ribbonTdCharSpacing'))}
        </div>
        <div className="dlg-body font-panels" ref={panels} onKeyDown={confirmOnEnter(apply)}>
          <div className="dlg-panel" role="tabpanel" hidden={tab !== 'font'}>
            <section className="dlg-group">
              <div className="font-faces">
                {familyField(t('ribbonTdLatinFont'), 'family', listId)}
                <PickField
                  label={t('ribbonTdFontStyle')}
                  className={ABOVE}
                  value={v.style}
                  options={FONT_STYLES.map((s) => ({ value: s, label: styleLabel[s] }))}
                  onPick={(style) => set({ style })}
                />
                <StepField
                  label={t('ribbonTdSize')}
                  className={ABOVE}
                  value={v.size}
                  {...mark('size')}
                  onChange={(size) => set({ size })}
                  onStep={(d) => set({ size: stepNumber(v.size, d, SIZE_STEP, 18) })}
                />
                <FieldError
                  id={`${errorId}-size`}
                  error={wrong.size ? reason('size') : null}
                  place="row"
                />
                {familyField(t('ribbonTdAsianFont'), 'asianFamily', asianListId)}
              </div>
            </section>
            <section className="dlg-group">
              <h3>{t('ribbonTdColorUnderline')}</h3>
              <div className="font-colors">
                {/* not a <label>: the open palette holds labels and buttons of its own */}
                <div className="dlg-field font-beside">
                  <span className="dlg-label">{fieldLabel(t('ribbonTdFontColor'))}</span>
                  {/* mixed is null and has no Automatic to name, so the field is blank */}
                  <ColorDropdown
                    value={v.color && bare(v.color)}
                    ariaLabel={fieldLabel(t('ribbonTdFontColor'))}
                    onPick={(hex, colorScheme) => hex && set({ color: `#${hex}`, colorScheme })}
                  />
                </div>
                <PickField
                  label={t('ribbonTdUnderlineStyle')}
                  className="dlg-field font-beside"
                  value={listed ? v.underlineStyle : ''}
                  options={[
                    { value: 'none', label: t('ribbonTdSpecialNone') },
                    ...UNDERLINES.map(([value, label, line]) => ({
                      value,
                      label,
                      render: <UnderlineSample {...line} />,
                    })),
                  ]}
                  onPick={(underlineStyle) => set({ underlineStyle })}
                />
                <div className="dlg-field font-beside">
                  <span className="dlg-label">{fieldLabel(t('ribbonTdUnderlineColor'))}</span>
                  {/* here '' is Automatic and null is mixed; the list has them the other way round:
                      null names Automatic, '' leaves the field blank */}
                  <ColorDropdown
                    value={v.underlineColor === null ? '' : bare(v.underlineColor) || null}
                    autoLabel={t('ribbonTdAutomatic')}
                    ariaLabel={fieldLabel(t('ribbonTdUnderlineColor'))}
                    disabled={noUnderline}
                    onPick={(hex) => set({ underlineColor: hex ? `#${hex}` : '' })}
                  />
                </div>
              </div>
            </section>
            <section className="dlg-group">
              <h3>{fieldLabel(t('ribbonTdEffects'))}</h3>
              <div className="font-effects">
                {strike('single', t('ribbonStrikethrough'))}
                {strike('double', t('ribbonTdDoubleStrike'))}
                {script('super', t('ribbonSuperscript'))}
                <div className="font-sub">
                  {script('sub', t('ribbonSubscript'))}
                  <StepField
                    label={t('ribbonTdOffset')}
                    className="font-offset"
                    value={v.offset === '' ? '' : `${v.offset.replace('%', '')}%`}
                    {...mark('offset')}
                    onChange={(text) => set({ offset: text.replace('%', '') })}
                    onStep={(d) => set({ offset: stepNumber(v.offset, d, OFFSET_STEP, 0) })}
                  />
                </div>
                {cap('small', t('ribbonTdSmallCaps'))}
                {cap('all', t('ribbonTdAllCaps'))}
              </div>
              <FieldError
                id={`${errorId}-offset`}
                error={wrong.offset ? reason('offset') : null}
                place="end"
                along
              />
            </section>
          </div>
          <div className="dlg-panel" role="tabpanel" hidden={tab !== 'spacing'}>
            <section className="dlg-group">
              <div className="dlg-grid">
                <PickField
                  label={t('ribbonTdCharSpacingLabel')}
                  value={v.spacing}
                  options={FONT_SPACINGS.map((k) => ({ value: k, label: spacingLabel[k] }))}
                  // PowerPoint starts from 1 pt where there was no spacing
                  onPick={(spacing) =>
                    set({
                      spacing,
                      ...(spacing === 'normal' || v.spacingBy.trim() ? {} : { spacingBy: '1' }),
                    })
                  }
                />
                <StepField
                  // some languages name the unit in the label; here it stands in the field
                  label={t('ribbonTdSpacingBy').replace(/\s*[(（][^)）]*[)）]/, '')}
                  unit={t('paneFormatPt')}
                  disabled={!v.spacing || v.spacing === 'normal'}
                  value={v.spacing === 'normal' ? '' : v.spacingBy}
                  {...mark('spacingBy')}
                  onChange={(spacingBy) => set({ spacingBy })}
                  onStep={(d) => set({ spacingBy: stepNumber(v.spacingBy, d, SPACING_BY_STEP, 1) })}
                />
                <FieldError
                  id={`${errorId}-spacingBy`}
                  error={spacingWrong === 'spacingBy' ? reason('spacingBy') : null}
                  place="row"
                />
              </div>
              <div className="dlg-kerning">
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={v.kerning === true}
                    ref={(el) => {
                      if (el) el.indeterminate = v.kerning === ''
                    }}
                    onChange={(e) =>
                      set({
                        kerning: e.target.checked,
                        kernFrom: v.kernFrom || String(DEFAULT_KERN_PT),
                      })
                    }
                  />
                  {t('ribbonTdKerning')}
                </label>
                <SpinField
                  disabled={v.kerning !== true}
                  onStep={(d) =>
                    set({ kernFrom: stepNumber(v.kernFrom, d, KERN_STEP, DEFAULT_KERN_PT) })
                  }
                >
                  <input
                    type="text"
                    inputMode="decimal"
                    aria-label={t('ribbonTdKerning')}
                    disabled={v.kerning !== true}
                    value={v.kernFrom}
                    aria-invalid={wrong.kernFrom}
                    aria-describedby={mark('kernFrom', spacingWrong === 'kernFrom').errorId}
                    onChange={(e) => set({ kernFrom: e.target.value })}
                  />
                </SpinField>
                <span>{t('ribbonTdKerningFrom')}</span>
              </div>
              <FieldError
                id={`${errorId}-kernFrom`}
                error={spacingWrong === 'kernFrom' ? reason('kernFrom') : null}
                place="end"
                along
              />
            </section>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={wrongHere} onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

export function ParagraphDialog({
  initial,
  onApply,
  onClose,
}: {
  initial: ParagraphDialogValues
  onApply: (patch: ParagraphDialogPatch) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [v, setV] = useState(initial)
  const set = (part: Partial<ParagraphDialogValues>) => setV((cur) => ({ ...cur, ...part }))
  const alignLabel: Record<ParaAlign, string> = {
    left: t('ribbonTdAlignLeft'),
    center: t('ribbonTdAlignCenter'),
    right: t('ribbonTdAlignRight'),
    justify: t('ribbonTdAlignJustify'),
  }
  const lineLabel: Record<LineSpacingRule, string> = {
    single: t('ribbonTdLineSingle'),
    onePointFive: t('ribbonTdLine15'),
    double: t('ribbonTdLineDouble'),
    exactly: t('ribbonTdLineExactly'),
    multiple: t('ribbonTdLineMultiple'),
  }
  const { show: length, parse, step } = useLengthText()
  // typed lengths are kept as text until they parse, so a half-typed value is not rewritten
  const [beforeText, setBeforeText] = useState(() => length(initial.beforeTextEmu))
  const [by, setBy] = useState(() => length(initial.byEmu))
  const beforeTextEmu = lengthEntry(
    beforeText,
    length(initial.beforeTextEmu),
    initial.beforeTextEmu,
    parse,
  )
  const byEmu = lengthEntry(by, length(initial.byEmu), initial.byEmu, parse)
  const now: ParagraphDialogValues = { ...v, beforeTextEmu, byEmu }
  const wrong = paragraphFieldsWrong(initial, now)
  const valid = !Object.values(wrong).includes(true)
  const errorId = useId()
  // one sentence for the indents, one for the spacing: about the first field that is wrong
  const indentWrong = wrong.beforeText ? 'beforeText' : wrong.by ? 'by' : null
  const spaceWrong = (['before', 'after', 'at'] as const).find((key) => wrong[key]) ?? null
  const mark = (key: ParagraphField) => ({
    invalid: wrong[key],
    errorId:
      key === indentWrong
        ? `${errorId}-indent`
        : key === spaceWrong
          ? `${errorId}-space`
          : undefined,
  })
  const indentReason = (key: 'beforeText' | 'by') =>
    fieldReason(
      t,
      parse(key === 'by' ? by : beforeText),
      indentRange(key, v.special, beforeTextEmu),
      length,
    )
  const spaceReason = (key: 'before' | 'after' | 'at') =>
    fieldReason(
      t,
      typedNumber(v[key]),
      key === 'at' ? lineAtRange(v.line) : PARA_SPACE,
      key === 'at' && v.line === 'multiple' ? undefined : (n) => `${n} ${t('paneFormatPt')}`,
    )
  const specialLabel: Record<SpecialIndent, string> = {
    none: t('ribbonTdSpecialNone'),
    firstLine: t('ribbonTdSpecialFirstLine'),
    hanging: t('ribbonTdSpecialHanging'),
  }
  const apply = () => {
    if (valid) onApply(paragraphDialogPatch(initial, now))
  }
  const points = (label: string, key: 'before' | 'after') => (
    <StepField
      label={label}
      unit={t('paneFormatPt')}
      value={v[key]}
      {...mark(key)}
      onChange={(text) => set({ [key]: text })}
      onStep={(d) => set({ [key]: stepNumber(v[key], d, PARA_SPACE_STEP, 0) })}
    />
  )
  const atKind = v.line === 'multiple' || v.line === 'exactly' ? v.line : null

  return (
    <div className="modal-backdrop" data-keep-edit="">
      <div className="modal dlg txt-dlg para-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonTdParagraphTitle')}</h2>
        <div className="dlg-body" onKeyDown={confirmOnEnter(apply)}>
          <div className="dlg-panel">
            <section className="dlg-group">
              <h3>{fieldLabel(t('ribbonTdGeneral'))}</h3>
              <div className="dlg-grid">
                <PickField
                  label={t('ribbonTdAlignment')}
                  value={v.align}
                  options={ALIGNS.map((a) => ({ value: a, label: alignLabel[a] }))}
                  onPick={(align) => set({ align })}
                />
              </div>
            </section>
            <section className="dlg-group">
              <h3>{fieldLabel(t('ribbonTdIndentation'))}</h3>
              <div className="dlg-grid">
                <StepField
                  label={t('ribbonTdBeforeText')}
                  value={beforeText}
                  {...mark('beforeText')}
                  onChange={setBeforeText}
                  onStep={(d) => setBeforeText(step(beforeText, d))}
                />
                <PickField
                  label={t('ribbonTdSpecial')}
                  className="dlg-field para-second"
                  value={v.special}
                  options={SPECIALS.map((k) => ({ value: k, label: specialLabel[k] }))}
                  onPick={(special) => set({ special })}
                />
                <StepField
                  label={t('ribbonTdBy')}
                  className="dlg-field para-third"
                  disabled={!v.special || v.special === 'none'}
                  value={v.special === 'none' ? '' : by}
                  {...mark('by')}
                  onChange={setBy}
                  onStep={(d) => setBy(step(by, d))}
                />
                <FieldError
                  id={`${errorId}-indent`}
                  error={indentWrong && indentReason(indentWrong)}
                  place="end"
                />
              </div>
            </section>
            <section className="dlg-group">
              <h3>{fieldLabel(t('ribbonTdSpacing'))}</h3>
              <div className="dlg-grid para-spacing">
                {points(t('ribbonTdBefore'), 'before')}
                {points(t('ribbonTdAfter'), 'after')}
                <PickField
                  label={t('ribbonTdLineSpacing')}
                  className="dlg-field para-line"
                  value={v.line}
                  options={LINE_RULES.map((r) => ({ value: r, label: lineLabel[r] }))}
                  onPick={(line) => set({ line, at: lineAtFor(line, initial) })}
                />
                <StepField
                  label={t('ribbonTdLineAt')}
                  className="dlg-field para-third"
                  unit={atKind === 'exactly' ? t('paneFormatPt') : undefined}
                  disabled={!atKind}
                  value={v.at}
                  {...mark('at')}
                  onChange={(at) => set({ at })}
                  onStep={(d) =>
                    atKind &&
                    set({
                      at: stepNumber(v.at, d, LINE_AT_STEP[atKind], atKind === 'exactly' ? 12 : 3),
                    })
                  }
                />
                {/* under the row of the field: Before has the first, After and At the second */}
                <FieldError
                  id={`${errorId}-space`}
                  error={spaceWrong === 'before' ? spaceReason(spaceWrong) : null}
                  place="row"
                />
                <FieldError
                  id={`${errorId}-space`}
                  error={spaceWrong && spaceWrong !== 'before' ? spaceReason(spaceWrong) : null}
                  place="last"
                  moved={spaceWrong === 'before'}
                />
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

const COLUMN_COUNT = { min: 1, max: 16, whole: true }
const NOT_NEGATIVE: FieldRange = { min: 0 }

export function ColumnsDialog({
  initial,
  onApply,
  onClose,
}: {
  initial: ColumnsValues
  /** without the gap when it was left alone */
  onApply: (cols: Partial<ColumnsValues>) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const { show, parse, step } = useLengthText()
  const [count, setCount] = useState(String(initial.count))
  const [gap, setGap] = useState(() => show(initial.gapEmu))
  const n = typedNumber(count)
  const gapEmu = parse(gap)
  const countWrong = n === null || !Number.isInteger(n) || n < 1 || n > COLUMN_COUNT.max
  const gapWrong = gapEmu === null || gapEmu < 0
  const valid = !countWrong && !gapWrong
  const apply = () => {
    if (countWrong || gapWrong) return
    onApply({ count: n, ...(gap === show(initial.gapEmu) ? {} : { gapEmu }) })
  }
  const errorId = useId()
  const sentences = [
    ...new Set([...fieldReasons(t, COLUMN_COUNT), ...fieldReasons(t, NOT_NEGATIVE, show)]),
  ]

  return (
    <div className="modal-backdrop" data-keep-edit="">
      <div className="modal dlg txt-dlg txt-one" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonTdColumns')}</h2>
        <div className="dlg-body" onKeyDown={confirmOnEnter(apply)}>
          <div className="dlg-panel">
            <div className="dlg-grid">
              <Field label={t('ribbonTdColNumber')}>
                <NumberSpin>
                  <input
                    type="number"
                    min={COLUMN_COUNT.min}
                    max={COLUMN_COUNT.max}
                    value={count}
                    autoFocus
                    aria-invalid={countWrong}
                    aria-describedby={countWrong ? errorId : undefined}
                    onChange={(e) => setCount(e.target.value)}
                  />
                </NumberSpin>
              </Field>
              <FieldError
                id={errorId}
                error={countWrong ? fieldReason(t, n, COLUMN_COUNT) : null}
                sentences={sentences}
                place="row"
              />
              <StepField
                label={t('ribbonTdColSpacing')}
                value={gap}
                invalid={gapWrong}
                errorId={gapWrong && !countWrong ? errorId : undefined}
                onChange={setGap}
                onStep={(d) => setGap(step(gap, d))}
              />
              <FieldError
                id={errorId}
                error={gapWrong && !countWrong ? fieldReason(t, gapEmu, NOT_NEGATIVE, show) : null}
                sentences={sentences}
                place="last"
                moved={countWrong}
              />
            </div>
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

export type CellMarginsValues = Record<'l' | 'r' | 't' | 'b', number | null>

const CELL_MARGIN_SIDES = [
  ['l', 'ribbonCellMarginLeft'],
  ['r', 'ribbonCellMarginRight'],
  ['t', 'ribbonCellMarginTop'],
  ['b', 'ribbonCellMarginBottom'],
] as const

/** PowerPoint's six, in its order: the last three also centre the text block across the cell */
export const CELL_ANCHORS = [
  ['top', false, 'paneVAlignTop'],
  ['middle', false, 'paneVAlignMiddle'],
  ['bottom', false, 'paneVAlignBottom'],
  ['top', true, 'ribbonCellVAlignTopCtr'],
  ['middle', true, 'ribbonCellVAlignMiddleCtr'],
  ['bottom', true, 'ribbonCellVAlignBottomCtr'],
] as const
const anchorKey = (anchor: TextAnchor, centered: boolean) => `${anchor}${centered ? '-ctr' : ''}`

/** PowerPoint's five, in the order its dialog lists them */
export const CELL_DIRECTIONS = [
  ['horz', 'paneTextDirH'],
  ['vert270', 'paneTextDirRot270'],
  ['eaVert', 'paneTextDirV'],
  ['vert', 'paneTextDirRot90'],
  ['wordArtVert', 'paneTextDirStacked'],
] as const

export interface CellTextLayoutValues {
  /** EMU; null where the cells differ */
  margins: CellMarginsValues
  /** null where the cells differ */
  anchor: TextAnchor | null
  /** whether the text block is centred across the cell too; null where the cells differ */
  centered: boolean | null
  vert: TextVert | null
}

/** What OK changes: only what was set differently from how the dialog opened */
export interface CellTextLayoutChange {
  margins?: Partial<Record<'l' | 'r' | 't' | 'b', number>>
  anchor?: TextAnchor
  /** given with `anchor`: the entry picked states both */
  centered?: boolean
  vert?: TextVert
}

/**
 * Cell Margins > Custom Margins…: PowerPoint's Cell Text Layout. A margin left
 * blank, or a list left on its blank entry (the cells differ), stays as each cell has it.
 */
export function CellMarginsDialog({
  initial,
  onApply,
  onClose,
}: {
  initial: CellTextLayoutValues
  onApply: (change: CellTextLayoutChange) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const { show, parse, step } = useLengthText()
  const opened = {
    l: show(initial.margins.l),
    r: show(initial.margins.r),
    t: show(initial.margins.t),
    b: show(initial.margins.b),
  }
  const [text, setText] = useState(opened)
  const openedAnchor =
    initial.anchor && initial.centered !== null ? anchorKey(initial.anchor, initial.centered) : ''
  const [anchor, setAnchor] = useState(openedAnchor)
  const [vert, setVert] = useState<TextVert | ''>(initial.vert ?? '')
  const parsed = CELL_MARGIN_SIDES.map(([k]) => {
    const raw = text[k].trim()
    const emu = raw ? parse(raw) : null
    // a field left as it opened keeps the file's exact value, not its rounded display
    const same = text[k] === opened[k]
    return { k, blank: !raw, same, emu, bad: !!raw && !same && (emu === null || emu < 0) }
  })
  const wrong = parsed.find((p) => p.bad)
  const valid = !wrong
  const errorId = useId()
  // Left and Top share the first row, Right and Bottom the second
  const upper = wrong?.k === 'l' || wrong?.k === 't'
  const reason = wrong && fieldReason(t, wrong.emu, NOT_NEGATIVE, show)
  const apply = () => {
    if (!valid) return
    const margins = Object.fromEntries(
      parsed.filter((p) => !p.blank && !p.same).map((p) => [p.k, p.emu!]),
    )
    onApply({
      ...(Object.keys(margins).length ? { margins } : {}),
      ...(anchor && anchor !== openedAnchor
        ? {
            anchor: anchor.replace('-ctr', '') as TextAnchor,
            centered: anchor.endsWith('-ctr'),
          }
        : {}),
      ...(vert && vert !== initial.vert ? { vert } : {}),
    })
  }

  return (
    <div className="modal-backdrop" data-keep-edit="">
      <div className="modal dlg txt-dlg cell-text-layout-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonCellTextLayout')}</h2>
        <div className="dlg-body" onKeyDown={confirmOnEnter(apply)}>
          <div className="dlg-panel">
            <section className="dlg-group">
              <h3>{t('ribbonCellTextLayoutGroup')}</h3>
              <div className="dlg-grid">
                <PickField
                  label={t('ribbonCellVAlign')}
                  className="dlg-field txt-wide"
                  value={anchor}
                  options={CELL_ANCHORS.map(([value, centered, label]) => ({
                    value: anchorKey(value, centered),
                    label: t(label),
                  }))}
                  onPick={setAnchor}
                />
                <PickField<TextVert>
                  label={t('ribbonCellTextDir')}
                  className="dlg-field txt-wide"
                  // a direction the list does not offer shows blank and is kept
                  value={CELL_DIRECTIONS.some(([value]) => value === vert) ? vert : ''}
                  options={CELL_DIRECTIONS.map(([value, label]) => ({ value, label: t(label) }))}
                  onPick={setVert}
                />
              </div>
            </section>
            <section className="dlg-group">
              <h3>{t('ribbonCellInternalMargin')}</h3>
              <div className="dlg-grid cell-margins">
                {CELL_MARGIN_SIDES.map(([k, label], i) => (
                  <StepField
                    key={k}
                    label={t(label)}
                    name={`cell-margin-${k}`}
                    value={text[k]}
                    invalid={parsed[i]!.bad}
                    errorId={wrong?.k === k ? errorId : undefined}
                    onChange={(next) => setText((cur) => ({ ...cur, [k]: next }))}
                    onStep={(d) => setText((cur) => ({ ...cur, [k]: step(cur[k], d) }))}
                  />
                ))}
                <FieldError id={errorId} error={(upper && reason) || null} place="row" />
                <FieldError
                  id={errorId}
                  error={(!upper && reason) || null}
                  place="last"
                  moved={upper}
                />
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

const SPLIT_MAX = 75
const SPLIT_RANGE = { min: 1, max: SPLIT_MAX, whole: true }

/** Split Cells: how many columns and rows each picked cell becomes */
export function SplitCellsDialog({
  onApply,
  onClose,
}: {
  onApply: (cols: number, rows: number) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [text, setText] = useState({ cols: '2', rows: '1' })
  const count = (raw: string) => {
    const n = Number(raw.trim())
    return raw.trim() && Number.isInteger(n) && n >= 1 && n <= SPLIT_MAX ? n : null
  }
  const cols = count(text.cols)
  const rows = count(text.rows)
  const apply = () => {
    if (cols !== null && rows !== null) onApply(cols, rows)
  }
  const errorId = useId()
  const wrong = cols === null ? 'cols' : rows === null ? 'rows' : null
  const errorUnder = (k: 'cols' | 'rows') => (
    <FieldError
      id={errorId}
      error={wrong === k ? fieldReason(t, typedNumber(text[k]), SPLIT_RANGE) : null}
      sentences={fieldReasons(t, SPLIT_RANGE)}
      place={k === 'cols' ? 'row' : 'last'}
      moved={k === 'rows' && wrong === 'cols'}
    />
  )
  const field = (k: 'cols' | 'rows', label: string, value: number | null) => (
    <Field label={label}>
      <NumberSpin>
        <input
          type="number"
          min={1}
          max={SPLIT_MAX}
          value={text[k]}
          autoFocus={k === 'cols'}
          aria-invalid={value === null}
          aria-describedby={wrong === k ? errorId : undefined}
          onChange={(e) => setText((v) => ({ ...v, [k]: e.target.value }))}
        />
      </NumberSpin>
    </Field>
  )

  return (
    <div className="modal-backdrop" data-keep-edit="">
      <div className="modal dlg txt-dlg txt-one" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonTblSplitCells')}</h2>
        <div className="dlg-body" onKeyDown={confirmOnEnter(apply)}>
          <div className="dlg-panel">
            <div className="dlg-grid">
              {field('cols', t('ribbonTblSplitCols'), cols)}
              {errorUnder('cols')}
              {field('rows', t('ribbonTblSplitRows'), rows)}
              {errorUnder('rows')}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={cols === null || rows === null} onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
