/** Format ▸ Font…, Paragraph… and Columns… */
import { useEffect, useId, useState } from 'react'
import { formatLength, parseLengthEmu } from '@genoffice/ui/measurement'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import { unitSuffixes, useMeasurementUnit } from '../measurement-unit'
import { useSystemFontFamilies } from '../system-fonts'
import type { TextVert } from '../../shared/ipc'
import type { TextAnchor } from '../text-direction'
import {
  fontDialogPatch,
  indentEntriesValid,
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
  type SpecialIndent,
} from '../text-dialogs'

const FONT_STYLES: FontStyle[] = ['regular', 'bold', 'italic', 'boldItalic']
const FONT_SPACINGS: FontSpacing[] = ['normal', 'expanded', 'condensed']
// PowerPoint lists its underline styles as line samples, without names
const UNDERLINES: Array<[style: string, sample: string]> = [
  ['sng', '\u2500'.repeat(10)],
  ['dbl', '\u2550'.repeat(10)],
  ['heavy', '\u2501'.repeat(10)],
  ['dotted', '\u2508'.repeat(10)],
  ['dottedHeavy', '\u2509'.repeat(10)],
  ['dash', '\u254c'.repeat(10)],
  ['dashHeavy', '\u254d'.repeat(10)],
  ['dashLong', '\u2500\u2500 '.repeat(4).trim()],
  ['dashLongHeavy', '\u2501\u2501 '.repeat(4).trim()],
  ['dotDash', '\u2500\u00b7'.repeat(5)],
  ['dotDashHeavy', '\u2501\u2022'.repeat(5)],
  ['dotDotDash', '\u2500\u00b7\u00b7'.repeat(4)],
  ['dotDotDashHeavy', '\u2501\u2022\u2022'.repeat(4)],
  ['wavy', '\u223f'.repeat(10)],
  ['wavyHeavy', '\u3030'.repeat(5)],
  ['wavyDbl', '\u2248'.repeat(10)],
]
const ALIGNS: ParaAlign[] = ['left', 'center', 'right', 'justify']
const SPECIALS: SpecialIndent[] = ['none', 'firstLine', 'hanging']
const LINE_RULES: LineSpacingRule[] = ['single', 'onePointFive', 'double', 'exactly', 'multiple']
const TWIPS_PER_EMU = 1 / 635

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
  const apply = () => onApply(fontDialogPatch(initial, v))
  const onEnter = (e: React.KeyboardEvent) => e.key === 'Enter' && apply()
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

  return (
    // data-keep-edit: over a text edit the dialog acts on the saved selection, which a commit would lose
    <div className="modal-backdrop" data-keep-edit="" onClick={onClose}>
      <div className="modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonTdFontTitle')}</h2>
        <div className="dlg-tabs" role="tablist">
          <button role="tab" aria-selected={tab === 'font'} onClick={() => setTab('font')}>
            {t('ribbonTdFontTitle')}
          </button>
          <button role="tab" aria-selected={tab === 'spacing'} onClick={() => setTab('spacing')}>
            {t('ribbonTdCharSpacing')}
          </button>
        </div>
        <div role="tabpanel" hidden={tab !== 'font'}>
          <label>
            {t('ribbonTdLatinFont')}
            <input
              type="text"
              list={listId}
              value={v.family}
              autoFocus
              onChange={(e) => set({ family: e.target.value })}
              onKeyDown={onEnter}
            />
            <datalist id={listId}>
              {families.map((f) => (
                <option key={f} value={f} />
              ))}
            </datalist>
          </label>
          <label>
            {t('ribbonTdAsianFont')}
            <input
              type="text"
              list={asianListId}
              value={v.asianFamily}
              onChange={(e) => set({ asianFamily: e.target.value })}
              onKeyDown={onEnter}
            />
            <datalist id={asianListId}>
              {families.map((f) => (
                <option key={f} value={f} />
              ))}
            </datalist>
          </label>
          <div className="dlg-two-col">
            <label>
              {t('ribbonTdFontStyle')}
              <select value={v.style} onChange={(e) => set({ style: e.target.value as FontStyle })}>
                {v.style === '' && <option value="" />}
                {FONT_STYLES.map((s) => (
                  <option key={s} value={s}>
                    {styleLabel[s]}
                  </option>
                ))}
              </select>
            </label>
            <label>
              {t('ribbonTdSize')}
              <input
                type="text"
                inputMode="decimal"
                value={v.size}
                onChange={(e) => set({ size: e.target.value })}
                onKeyDown={onEnter}
              />
            </label>
          </div>
          <div className="dlg-two-col">
            <label>
              {t('ribbonTdFontColor')}
              <input
                type="color"
                value={v.color ?? '#000000'}
                onChange={(e) => set({ color: e.target.value })}
              />
            </label>
            <label>
              {t('ribbonTdUnderlineStyle')}
              <select
                value={listed ? v.underlineStyle : ''}
                onChange={(e) => set({ underlineStyle: e.target.value })}
              >
                {!listed && <option value="" />}
                <option value="none">{t('ribbonTdSpecialNone')}</option>
                {UNDERLINES.map(([style, sample]) => (
                  <option key={style} value={style}>
                    {sample}
                  </option>
                ))}
              </select>
            </label>
          </div>
          <div className="dlg-two-col">
            <label>
              {t('ribbonTdUnderlineColor')}
              <input
                type="color"
                disabled={noUnderline || !v.underlineColor}
                value={v.underlineColor || v.color || '#000000'}
                onChange={(e) => set({ underlineColor: e.target.value })}
              />
            </label>
            <label className="dlg-check">
              <input
                type="checkbox"
                disabled={noUnderline}
                checked={v.underlineColor === ''}
                ref={(el) => {
                  if (el) el.indeterminate = v.underlineColor === null
                }}
                onChange={(e) =>
                  set({ underlineColor: e.target.checked ? '' : v.color || '#000000' })
                }
              />
              {t('ribbonTdAutomatic')}
            </label>
          </div>
          <fieldset className="dlg-group">
            <legend>{t('ribbonTdEffects')}</legend>
            <div className="dlg-check-grid">
              {strike('single', t('ribbonStrikethrough'))}
              {cap('small', t('ribbonTdSmallCaps'))}
              {strike('double', t('ribbonTdDoubleStrike'))}
              {cap('all', t('ribbonTdAllCaps'))}
              {script('super', t('ribbonSuperscript'))}
              {script('sub', t('ribbonSubscript'))}
            </div>
            <label>
              {t('ribbonTdOffset')}
              <input
                type="text"
                inputMode="decimal"
                value={v.offset === '' ? '' : `${v.offset.replace('%', '')}%`}
                onChange={(e) => set({ offset: e.target.value.replace('%', '') })}
                onKeyDown={onEnter}
              />
            </label>
          </fieldset>
        </div>
        <div role="tabpanel" hidden={tab !== 'spacing'}>
          <div className="dlg-two-col">
            <label>
              {t('ribbonTdCharSpacingLabel')}
              <select
                value={v.spacing}
                onChange={(e) => set({ spacing: e.target.value as FontSpacing })}
              >
                {!v.spacing && <option value="" />}
                {FONT_SPACINGS.map((k) => (
                  <option key={k} value={k}>
                    {spacingLabel[k]}
                  </option>
                ))}
              </select>
            </label>
            <label>
              {t('ribbonTdSpacingBy')}
              <input
                type="text"
                inputMode="decimal"
                placeholder={t('paneFormatPt')}
                disabled={!v.spacing || v.spacing === 'normal'}
                value={v.spacing === 'normal' ? '' : v.spacingBy}
                onChange={(e) => set({ spacingBy: e.target.value })}
                onKeyDown={onEnter}
              />
            </label>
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
            <input
              type="text"
              inputMode="decimal"
              aria-label={t('ribbonTdKerning')}
              disabled={v.kerning !== true}
              value={v.kernFrom}
              onChange={(e) => set({ kernFrom: e.target.value })}
              onKeyDown={onEnter}
            />
            <span>{t('ribbonTdKerningFrom')}</span>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" onClick={apply}>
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
  const unit = useMeasurementUnit()
  const suffixes = unitSuffixes(t)
  const length = (emu: number | null) =>
    emu === null ? '' : formatLength(emu * TWIPS_PER_EMU, unit, suffixes[unit])
  // typed lengths are kept as text until they parse, so a half-typed value is not rewritten
  const [beforeText, setBeforeText] = useState(() => length(initial.beforeTextEmu))
  const [by, setBy] = useState(() => length(initial.byEmu))
  const parse = (text: string) => parseLengthEmu(text, unit, suffixes)
  const beforeTextEmu = lengthEntry(
    beforeText,
    length(initial.beforeTextEmu),
    initial.beforeTextEmu,
    parse,
  )
  const byEmu = lengthEntry(by, length(initial.byEmu), initial.byEmu, parse)
  const valid = indentEntriesValid(beforeTextEmu, v.special, byEmu)
  const specialLabel: Record<SpecialIndent, string> = {
    none: t('ribbonTdSpecialNone'),
    firstLine: t('ribbonTdSpecialFirstLine'),
    hanging: t('ribbonTdSpecialHanging'),
  }
  const apply = () => {
    if (valid) onApply(paragraphDialogPatch(initial, { ...v, beforeTextEmu, byEmu }))
  }
  const points = (label: string, key: 'before' | 'after') => (
    <label>
      {label}
      <input
        type="text"
        inputMode="decimal"
        placeholder={t('paneFormatPt')}
        value={v[key]}
        onChange={(e) => set({ [key]: e.target.value })}
        onKeyDown={(e) => e.key === 'Enter' && apply()}
      />
    </label>
  )

  return (
    <div className="modal-backdrop" data-keep-edit="" onClick={onClose}>
      <div className="modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonTdParagraphTitle')}</h2>
        <fieldset className="dlg-group">
          <legend>{t('ribbonTdGeneral')}</legend>
          <label>
            {t('ribbonTdAlignment')}
            <select
              value={v.align}
              autoFocus
              onChange={(e) => set({ align: e.target.value as ParaAlign })}
            >
              {v.align === '' && <option value="" />}
              {ALIGNS.map((a) => (
                <option key={a} value={a}>
                  {alignLabel[a]}
                </option>
              ))}
            </select>
          </label>
        </fieldset>
        <fieldset className="dlg-group">
          <legend>{t('ribbonTdIndentation')}</legend>
          <label>
            {t('ribbonTdBeforeText')}
            <input
              type="text"
              inputMode="decimal"
              value={beforeText}
              aria-invalid={Number.isNaN(beforeTextEmu)}
              onChange={(e) => setBeforeText(e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && apply()}
            />
          </label>
          <div className="dlg-two-col">
            <label>
              {t('ribbonTdSpecial')}
              <select
                value={v.special}
                onChange={(e) => set({ special: e.target.value as SpecialIndent })}
              >
                {v.special === '' && <option value="" />}
                {SPECIALS.map((k) => (
                  <option key={k} value={k}>
                    {specialLabel[k]}
                  </option>
                ))}
              </select>
            </label>
            <label>
              {t('ribbonTdBy')}
              <input
                type="text"
                inputMode="decimal"
                disabled={!v.special || v.special === 'none'}
                value={v.special === 'none' ? '' : by}
                aria-invalid={Number.isNaN(byEmu)}
                onChange={(e) => setBy(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && apply()}
              />
            </label>
          </div>
        </fieldset>
        <fieldset className="dlg-group">
          <legend>{t('ribbonTdSpacing')}</legend>
          <div className="dlg-two-col">
            {points(t('ribbonTdBefore'), 'before')}
            {points(t('ribbonTdAfter'), 'after')}
          </div>
          <div className="dlg-two-col">
            <label>
              {t('ribbonTdLineSpacing')}
              <select
                value={v.line}
                onChange={(e) => {
                  const line = e.target.value as LineSpacingRule
                  set({ line, at: lineAtFor(line, initial) })
                }}
              >
                <option value="" />
                {LINE_RULES.map((r) => (
                  <option key={r} value={r}>
                    {lineLabel[r]}
                  </option>
                ))}
              </select>
            </label>
            <label>
              {t('ribbonTdLineAt')}
              <input
                type="text"
                inputMode="decimal"
                disabled={v.line !== 'multiple' && v.line !== 'exactly'}
                value={v.at}
                onChange={(e) => set({ at: e.target.value })}
                onKeyDown={(e) => e.key === 'Enter' && apply()}
              />
            </label>
          </div>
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

export function ColumnsDialog({
  initial,
  onApply,
  onClose,
}: {
  initial: ColumnsValues
  onApply: (cols: ColumnsValues) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const unit = useMeasurementUnit()
  const suffixes = unitSuffixes(t)
  const [count, setCount] = useState(String(initial.count))
  const [gap, setGap] = useState(() =>
    formatLength(initial.gapEmu * TWIPS_PER_EMU, unit, suffixes[unit]),
  )
  const n = Number(count)
  const gapEmu = parseLengthEmu(gap, unit, suffixes)
  const valid = Number.isInteger(n) && n >= 1 && n <= 16 && gapEmu !== null && gapEmu >= 0
  const apply = () => {
    if (valid) onApply({ count: n, gapEmu: gapEmu })
  }
  const onEnter = (e: React.KeyboardEvent) => e.key === 'Enter' && apply()

  return (
    <div className="modal-backdrop" data-keep-edit="" onClick={onClose}>
      <div className="modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonTdColumns')}</h2>
        <div className="dlg-two-col">
          <label>
            {t('ribbonTdColNumber')}
            <input
              type="number"
              min={1}
              max={16}
              value={count}
              autoFocus
              onChange={(e) => setCount(e.target.value)}
              onKeyDown={onEnter}
            />
          </label>
          <label>
            {t('ribbonTdColSpacing')}
            <input
              type="text"
              inputMode="decimal"
              value={gap}
              aria-invalid={gapEmu === null}
              onChange={(e) => setGap(e.target.value)}
              onKeyDown={onEnter}
            />
          </label>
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
  const unit = useMeasurementUnit()
  const suffixes = unitSuffixes(t)
  const show = (emu: number | null) =>
    emu === null ? '' : formatLength(emu * TWIPS_PER_EMU, unit, suffixes[unit])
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
    const emu = raw ? parseLengthEmu(raw, unit, suffixes) : null
    // a field left as it opened keeps the file's exact value, not its rounded display
    const same = text[k] === opened[k]
    return { k, blank: !raw, same, emu, bad: !!raw && !same && (emu === null || emu < 0) }
  })
  const valid = parsed.every((p) => !p.bad)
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
  const onEnter = (e: React.KeyboardEvent) => e.key === 'Enter' && apply()

  return (
    <div className="modal-backdrop" data-keep-edit="" onClick={onClose}>
      <div
        className="modal cell-text-layout-dlg"
        {...dialogProps}
        onClick={(e) => e.stopPropagation()}
      >
        <h2 id={titleId}>{t('ribbonCellTextLayout')}</h2>
        <fieldset>
          <legend>{t('ribbonCellTextLayoutGroup')}</legend>
          <label>
            {t('ribbonCellVAlign')}
            <select
              name="cell-anchor"
              autoFocus
              value={anchor}
              onChange={(e) => setAnchor(e.target.value)}
            >
              {anchor === '' && <option value="" />}
              {CELL_ANCHORS.map(([value, centered, label]) => (
                <option key={anchorKey(value, centered)} value={anchorKey(value, centered)}>
                  {t(label)}
                </option>
              ))}
            </select>
          </label>
          <label>
            {t('ribbonCellTextDir')}
            <select
              name="cell-direction"
              value={vert}
              onChange={(e) => setVert(e.target.value as TextVert)}
            >
              {(vert === '' || !CELL_DIRECTIONS.some(([v]) => v === vert)) && (
                <option value={vert} />
              )}
              {CELL_DIRECTIONS.map(([value, label]) => (
                <option key={value} value={value}>
                  {t(label)}
                </option>
              ))}
            </select>
          </label>
        </fieldset>
        <fieldset>
          <legend>{t('ribbonCellInternalMargin')}</legend>
          {[0, 2].map((from) => (
            <div key={from} className="dlg-two-col">
              {CELL_MARGIN_SIDES.slice(from, from + 2).map(([k, label], i) => (
                <label key={k}>
                  {t(label)}
                  <input
                    type="text"
                    inputMode="decimal"
                    name={`cell-margin-${k}`}
                    value={text[k]}
                    aria-invalid={parsed[from + i]!.bad}
                    onChange={(e) => setText((v) => ({ ...v, [k]: e.target.value }))}
                    onKeyDown={onEnter}
                  />
                </label>
              ))}
            </div>
          ))}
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

const SPLIT_MAX = 75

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
  const field = (k: 'cols' | 'rows', label: string, value: number | null) => (
    <label>
      {label}
      <input
        type="number"
        min={1}
        max={SPLIT_MAX}
        value={text[k]}
        autoFocus={k === 'cols'}
        aria-invalid={value === null}
        onChange={(e) => setText((v) => ({ ...v, [k]: e.target.value }))}
        onKeyDown={(e) => e.key === 'Enter' && apply()}
      />
    </label>
  )

  return (
    <div className="modal-backdrop" data-keep-edit="" onClick={onClose}>
      <div className="modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonTblSplitCells')}</h2>
        <div className="dlg-two-col">
          {field('cols', t('ribbonTblSplitCols'), cols)}
          {field('rows', t('ribbonTblSplitRows'), rows)}
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={cols === null || rows === null} onClick={apply}>
            {t('ribbonInsert')}
          </button>
        </div>
      </div>
    </div>
  )
}
