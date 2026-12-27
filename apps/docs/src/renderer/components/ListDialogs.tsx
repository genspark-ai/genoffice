import { useMemo, useRef, useState } from 'react'
import type { ChangeEvent, ReactNode } from 'react'
import { Dropdown, SpinField, stepOnGrid } from '@genoffice/ui'
import { formatNumber, type CustomNumberingLevel, type StyleInfo } from '@genoffice/docx-engine'
import { useI18n, type StringKey } from '../i18n/locale'
import { fontFamiliesFor } from '../font-list'
import { useSystemFontFamilies } from '../system-fonts'
import { ColorDropdown } from './ColorDropdown'
import { useModalKeys } from './modal-keys'
import { LengthInput } from './LengthInput'
import {
  BULLET_LIBRARY,
  LIST_NUM_FMTS,
  MULTILEVEL_LIBRARY,
  bulletPresetLevels,
  numFmtSample,
  numberPresetLevels,
  previewLevelText,
} from '../list-presets'
import { nineListLevels } from '../list-styles'

/** `style` is the multilevel dialog naming a new list style, `styleModify` the same dialog on an existing one */
export type ListDialogKind =
  'bullet' | 'number' | 'multi' | 'value' | 'indents' | 'style' | 'styleModify'

type Suff = NonNullable<CustomNumberingLevel['suff']>
type Jc = NonNullable<CustomNumberingLevel['lvlJc']>

const SUFF_OPTIONS: Array<{ value: Suff; labelKey: StringKey }> = [
  { value: 'tab', labelKey: 'ribbonFollowTab' },
  { value: 'space', labelKey: 'ribbonFollowSpace' },
  { value: 'nothing', labelKey: 'ribbonFollowNothing' },
]
const JC_OPTIONS: Array<{ value: Jc; labelKey: StringKey }> = [
  { value: 'left', labelKey: 'appAlignLeft' },
  { value: 'center', labelKey: 'appAlignCenter' },
  { value: 'right', labelKey: 'appAlignRight' },
]

/** Unicode bullets grouped the way Word's Symbol dialog subsets read */
const BULLET_SYMBOLS =
  '•◦▪▫■□●○◆◇▶▷►‣⁃‐–—' + '→⇒➢➤➔➜➡✓✔✗✘★☆✦✧✩✪✳' + '❀❈❍❖❤♥♦♣♠☺☀☁☂☎✉✎✑✒' + '†‡§¶°»›◈◉◎⬤⬛⬜⬥'

/** list geometry fields: Word bounds them by the page (0–22") */
const MAX_LIST_TWIPS = 31680
const START_STEP = { step: 1, min: 0, max: Infinity }

function Modal({
  title,
  className,
  onClose,
  onOk,
  okDisabled,
  extra,
  wide,
  children,
}: {
  title: string
  className: string
  onClose: () => void
  onOk: () => void
  okDisabled?: boolean
  /** a button at the lower left */
  extra?: ReactNode
  /** the dialog brings its own columns */
  wide?: boolean
  children: ReactNode
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <div
        className={`modal dlg fmt-dlg list-dialog ${className}`}
        role="dialog"
        aria-label={title}
      >
        <h2>{title}</h2>
        <div className="dlg-body">
          <div className={wide ? undefined : 'dlg-panel fmt-one'}>{children}</div>
        </div>
        <div className="modal-actions">
          {extra}
          <button type="button" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button type="button" className="primary" onClick={onOk} disabled={okDisabled}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

function NumFmtDropdown({
  value,
  withBullet,
  onPick,
}: {
  value: string
  withBullet?: boolean
  onPick: (numFmt: string) => void
}) {
  const { t } = useI18n()
  const options = useMemo(() => {
    const fmts: string[] = withBullet ? ['bullet', ...LIST_NUM_FMTS] : [...LIST_NUM_FMTS]
    if (!fmts.includes(value)) fmts.unshift(value)
    return fmts.map((f) => ({ value: f, label: numFmtSample(f) }))
  }, [value, withBullet])
  return (
    <Dropdown
      value={value}
      ariaLabel={t('ribbonListNumStyle')}
      options={options}
      onPick={onPick}
      className="list-dialog-fmt"
    />
  )
}

/** Marker font / size / color / weight (the level's w:rPr); empty = follow the text */
function MarkerFontFields({
  level,
  onChange,
}: {
  level: CustomNumberingLevel
  onChange: (patch: Partial<CustomNumberingLevel>) => void
}) {
  const { t, lang } = useI18n()
  const { families: systemFamilies, load } = useSystemFontFamilies()
  const fontOptions = useMemo(() => {
    const names = new Set<string>([...fontFamiliesFor(lang), ...systemFamilies])
    if (level.font) names.add(level.font)
    return [
      { value: '', label: t('ribbonAuto') },
      ...[...names].map((f) => ({ value: f, label: f })),
    ]
  }, [lang, systemFamilies, level.font, t])
  return (
    <div className="list-marker-font" onMouseEnter={load}>
      <label className="fld dlg-field fmt-above">
        <span className="dlg-label">{t('ribbonBulletFont')}</span>
        <Dropdown
          value={level.font ?? ''}
          ariaLabel={t('ribbonBulletFont')}
          options={fontOptions}
          onPick={(font) => onChange({ font: font || undefined })}
          className="list-dialog-fontname"
        />
      </label>
      <label className="fld list-dialog-num dlg-field fmt-above">
        <span className="dlg-label">{t('ribbonMarkerSizePt')}</span>
        <input
          type="number"
          min={1}
          max={400}
          step={0.5}
          placeholder={t('ribbonAuto')}
          value={level.szHalfPoints ? level.szHalfPoints / 2 : ''}
          onChange={(e) => {
            const v = parseFloat(e.target.value)
            onChange({
              szHalfPoints: Number.isFinite(v) && v > 0 ? Math.round(v * 2) : undefined,
            })
          }}
        />
      </label>
      <div className="fld list-dialog-num dlg-field fmt-above">
        <span className="dlg-label">{t('ribbonMarkerColor')}</span>
        <ColorDropdown
          value={level.color ?? null}
          autoLabel={t('ribbonAutomatic')}
          ariaLabel={t('ribbonMarkerColor')}
          onPick={(hex) => onChange({ color: hex ?? undefined })}
        />
      </div>
      <div className="fmt-inline">
        <label className="font-check dlg-check">
          <input
            type="checkbox"
            checked={!!level.bold}
            onChange={(e) => onChange({ bold: e.target.checked || undefined })}
          />
          <span>{t('ribbonMarkerBold')}</span>
        </label>
        <label className="font-check dlg-check">
          <input
            type="checkbox"
            checked={!!level.italic}
            onChange={(e) => onChange({ italic: e.target.checked || undefined })}
          />
          <span>{t('ribbonMarkerItalic')}</span>
        </label>
      </div>
    </div>
  )
}

/** Word's Font… beside the number: unfolds the marker's font fields under it */
function FontToggle({ open, onToggle }: { open: boolean; onToggle: () => void }) {
  const { t } = useI18n()
  return (
    <button type="button" className="fmt-btn" aria-expanded={open} onClick={onToggle}>
      {t('appFontMenu')}
    </button>
  )
}

function LevelPreview({
  levels,
  picSrc,
  count = 3,
}: {
  levels: CustomNumberingLevel[]
  picSrc?: string
  count?: number
}) {
  const { t } = useI18n()
  const first = levels[0]
  const style = {
    fontFamily: first?.font,
    color: first?.color ? `#${first.color}` : undefined,
    fontWeight: first?.bold ? 700 : undefined,
    fontStyle: first?.italic ? 'italic' : undefined,
    fontSize: first?.szHalfPoints ? `${first.szHalfPoints / 2}pt` : undefined,
  }
  return (
    <div className="list-dialog-preview dlg-preview" aria-label={t('ribbonListPreviewCol')}>
      {Array.from({ length: count }, (_, row) => {
        const value = (first?.start ?? 1) + row
        const text =
          first?.numFmt === 'bullet'
            ? first.lvlText
            : (first?.lvlText ?? '').replace(/%1/g, formatNumber(value, first?.numFmt ?? 'decimal'))
        return (
          <div key={row} className="list-dialog-preview-row">
            {picSrc ? (
              <img src={picSrc} alt="" className="list-dialog-preview-pic" />
            ) : (
              <span className="list-dialog-preview-marker" style={style}>
                {text}
              </span>
            )}
            <span className="list-gallery-preview-line" />
          </div>
        )
      })}
    </div>
  )
}

/* ================= Set Numbering Value ================= */

export function SetNumberingValueDialog({
  numFmt,
  lvlText,
  currentValue,
  canContinue,
  onApply,
  onClose,
}: {
  numFmt: string
  lvlText: string
  /** the number the caret's item shows now */
  currentValue: number
  canContinue: boolean
  onApply: (mode: 'restart' | 'continue', value: number | undefined) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [mode, setMode] = useState<'restart' | 'continue'>('restart')
  const [advance, setAdvance] = useState(false)
  const [value, setValue] = useState(currentValue)
  const valueEnabled = mode === 'restart' || advance
  const preview = lvlText.replace(/%\d/g, formatNumber(valueEnabled ? value : currentValue, numFmt))
  return (
    <Modal
      title={t('ribbonSetNumberingValue')}
      className="list-value-dialog"
      onClose={onClose}
      onOk={() => onApply(mode, valueEnabled ? value : undefined)}
    >
      <div className="dlg-check-list">
        <label className="font-check dlg-check">
          <input
            type="radio"
            name="list-value-mode"
            checked={mode === 'restart'}
            onChange={() => setMode('restart')}
          />
          <span>{t('ribbonStartNewList')}</span>
        </label>
        <label className="font-check dlg-check">
          <input
            type="radio"
            name="list-value-mode"
            disabled={!canContinue}
            checked={mode === 'continue'}
            onChange={() => setMode('continue')}
          />
          <span>{t('ribbonContinuePreviousList')}</span>
        </label>
        <label className="font-check list-dialog-indent dlg-check">
          <input
            type="checkbox"
            disabled={mode !== 'continue'}
            checked={mode === 'continue' && advance}
            onChange={(e) => setAdvance(e.target.checked)}
          />
          <span>{t('ribbonAdvanceValue')}</span>
        </label>
      </div>
      <div className="dlg-grid">
        <label className="fld list-dialog-num dlg-field">
          <span className="dlg-label">{t('ribbonSetValueTo')}</span>
          <SpinField
            disabled={!valueEnabled}
            onStep={(d) => setValue(stepOnGrid(value, d, { step: 1, min: 0, max: 32767 }))}
          >
            <input
              type="number"
              min={0}
              max={32767}
              disabled={!valueEnabled}
              value={value}
              onChange={(e) => setValue(Math.max(0, Math.floor(Number(e.target.value) || 0)))}
            />
          </SpinField>
        </label>
      </div>
      <div className="list-dialog-preview-line">
        <span>{t('ribbonListPreviewCol')}</span>
        <strong>{preview}</strong>
      </div>
    </Modal>
  )
}

/* ================= Adjust List Indents ================= */

export function AdjustListIndentsDialog({
  level,
  onApply,
  onClose,
}: {
  level: CustomNumberingLevel
  onApply: (patch: Partial<CustomNumberingLevel>) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const hanging = level.hanging ?? 0
  const [markerTwips, setMarkerTwips] = useState(Math.max(0, level.indentLeft - hanging))
  const [textTwips, setTextTwips] = useState(level.indentLeft)
  const [suff, setSuff] = useState<Suff>(level.suff ?? 'tab')
  const [addTab, setAddTab] = useState(level.tabStop !== undefined)
  const [tabTwips, setTabTwips] = useState(level.tabStop ?? level.indentLeft)
  const apply = () => {
    const indentLeft = textTwips
    const marker = Math.min(markerTwips, indentLeft)
    onApply({
      indentLeft,
      hanging: indentLeft - marker,
      suff,
      tabStop: suff === 'tab' && addTab ? tabTwips : undefined,
    })
  }
  const num = (value: number, set: (v: number) => void, label: string) => (
    <label className="fld list-dialog-num dlg-field">
      <span className="dlg-label">{label}</span>
      <SpinField>
        <LengthInput
          value={value}
          min={0}
          max={MAX_LIST_TWIPS}
          ariaLabel={label}
          live
          onCommit={(twips) => set(twips ?? 0)}
        />
      </SpinField>
    </label>
  )
  return (
    <Modal
      title={t('ribbonAdjustListIndents')}
      className="list-indents-dialog"
      onClose={onClose}
      onOk={apply}
    >
      <div className="dlg-grid">
        {num(markerTwips, setMarkerTwips, t('ribbonNumberPosition'))}
        {num(textTwips, setTextTwips, t('ribbonTextIndent'))}
        <label className="fld dlg-field">
          <span className="dlg-label">{t('ribbonFollowNumberWith')}</span>
          <Dropdown
            value={suff}
            ariaLabel={t('ribbonFollowNumberWith')}
            options={SUFF_OPTIONS.map((o) => ({ value: o.value, label: t(o.labelKey) }))}
            onPick={setSuff}
          />
        </label>
      </div>
      <div className="dlg-check-list">
        <label className="font-check dlg-check">
          <input
            type="checkbox"
            disabled={suff !== 'tab'}
            checked={suff === 'tab' && addTab}
            onChange={(e) => setAddTab(e.target.checked)}
          />
          <span>{t('ribbonAddTabStopAt')}</span>
        </label>
      </div>
      {suff === 'tab' && addTab && (
        <div className="dlg-grid">{num(tabTwips, setTabTwips, t('ribbonAddTabStopAt'))}</div>
      )}
    </Modal>
  )
}

/* ================= Define New Bullet ================= */

export interface BulletPicture {
  base64: string
  mime: 'image/png' | 'image/jpeg' | 'image/gif'
}

/** the marker formatting a define dialog owns; pattern, glyph and geometry come from the preset helpers */
function markerExtras(level: CustomNumberingLevel): Partial<CustomNumberingLevel> {
  const out: Partial<CustomNumberingLevel> = {}
  if (level.font) out.font = level.font
  if (level.szHalfPoints) out.szHalfPoints = level.szHalfPoints
  if (level.color) out.color = level.color
  if (level.bold) out.bold = true
  if (level.italic) out.italic = true
  if (level.lvlJc && level.lvlJc !== 'left') out.lvlJc = level.lvlJc
  return out
}

export function DefineBulletDialog({
  ilvl = 0,
  initial,
  onApply,
  onClose,
}: {
  /** the caret's list level: Word's Define New Bullet changes that level */
  ilvl?: number
  initial?: CustomNumberingLevel
  /** the picture stays in dialog state until OK, so Cancel leaves nothing behind */
  onApply: (levels: CustomNumberingLevel[], picture: BulletPicture | null) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [level, setLevel] = useState<CustomNumberingLevel>(
    initial ?? {
      numFmt: 'bullet',
      lvlText: '\u2022',
      indentLeft: 720,
      hanging: 360,
      lvlJc: 'left',
    },
  )
  const [picture, setPicture] = useState<BulletPicture | null>(null)
  const [usePicture, setUsePicture] = useState(false)
  const [allSymbols, setAllSymbols] = useState(false)
  const [fontOpen, setFontOpen] = useState(false)
  const file = useRef<HTMLInputElement>(null)
  // a bullet from outside the library takes the last tile
  const tiles = BULLET_LIBRARY.includes(level.lvlText)
    ? BULLET_LIBRARY
    : [...BULLET_LIBRARY.slice(0, -1), level.lvlText]
  const patch = (p: Partial<CustomNumberingLevel>) => setLevel((l) => ({ ...l, ...p }))
  const onFile = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]
    if (!file) return
    const mime = file.type
    if (mime !== 'image/png' && mime !== 'image/jpeg' && mime !== 'image/gif') return
    const bytes = new Uint8Array(await file.arrayBuffer())
    let bin = ''
    for (const b of bytes) bin += String.fromCharCode(b)
    setPicture({ base64: btoa(bin), mime })
    setUsePicture(true)
  }
  const apply = () => {
    onApply(
      bulletPresetLevels(level.lvlText, markerExtras(level), ilvl),
      usePicture ? picture : null,
    )
  }
  return (
    <Modal
      title={t('ribbonDefineNewBullet')}
      className="list-bullet-dialog"
      onClose={onClose}
      onOk={apply}
      wide
    >
      <div className="list-def-cols">
        <div className="dlg-panel fmt-one">
          <div className="dlg-group">
            <h3>{t('ribbonBulletCharacter')}</h3>
            <div
              className={
                allSymbols ? 'list-dialog-symbols' : 'list-dialog-symbols list-dialog-tiles'
              }
              role="listbox"
              aria-label={t('ribbonBulletCharacter')}
            >
              {(allSymbols ? [...BULLET_SYMBOLS] : tiles).map((ch) => {
                const selected = !usePicture && level.lvlText === ch
                return (
                  <button
                    key={ch}
                    type="button"
                    role="option"
                    aria-selected={selected}
                    className={selected ? 'selected' : undefined}
                    style={{ fontFamily: level.font }}
                    onClick={() => {
                      setUsePicture(false)
                      patch({ lvlText: ch })
                    }}
                  >
                    {ch}
                  </button>
                )
              })}
              {picture !== null && (
                <button
                  type="button"
                  role="option"
                  aria-label={t('ribbonBulletPicture')}
                  aria-selected={usePicture}
                  className={usePicture ? 'selected' : undefined}
                  onClick={() => setUsePicture(true)}
                >
                  <img
                    src={`data:${picture.mime};base64,${picture.base64}`}
                    alt=""
                    className="list-dialog-preview-pic"
                  />
                </button>
              )}
            </div>
            <div className="list-def-buttons">
              <FontToggle open={fontOpen} onToggle={() => setFontOpen((v) => !v)} />
              <button
                type="button"
                className="fmt-btn"
                aria-expanded={allSymbols}
                onClick={() => setAllSymbols((v) => !v)}
              >
                {t('ribbonBulletSymbol')}…
              </button>
              <button
                type="button"
                className="fmt-btn"
                title={t('ribbonChooseImage')}
                onClick={() => file.current?.click()}
              >
                {t('ribbonBulletPicture')}…
              </button>
              <input
                ref={file}
                type="file"
                className="list-def-file"
                accept="image/png,image/jpeg,image/gif"
                onChange={onFile}
              />
              {usePicture && (
                <span className="list-dialog-hint">{t('ribbonPictureBulletChosen')}</span>
              )}
            </div>
            {allSymbols && (
              <div className="dlg-grid list-def-char">
                <label className="fld list-dialog-num dlg-field">
                  <span className="dlg-label">{t('ribbonBulletCharacter')}</span>
                  <input
                    value={level.lvlText}
                    maxLength={2}
                    onChange={(e) => {
                      setUsePicture(false)
                      patch({ lvlText: [...e.target.value].slice(0, 1).join('') || '•' })
                    }}
                  />
                </label>
              </div>
            )}
            {fontOpen && <MarkerFontFields level={level} onChange={patch} />}
          </div>
          <div className="dlg-group">
            <h3>{t('ribbonListBulletPosition')}</h3>
            <div className="dlg-grid">
              <label className="fld dlg-field">
                <span className="dlg-label">{t('ribbonListAlignment')}</span>
                <Dropdown
                  value={level.lvlJc ?? 'left'}
                  ariaLabel={t('ribbonListAlignment')}
                  options={JC_OPTIONS.map((o) => ({ value: o.value, label: t(o.labelKey) }))}
                  onPick={(lvlJc) => patch({ lvlJc })}
                />
              </label>
            </div>
          </div>
        </div>
        <LevelPreview
          levels={[level]}
          picSrc={
            usePicture && picture ? `data:${picture.mime};base64,${picture.base64}` : undefined
          }
        />
      </div>
    </Modal>
  )
}

/* ================= Define New Number Format ================= */

export function DefineNumberFormatDialog({
  ilvl = 0,
  initial,
  onApply,
  onClose,
}: {
  /** the caret's list level: the defined format lands there */
  ilvl?: number
  initial?: CustomNumberingLevel
  onApply: (levels: CustomNumberingLevel[]) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [level, setLevel] = useState<CustomNumberingLevel>(
    initial ?? { numFmt: 'decimal', lvlText: '%1.', indentLeft: 720, hanging: 360, start: 1 },
  )
  const [fontOpen, setFontOpen] = useState(false)
  const patch = (p: Partial<CustomNumberingLevel>) => setLevel((l) => ({ ...l, ...p }))
  return (
    <Modal
      title={t('ribbonDefineNewNumber')}
      className="list-number-dialog"
      onClose={onClose}
      onOk={() =>
        onApply(
          numberPresetLevels(
            level.numFmt,
            level.lvlText,
            { ...markerExtras(level), start: level.start ?? 1 },
            ilvl,
          ),
        )
      }
      wide
    >
      <div className="list-def-cols">
        <div className="dlg-panel fmt-one">
          <div className="dlg-group">
            <h3>{t('ribbonListFormatText')}</h3>
            <div className="list-def-format">
              <input
                className="dlg-input"
                value={level.lvlText}
                onChange={(e) => patch({ lvlText: e.target.value })}
                aria-label={t('ribbonListFormatText')}
              />
              <FontToggle open={fontOpen} onToggle={() => setFontOpen((v) => !v)} />
            </div>
            {fontOpen && <MarkerFontFields level={level} onChange={patch} />}
            <div className="list-def-style">
              <label className="fld dlg-field fmt-above">
                <span className="dlg-label">{t('ribbonListNumStyle')}</span>
                <NumFmtDropdown value={level.numFmt} onPick={(numFmt) => patch({ numFmt })} />
              </label>
              <label className="fld list-dialog-num dlg-field fmt-above">
                <span className="dlg-label">{t('ribbonListStartAt')}</span>
                <SpinField
                  onStep={(d) => patch({ start: stepOnGrid(level.start ?? 1, d, START_STEP) })}
                >
                  <input
                    type="number"
                    min={0}
                    value={level.start ?? 1}
                    onChange={(e) =>
                      patch({ start: Math.max(0, Math.floor(Number(e.target.value) || 0)) })
                    }
                  />
                </SpinField>
              </label>
            </div>
          </div>
          <div className="dlg-group">
            <h3>{t('ribbonNumberPosition')}</h3>
            <div className="dlg-grid">
              <label className="fld dlg-field">
                <span className="dlg-label">{t('ribbonListAlignment')}</span>
                <Dropdown
                  value={level.lvlJc ?? 'left'}
                  ariaLabel={t('ribbonListAlignment')}
                  options={JC_OPTIONS.map((o) => ({ value: o.value, label: t(o.labelKey) }))}
                  onPick={(lvlJc) => patch({ lvlJc })}
                />
              </label>
            </div>
          </div>
        </div>
        <LevelPreview levels={[level]} />
      </div>
    </Modal>
  )
}

/* ================= Define New Multilevel List ================= */

export function DefineMultilevelDialog({
  initial,
  styles,
  takenStyleNames,
  modify,
  onApply,
  onClose,
}: {
  initial?: CustomNumberingLevel[]
  /** paragraph styles a level can be linked to */
  styles: StyleInfo[]
  /** given, the dialog defines a named list style: it asks for a name these lower-cased ones rule out */
  takenStyleNames?: string[]
  /** given, the dialog is Modify Style on that list style; one of Word's own keeps its name */
  modify?: { name: string; builtIn: boolean }
  onApply: (levels: CustomNumberingLevel[], styleName: string) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const naming = takenStyleNames !== undefined
  const [styleName, setStyleName] = useState(modify?.name ?? '')
  const wantedName = styleName.trim()
  const [levels, setLevels] = useState<CustomNumberingLevel[]>(
    initial && initial.length > 0 ? nineListLevels(initial) : MULTILEVEL_LIBRARY[1],
  )
  const [active, setActive] = useState(0)
  const [fontOpen, setFontOpen] = useState(false)
  const [moreOpen, setMoreOpen] = useState(false)
  // null until the box is touched: each level then keeps its own w:isLgl
  const [legal, setLegal] = useState<boolean | null>(null)
  const legalized = (l: CustomNumberingLevel): CustomNumberingLevel =>
    legal === null ? l : { ...l, isLgl: legal || undefined }
  const update = (i: number, patch: Partial<CustomNumberingLevel>) =>
    setLevels((ls) => ls.map((l, k) => (k === i ? { ...l, ...patch } : l)))
  const level = levels[active]
  const styleOptions = useMemo(
    () => [
      { value: '', label: t('ribbonNoStyle') },
      ...styles
        .filter((s) => s.type === 'paragraph' && !s.semiHidden)
        .map((s) => ({ value: s.styleId, label: s.name || s.styleId })),
    ],
    [styles, t],
  )
  const restartOptions = [
    { value: '-1', label: t('ribbonAuto') },
    { value: '0', label: t('ribbonRestartNever') },
    ...Array.from({ length: active }, (_, i) => ({ value: String(i + 1), label: String(i + 1) })),
  ]
  const apply = () => onApply(levels.map(legalized), wantedName)
  return (
    <Modal
      title={t(
        modify
          ? 'ribbonStyleDialogModify'
          : naming
            ? 'ribbonStyleDialogNew'
            : 'ribbonDefineNewList',
      )}
      className="list-define-modal"
      wide
      extra={
        <button
          type="button"
          className="list-def-more"
          aria-expanded={moreOpen}
          aria-label={t('appFontTabAdvanced')}
          title={t('appFontTabAdvanced')}
          onClick={() => setMoreOpen((v) => !v)}
        >
          <svg width="10" height="6" viewBox="0 0 8 5" fill="none" aria-hidden="true">
            <path
              d={moreOpen ? 'M1 4l3-3 3 3' : 'M1 1l3 3 3-3'}
              stroke="currentColor"
              strokeWidth="1.3"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        </button>
      }
      onClose={onClose}
      onOk={apply}
      okDisabled={naming && (!wantedName || takenStyleNames.includes(wantedName.toLowerCase()))}
    >
      {naming && (
        <div className="dlg-panel fmt-one list-define-name">
          <div className="dlg-grid">
            <label className="fld dlg-field">
              <span className="dlg-label">{t('ribbonStyleDialogName')}</span>
              <input
                name="list-style-name"
                value={styleName}
                disabled={modify?.builtIn}
                aria-label={t('ribbonStyleDialogName')}
                onChange={(e) => setStyleName(e.target.value)}
              />
            </label>
          </div>
        </div>
      )}
      <div className="list-define-layout">
        <div className="list-define-levels-col">
          <h3>{t('ribbonListLevel')}</h3>
          <div
            className="list-define-levels dlg-list"
            role="listbox"
            aria-label={t('ribbonListLevel')}
          >
            {levels.map((_, i) => (
              <button
                key={i}
                type="button"
                role="option"
                aria-selected={active === i}
                className={active === i ? 'selected' : undefined}
                onClick={() => setActive(i)}
              >
                {i + 1}
              </button>
            ))}
          </div>
        </div>
        <div className="list-define-fields dlg-panel">
          <div className="dlg-group">
            <h3>{t('ribbonListFormatText')}</h3>
            <div className="list-def-format">
              <input
                className="dlg-input"
                value={level.lvlText}
                aria-label={t('ribbonListFormatText')}
                onChange={(e) => update(active, { lvlText: e.target.value })}
              />
              <FontToggle open={fontOpen} onToggle={() => setFontOpen((v) => !v)} />
            </div>
            {fontOpen && <MarkerFontFields level={level} onChange={(p) => update(active, p)} />}
            <div className="list-def-style">
              <label className="fld dlg-field fmt-above">
                <span className="dlg-label">{t('ribbonListNumStyle')}</span>
                <NumFmtDropdown
                  value={level.numFmt}
                  withBullet
                  onPick={(numFmt) =>
                    update(active, {
                      numFmt,
                      lvlText:
                        numFmt === 'bullet'
                          ? '•'
                          : level.lvlText.includes('%')
                            ? level.lvlText
                            : `%${active + 1}.`,
                    })
                  }
                />
              </label>
              <label className="fld list-dialog-num dlg-field fmt-above">
                <span className="dlg-label">{t('ribbonListStartAt')}</span>
                <SpinField
                  onStep={(d) =>
                    update(active, { start: stepOnGrid(level.start ?? 1, d, START_STEP) })
                  }
                >
                  <input
                    type="number"
                    min={0}
                    value={level.start ?? 1}
                    onChange={(e) =>
                      update(active, {
                        start: Math.max(0, Math.floor(Number(e.target.value) || 0)),
                      })
                    }
                  />
                </SpinField>
              </label>
            </div>
            <div className="dlg-check-list list-def-legal">
              <label className="font-check dlg-check">
                <input
                  type="checkbox"
                  checked={legal ?? levels.some((l) => l.isLgl)}
                  onChange={(e) => setLegal(e.target.checked)}
                />
                <span>{t('ribbonLegalStyleNumbering')}</span>
              </label>
            </div>
          </div>
        </div>
        <div className="list-define-positions dlg-panel">
          <div className="dlg-group">
            <h3>{t('ribbonNumberPosition')}</h3>
            <div className="dlg-grid">
              <label className="fld dlg-field">
                <span className="dlg-label">{t('ribbonListAlignment')}</span>
                <Dropdown
                  value={level.lvlJc ?? 'left'}
                  ariaLabel={t('ribbonListAlignment')}
                  options={JC_OPTIONS.map((o) => ({ value: o.value, label: t(o.labelKey) }))}
                  onPick={(lvlJc) => update(active, { lvlJc })}
                />
              </label>
              <label className="fld list-dialog-num dlg-field">
                <span className="dlg-label">{t('ribbonListAlignedAt')}</span>
                <SpinField>
                  <LengthInput
                    key={`marker:${active}`}
                    value={Math.max(0, level.indentLeft - (level.hanging ?? 0))}
                    min={0}
                    max={MAX_LIST_TWIPS}
                    ariaLabel={t('ribbonListAlignedAt')}
                    live
                    onCommit={(twips) => {
                      const marker = Math.min(twips ?? 0, level.indentLeft)
                      update(active, { hanging: level.indentLeft - marker })
                    }}
                  />
                </SpinField>
              </label>
            </div>
          </div>
          <div className="dlg-group list-def-text">
            <h3>{t('ribbonListTextPosition')}</h3>
            <div className="dlg-grid">
              <label className="fld list-dialog-num dlg-field">
                <span className="dlg-label">{t('ribbonTextIndent')}</span>
                <SpinField>
                  <LengthInput
                    key={`text:${active}`}
                    value={level.indentLeft}
                    min={0}
                    max={MAX_LIST_TWIPS}
                    ariaLabel={t('ribbonTextIndent')}
                    live
                    onCommit={(twips) => {
                      const marker = Math.max(0, level.indentLeft - (level.hanging ?? 0))
                      const indentLeft = twips ?? 0
                      update(active, { indentLeft, hanging: Math.max(0, indentLeft - marker) })
                    }}
                  />
                </SpinField>
              </label>
            </div>
          </div>
        </div>
        <div
          className="list-define-preview list-dialog-preview dlg-preview"
          role="img"
          aria-label={t('ribbonListPreviewCol')}
        >
          {levels.map((_, i) => (
            <span
              key={i}
              className={active === i ? 'active' : undefined}
              style={{ paddingInlineStart: i * 12 }}
            >
              <span className="list-define-level-text">
                {previewLevelText(levels.map(legalized), i)}
              </span>
              <span className="list-gallery-preview-line" />
            </span>
          ))}
        </div>
      </div>
      {moreOpen && (
        <div className="dlg-panel list-define-more">
          <div className="dlg-grid">
            <label className="fld dlg-field">
              <span className="dlg-label">{t('ribbonRestartAfterLevel')}</span>
              <Dropdown
                value={String(level.lvlRestart ?? -1)}
                ariaLabel={t('ribbonRestartAfterLevel')}
                options={restartOptions}
                onPick={(v) => update(active, { lvlRestart: v === '-1' ? undefined : Number(v) })}
              />
            </label>
            {/* a level's link puts the list on the paragraph style too, which a list that is only defined cannot do */}
            {!naming && (
              <label className="fld dlg-field">
                <span className="dlg-label">{t('ribbonLinkLevelToStyle')}</span>
                <Dropdown
                  value={level.pStyle ?? ''}
                  ariaLabel={t('ribbonLinkLevelToStyle')}
                  options={styleOptions}
                  onPick={(pStyle) => update(active, { pStyle: pStyle || undefined })}
                />
              </label>
            )}
            <label className="fld dlg-field">
              <span className="dlg-label">{t('ribbonFollowNumberWith')}</span>
              <Dropdown
                value={level.suff ?? 'tab'}
                ariaLabel={t('ribbonFollowNumberWith')}
                options={SUFF_OPTIONS.map((o) => ({ value: o.value, label: t(o.labelKey) }))}
                onPick={(suff) => update(active, { suff })}
              />
            </label>
          </div>
        </div>
      )}
    </Modal>
  )
}
