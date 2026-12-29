import { fieldLabel, SpinField } from '@genoffice/ui'
import { useEffect, useRef, useState, type ReactNode } from 'react'
import { flushSync } from 'react-dom'
import { DEFAULT_MATH_BREAKS, type LineNumbering, type MathPr } from '@genoffice/docx-engine'
import type { DocMoveResult, TemplateEntry } from '../../shared/ipc'
import { originalPictureSizeOf } from '../editor/picture-bytes'
import {
  restatedOffset,
  type FrameH,
  type FrameV,
  type WrapDistSide,
} from '../editor/picture-layout'
import type { PictureGeometry, PicturePreset } from '../editor/picture-props'
import {
  MAX_SORT_KEYS,
  sortFields,
  type SortBy,
  type SortOptions,
  type SortScope,
} from '../editor/sort-paragraphs'
import { TEXT_DIRECTION_APPLY_TO, type TextDirectionContext } from '../commands/text-direction'
import { useI18n, type StringKey } from '../i18n/locale'
import { formatNoteNumber } from '../note-format'
import type { ReduceResult } from '../reduce-file-size'
import { REDUCE_PPI, type ReducePpi } from '../reduce-pictures'
import { MATH_FONT_CANDIDATES, WORD_MATH_FONT } from '../editor/math-defaults'
import { useSystemFontFamilies } from '../system-fonts'
import { pxToTwips, twipsToPx } from '../units'
import { PICTURE_TWIPS_MAX, PICTURE_TWIPS_MIN } from '../editor/picture-size'
import { IconDoc } from './icons'
import { LengthInput } from './LengthInput'
import { useModalKeys } from './modal-keys'

/** the small one-form dialogs the menus open: a title, the fields, Cancel and OK */
export function FormDialog({
  title,
  name,
  okDisabled,
  onSubmit,
  onClose,
  children,
}: {
  title: string
  name: string
  okDisabled?: boolean
  onSubmit: () => void
  onClose: () => void
  children: ReactNode
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <form
        className={`modal gs-form tco-dialog hlc-dialog ${name}`}
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          onSubmit()
        }}
      >
        <h2>{title}</h2>
        {/* a .dlg form lays out its own body */}
        {name.startsWith('dlg ') ? children : <div className="dlg-body">{children}</div>}
        <div className="modal-actions">
          <span />
          <div className="tco-actions-right">
            <button type="button" onClick={onClose}>
              {t('ribbonCancel')}
            </button>
            <button type="submit" className="primary" disabled={okDisabled}>
              {t('ribbonOk')}
            </button>
          </div>
        </div>
      </form>
    </div>
  )
}

/** Word's tabs: every panel stays mounted, so what is typed on one is still there on the way back */
function DialogTabs<Id extends string>({
  tabs,
  current,
  onPick,
}: {
  tabs: ReadonlyArray<{ id: Id; label: string; disabled?: boolean }>
  current: Id
  onPick: (id: Id) => void
}) {
  return (
    <div className="dlg-tabs" role="tablist">
      {tabs.map(({ id, label, disabled }) => (
        <button
          key={id}
          type="button"
          role="tab"
          aria-selected={current === id}
          className={current === id ? 'active' : ''}
          disabled={disabled}
          onClick={() => onPick(id)}
        >
          {label}
        </button>
      ))}
    </div>
  )
}

const panelClass = (shown: boolean) => `dlg-panel${shown ? '' : ' tab-off'}`

const RENAME_ERRORS: Record<Extract<DocMoveResult, { ok: false }>['error'], StringKey> = {
  badName: 'ribbonRenameBadName',
  exists: 'ribbonRenameExists',
  missing: 'ribbonMoveFailed',
  failed: 'ribbonMoveFailed',
}

export const moveErrorKey = (result: Extract<DocMoveResult, { ok: false }>) =>
  RENAME_ERRORS[result.error]

/** Word's File > Rename…: the file's name without its extension; stays open on a name that cannot be used */
export function RenameDialog({
  fileName,
  onRename,
  onClose,
}: {
  fileName: string
  onRename: (name: string) => Promise<DocMoveResult>
  onClose: () => void
}) {
  const { t } = useI18n()
  const [name, setName] = useState(fileName.replace(/\.[^.]+$/, ''))
  const [error, setError] = useState<StringKey | null>(null)
  return (
    <FormDialog
      title={t('ribbonRenameTitle')}
      name="rename-dialog"
      okDisabled={!name.trim()}
      onClose={onClose}
      onSubmit={() =>
        void onRename(name).then((result) =>
          result.ok ? onClose() : setError(moveErrorKey(result)),
        )
      }
    >
      <label>
        {t('ribbonStyleDialogName')}
        <input name="name" value={name} onChange={(e) => setName(e.target.value)} />
      </label>
      {error && <div className="modal-error">{t(error)}</div>}
    </FormDialog>
  )
}

const NUMBER_TYPES = ['decimal', 'lowerLetter', 'upperLetter', 'lowerRoman', 'upperRoman'] as const

/** Word's Insert > Number: a number written out in the chosen numbering type */
export function NumberDialog({
  onInsert,
  onClose,
}: {
  onInsert: (text: string) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [value, setValue] = useState('1')
  const [type, setType] = useState<(typeof NUMBER_TYPES)[number]>('decimal')
  const number = Number(value)
  const valid = Number.isInteger(number) && number >= 1 && number <= 3999
  return (
    <FormDialog
      title={t('ribbonNumber')}
      name="number-dialog"
      okDisabled={!valid}
      onClose={onClose}
      onSubmit={() => {
        onClose()
        onInsert(formatNoteNumber(type, number))
      }}
    >
      <label>
        {t('ribbonNumber')}
        <input
          name="number"
          inputMode="numeric"
          value={value}
          onChange={(e) => setValue(e.target.value)}
        />
      </label>
      <label>
        {t('ribbonNumberType')}
        <select
          name="type"
          size={NUMBER_TYPES.length}
          value={type}
          onChange={(e) => setType(e.target.value as (typeof NUMBER_TYPES)[number])}
        >
          {NUMBER_TYPES.map((code) => (
            <option key={code} value={code}>
              {[1, 2, 3].map((n) => formatNoteNumber(code, n)).join(', ')}, …
            </option>
          ))}
        </select>
      </label>
    </FormDialog>
  )
}

const SORT_TYPES: ReadonlyArray<{ by: SortBy; label: StringKey }> = [
  { by: 'text', label: 'ribbonGroupText' },
  { by: 'number', label: 'ribbonSortNumber' },
  { by: 'date', label: 'ribbonFieldDate' },
]

const SEPARATORS = [
  { id: 'tab', label: 'ribbonSortTabs', text: '\t' },
  { id: 'comma', label: 'ribbonSortCommas', text: ',' },
  { id: 'other', label: 'ribbonSortOther', text: null },
] as const satisfies ReadonlyArray<{ id: string; label: StringKey; text: string | null }>

type SeparatorId = (typeof SEPARATORS)[number]['id']

const NO_KEY = -1

/** the rows of fields the keys choose from: a table's cells, or each paragraph's parts */
export function sortFieldRows(scope: SortScope | null, separator: string): string[][] {
  if (!scope) return []
  if (scope.kind === 'table') return scope.rows
  return scope.texts.map((text) => sortFields(text, separator).slice(1))
}

/**
 * The keys the dialog lists, by field number. A table's are its columns; a
 * paragraph is one key itself and, once the separator parts it, a key per
 * field. With a header row the fields go by the names it gives them.
 */
export function sortKeyChoices(
  scope: SortScope | null,
  separator: string,
  header: boolean,
): Array<{ field: number; name: string | null }> {
  const rows = sortFieldRows(scope, separator)
  const count = rows.reduce((most, row) => Math.max(most, row.length), 0)
  const table = scope?.kind === 'table'
  const names = header ? (rows[0] ?? []) : []
  const fields =
    table || count > 1
      ? Array.from({ length: count }, (_, index) => ({
          field: index + 1,
          name: names[index]?.trim() || null,
        }))
      : []
  return table ? fields : [{ field: 0, name: null }, ...fields]
}

interface SortKeyDraft {
  field: number
  by: SortBy
  descending: boolean
}

interface SortFieldOptions {
  separatorId: SeparatorId
  other: string
  caseSensitive: boolean
}

/** the Options… sheet of Word's Sort: what parts a paragraph into fields, and whether case counts */
function SortOptionsDialog({
  current,
  table,
  onApply,
  onClose,
}: {
  current: SortFieldOptions
  table: boolean
  onApply: (next: SortFieldOptions) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  const [draft, setDraft] = useState(current)
  const set = (patch: Partial<SortFieldOptions>) => setDraft((prev) => ({ ...prev, ...patch }))
  return (
    <div
      className="modal-backdrop"
      ref={keys.ref}
      onKeyDown={(e) => {
        e.stopPropagation()
        keys.onKeyDown(e)
      }}
    >
      <form
        className="modal dlg review-dlg gs-form tco-dialog hlc-dialog sort-options-dialog"
        role="dialog"
        aria-label={t('ribbonSortOptionsTitle')}
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          onClose()
          onApply(draft)
        }}
      >
        <h2>{t('ribbonSortOptionsTitle')}</h2>
        <div className="dlg-body">
          {/* a table's fields are its cells: the separators are Word's greyed ones there */}
          <fieldset className="dlg-group">
            <legend>{t('ribbonSortSeparator')}</legend>
            <div className="dlg-check-list">
              {SEPARATORS.map((entry) => (
                <div key={entry.id} className="sort-separator">
                  <label className="dlg-check">
                    <input
                      type="radio"
                      name="separator"
                      value={entry.id}
                      checked={draft.separatorId === entry.id}
                      disabled={table}
                      onChange={() => set({ separatorId: entry.id })}
                    />
                    {t(entry.label)}
                  </label>
                  {entry.id === 'other' && (
                    <input
                      name="other"
                      className="dlg-input sort-other"
                      aria-label={t('ribbonSortOther')}
                      maxLength={1}
                      value={draft.other}
                      disabled={table || draft.separatorId !== 'other'}
                      onChange={(e) => set({ other: e.target.value })}
                    />
                  )}
                </div>
              ))}
            </div>
          </fieldset>
          <div className="dlg-group">
            <h3>{t('ribbonGroupHfOptions')}</h3>
            <label className="dlg-check">
              <input
                type="checkbox"
                name="caseSensitive"
                checked={draft.caseSensitive}
                onChange={(e) => set({ caseSensitive: e.target.checked })}
              />
              {t('ribbonSortCaseSensitive')}
            </label>
          </div>
        </div>
        <div className="modal-actions">
          <span />
          <div className="tco-actions-right">
            <button type="button" onClick={onClose}>
              {t('ribbonCancel')}
            </button>
            <button type="submit" className="primary">
              {t('ribbonOk')}
            </button>
          </div>
        </div>
      </form>
    </div>
  )
}

/**
 * Word's Sort: up to three keys, each a column of the table at the selection
 * or a field of the selected paragraphs, with a type and a direction
 */
export function SortDialog({
  loadScope,
  onSort,
  onClose,
}: {
  /** what the selection holds as the dialog opens; null for nothing Sort can order: OK then says so */
  loadScope: () => SortScope | null
  onSort: (options: SortOptions) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [scope] = useState(loadScope)
  const table = scope?.kind === 'table'
  const [keys, setKeys] = useState<SortKeyDraft[]>(() =>
    Array.from({ length: MAX_SORT_KEYS }, (_, index) => ({
      field: index > 0 ? NO_KEY : table ? 1 : 0,
      by: 'text' as const,
      descending: false,
    })),
  )
  const [header, setHeader] = useState(false)
  const [options, setOptions] = useState<SortFieldOptions>({
    separatorId: 'tab',
    other: '-',
    caseSensitive: false,
  })
  const [showOptions, setShowOptions] = useState(false)
  const modalKeys = useModalKeys(onClose)
  const { separatorId, other, caseSensitive } = options
  const separator = SEPARATORS.find((entry) => entry.id === separatorId)?.text ?? other
  const choices = sortKeyChoices(scope, separator, header)
  const offered = (field: number) => choices.some((choice) => choice.field === field)
  const setKey = (index: number, patch: Partial<SortKeyDraft>) =>
    setKeys((prev) => prev.map((key, i) => (i === index ? { ...key, ...patch } : key)))
  const choiceName = (choice: (typeof choices)[number]) =>
    choice.name ??
    (choice.field === 0
      ? t('appStatParagraphs')
      : t(table ? 'ribbonColumnN' : 'ribbonSortFieldN', { n: choice.field }))
  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <form
        className="modal dlg review-dlg gs-form tco-dialog hlc-dialog sort-dialog"
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          onClose()
          onSort({
            // a key whose field the separator no longer makes falls back to the first one offered
            keys: keys
              .filter((key, index) => index === 0 || key.field !== NO_KEY)
              .map((key) => ({
                ...key,
                field: offered(key.field) ? key.field : choices[0].field,
              })),
            header,
            separator,
            caseSensitive,
          })
        }}
      >
        <h2>{t('ribbonSort')}</h2>
        <div className="dlg-body">
          <div className="sort-keys">
            {keys.map((key, index) => {
              const unused = key.field === NO_KEY
              // Word offers a Then by once the key above it is set
              const locked = index > 0 && keys[index - 1].field === NO_KEY
              return (
                <fieldset key={index} disabled={locked}>
                  <legend>{t(index === 0 ? 'ribbonSortBy' : 'ribbonSortThenBy')}</legend>
                  <select
                    name={`key${index + 1}`}
                    className="dlg-input"
                    value={offered(key.field) || unused ? key.field : choices[0].field}
                    onChange={(e) => {
                      const field = Number(e.target.value)
                      setKeys((prev) =>
                        prev.map((entry, i) =>
                          i === index
                            ? { ...entry, field }
                            : // a key under one switched off has nothing to follow
                              i > index && field === NO_KEY
                              ? { ...entry, field: NO_KEY }
                              : entry,
                        ),
                      )
                    }}
                  >
                    {index > 0 && <option value={NO_KEY}>{t('ribbonSortNoKey')}</option>}
                    {choices.map((choice) => (
                      <option key={choice.field} value={choice.field}>
                        {choiceName(choice)}
                      </option>
                    ))}
                  </select>
                  <span className="dlg-label">{t('ribbonSortType')}</span>
                  <select
                    name={`type${index + 1}`}
                    className="dlg-input"
                    aria-label={t('ribbonSortType')}
                    value={key.by}
                    disabled={unused}
                    onChange={(e) => setKey(index, { by: e.target.value as SortBy })}
                  >
                    {SORT_TYPES.map((type) => (
                      <option key={type.by} value={type.by}>
                        {t(type.label)}
                      </option>
                    ))}
                  </select>
                  <span className="sort-order">
                    {[false, true].map((down) => (
                      <label key={String(down)} className="dlg-check">
                        <input
                          type="radio"
                          name={`order${index + 1}`}
                          value={down ? 'descending' : 'ascending'}
                          checked={key.descending === down}
                          disabled={unused}
                          onChange={() => setKey(index, { descending: down })}
                        />
                        {t(down ? 'ribbonSortDescending' : 'ribbonSortAscending')}
                      </label>
                    ))}
                  </span>
                </fieldset>
              )
            })}
          </div>
          <fieldset className="dlg-group sort-list-has">
            <legend>{t('ribbonSortMyListHas')}</legend>
            <div className="sort-choices">
              {[false, true].map((on) => (
                <label key={String(on)} className="dlg-check">
                  <input
                    type="radio"
                    name="header"
                    value={on ? 'header' : 'none'}
                    checked={header === on}
                    onChange={() => setHeader(on)}
                  />
                  {t(on ? 'ribbonSortHeaderRow' : 'ribbonSortNoHeaderRow')}
                </label>
              ))}
            </div>
          </fieldset>
        </div>
        <div className="modal-actions">
          <button type="button" name="sortOptions" onClick={() => setShowOptions(true)}>
            {t('ribbonPbOptions')}
          </button>
          <div className="tco-actions-right">
            <button type="button" onClick={onClose}>
              {t('ribbonCancel')}
            </button>
            <button type="submit" className="primary">
              {t('ribbonOk')}
            </button>
          </div>
        </div>
      </form>
      {showOptions && (
        <SortOptionsDialog
          current={options}
          table={table}
          onApply={setOptions}
          onClose={() => setShowOptions(false)}
        />
      )}
    </div>
  )
}

/** Word's Format > Text Direction…: how the text of the target at the caret runs */
export function TextDirectionDialog({
  context: { target, choices, current },
  onApply,
  onClose,
}: {
  context: TextDirectionContext
  onApply: (direction: string) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  // the target's own direction; nothing for one the dialog does not offer
  const [direction, setDirection] = useState(current)
  return (
    <FormDialog
      title={t('ribbonTextDirection')}
      name="text-direction-dialog"
      okDisabled={!direction}
      onClose={onClose}
      onSubmit={() => {
        onClose()
        if (direction && direction !== current) onApply(direction)
      }}
    >
      <fieldset>
        <legend>{t('ribbonOrientation')}</legend>
        <div className="direction-tiles">
          {choices.map((option) => (
            <label key={option.value} className="direction-tile" data-direction={option.label}>
              <span className="direction-sample">
                <input
                  type="radio"
                  name="direction"
                  value={option.value}
                  checked={direction === option.value}
                  onChange={() => setDirection(option.value)}
                />
                <span aria-hidden="true">{'Abc\u6587'}</span>
              </span>
              {t(option.label)}
            </label>
          ))}
        </div>
      </fieldset>
      <div className="modal-row margin-row">
        <label>
          {t('ribbonPaperApplyTo')}
          <select name="applyTo">
            <option value={target}>{t(TEXT_DIRECTION_APPLY_TO[target])}</option>
          </select>
        </label>
      </div>
    </FormDialog>
  )
}

/** a menu label as a dialog title: without the ellipsis that says a dialog follows */
const asTitle = (label: string) => label.replace(/(?:\u2026|\.{3})$/, '')

/** Word's View Alt Text…: the description of the selected picture for readers who cannot see it */
export function AltTextDialog({
  current,
  onApply,
  onClose,
}: {
  current: string
  onApply: (alt: string) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [alt, setAlt] = useState(current)
  return (
    <FormDialog
      title={t('ribbonTabAltText')}
      name="alt-text-dialog"
      onClose={onClose}
      onSubmit={() => {
        onClose()
        onApply(alt)
      }}
    >
      <label>
        {t('ribbonAltDescription')}
        <textarea
          name="alt"
          rows={4}
          autoFocus
          value={alt}
          onChange={(e) => setAlt(e.target.value)}
        />
      </label>
      <p className="modal-desc">{t('ribbonPictureAltHint')}</p>
    </FormDialog>
  )
}

export const OFFSET_TWIPS_MAX = 31680

const SCALE_MIN = 1
const SCALE_MAX = 10000
export const PRESET_H: Array<{ value: PicturePreset['h']; label: StringKey }> = [
  { value: 'left', label: 'appAlignLeft' },
  { value: 'center', label: 'appAlignCenter' },
  { value: 'right', label: 'appAlignRight' },
]
export const PRESET_V: Array<{ value: PicturePreset['v']; label: StringKey }> = [
  { value: 'top', label: 'ribbonMarginTop' },
  { value: 'center', label: 'ribbonPgCentered' },
  { value: 'bottom', label: 'ribbonMarginBottom' },
]

export const WRAP_DIST_TWIPS_MAX = 31680
export const WRAP_DIST_SIDES: Array<{ side: WrapDistSide; label: StringKey }> = [
  { side: 'top', label: 'ribbonMarginTop' },
  { side: 'left', label: 'ribbonMarginLeft' },
  { side: 'bottom', label: 'ribbonMarginBottom' },
  { side: 'right', label: 'ribbonMarginRight' },
]
export type OfferedFrame = FrameH | Exclude<FrameV, 'line'>
export const FRAME_LABELS: Record<OfferedFrame, StringKey> = {
  column: 'ribbonSizePosColumn',
  margin: 'ribbonSizePosMargin',
  page: 'ribbonDocPage',
  paragraph: 'ribbonSpParagraph',
}

/** a size as a percentage of what it is scaled from, the way the field shows it */
const percentOf = (px: number, base: number) => String(Math.round((px / base) * 1000) / 10)

type SizePositionTab = 'position' | 'wrapping' | 'size'

/** Word's Size and Position… (its Advanced Layout): the selected picture's place, text distance and size */
export function SizePositionDialog({
  current,
  onApply,
  onClose,
}: {
  current: PictureGeometry
  onApply: (next: PictureGeometry) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [size, setSize] = useState({ w: current.widthPx, h: current.heightPx })
  const [lock, setLock] = useState(true)
  const [rotation, setRotation] = useState(String(current.rotDeg))
  const [offset, setOffset] = useState(current.offsetPx)
  const [original, setOriginal] = useState<{ w: number; h: number } | null>(null)
  const [fromOriginal, setFromOriginal] = useState(true)
  // a percentage being typed stays as typed until it is a number the picture can take
  const [typed, setTyped] = useState<{ side: 'w' | 'h'; text: string } | null>(null)
  const opened = current.preset
  const [preset, setPreset] = useState<PicturePreset | null>(opened)
  const [dist, setDist] = useState(current.wrapDistPx)
  const [frame, setFrame] = useState(current.frame)
  const [tab, setTab] = useState<SizePositionTab>('size')
  const rotationRef = useRef<HTMLInputElement>(null)
  const { w: shownW, h: shownH } = current.shownShare
  const distSides = WRAP_DIST_SIDES.filter((o) => current.wrapDistPx[o.side] !== undefined)
  // the offset is restated with its frame, so the picture stays where it is on the page
  const reframe = (axis: 'h' | 'v', to: string) => {
    if (!offset) return
    const origins = axis === 'h' ? current.frameOrigins.h : current.frameOrigins.v
    const at = restatedOffset(axis === 'h' ? offset.x : offset.y, frame[axis], to, origins)
    if (at === null) return
    setOffset(axis === 'h' ? { ...offset, x: at } : { ...offset, y: at })
    setFrame(axis === 'h' ? { ...frame, h: to } : { ...frame, v: to })
  }
  const frameField = (axis: 'h' | 'v', label: string) => {
    const origins = axis === 'h' ? current.frameOrigins.h : current.frameOrigins.v
    if (!origins) return null
    return (
      <div className="dlg-field size-frame">
        <span className="dlg-label">{t('ribbonSizeRelativeTo')}</span>
        <select
          name={axis === 'h' ? 'frameH' : 'frameV'}
          disabled={!!preset}
          aria-label={`${label}: ${t('ribbonSizeRelativeTo')}`}
          value={frame[axis]}
          onChange={(e) => reframe(axis, e.target.value)}
        >
          {(Object.keys(origins) as OfferedFrame[]).map((f) => (
            <option key={f} value={f}>
              {t(FRAME_LABELS[f])}
            </option>
          ))}
        </select>
      </div>
    )
  }
  useEffect(() => {
    let live = true
    if (current.dataUrl)
      originalPictureSizeOf(current.dataUrl).then(
        (natural) => {
          if (live && natural.width > 0 && natural.height > 0)
            setOriginal({ w: natural.width * shownW, h: natural.height * shownH })
        },
        () => {},
      )
    return () => {
      live = false
    }
  }, [current.dataUrl, shownW, shownH])
  const turn = Number(rotation)
  const valid = rotation.trim() !== '' && Number.isFinite(turn) && turn >= -3600 && turn <= 3600
  // Word scales from the picture's own size, or from the size it had when the dialog opened
  const base = fromOriginal && original ? original : { w: current.widthPx, h: current.heightPx }
  const setSide = (side: 'w' | 'h', px: number) =>
    // locked: the other side follows at the ratio the picture has now
    setSize((was) =>
      side === 'w'
        ? { w: px, h: lock ? (px * was.h) / was.w : was.h }
        : { w: lock ? (px * was.w) / was.h : was.w, h: px },
    )
  const resize = (side: 'w' | 'h', twips: number | null) => {
    if (!twips) return
    setTyped(null)
    setSide(side, twipsToPx(twips))
  }
  const scale = (side: 'w' | 'h', text: string) => {
    setTyped({ side, text })
    const pct = Number(text)
    if (text.trim() === '' || !Number.isFinite(pct) || pct < SCALE_MIN || pct > SCALE_MAX) return
    const px = (base[side] * pct) / 100
    if (pxToTwips(px) >= PICTURE_TWIPS_MIN && pxToTwips(px) <= PICTURE_TWIPS_MAX) setSide(side, px)
  }
  const stepScale = (side: 'w' | 'h', direction: 1 | -1) => {
    scale(side, String(Math.round((size[side] / base[side]) * 100) + direction))
    setTyped(null)
  }
  const scaleField = (side: 'w' | 'h', label: string) => (
    <div className="dlg-field">
      <span className="dlg-label">{label}</span>
      <SpinField unit="%" onStep={(direction) => stepScale(side, direction)}>
        <input
          name={side === 'w' ? 'scaleWidth' : 'scaleHeight'}
          inputMode="decimal"
          aria-label={`${t('ribbonSizeScale')}: ${label}`}
          value={typed?.side === side ? typed.text : percentOf(size[side], base[side])}
          onChange={(e) => scale(side, e.target.value)}
          onBlur={() => setTyped(null)}
        />
      </SpinField>
    </div>
  )
  const sizeField = (side: 'w' | 'h', label: string) => (
    <div className="dlg-field">
      <span className="dlg-label">{label}</span>
      <SpinField>
        <LengthInput
          value={pxToTwips(size[side])}
          min={PICTURE_TWIPS_MIN}
          max={PICTURE_TWIPS_MAX}
          ariaLabel={label}
          autoFocus={side === 'h'}
          live
          onCommit={(twips) => resize(side, twips)}
        />
      </SpinField>
    </div>
  )
  const offsetField = (axis: 'x' | 'y', label: string) =>
    offset && (
      <div className="dlg-field size-offset">
        <span className="dlg-label">{label}</span>
        <SpinField disabled={!!preset}>
          <LengthInput
            value={pxToTwips(offset[axis])}
            min={-OFFSET_TWIPS_MAX}
            max={OFFSET_TWIPS_MAX}
            ariaLabel={label}
            live
            disabled={!!preset}
            onCommit={(twips) =>
              twips !== null && setOffset((was) => was && { ...was, [axis]: twipsToPx(twips) })
            }
          />
        </SpinField>
      </div>
    )
  return (
    <FormDialog
      title={asTitle(t('appSizeAndPosition'))}
      name="dlg review-dlg size-position-dialog"
      // from another tab OK stays live: it leads back to the value that stops it
      okDisabled={!valid && tab === 'size'}
      onClose={onClose}
      onSubmit={() => {
        if (!valid) {
          flushSync(() => setTab('size'))
          rotationRef.current?.focus()
          return
        }
        onClose()
        const moved = preset && (preset.h !== opened?.h || preset.v !== opened?.v)
        onApply({
          ...current,
          widthPx: size.w,
          heightPx: size.h,
          rotDeg: turn,
          offsetPx: preset ? null : offset,
          preset: moved ? preset : null,
          wrapDistPx: dist,
          frame: preset ? current.frame : frame,
        })
      }}
    >
      <DialogTabs
        tabs={[
          {
            id: 'position',
            label: t('ribbonPosition'),
            disabled: !offset && !current.canPreset,
          },
          { id: 'wrapping', label: t('ribbonWrapText'), disabled: distSides.length === 0 },
          { id: 'size', label: t('ribbonGroupSize') },
        ]}
        current={tab}
        onPick={setTab}
      />
      <div className="dlg-body tab-stack">
        <div className={panelClass(tab === 'position')} role="tabpanel" data-tab="position">
          {current.canPreset && (
            <section className="dlg-group">
              <label className="dlg-check">
                <input
                  type="radio"
                  name="place"
                  value="preset"
                  checked={!!preset}
                  onChange={() => setPreset(opened ?? { h: 'left', v: 'top' })}
                />
                {t('ribbonSizePosAlignment')}
              </label>
              <div className="dlg-grid">
                <div className="dlg-field">
                  <span className="dlg-label">{t('ribbonWatermarkHorizontal')}</span>
                  <select
                    name="presetH"
                    disabled={!preset}
                    aria-label={t('ribbonWatermarkHorizontal')}
                    value={preset?.h ?? 'left'}
                    onChange={(e) =>
                      setPreset((was) => was && { ...was, h: e.target.value as PicturePreset['h'] })
                    }
                  >
                    {PRESET_H.map((o) => (
                      <option key={o.value} value={o.value}>
                        {t(o.label)}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="dlg-field">
                  <span className="dlg-label">{t('ribbonDocVertical')}</span>
                  <select
                    name="presetV"
                    disabled={!preset}
                    aria-label={t('ribbonDocVertical')}
                    value={preset?.v ?? 'top'}
                    onChange={(e) =>
                      setPreset((was) => was && { ...was, v: e.target.value as PicturePreset['v'] })
                    }
                  >
                    {PRESET_V.map((o) => (
                      <option key={o.value} value={o.value}>
                        {t(o.label)}
                      </option>
                    ))}
                  </select>
                </div>
              </div>
            </section>
          )}
          {(offset || current.canPreset) && (
            <section className="dlg-group">
              {current.canPreset && (
                <label className="dlg-check">
                  <input
                    type="radio"
                    name="place"
                    value="offset"
                    // a picture at a preset place has no other place to go back to
                    disabled={!!opened && !offset}
                    checked={!preset}
                    onChange={() => setPreset(null)}
                  />
                  {t(offset || current.floating ? 'ribbonSizePosAbsolute' : 'appWrapInline')}
                </label>
              )}
              {offset && (
                <div className="dlg-grid">
                  {offsetField('x', t('ribbonWatermarkHorizontal'))}
                  {frameField('h', t('ribbonWatermarkHorizontal'))}
                  {offsetField('y', t('ribbonDocVertical'))}
                  {frameField('v', t('ribbonDocVertical'))}
                </div>
              )}
            </section>
          )}
        </div>
        <div className={panelClass(tab === 'wrapping')} role="tabpanel" data-tab="wrapping">
          {distSides.length > 0 && (
            <section className="dlg-group">
              <h3>{t('ribbonDropCapDistance')}</h3>
              <div className="dlg-grid">
                {distSides.map(({ side, label }) => (
                  <div key={side} className="dlg-field" data-side={side}>
                    <span className="dlg-label">{t(label)}</span>
                    <SpinField>
                      <LengthInput
                        value={pxToTwips(dist[side] ?? 0)}
                        min={0}
                        max={WRAP_DIST_TWIPS_MAX}
                        ariaLabel={`${t('ribbonDropCapDistance')}: ${t(label)}`}
                        live
                        onCommit={(twips) =>
                          twips !== null && setDist((was) => ({ ...was, [side]: twipsToPx(twips) }))
                        }
                      />
                    </SpinField>
                  </div>
                ))}
              </div>
            </section>
          )}
        </div>
        <div className={panelClass(tab === 'size')} role="tabpanel" data-tab="size">
          <section className="dlg-group">
            <div className="dlg-grid">
              {sizeField('h', t('ribbonPicHeight'))}
              {sizeField('w', t('ribbonPicWidth'))}
              <div className="dlg-field">
                <span className="dlg-label">{t('ribbonArrangeRotate')}</span>
                <SpinField
                  unit="°"
                  disabled={!current.canRotate}
                  onStep={(direction) => {
                    const next = Math.round(turn) + direction
                    if (current.canRotate && Math.abs(next) <= 3600) setRotation(String(next))
                  }}
                >
                  <input
                    ref={rotationRef}
                    name="rotation"
                    disabled={!current.canRotate}
                    inputMode="numeric"
                    aria-label={t('ribbonArrangeRotate')}
                    aria-invalid={!valid}
                    value={rotation}
                    onChange={(e) => setRotation(e.target.value)}
                  />
                </SpinField>
              </div>
            </div>
          </section>
          <section className="dlg-group">
            <h3>{t('ribbonSizeScale')}</h3>
            <div className="dlg-grid">
              {scaleField('h', t('ribbonPicHeight'))}
              {scaleField('w', t('ribbonPicWidth'))}
            </div>
            <div className="dlg-check-list">
              <label className="dlg-check">
                <input
                  type="checkbox"
                  name="lock"
                  checked={lock}
                  onChange={(e) => setLock(e.target.checked)}
                />
                {t('ribbonLockAspectRatio')}
              </label>
              <label className="dlg-check">
                <input
                  type="checkbox"
                  name="fromOriginal"
                  disabled={!original}
                  checked={fromOriginal && !!original}
                  onChange={(e) => {
                    setTyped(null)
                    setFromOriginal(e.target.checked)
                  }}
                />
                {t('ribbonSizeScaleFromOriginal')}
              </label>
            </div>
          </section>
        </div>
      </div>
    </FormDialog>
  )
}

const REDUCE_LABELS: Record<ReducePpi, StringKey> = {
  220: 'ribbonReducePrint',
  150: 'ribbonReduceScreen',
  96: 'ribbonReduceEmail',
}

const megabytes = (bytes: number) =>
  bytes >= 1024 * 1024
    ? `${(bytes / (1024 * 1024)).toFixed(1)} MB`
    : `${Math.max(1, Math.round(bytes / 1024))} KB`

/**
 * Word's File > Reduce File Size: the pictures stored at more pixels than the
 * chosen quality needs are resampled and the document is saved; the dialog
 * stays open to say what happened.
 */
export function ReduceFileSizeDialog({
  selectedPictures,
  onReduce,
  onClose,
}: {
  /** how many pictures the selection held when the dialog opened */
  selectedPictures: number
  onReduce: (
    ppi: ReducePpi | null,
    deleteCropped: boolean,
    selectedOnly: boolean,
  ) => Promise<ReduceResult>
  onClose: () => void
}) {
  const { t } = useI18n()
  const [ppi, setPpi] = useState<ReducePpi | null>(150)
  const [deleteCropped, setDeleteCropped] = useState(false)
  const [selectedOnly, setSelectedOnly] = useState(false)
  const [busy, setBusy] = useState(false)
  const [result, setResult] = useState<ReduceResult | null>(null)
  const close = () => {
    if (!busy) onClose()
  }
  const keys = useModalKeys(close)
  const untouched = result && 'outcome' in result ? result.outcome.untouched : 0
  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <form
        className="modal gs-form tco-dialog hlc-dialog reduce-size-dialog"
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          setBusy(true)
          setResult(null)
          void onReduce(ppi, deleteCropped, selectedOnly)
            .catch((): ReduceResult => ({ status: 'failed' }))
            .then((next) => {
              setResult(next)
              setBusy(false)
            })
        }}
      >
        <h2>{t('ribbonReduceFileSize')}</h2>
        <div className="dlg-body">
          <fieldset>
            <legend>{t('ribbonReduceQuality')}</legend>
            {REDUCE_PPI.map((value) => (
              <label key={value} className="tco-check">
                <input
                  type="radio"
                  name="ppi"
                  value={value}
                  disabled={busy}
                  checked={ppi === value}
                  onChange={() => setPpi(value)}
                />
                {t(REDUCE_LABELS[value])}
              </label>
            ))}
            <label className="tco-check">
              <input
                type="radio"
                name="ppi"
                value="keep"
                disabled={busy}
                checked={ppi === null}
                onChange={() => setPpi(null)}
              />
              {t('ribbonReduceKeepResolution')}
            </label>
          </fieldset>
          <label className="tco-check">
            <input
              type="checkbox"
              name="deleteCropped"
              disabled={busy}
              checked={deleteCropped}
              onChange={(e) => setDeleteCropped(e.target.checked)}
            />
            {t('ribbonReduceDeleteCropped')}
          </label>
          <fieldset>
            <legend>{t('ribbonReduceApplyTo')}</legend>
            <label className="tco-check">
              <input
                type="radio"
                name="scope"
                value="all"
                disabled={busy}
                checked={!selectedOnly}
                onChange={() => setSelectedOnly(false)}
              />
              {t('ribbonReduceAllPictures')}
            </label>
            <label className="tco-check">
              <input
                type="radio"
                name="scope"
                value="selected"
                disabled={busy || selectedPictures === 0}
                checked={selectedOnly}
                onChange={() => setSelectedOnly(true)}
              />
              {t('ribbonReduceSelectedOnly')}
            </label>
          </fieldset>
          <p className="reduce-size-note">{t('ribbonReduceNote')}</p>
          <div className="reduce-size-result" role="status" data-status={result?.status}>
            {busy && t('ribbonReduceWorking')}
            {result?.status === 'done' &&
              t('ribbonReduceDone', {
                n: result.outcome.reduced,
                total: result.outcome.reduced + result.outcome.smallEnough + untouched,
                before: megabytes(result.outcome.bytesBefore),
                after: megabytes(result.outcome.bytesAfter),
              })}
            {result?.status === 'none' &&
              t(
                ppi === null || deleteCropped || selectedOnly
                  ? 'ribbonReduceNothing'
                  : 'ribbonReduceNone',
              )}
            {result?.status === 'failed' && t('ribbonReduceFailed')}
            {result?.status === 'raced' && t('ribbonReduceRaced')}
            {untouched > 0 && <div>{t('ribbonReduceUntouched', { n: untouched })}</div>}
          </div>
        </div>
        <div className="modal-actions">
          <span />
          <div className="tco-actions-right">
            <button type="button" disabled={busy} onClick={close}>
              {t('ribbonClose')}
            </button>
            <button
              type="submit"
              className="primary"
              disabled={busy || (ppi === null && !deleteCropped)}
            >
              {t('ribbonReduceAction')}
            </button>
          </div>
        </div>
      </form>
    </div>
  )
}

/**
 * Insert > File, once the file is picked: the whole of it or only what one of
 * its bookmarks covers (the Range of Word's dialog), and whether what goes in
 * stays linked to the file (Link to File).
 */
export function InsertFileRangeDialog({
  fileName,
  bookmarks,
  onAnswer,
}: {
  fileName: string
  bookmarks: string[]
  /** the range (a bookmark's name, null for the whole document) and the link; undefined to give up */
  onAnswer: (options: { range: string | null; link: boolean } | undefined) => void
}) {
  const { t } = useI18n()
  const [range, setRange] = useState('')
  const [link, setLink] = useState(false)
  return (
    <FormDialog
      title={t('ribbonInsertFileRangeTitle')}
      name="insert-file-range-dialog"
      onSubmit={() => onAnswer({ range: range === '' ? null : range, link })}
      onClose={() => onAnswer(undefined)}
    >
      <p className="insert-file-name">{fileName}</p>
      <label className="tco-check insert-file-link">
        <input
          type="checkbox"
          name="link"
          checked={link}
          onChange={(e) => setLink(e.target.checked)}
        />
        {t('ribbonInsertFileLink')}
      </label>
      <label className="insert-file-range">
        {fieldLabel(t('ribbonInsertFileRange'))}
        <select name="range" autoFocus value={range} onChange={(e) => setRange(e.target.value)}>
          <option value="">{t('ribbonInsertFileWhole')}</option>
          {bookmarks.map((name) => (
            <option key={name} value={name}>
              {name}
            </option>
          ))}
        </select>
      </label>
    </FormDialog>
  )
}

/** Insert > Pictures > Picture from File, once the file is picked: the Options of Word's picture panel */
export function InsertPictureOptionsDialog({
  fileName,
  onAnswer,
}: {
  fileName: string
  /** undefined to give up */
  onAnswer: (options: { link: boolean } | undefined) => void
}) {
  const { t } = useI18n()
  const [link, setLink] = useState(false)
  return (
    <FormDialog
      title={t('ribbonInsertPictureTitle')}
      name="insert-file-range-dialog insert-picture-options-dialog"
      onSubmit={() => onAnswer({ link })}
      onClose={() => onAnswer(undefined)}
    >
      <p className="insert-file-name">{fileName}</p>
      <label className="tco-check insert-file-link">
        <input
          type="checkbox"
          name="link"
          checked={link}
          onChange={(e) => setLink(e.target.checked)}
        />
        {t('ribbonInsertFileLink')}
      </label>
    </FormDialog>
  )
}

const templateTitle = (fileName: string) => fileName.replace(/\.[^.]+$/, '')

/** File > New from Template: the templates folder as a gallery, and a way to any other file */
export function TemplateGalleryDialog({
  onCreate,
  onBrowse,
  onClose,
}: {
  onCreate: (fileName: string) => Promise<unknown>
  onBrowse: () => Promise<unknown>
  onClose: () => void
}) {
  const { t } = useI18n()
  const [templates, setTemplates] = useState<TemplateEntry[] | null>(null)
  const [picked, setPicked] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  // the ref turns away a second activation that lands before the re-render
  const busyRef = useRef(false)
  const run = async (start: () => Promise<unknown>) => {
    if (busyRef.current) return
    busyRef.current = true
    setBusy(true)
    try {
      await start()
    } finally {
      busyRef.current = false
      setBusy(false)
    }
  }
  const close = () => {
    if (!busyRef.current) onClose()
  }
  const keys = useModalKeys(close)
  useEffect(() => {
    let live = true
    void window.desktop
      .listTemplates()
      .catch((): TemplateEntry[] => [])
      .then((list) => {
        if (!live) return
        setTemplates(list)
        setPicked(list[0]?.name ?? null)
      })
    return () => {
      live = false
    }
  }, [])
  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <form
        className="modal gs-form tco-dialog template-gallery-dialog"
        noValidate
        aria-busy={busy}
        onSubmit={(e) => {
          e.preventDefault()
          if (picked) void run(() => onCreate(picked))
        }}
      >
        <h2>{t('appTemplateGalleryTitle')}</h2>
        <div className="dlg-body">
          <div
            className="template-gallery"
            role="listbox"
            aria-label={t('appTemplateGalleryTitle')}
          >
            {templates?.length === 0 && (
              <p className="template-gallery-empty">{t('appTemplateGalleryEmpty')}</p>
            )}
            {templates?.map((entry) => (
              <button
                key={entry.name}
                type="button"
                role="option"
                aria-selected={picked === entry.name}
                className="template-tile"
                data-template={entry.name}
                title={entry.name}
                onClick={() => setPicked(entry.name)}
                onDoubleClick={() => void run(() => onCreate(entry.name))}
              >
                <span className="template-thumb">
                  {entry.thumbnail ? <img src={entry.thumbnail} alt="" /> : <IconDoc />}
                </span>
                <span className="template-name">{templateTitle(entry.name)}</span>
              </button>
            ))}
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" name="browse" onClick={() => void run(onBrowse)}>
            {t('appTemplateGalleryBrowse')}
          </button>
          <div className="tco-actions-right">
            <button type="button" onClick={close}>
              {t('ribbonCancel')}
            </button>
            <button type="submit" className="primary" disabled={!picked}>
              {t('appTemplateGalleryCreate')}
            </button>
          </div>
        </div>
      </form>
    </div>
  )
}

const LN_RESTARTS: Array<[LineNumbering['restart'], StringKey]> = [
  ['newPage', 'ribbonLnRestartPage'],
  ['newSection', 'ribbonLnRestartSection'],
  ['continuous', 'ribbonBreakContinuous'],
]

/** Word's Line Numbers dialog: whether the section's lines are numbered, and how */
export function LineNumbersDialog({
  current,
  onApply,
  onClose,
}: {
  /** the section's numbering; undefined when its lines are not numbered */
  current: LineNumbering | undefined
  /** null takes the numbering off */
  onApply: (next: LineNumbering | null) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [on, setOn] = useState(!!current)
  const [start, setStart] = useState(String(current?.start ?? 1))
  const [countBy, setCountBy] = useState(String(current?.countBy ?? 1))
  const [distance, setDistance] = useState<number | null>(current?.distance ?? null)
  const [restart, setRestart] = useState<LineNumbering['restart']>(current?.restart ?? 'newPage')
  const whole = (text: string) => (/^\d+$/.test(text.trim()) ? Number(text) : NaN)
  const valid = !on || (whole(start) >= 1 && whole(countBy) >= 1 && whole(countBy) <= 100)
  return (
    <FormDialog
      title={t('ribbonLineNumbers')}
      name="line-numbers-dialog"
      okDisabled={!valid}
      onClose={onClose}
      onSubmit={() => {
        onClose()
        onApply(
          on
            ? {
                countBy: whole(countBy),
                start: whole(start),
                restart,
                ...(distance !== null ? { distance } : {}),
              }
            : null,
        )
      }}
    >
      <label className="tco-check">
        <input type="checkbox" name="on" checked={on} onChange={(e) => setOn(e.target.checked)} />
        {t('ribbonLnAdd')}
      </label>
      <div className="tco-grid">
        <span>{t('ribbonListStartAt')}</span>
        <input
          name="start"
          inputMode="numeric"
          aria-label={t('ribbonListStartAt')}
          disabled={!on}
          value={start}
          onChange={(e) => setStart(e.target.value)}
        />
        <span>{t('ribbonLnFromText')}</span>
        <LengthInput
          value={distance}
          max={31680}
          allowEmpty
          placeholder={t('ribbonAuto')}
          ariaLabel={t('ribbonLnFromText')}
          disabled={!on}
          live
          onCommit={setDistance}
        />
        <span>{t('ribbonLnCountBy')}</span>
        <input
          name="countBy"
          inputMode="numeric"
          aria-label={t('ribbonLnCountBy')}
          disabled={!on}
          value={countBy}
          onChange={(e) => setCountBy(e.target.value)}
        />
      </div>
      <fieldset>
        <legend>{t('ribbonLnNumbering')}</legend>
        {LN_RESTARTS.map(([value, label]) => (
          <label key={value} className="tco-check">
            <input
              type="radio"
              name="restart"
              value={value}
              disabled={!on}
              checked={restart === value}
              onChange={() => setRestart(value)}
            />
            {t(label)}
          </label>
        ))}
      </fieldset>
    </FormDialog>
  )
}

/** Word's Custom Paragraph Spacing: the spacing of the document's default paragraph style, typed by hand */
export function ParagraphSpacingDialog({
  current,
  onApply,
  onClose,
}: {
  current: { beforeTwips: number; afterTwips: number; line: number }
  onApply: (next: { beforeTwips: number; afterTwips: number; line: number }) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [before, setBefore] = useState(String(current.beforeTwips / 20))
  const [after, setAfter] = useState(String(current.afterTwips / 20))
  const [line, setLine] = useState(String(current.line))
  const points = (text: string) => (/^\d+(\.\d+)?$/.test(text.trim()) ? Number(text) : NaN)
  const valid =
    points(before) <= 1584 && points(after) <= 1584 && points(line) >= 0.25 && points(line) <= 10
  const field = (name: string, label: string, value: string, set: (v: string) => void) => (
    <>
      <span>{label}</span>
      <input
        name={name}
        inputMode="decimal"
        aria-label={label}
        value={value}
        onChange={(e) => set(e.target.value)}
      />
    </>
  )
  return (
    <FormDialog
      title={asTitle(t('ribbonPsCustom'))}
      name="paragraph-spacing-dialog"
      okDisabled={!valid}
      onClose={onClose}
      onSubmit={() => {
        onClose()
        onApply({
          beforeTwips: Math.round(points(before) * 20),
          afterTwips: Math.round(points(after) * 20),
          line: points(line),
        })
      }}
    >
      <div className="tco-grid">
        {field('before', `${t('ribbonSpaceBefore')} (pt)`, before, setBefore)}
        {field('after', `${t('ribbonSpaceAfter')} (pt)`, after, setAfter)}
        {field('line', t('appLineSpacingLabel'), line, setLine)}
      </div>
    </FormDialog>
  )
}

/** Word's Save as a New Style Set: the name the document's styles are kept under on this computer */
export function SaveStyleSetDialog({
  onSave,
  onClose,
}: {
  onSave: (name: string) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [name, setName] = useState('')
  return (
    <FormDialog
      title={asTitle(t('ribbonStyleSetSave'))}
      name="save-style-set-dialog"
      okDisabled={!name.trim()}
      onClose={onClose}
      onSubmit={() => {
        onClose()
        onSave(name.trim())
      }}
    >
      <div className="tco-grid">
        <span>{t('ribbonStyleDialogName')}</span>
        <input
          name="name"
          autoFocus
          aria-label={t('ribbonStyleDialogName')}
          value={name}
          onChange={(e) => setName(e.target.value)}
        />
      </div>
    </FormDialog>
  )
}

const EQ_JC: Array<[MathPr['defJc'], StringKey]> = [
  ['centerGroup', 'ribbonEqOptJcGroup'],
  ['left', 'ribbonMarginLeft'],
  ['right', 'ribbonMarginRight'],
  ['center', 'ribbonPgCentered'],
]

const EQ_BRK: Array<[NonNullable<MathPr['brkBin']>, StringKey]> = [
  ['before', 'ribbonEqOptBrkBefore'],
  ['after', 'ribbonEqOptBrkAfter'],
  ['repeat', 'ribbonEqOptBrkRepeat'],
]

const EQ_BREAK_DEFAULTS: Partial<MathPr> = { ...DEFAULT_MATH_BREAKS, wrapRight: false }

const EQ_LIMITS: Array<['intLim' | 'naryLim', StringKey, StringKey, StringKey]> = [
  ['intLim', 'ribbonEqOptIntegrals', 'ribbonEqOptIntSide', 'ribbonEqOptIntCenter'],
  ['naryLim', 'ribbonEqOptNary', 'ribbonEqOptNarySide', 'ribbonEqOptNaryCenter'],
]

/** Word's Equation Options: the document's math settings (settings.xml m:mathPr) */
export function EquationOptionsDialog({
  current,
  onApply,
  onClose,
}: {
  current: MathPr
  onApply: (next: MathPr) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [next, setNext] = useState(current)
  const [tab, setTab] = useState<'general' | 'display'>('general')
  const set = (patch: Partial<MathPr>) => setNext((prev) => ({ ...prev, ...patch }))
  // an absent break child and Word's value for it are the same setting
  const valueOf = (pr: MathPr, k: keyof MathPr) => pr[k] ?? EQ_BREAK_DEFAULTS[k]
  const changed = (Object.keys(next) as Array<keyof MathPr>).some(
    (k) => valueOf(next, k) !== valueOf(current, k),
  )
  const { families, load: loadFonts } = useSystemFontFamilies()
  const mathFont = next.mathFont ?? WORD_MATH_FONT
  const brkBin = next.brkBin ?? DEFAULT_MATH_BREAKS.brkBin
  const mathFonts = [
    ...new Set([
      WORD_MATH_FONT,
      current.mathFont ?? WORD_MATH_FONT,
      ...MATH_FONT_CANDIDATES.filter((font) => families.includes(font)),
    ]),
  ]
  return (
    <FormDialog
      title={t('ribbonEqOptTitle')}
      name="dlg review-dlg equation-options-dialog"
      onClose={onClose}
      onSubmit={() => {
        onClose()
        if (changed) onApply(next)
      }}
    >
      <DialogTabs
        tabs={[
          { id: 'general', label: t('ribbonPropGeneral') },
          { id: 'display', label: t('ribbonEqOptDisplay') },
        ]}
        current={tab}
        onPick={setTab}
      />
      <div className="dlg-body tab-stack">
        <div
          className={`${panelClass(tab === 'general')} review-single`}
          role="tabpanel"
          data-tab="general"
        >
          <div className="dlg-grid">
            <div className="dlg-field">
              <span className="dlg-label">{fieldLabel(t('ribbonEqOptFont'))}</span>
              <select
                name="mathFont"
                autoFocus
                value={mathFont}
                aria-label={t('ribbonEqOptFont')}
                onFocus={loadFonts}
                onChange={(e) => set({ mathFont: e.target.value })}
              >
                {mathFonts.map((font) => (
                  <option key={font} value={font}>
                    {font}
                  </option>
                ))}
              </select>
            </div>
            <label className="dlg-check eq-opt-wide">
              <input
                type="checkbox"
                name="smallFrac"
                checked={next.smallFrac === true}
                onChange={(e) => set({ smallFrac: e.target.checked })}
              />
              {t('ribbonEqOptSmallFrac')}
            </label>
            <div className="dlg-field">
              <span className="dlg-label">{fieldLabel(t('ribbonEqOptBrkBin'))}</span>
              <select
                name="brkBin"
                value={brkBin}
                aria-label={t('ribbonEqOptBrkBin')}
                onChange={(e) => set({ brkBin: e.target.value as MathPr['brkBin'] })}
              >
                {EQ_BRK.map(([value, label]) => (
                  <option key={value} value={value}>
                    {t(label)}
                  </option>
                ))}
              </select>
            </div>
            <div className="dlg-field">
              <span className="dlg-label">{fieldLabel(t('ribbonEqOptBrkSub'))}</span>
              <select
                name="brkBinSub"
                disabled={brkBin !== 'repeat'}
                value={next.brkBinSub ?? DEFAULT_MATH_BREAKS.brkBinSub}
                aria-label={t('ribbonEqOptBrkSub')}
                onChange={(e) => set({ brkBinSub: e.target.value as MathPr['brkBinSub'] })}
              >
                {['--', '-+', '+-'].map((value) => (
                  <option key={value} value={value}>
                    {value}
                  </option>
                ))}
              </select>
            </div>
          </div>
        </div>
        <div className={panelClass(tab === 'display')} role="tabpanel" data-tab="display">
          {EQ_LIMITS.map(([field, title, side, centered]) => (
            <div key={field} className="dlg-group eq-opt-limits">
              <h3>{t(title)}</h3>
              <div className="dlg-check-list">
                {(
                  [
                    ['subSup', side],
                    ['undOvr', centered],
                  ] as const
                ).map(([value, label]) => (
                  <label key={value} className="dlg-check">
                    <input
                      type="radio"
                      name={field}
                      value={value}
                      checked={next[field] === value}
                      onChange={() => set({ [field]: value })}
                    />
                    {t(label)}
                  </label>
                ))}
              </div>
            </div>
          ))}
          <div className="dlg-group">
            <label className="dlg-check">
              <input
                type="checkbox"
                name="dispDef"
                checked={next.dispDef}
                onChange={(e) => set({ dispDef: e.target.checked })}
              />
              {t('ribbonEqOptDispDef')}
            </label>
            <div className="dlg-grid">
              <div className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('ribbonEqOptLeftMargin'))}</span>
                <SpinField disabled={!next.dispDef}>
                  <LengthInput
                    value={next.lMarginTwips}
                    max={31680}
                    ariaLabel={t('ribbonEqOptLeftMargin')}
                    disabled={!next.dispDef}
                    live
                    onCommit={(twips) => set({ lMarginTwips: twips ?? 0 })}
                  />
                </SpinField>
              </div>
              <div className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('ribbonEqOptRightMargin'))}</span>
                <SpinField disabled={!next.dispDef}>
                  <LengthInput
                    value={next.rMarginTwips}
                    max={31680}
                    ariaLabel={t('ribbonEqOptRightMargin')}
                    disabled={!next.dispDef}
                    live
                    onCommit={(twips) => set({ rMarginTwips: twips ?? 0 })}
                  />
                </SpinField>
              </div>
              <div className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('ribbonEqOptJc'))}</span>
                <select
                  name="defJc"
                  aria-label={t('ribbonEqOptJc')}
                  disabled={!next.dispDef}
                  value={next.defJc}
                  onChange={(e) => set({ defJc: e.target.value as MathPr['defJc'] })}
                >
                  {EQ_JC.map(([value, label]) => (
                    <option key={value} value={value}>
                      {t(label)}
                    </option>
                  ))}
                </select>
              </div>
            </div>
          </div>
          <div className="dlg-group">
            <h3>{t('ribbonEqOptWrapped')}</h3>
            <div className="eq-opt-wrap">
              <label className="dlg-check">
                <input
                  type="radio"
                  name="wrap"
                  value="indent"
                  checked={next.wrapRight !== true}
                  onChange={() => set({ wrapRight: false })}
                />
                {fieldLabel(t('ribbonEqOptWrapIndent'))}
              </label>
              <SpinField disabled={next.wrapRight === true}>
                <LengthInput
                  value={next.wrapIndentTwips ?? DEFAULT_MATH_BREAKS.wrapIndentTwips}
                  max={31680}
                  ariaLabel={t('ribbonEqOptWrapIndent')}
                  disabled={next.wrapRight === true}
                  live
                  onCommit={(twips) => set({ wrapIndentTwips: twips ?? 0 })}
                />
              </SpinField>
            </div>
            <label className="dlg-check">
              <input
                type="radio"
                name="wrap"
                value="right"
                checked={next.wrapRight === true}
                onChange={() => set({ wrapRight: true })}
              />
              {t('ribbonEqOptWrapRight')}
            </label>
          </div>
        </div>
      </div>
    </FormDialog>
  )
}
