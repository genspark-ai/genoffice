/**
 * The dialogs of the File and Tools menus: Rename…, Properties, New from
 * Template…, the read-only question a file asks on opening, Set Proofing
 * Language…, AutoCorrect Options… and Translate….
 */
import { useEffect, useId, useRef, useState } from 'react'
import type { KeyboardEvent } from 'react'
import { Dropdown, fieldLabel } from '@genoffice/ui'
import type {
  CustomPropertyKind,
  DeckPropertiesInfo,
  DeckPropertyChanges,
  FileMoveResult,
  TemplateEntry,
} from '../../shared/ipc'
import {
  AUTOFORMAT_RULES,
  upsertEntry,
  type AutocorrectExceptions,
  type AutocorrectPrefs,
  type AutocorrectRule,
  type ReplaceEntry,
} from '../autocorrect'
import { useI18n, type StringKey } from '../i18n/locale'
import { PROOFING_LANGUAGES, languageName } from '../proofing-languages'
import type { ProofingScope, readProofingScopes } from '../text-dialogs'
import { FieldError } from './FieldError'
import { useModalDialog } from './modal-dialog'

/** Enter in a text field, a check box or a radio; the default is stopped so that the key does not
 *  also press the button that has the focus once the dialog is gone */
const onEnter = (run: () => void) => (e: KeyboardEvent) => {
  if (e.key !== 'Enter' || e.nativeEvent.isComposing) return
  if (!(e.target instanceof HTMLInputElement)) return
  e.preventDefault()
  run()
}

type MoveFailure = Exclude<FileMoveResult, { ok: true }>['error']
const MOVE_ERRORS: Record<MoveFailure, StringKey> = {
  badName: 'appFileRenameBadName',
  exists: 'appFileRenameExists',
  failed: 'appFileMoveFailed',
  missing: 'appFileMoveFailed',
}

export const fileMoveError = (result: FileMoveResult): StringKey | null =>
  result.ok ? null : MOVE_ERRORS[result.error]

/** File > Rename…: the file's name without its extension; the file stays in its folder */
export function RenameDialog({
  name,
  onRename,
  onClose,
}: {
  name: string
  onRename: (name: string) => Promise<FileMoveResult>
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [text, setText] = useState(name)
  const [failure, setFailure] = useState<MoveFailure | null>(null)
  const error = failure && MOVE_ERRORS[failure]
  // the same name would be refused again; a move that failed for another reason may work now
  const refused = failure !== null && failure !== 'failed'
  const input = useRef<HTMLInputElement>(null)
  const errorId = useId()
  const [busy, setBusy] = useState(false)
  const submit = async () => {
    if (busy || refused || !text.trim()) return
    setBusy(true)
    const result = await onRename(text).catch((): FileMoveResult => ({
      ok: false,
      error: 'failed',
    }))
    setBusy(false)
    if (result.ok) onClose()
    else {
      setFailure(result.error)
      input.current?.focus()
    }
  }
  return (
    <div className="modal-backdrop">
      <div className="modal dlg file-dlg rename-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('appFileRenameTitle')}</h2>
        <div className="dlg-body" onKeyDown={onEnter(() => void submit())}>
          <div className="dlg-panel">
            <label className="dlg-field">
              <span className="dlg-label">{t('appFileRenameName')}</span>
              <input
                type="text"
                name="file-name"
                ref={input}
                autoFocus
                value={text}
                aria-invalid={error !== null}
                aria-describedby={error ? errorId : undefined}
                onFocus={(e) => e.currentTarget.select()}
                onChange={(e) => {
                  setText(e.target.value)
                  setFailure(null)
                }}
              />
            </label>
            <FieldError
              id={errorId}
              error={error && t(error)}
              sentences={[...new Set(Object.values(MOVE_ERRORS))].map((key) => t(key))}
            />
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button
            className="primary"
            disabled={busy || refused || !text.trim()}
            onClick={() => void submit()}
          >
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

/** the Summary fields of PowerPoint's Properties, in its order */
const SUMMARY: ReadonlyArray<{ part: 'core' | 'app'; key: string; label: StringKey }> = [
  { part: 'core', key: 'title', label: 'appPropsFieldTitle' },
  { part: 'core', key: 'subject', label: 'appPropsSubject' },
  { part: 'core', key: 'creator', label: 'appPropsAuthor' },
  { part: 'app', key: 'manager', label: 'appPropsManager' },
  { part: 'app', key: 'company', label: 'appPropsCompany' },
  { part: 'core', key: 'category', label: 'appPropsCategory' },
  { part: 'core', key: 'keywords', label: 'appPropsKeywords' },
  { part: 'core', key: 'description', label: 'appPropsComments' },
  { part: 'app', key: 'hyperlinkBase', label: 'appPropsHyperlinkBase' },
]
const summaryId = (field: (typeof SUMMARY)[number]) => `${field.part}.${field.key}`

export function summaryValues(props: Pick<DeckPropertiesInfo, 'core' | 'app'>) {
  return Object.fromEntries(SUMMARY.map((f) => [summaryId(f), props[f.part][f.key] ?? '']))
}

/** what turns `before` into `after`: an emptied field removes its property */
export function summaryChanges(
  before: Record<string, string>,
  after: Record<string, string>,
): Pick<DeckPropertyChanges, 'core' | 'app'> {
  const core: Record<string, string | null> = {}
  const app: Record<string, string | null> = {}
  for (const field of SUMMARY) {
    const value = (after[summaryId(field)] ?? '').trim()
    if (value !== (before[summaryId(field)] ?? ''))
      (field.part === 'core' ? core : app)[field.key] = value || null
  }
  return {
    ...(Object.keys(core).length ? { core } : {}),
    ...(Object.keys(app).length ? { app } : {}),
  }
}

/** a row of the Custom tab; a date is its day (YYYY-MM-DD), a yes or no is true / false */
export interface CustomRow {
  name: string
  /** null for a stored type the tab has no type for: listed, and only Delete acts on it */
  kind: CustomPropertyKind | null
  value: string
}

export const customRows = (props: Pick<DeckPropertiesInfo, 'custom'>): CustomRow[] =>
  props.custom.map((p) => ({
    name: p.name,
    kind: p.kind,
    value: p.kind === 'date' ? p.value.slice(0, 10) : p.value,
  }))

/** the typed value of a row, or null when the text is not a value of its type */
export function customValue(
  kind: CustomPropertyKind,
  text: string,
): string | number | boolean | null {
  const value = text.trim()
  if (kind === 'bool') return value === 'true'
  if (kind === 'number')
    return value !== '' && Number.isFinite(Number(value)) ? Number(value) : null
  if (kind === 'date') return /^\d{4}-\d{2}-\d{2}$/.test(value) ? value : null
  return value || null
}

/** what turns the `before` rows into the `after` rows: removed names go, new and changed rows are set */
export function customChanges(
  before: readonly CustomRow[],
  after: readonly CustomRow[],
): Pick<DeckPropertyChanges, 'custom' | 'customKinds'> {
  const custom: NonNullable<DeckPropertyChanges['custom']> = {}
  const customKinds: NonNullable<DeckPropertyChanges['customKinds']> = {}
  for (const row of before) {
    if (!after.some((r) => r.name === row.name)) custom[row.name] = null
  }
  for (const row of after) {
    const old = before.find((r) => r.name === row.name)
    if (!row.kind || (old && old.kind === row.kind && old.value === row.value)) continue
    const value = customValue(row.kind, row.value)
    if (value === null) continue
    custom[row.name] = value
    customKinds[row.name] = row.kind
  }
  return Object.keys(custom).length ? { custom, customKinds } : {}
}

const KINDS: ReadonlyArray<{ kind: CustomPropertyKind; label: StringKey }> = [
  { kind: 'text', label: 'appPropsTypeText' },
  { kind: 'date', label: 'appPropsTypeDate' },
  { kind: 'number', label: 'appPropsTypeNumber' },
  { kind: 'bool', label: 'appPropsYesNo' },
]

const CONTENT_GROUPS: ReadonlyArray<[keyof DeckPropertiesInfo['contents'], StringKey]> = [
  ['fonts', 'appPropsFontsUsed'],
  ['themes', 'appPropsTheme'],
  ['titles', 'appPropsSlideTitles'],
]

type PropsTab = 'general' | 'summary' | 'statistics' | 'content' | 'custom'

/** File > Properties: General, Summary, Statistics, Content and Custom, as PowerPoint's dialog */
export function PropertiesDialog({
  props,
  fileName,
  slideCount,
  hiddenCount,
  onApply,
  onClose,
}: {
  props: DeckPropertiesInfo
  fileName: string
  slideCount: number
  hiddenCount: number
  onApply: (changes: DeckPropertyChanges) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t, dateLocale } = useI18n()
  const [tab, setTab] = useState<PropsTab>('summary')
  const [before] = useState(() => summaryValues(props))
  const [summary, setSummary] = useState(before)
  const [rowsBefore] = useState(() => customRows(props))
  const [rows, setRows] = useState(rowsBefore)
  const [name, setName] = useState('')
  const [kind, setKind] = useState<CustomPropertyKind>('text')
  const [value, setValue] = useState('')
  const picked = rows.find((r) => r.name === name.trim())
  const typed = kind === 'bool' ? value === 'true' : customValue(kind, value)
  const canAdd = !!name.trim() && typed !== null && picked?.kind !== null
  // an empty value is not wrong yet: Add waits for it
  const valueWrong = kind === 'number' && value.trim() !== '' && typed === null
  const errorId = useId()

  const when = (text: string | undefined, ms?: number) => {
    const date = text ? new Date(text) : ms ? new Date(ms) : null
    return date && !Number.isNaN(date.getTime()) ? date.toLocaleString(dateLocale) : ''
  }
  const pick = (row: CustomRow) => {
    setName(row.name)
    if (row.kind) setKind(row.kind)
    setValue(row.value)
  }
  const addRow = () => {
    if (!canAdd) return
    const row: CustomRow = {
      name: name.trim(),
      kind,
      value: kind === 'bool' ? String(typed) : value.trim(),
    }
    setRows((list) =>
      list.some((r) => r.name === row.name)
        ? list.map((r) => (r.name === row.name ? row : r))
        : [...list, row],
    )
  }
  const apply = () => {
    onApply({ ...summaryChanges(before, summary), ...customChanges(rowsBefore, rows) })
  }
  const tabs: Array<[PropsTab, StringKey]> = [
    ['general', 'appPropsGeneral'],
    ['summary', 'appPropsSummary'],
    ['statistics', 'appPropsStatistics'],
    ['content', 'appPropsContent'],
    ['custom', 'appPropsCustom'],
  ]
  const fact = (label: StringKey, text: string) => (
    <div className="dlg-field" key={label}>
      <span className="dlg-label">{t(label)}</span>
      <span className="props-value">{text}</span>
    </div>
  )
  const minutes = Number(props.app.totalTime)
  const extension = /\.[^./\\]+$/.exec(props.file?.path ?? '')?.[0].toLowerCase()
  const counts: Array<[StringKey, number]> = [
    ['ribbonGroupSlides', slideCount],
    ['appPropsHiddenSlides', hiddenCount],
  ]

  return (
    <div className="modal-backdrop">
      <div className="modal dlg file-dlg props-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('appPropsTitle')}</h2>
        <div className="dlg-tabs" role="tablist">
          {tabs.map(([id, label]) => (
            <button
              key={id}
              type="button"
              role="tab"
              aria-selected={tab === id}
              className={tab === id ? 'active' : undefined}
              onClick={() => setTab(id)}
            >
              {t(label)}
            </button>
          ))}
        </div>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div role="tabpanel" hidden={tab !== 'general'} className="dlg-grid props-facts">
              {fact('appFileRenameName', fileName)}
              {extension && fact('appPropsType', t('appPropsFileType', { ext: extension }))}
              {props.file && fact('appPropsLocation', props.file.path)}
              {props.file &&
                fact(
                  'appPropsSize',
                  t('appPropsSizeValue', {
                    kb: Math.max(1, Math.round(props.file.sizeBytes / 1024)).toLocaleString(
                      dateLocale,
                    ),
                    n: props.file.sizeBytes.toLocaleString(dateLocale),
                  }),
                )}
              {props.file && fact('appPropsCreated', when(undefined, props.file.createdMs))}
              {props.file && fact('appPropsModified', when(undefined, props.file.modifiedMs))}
            </div>
            <div
              role="tabpanel"
              hidden={tab !== 'summary'}
              className="dlg-grid"
              onKeyDown={onEnter(apply)}
            >
              {SUMMARY.map((field) => {
                const id = summaryId(field)
                const control = {
                  name: id,
                  value: summary[id] ?? '',
                  onChange: (e: { target: { value: string } }) =>
                    setSummary((s) => ({ ...s, [id]: e.target.value })),
                }
                return (
                  <label key={id} className="dlg-field">
                    <span className="dlg-label">{t(field.label)}</span>
                    {field.key === 'description' ? (
                      <textarea className="dlg-input" rows={3} {...control} />
                    ) : (
                      <input type="text" {...control} />
                    )}
                  </label>
                )
              })}
            </div>
            <div
              role="tabpanel"
              hidden={tab !== 'statistics'}
              className="dlg-grid props-facts props-statistics"
            >
              {fact('appPropsCreated', when(props.core.created))}
              {fact('appPropsModified', when(props.core.modified))}
              {fact('appPropsLastSavedBy', props.core.lastModifiedBy ?? '')}
              {fact('appPropsRevision', props.core.revision ?? '')}
              {fact(
                'appPropsEditingTime',
                Number.isFinite(minutes) && props.app.totalTime
                  ? minutes.toLocaleString(dateLocale, {
                      style: 'unit',
                      unit: 'minute',
                      unitDisplay: 'long',
                    })
                  : '',
              )}
              <div className="dlg-field">
                <span className="dlg-label">{t('appPropsStatistics')}</span>
                <div className="dlg-list props-table">
                  <table aria-label={t('appPropsStatistics')}>
                    <thead>
                      <tr>
                        <th scope="col">{t('appFileRenameName')}</th>
                        <th scope="col">{t('appPropsValue')}</th>
                      </tr>
                    </thead>
                    <tbody>
                      {counts.map(([label, n]) => (
                        <tr key={label}>
                          <td>{t(label)}</td>
                          <td>{n.toLocaleString(dateLocale)}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
            <div role="tabpanel" hidden={tab !== 'content'} className="dlg-grid props-content">
              <div className="props-contents-label">
                {fieldLabel(t('appPropsDocumentContents'))}
              </div>
              <div className="dlg-list props-contents">
                {CONTENT_GROUPS.map(([group, label]) => (
                  <div key={group} role="group" aria-label={t(label)}>
                    <div className="props-contents-heading">{t(label)}</div>
                    {props.contents[group].map((entry, i) => (
                      <div key={i} className="props-contents-entry" data-tip={entry}>
                        {entry}
                      </div>
                    ))}
                  </div>
                ))}
              </div>
            </div>
            <div
              role="tabpanel"
              hidden={tab !== 'custom'}
              className="dlg-grid props-custom"
              onKeyDown={onEnter(addRow)}
            >
              <label className="dlg-field">
                <span className="dlg-label">{t('appFileRenameName')}</span>
                <input
                  type="text"
                  name="custom-name"
                  value={name}
                  onChange={(e) => setName(e.target.value)}
                />
              </label>
              <button
                type="button"
                name="custom-add"
                className="dlg-options"
                disabled={!canAdd}
                onClick={addRow}
              >
                {t(picked ? 'appPropsModify' : 'appPropsAdd')}
              </button>
              <label className="dlg-field">
                <span className="dlg-label">{t('appPropsType')}</span>
                <Dropdown
                  value={kind}
                  ariaLabel={t('appPropsType')}
                  options={KINDS.map((k) => ({ value: k.kind, label: t(k.label) }))}
                  onPick={(next) => {
                    if (next === kind) return
                    setKind(next)
                    setValue(next === 'bool' ? 'true' : '')
                  }}
                />
              </label>
              <label className="dlg-field">
                <span className="dlg-label">{t('appPropsValue')}</span>
                {kind === 'bool' ? (
                  <Dropdown
                    value={value}
                    ariaLabel={t('appPropsValue')}
                    options={[
                      { value: 'true', label: t('appPropsYes') },
                      { value: 'false', label: t('appPropsNo') },
                    ]}
                    onPick={setValue}
                  />
                ) : (
                  <input
                    type={kind === 'date' ? 'date' : 'text'}
                    name="custom-value"
                    inputMode={kind === 'number' ? 'decimal' : undefined}
                    value={value}
                    aria-invalid={valueWrong}
                    aria-describedby={valueWrong ? errorId : undefined}
                    onChange={(e) => setValue(e.target.value)}
                  />
                )}
              </label>
              <FieldError
                id={errorId}
                error={valueWrong ? t('ribbonFieldNumber') : null}
                place="row"
              />
              <div className="dlg-field">
                <span className="dlg-label">{t('appPropsTitle')}</span>
                <div className="dlg-list props-table">
                  <div className="props-table-head" aria-hidden="true">
                    <span>{t('appFileRenameName')}</span>
                    <span>{t('appPropsValue')}</span>
                    <span>{t('appPropsType')}</span>
                  </div>
                  <div
                    className="dlg-list props-custom-list"
                    role="listbox"
                    aria-label={t('appPropsCustom')}
                  >
                    {rows.map((row) => {
                      const type = KINDS.find((k) => k.kind === row.kind)
                      return (
                        <button
                          key={row.name}
                          type="button"
                          role="option"
                          aria-selected={picked?.name === row.name}
                          className={picked?.name === row.name ? 'active' : undefined}
                          onClick={() => pick(row)}
                        >
                          <span>{row.name}</span>
                          <span>
                            {row.kind === 'bool'
                              ? t(row.value === 'true' ? 'appPropsYes' : 'appPropsNo')
                              : row.value}
                          </span>
                          <span>{type && t(type.label)}</span>
                        </button>
                      )
                    })}
                  </div>
                </div>
              </div>
              <button
                type="button"
                name="custom-delete"
                className="dlg-options"
                disabled={!picked}
                onClick={() => setRows((list) => list.filter((r) => r.name !== name.trim()))}
              >
                {t('appCtxDelete')}
              </button>
            </div>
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

const templateTitle = (fileName: string) => fileName.replace(/\.[^.]+$/, '')

/** File > New from Template…: the templates folder as a gallery, and a way to any other file */
export function TemplateGalleryDialog({
  onCreate,
  onBrowse,
  onClose,
}: {
  onCreate: (fileName: string) => Promise<boolean>
  onBrowse: () => Promise<boolean>
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [templates, setTemplates] = useState<TemplateEntry[] | null>(null)
  const [picked, setPicked] = useState<string | null>(null)
  const busy = useRef(false)
  const run = async (start: () => Promise<boolean>) => {
    if (busy.current) return
    busy.current = true
    const made = await start().catch(() => false)
    busy.current = false
    if (made) onClose()
  }
  useEffect(() => {
    let live = true
    void window.slidesApi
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
    <div className="modal-backdrop">
      <div className="modal dlg file-dlg template-gallery-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('appTemplateGalleryTitle')}</h2>
        <div className="dlg-body">
          <div className="template-gallery" role="listbox" aria-labelledby={titleId}>
            {templates?.length === 0 && (
              <p className="template-gallery-empty">{t('appTemplateGalleryEmpty')}</p>
            )}
            {templates?.map((entry, i) => (
              <button
                key={entry.name}
                autoFocus={i === 0}
                type="button"
                role="option"
                aria-selected={picked === entry.name}
                className="template-tile"
                data-template={entry.name}
                data-tip={entry.name}
                onClick={() => setPicked(entry.name)}
                onDoubleClick={() => void run(() => onCreate(entry.name))}
              >
                <span className="template-thumb">
                  {entry.thumbnail && <img src={entry.thumbnail} alt="" />}
                </span>
                <span className="template-name">{templateTitle(entry.name)}</span>
              </button>
            ))}
          </div>
        </div>
        <div className="modal-actions">
          <button className="template-browse" onClick={() => void run(onBrowse)}>
            {t('appTemplateGalleryBrowse')}
          </button>
          <span className="dlg-actions-gap" />
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button
            className="primary"
            disabled={!picked}
            onClick={() => picked && void run(() => onCreate(picked))}
          >
            {t('appTemplateGalleryCreate')}
          </button>
        </div>
      </div>
    </div>
  )
}

/** what a file marked Always Open Read-Only asks when it is opened */
export function ReadOnlyPrompt({
  name,
  onAnswer,
}: {
  name: string
  onAnswer: (readOnly: boolean) => void
}) {
  const { titleId, dialogProps } = useModalDialog(() => onAnswer(true))
  const { t } = useI18n()
  return (
    <div className="modal-backdrop">
      <div className="modal dlg file-dlg read-only-prompt" {...dialogProps}>
        <div className="dlg-body">
          <p id={titleId} className="read-only-question">
            {t('appReadOnlyPrompt', { name })}
          </p>
        </div>
        <div className="modal-actions">
          <button name="read-only-no" onClick={() => onAnswer(false)}>
            {t('appPropsNo')}
          </button>
          <button name="read-only-yes" className="primary" autoFocus onClick={() => onAnswer(true)}>
            {t('appPropsYes')}
          </button>
        </div>
      </div>
    </div>
  )
}

const PROOFING_SCOPES = [
  ['document', 'appLangScopeDocument'],
  ['slide', 'appLangScopeSlide'],
  ['selected', 'appLangScopeSelected'],
] as const
const MARK_AS: Record<ProofingScope, StringKey> = {
  document: 'appLangMarkDocument',
  slide: 'appLangMarkSlide',
  selected: 'appLangMarkSelected',
}

/** Tools > Set Proofing Language…: the language the document, the slide or the selected text is proofed as */
export function LanguageDialog({
  initial,
  onApply,
  onClose,
}: {
  /** what each scope has now; `selected` is null when nothing is picked */
  initial: ReturnType<typeof readProofingScopes>
  /** the language only when one was stated or picked, `noProof` only when the box was changed */
  onApply: (scope: ProofingScope, lang: string | undefined, noProof?: boolean) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t, lang } = useI18n()
  const [scope, setScope] = useState<ProofingScope>(initial.selected ? 'selected' : 'slide')
  const now = initial[scope] ?? initial.slide
  const known = (PROOFING_LANGUAGES as readonly string[]).includes(now.lang)
  const tags = now.lang && !known ? [now.lang, ...PROOFING_LANGUAGES] : PROOFING_LANGUAGES
  // what was picked by hand; until then the list and the box show the scope's own values
  const [picked, setPicked] = useState<string | null>(null)
  const [skip, setSkip] = useState<boolean | null>(null)
  const shownLang = picked ?? (now.lang || tags[0]!)
  const shownSkip = skip ?? now.noProof
  // text of no or several languages keeps them unless a language is picked
  const apply = () =>
    onApply(
      scope,
      now.lang || picked !== null ? shownLang : undefined,
      shownSkip === now.noProof ? undefined : shownSkip,
    )
  return (
    <div className="modal-backdrop" data-keep-edit="">
      <div className="modal dlg file-dlg language-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('appLangTitle')}</h2>
        <div className="dlg-body" onKeyDown={onEnter(apply)}>
          <div className="language-scope" role="radiogroup" aria-labelledby={titleId}>
            {/* with no text selected PowerPoint offers Document and Slide alone */}
            {PROOFING_SCOPES.filter(([value]) => value !== 'selected' || initial.selected).map(
              ([value, label]) => (
                <label key={value}>
                  <input
                    type="radio"
                    name="proofing-scope"
                    value={value}
                    checked={scope === value}
                    onChange={() => setScope(value)}
                  />
                  {t(label)}
                </label>
              ),
            )}
          </div>
          <div className="language-mark" aria-live="polite">
            {t(MARK_AS[scope])}
          </div>
          <select
            className="language-list"
            name="proofing-language"
            aria-label={t('appLangTitle')}
            size={9}
            autoFocus
            value={shownLang}
            onChange={(e) => setPicked(e.target.value)}
            onClick={(e) => setPicked((e.target as HTMLSelectElement).value || shownLang)}
            onDoubleClick={apply}
            onKeyDown={(e) => {
              if (e.key !== 'Enter') return
              e.preventDefault()
              apply()
            }}
          >
            {tags.map((tag) => (
              <option key={tag} value={tag}>
                {languageName(tag, lang)}
              </option>
            ))}
          </select>
          <div className="dlg-check-list">
            <label className="dlg-check">
              <input
                type="checkbox"
                name="no-proof"
                checked={shownSkip}
                onChange={(e) => setSkip(e.target.checked)}
              />
              {t('appLangNoCheck')}
            </label>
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

const RULE_LABELS: Record<AutocorrectRule, StringKey> = {
  twoInitialCaps: 'appAcTwoCaps',
  capitalize: 'appAcCapitalize',
  capitalizeDays: 'appAcDays',
  replaceText: 'appAcReplaceText',
  hyperlinks: 'appAcHyperlinks',
  smartQuotes: 'appAcSmartQuotes',
}
const RULE_ORDER: AutocorrectRule[] = [
  'capitalize',
  'capitalizeDays',
  'twoInitialCaps',
  'replaceText',
]

type ExceptionList = keyof AutocorrectExceptions

/** Exceptions…: the abbreviations no capital follows, and the words that keep two capitals */
function ExceptionsDialog({
  lists: initial,
  onApply,
  onClose,
}: {
  lists: AutocorrectExceptions
  onApply: (lists: AutocorrectExceptions) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [lists, setLists] = useState(initial)
  const [tab, setTab] = useState<ExceptionList>('firstLetter')
  const [word, setWord] = useState('')
  const words = lists[tab]
  const typed = word.trim()
  const known = words.includes(typed)
  const set = (next: string[]) => {
    setLists({ ...lists, [tab]: next })
    setWord('')
  }
  const add = () => {
    if (typed && !known) set([...words, typed].sort((a, b) => a.localeCompare(b)))
  }
  return (
    <div className="modal-backdrop">
      <div className="modal dlg file-dlg autocorrect-dlg ac-exceptions" {...dialogProps}>
        <h2 id={titleId}>{t('appAcExceptionsTitle')}</h2>
        <div className="dlg-tabs" role="tablist">
          {(['firstLetter', 'initialCaps'] as const).map((id) => (
            <button
              key={id}
              type="button"
              role="tab"
              aria-selected={tab === id}
              className={tab === id ? 'active' : undefined}
              onClick={() => {
                setTab(id)
                setWord('')
              }}
            >
              {t(id === 'firstLetter' ? 'appAcExFirstLetter' : 'appAcExInitialCaps')}
            </button>
          ))}
        </div>
        <div className="dlg-body">
          <div className="ac-entries" role="tabpanel" onKeyDown={onEnter(add)}>
            <label className="ac-exception-word">
              <span>
                {fieldLabel(
                  t(tab === 'firstLetter' ? 'appAcExDontCapitalizeAfter' : 'appAcExDontCorrect'),
                )}
              </span>
              <input
                type="text"
                name="ac-exception"
                className="dlg-input"
                spellCheck={false}
                value={word}
                onChange={(e) => setWord(e.target.value)}
              />
            </label>
            <div className="dlg-list autocorrect-list" role="listbox" aria-labelledby={titleId}>
              {words.map((w) => (
                <button
                  key={w}
                  type="button"
                  role="option"
                  aria-selected={w === typed}
                  className={w === typed ? 'active' : undefined}
                  onClick={() => setWord(w)}
                >
                  <span>{w}</span>
                </button>
              ))}
            </div>
            <div className="ac-buttons">
              <button
                type="button"
                name="ac-exception-add"
                className="dlg-options"
                disabled={!typed || known}
                onClick={add}
              >
                {t('appPropsAdd')}
              </button>
              <button
                type="button"
                name="ac-exception-delete"
                className="dlg-options"
                disabled={!known}
                onClick={() => set(words.filter((w) => w !== typed))}
              >
                {t('paneCsdDelete')}
              </button>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button
            className="primary"
            name="ac-exception-ok"
            onClick={() => {
              onApply(lists)
              onClose()
            }}
          >
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

/** Tools > AutoCorrect Options…: the AutoCorrect and AutoFormat As You Type tabs, as PowerPoint's dialog */
export function AutoCorrectDialog({
  prefs: initialPrefs,
  entries: initialEntries,
  exceptions: initialExceptions,
  onApply,
  onClose,
}: {
  prefs: AutocorrectPrefs
  entries: ReplaceEntry[]
  exceptions: AutocorrectExceptions
  onApply: (
    prefs: AutocorrectPrefs,
    entries: ReplaceEntry[],
    exceptions: AutocorrectExceptions,
  ) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [prefs, setPrefs] = useState(initialPrefs)
  const [entries, setEntries] = useState(initialEntries)
  const [exceptions, setExceptions] = useState(initialExceptions)
  const [exceptionsOpen, setExceptionsOpen] = useState(false)
  const [tab, setTab] = useState<'autocorrect' | 'autoformat'>('autocorrect')
  const [from, setFrom] = useState('')
  const [to, setTo] = useState('')
  const existing = entries.find(([f]) => f === from)
  const canAdd = !!from && !!to && existing?.[1] !== to
  const add = () => {
    if (canAdd) setEntries((list) => upsertEntry(list, from, to))
  }
  const check = (rule: AutocorrectRule) => (
    <label key={rule} className="dlg-check">
      <input
        type="checkbox"
        name={rule}
        checked={prefs[rule]}
        onChange={(e) => setPrefs((p) => ({ ...p, [rule]: e.target.checked }))}
      />
      {t(RULE_LABELS[rule])}
    </label>
  )
  const apply = () => onApply(prefs, entries, exceptions)
  return (
    <div className="modal-backdrop">
      <div className="modal dlg file-dlg autocorrect-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('appAcTitle')}</h2>
        <div className="dlg-tabs" role="tablist">
          {(['autocorrect', 'autoformat'] as const).map((id) => (
            <button
              key={id}
              type="button"
              role="tab"
              aria-selected={tab === id}
              className={tab === id ? 'active' : undefined}
              onClick={() => setTab(id)}
            >
              {t(id === 'autocorrect' ? 'appAcTabAutoCorrect' : 'appAcTabAutoFormat')}
            </button>
          ))}
        </div>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div role="tabpanel" hidden={tab !== 'autocorrect'}>
              <section className="dlg-group">
                <div className="dlg-check-list" onKeyDown={onEnter(apply)}>
                  {RULE_ORDER.map(check)}
                </div>
                <button
                  type="button"
                  name="ac-exceptions"
                  className="dlg-options"
                  onClick={() => setExceptionsOpen(true)}
                >
                  {t('appAcExceptions')}
                </button>
              </section>
              <section className="dlg-group">
                <div className="dlg-grid" onKeyDown={onEnter(add)}>
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('appAcReplaceLabel'))}</span>
                    <input
                      type="text"
                      name="ac-replace"
                      value={from}
                      onChange={(e) => setFrom(e.target.value)}
                    />
                  </label>
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('appAcWithLabel'))}</span>
                    <input
                      type="text"
                      name="ac-with"
                      value={to}
                      onChange={(e) => setTo(e.target.value)}
                    />
                  </label>
                </div>
                <div
                  className="dlg-list autocorrect-list"
                  role="listbox"
                  aria-label={t('appAcReplaceText')}
                >
                  {entries.map(([f, w]) => (
                    <button
                      key={f}
                      type="button"
                      role="option"
                      aria-selected={f === from}
                      className={f === from ? 'active' : undefined}
                      onClick={() => {
                        setFrom(f)
                        setTo(w)
                      }}
                    >
                      <span>{f}</span>
                      <span>{w}</span>
                    </button>
                  ))}
                </div>
                <div className="ac-buttons">
                  <button
                    type="button"
                    name="ac-add"
                    className="dlg-options"
                    disabled={!canAdd}
                    onClick={add}
                  >
                    {t(existing ? 'appAcReplace' : 'appPropsAdd')}
                  </button>
                  <button
                    type="button"
                    name="ac-delete"
                    className="dlg-options"
                    disabled={!existing}
                    onClick={() => setEntries((list) => list.filter(([f]) => f !== from))}
                  >
                    {t('paneCsdDelete')}
                  </button>
                </div>
              </section>
            </div>
            <div role="tabpanel" hidden={tab !== 'autoformat'}>
              <section className="dlg-group">
                <h3>{t('appAcReplaceHeading')}</h3>
                <div className="dlg-check-list" onKeyDown={onEnter(apply)}>
                  {AUTOFORMAT_RULES.map(check)}
                </div>
              </section>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
      {/* beside the card, not in it: the card's Tab trap would take the keys of this one */}
      {exceptionsOpen && (
        <ExceptionsDialog
          lists={exceptions}
          onApply={setExceptions}
          onClose={() => setExceptionsOpen(false)}
        />
      )}
    </div>
  )
}

/** Tools > Translate…: the language the AI translation the Review tab offers translates into */
export function TranslateDialog({
  targets,
  onTranslate,
  onClose,
}: {
  targets: readonly StringKey[]
  onTranslate: (target: StringKey) => void
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [target, setTarget] = useState(targets[0]!)
  return (
    <div className="modal-backdrop">
      <div className="modal dlg file-dlg translate-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonTranslate')}</h2>
        <p className="modal-note">
          {t('ribbonTranslateTip')} — {t('ribbonAiCreditNote')}
        </p>
        <div className="dlg-body">
          <div className="dlg-panel">
            <label className="dlg-field">
              <span className="dlg-label">{fieldLabel(t('appTranslateTo'))}</span>
              <Dropdown
                value={target}
                ariaLabel={fieldLabel(t('appTranslateTo'))}
                options={targets.map((key) => ({ value: key, label: t(key) }))}
                onPick={setTarget}
              />
            </label>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" onClick={() => onTranslate(target)}>
            {t('ribbonTranslate')}
          </button>
        </div>
      </div>
    </div>
  )
}
