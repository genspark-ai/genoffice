import type { NoteInfo } from '@genoffice/docx-engine'
import { noteMarkText } from '../note-format'
import { useEffect, useRef, useSyncExternalStore, type CSSProperties } from 'react'
import type { PageNoteItem } from '../pagination-types'
import {
  noteColumnWidth,
  noteColumnsClass,
  noteColumnsStyle,
  type NoteColumns,
} from '../note-columns'
import { noteSeparatorPx, noteSeparatorRulePx } from '../line-metrics'
import { NoteContent } from './NoteContent'
import { useI18n } from '../i18n/locale'
import { docHyphenationSig, onDocHyphenationChange } from '../editor/hyphenation'
import {
  STATIC_HYPH_CLASS,
  enforceStaticLineRules,
  hyphenPieces,
} from '../editor/hyphenation-static'
import { HyphenatedText } from './HyphenatedText'
import { noteIsRtl, noteRowBox } from '../editor/note-dom'

/** the footnote area at the bottom of the last page (layout px in the paper stack) */
export interface LastPageNotes {
  items: PageNoteItem[]
  cols: NoteColumns | null
  topPx: number
  leftPx: number
  widthPx: number
  heightPx: number
  lineHeightPx: number
}

/** the text ahead of a number the file puts inside the note ("(" of "(1)"), else null */
function textBeforeInlineMark(note: NoteInfo): string | null {
  const runs = note.richParas?.[0]
  const at = runs?.findIndex((run) => run.refMark) ?? -1
  if (!runs || at < 0) return null
  const lead = runs
    .slice(0, at)
    .map((run) => run.text)
    .join('')
  return note.text.startsWith(lead) ? lead : null
}

function NoteButtons({
  id,
  editTip,
  deleteTip,
  onEdit,
  onDelete,
}: {
  id: string
  editTip: string
  deleteTip: string
  onEdit: (id: string) => void
  onDelete: (id: string) => void
}) {
  return (
    <>
      <button
        className="page-note-btn"
        data-tip={editTip}
        aria-label={editTip}
        onClick={() => onEdit(id)}
      >
        ✎
      </button>
      <button
        className="page-note-btn"
        data-tip={deleteTip}
        aria-label={deleteTip}
        onClick={() => onDelete(id)}
      >
        ×
      </button>
    </>
  )
}

function NoteRow({
  kind,
  marker,
  note,
  editTip,
  deleteTip,
  onEdit,
  onDelete,
}: {
  kind: 'footnote' | 'endnote'
  marker: string
  note: NoteInfo
  editTip: string
  deleteTip: string
  onEdit: (id: string) => void
  onDelete: (id: string) => void
}) {
  const hyphenation = useSyncExternalStore(onDocHyphenationChange, docHyphenationSig)
  const lead = note.noRefMark ? null : textBeforeInlineMark(note)
  const body = lead === null ? note.text : note.text.slice(lead.length)
  const pieces = hyphenPieces([body])
  const rowRef = useRef<HTMLDivElement>(null)
  useEffect(() => {
    if (hyphenation && rowRef.current) enforceStaticLineRules(rowRef.current)
  }, [hyphenation, note.text])
  return (
    <div
      ref={rowRef}
      className={hyphenation ? `page-note ${STATIC_HYPH_CLASS}` : 'page-note'}
      data-note-row={kind}
      data-note-id={note.id}
      dir={noteIsRtl(note) ? 'rtl' : undefined}
    >
      {!note.noRefMark && lead === null && <sup>{marker}</sup>}
      <span className="page-note-text">
        {lead !== null && (
          <>
            {lead}
            <sup className="page-note-inline-mark">{marker}</sup>
          </>
        )}
        {pieces ? <HyphenatedText pieces={pieces[0]} /> : body}
      </span>
      <NoteButtons {...{ id: note.id, editTip, deleteTip, onEdit, onDelete }} />
    </div>
  )
}

/** a footnote as the page lays it out (the areas in the page gaps draw theirs the same way) */
function LaidNoteRow({
  item,
  inColumns,
  ...actions
}: {
  item: PageNoteItem
  inColumns: boolean
  editTip: string
  deleteTip: string
  onEdit: (id: string) => void
  onDelete: (id: string) => void
}) {
  const hyphenation = useSyncExternalStore(onDocHyphenationChange, docHyphenationSig)
  const rowRef = useRef<HTMLDivElement>(null)
  useEffect(() => {
    if (hyphenation && rowRef.current) enforceStaticLineRules(rowRef.current)
  }, [hyphenation, item])
  const box = noteRowBox(item)
  return (
    <div
      ref={rowRef}
      className={`page-note page-note-laid${hyphenation ? ` ${STATIC_HYPH_CLASS}` : ''}`}
      data-note-row="footnote"
      data-note-id={item.id}
      onDoubleClick={() => actions.onEdit(item.id)}
    >
      <div
        className={box.classes.join(' ') || undefined}
        style={{ ...(inColumns ? {} : { minHeight: item.height }), ...box.style }}
      >
        <NoteContent item={item} kind="footnote" textClass="page-note-text" canvas />
      </div>
      <span className="page-note-tools">
        <NoteButtons id={item.id} {...actions} />
      </span>
    </div>
  )
}

function LastPageFootnotes({
  area,
  ...actions
}: {
  area: LastPageNotes
  editTip: string
  deleteTip: string
  onEdit: (id: string) => void
  onDelete: (id: string) => void
}) {
  const { items, cols } = area
  const rows = items.map((item) => (
    <LaidNoteRow key={item.id} item={item} inColumns={cols !== null} {...actions} />
  ))
  return (
    <div
      className="page-notes page-notes-laid"
      style={
        {
          top: area.topPx,
          '--notes-x': `${area.leftPx}px`,
          width: area.widthPx,
          height: area.heightPx,
          lineHeight: `${area.lineHeightPx}px`,
          '--note-sep-h': `${noteSeparatorPx('footnote')}px`,
          '--note-sep-rule': `${noteSeparatorRulePx('footnote')}px`,
          ...(cols ? { '--note-col-w': `${noteColumnWidth(area.widthPx, cols)}px` } : {}),
          ...(noteIsRtl(items[0]) ? { direction: 'rtl' } : {}),
        } as CSSProperties
      }
    >
      {cols ? (
        <div className={noteColumnsClass(cols)} style={noteColumnsStyle(items, cols)}>
          {rows}
        </div>
      ) : (
        rows
      )}
    </div>
  )
}

/** The footnotes no page gap shows: the last page's at the bottom of that page, and as a list
 *  after it the ones no page has room set aside for (numbering keeps full-list order) */
export function PageFootnotes({
  notes,
  skipIds,
  lastPage = null,
  numberOf,
  fmtOf,
  onEdit,
  onDelete,
}: {
  notes: NoteInfo[]
  skipIds: ReadonlySet<string>
  lastPage?: LastPageNotes | null
  /** display number of a note (document reference order); default = list position */
  numberOf?: (note: NoteInfo, index: number) => number
  /** w:numFmt of a note's section */
  fmtOf?: (note: NoteInfo) => string | undefined
  onEdit: (id: string) => void
  onDelete: (id: string) => void
}) {
  const { t } = useI18n()
  const held = new Set(notes.map((n) => n.id))
  const items = lastPage?.items.filter((item) => held.has(item.id)) ?? []
  const laid = new Set(items.map((item) => item.id))
  const listed = notes.filter((n) => !skipIds.has(n.id) && !laid.has(n.id))
  const actions = {
    editTip: t('appEditFootnote'),
    deleteTip: t('appDeleteFootnote'),
    onEdit,
    onDelete,
  }
  const laidArea = lastPage && items.length > 0 && (
    <LastPageFootnotes area={{ ...lastPage, items }} {...actions} />
  )
  if (listed.length === 0) return laidArea || null
  const list = (
    <div className="page-notes">
      {listed.map((n) => (
        <NoteRow
          key={`f${n.id}`}
          kind="footnote"
          marker={noteMarkText(
            'footnote',
            numberOf?.(n, notes.indexOf(n)) ?? notes.indexOf(n) + 1,
            fmtOf?.(n),
          )}
          note={n}
          {...actions}
        />
      ))}
    </div>
  )
  return (
    <>
      {laidArea}
      {list}
    </>
  )
}

/**
 * Endnote area (lowerRoman unless w:endnotePr says otherwise), never mixed into the footnote block. Word shows
 * no heading and places it right after the last body line, so when the measured
 * flow-end anchor is available the area is absolutely positioned there instead
 * of stacking after the (page-tall) editor.
 */
export function PageEndnotes({
  notes,
  top,
  numberOf,
  fmtOf,
  onEdit,
  onDelete,
}: {
  notes: NoteInfo[]
  /** flow-end anchor (layout px from the page-wrap top); null = not measured yet */
  top: number | null
  numberOf?: (note: NoteInfo, index: number) => number
  fmtOf?: (note: NoteInfo) => string | undefined
  onEdit: (id: string) => void
  onDelete: (id: string) => void
}) {
  const { t } = useI18n()
  if (notes.length === 0) return null
  return (
    <div
      className={`page-notes page-endnotes${top != null ? ' page-endnotes-anchored' : ''}`}
      style={top != null ? { top } : undefined}
    >
      {notes.map((n, i) => (
        <NoteRow
          key={`e${n.id}`}
          kind="endnote"
          marker={noteMarkText('endnote', numberOf?.(n, i) ?? i + 1, fmtOf?.(n))}
          note={n}
          editTip={t('appEditEndnote')}
          deleteTip={t('appDeleteEndnote')}
          onEdit={onEdit}
          onDelete={onDelete}
        />
      ))}
    </div>
  )
}
