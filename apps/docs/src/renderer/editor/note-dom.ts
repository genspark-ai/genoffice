import type { DocGrid, NoteInfo, NoteParaFormat, NoteRun } from '@genoffice/docx-engine'
import type { NoteSqueeze, PageNoteItem } from '../pagination-types'
import { noteMarkText, type NoteKind } from '../note-format'
import { t } from '../i18n/locale'
import { textColorValue } from './text-color'
import { textOutlineCssValue } from './text-outline'
import { setDkColor } from './dark-page'
import {
  noteLineHeightPx,
  noteSeparatorPx,
  noteSeparatorRulePx,
  type NoteStyleOpts,
} from '../line-metrics'
import { cssFontFamily } from '../text-layout/font-rules'
import {
  noteColumnWidth,
  noteColumnsClass,
  noteColumnsStyle,
  type NoteColumns,
} from '../note-columns'
import { fromNoteRuns, toStyleRecord } from './para-layout-spec'
import { firstStrongDir } from './direction'
import { effectivePPrStyle } from './effective-css'
import { acceptedNoteRuns, noteRunsInView, type RevisionDisplayMode } from './revision-view'
import { settleNoteSqueezes, squeezedPieces } from './note-squeeze'
import {
  STATIC_HYPH_CLASS,
  appendPieces,
  hyphenPieces,
  scheduleStaticLineRules,
  staticHyphenationOn,
} from './hyphenation-static'

type NoteDirSource = Partial<Pick<PageNoteItem, 'bidi' | 'text'>> & Pick<PageNoteItem, 'richParas'>

/** a note reads right-to-left by its paragraph's w:bidi, else by its first strong
 *  character: the same rule the body's paragraphs follow */
export function noteIsRtl(item: NoteDirSource): boolean {
  if (item.bidi) return true
  const text = item.richParas?.[0]?.map((run) => run.text).join('') ?? item.text ?? ''
  return firstStrongDir(text) === 'rtl'
}

/** the note draws its number inside its text, where the file has it */
export function hasInlineRefMark(item: Pick<PageNoteItem, 'richParas'>): boolean {
  return item.richParas?.[0]?.some((run) => run.refMark) === true
}

/** a superscript / subscript note run at the size of the number mark */
export function noteRunRaise(run: {
  vertAlign?: 'superscript' | 'subscript'
  sizeHalfPoints?: number
}): { verticalAlign: string; fontSize: string; lineHeight: string } | null {
  if (!run.vertAlign) return null
  return {
    verticalAlign: run.vertAlign === 'superscript' ? 'super' : 'sub',
    fontSize: run.sizeHalfPoints ? `${(run.sizeHalfPoints / 2) * 0.65}pt` : '0.65em',
    lineHeight: '0',
  }
}

/** a Markup view, or a note as it reads with its changes accepted */
export type NoteView = RevisionDisplayMode | 'accepted'

/** what a note entry shows of its note: text, runs as the view shows them, paragraph formats */
export function noteContentOf(
  note: NoteInfo | undefined,
  view: NoteView,
): Pick<PageNoteItem, 'text' | 'richParas' | 'paraFormats' | 'noRefMark' | 'markGap' | 'bidi'> {
  const richParas =
    view === 'accepted' ? acceptedNoteRuns(note?.richParas) : noteRunsInView(view, note?.richParas)
  return {
    text: note?.text ?? '',
    ...(richParas ? { richParas } : {}),
    ...(note?.paraFormats ? { paraFormats: note.paraFormats } : {}),
    ...(note?.noRefMark ? { noRefMark: true as const } : {}),
    ...(note?.markGap !== undefined ? { markGap: note.markGap } : {}),
    ...(note?.bidi ? { bidi: true as const } : {}),
  }
}

/** class of one paragraph of a note entry */
export const NOTE_PARA_CLASS = 'note-para'

function noteParaStyle(format: NoteParaFormat | undefined): Record<string, string> {
  if (!format) return {}
  const { align, indentLeftTwips, indentRightTwips, indentFirstLineTwips } = format
  return {
    ...effectivePPrStyle({ indentLeftTwips, indentRightTwips, indentFirstLineTwips }),
    ...(align === 'distribute'
      ? { textAlign: 'justify', textAlignLast: 'justify', textJustify: 'distribute' }
      : align
        ? { textAlign: align }
        : {}),
  }
}

type NoteItemRun = NonNullable<PageNoteItem['richParas']>[number][number] & {
  /** the space between the number and the text */
  markGap?: true
}

type NoteContentItem = Pick<
  PageNoteItem,
  'text' | 'richParas' | 'paraFormats' | 'noRefMark' | 'markGap' | 'part'
>

/** the paragraphs of a note entry with their inline styles, the number a run of its own ahead
 *  of the first text and the space the file has there. A note whose paragraphs were added or
 *  removed since is written back without its formats, so it shows none either. */
export function noteParagraphs(
  item: NoteContentItem,
): Array<{ runs: NoteItemRun[]; style: Record<string, string> }> {
  let paras: NoteItemRun[][] =
    item.richParas ?? item.text.split('\n').map((text): NoteItemRun[] => [{ text }])
  if (!item.noRefMark && !hasInlineRefMark(item)) {
    const gap = item.markGap?.replace(/\t/g, ' ') ?? ' '
    const [first = [], ...rest] = paras
    paras = [
      [
        { text: '', refMark: true },
        ...(gap ? [{ text: gap, markGap: true as const }] : []),
        ...first,
      ],
      ...rest,
    ]
  }
  const formats = item.paraFormats?.length === paras.length ? item.paraFormats : undefined
  const above = item.part?.fromPx
  return paras.map((runs, i) => ({
    runs,
    style: {
      ...noteParaStyle(formats?.[i]),
      // the lines on the page before stay out of the row, which clips to its part
      ...(i === 0 && above ? { marginTop: `${-above}px` } : {}),
    },
  }))
}

/** classes and inline style of one note row: the first paragraph's line box
 *  (para-layout-spec) under the reservation model's line height, size and face */
export function noteRowBox(
  item: Pick<PageNoteItem, 'richParas' | 'lineHeightPx' | 'fontSizePt' | 'fontFamily'> &
    Partial<Pick<PageNoteItem, 'part' | 'height'>> &
    NoteDirSource,
): { classes: string[]; style: Record<string, string> } {
  const rtl = noteIsRtl(item)
  const box = fromNoteRuns(item.richParas?.[0] ?? [], rtl)
  const style = toStyleRecord(box)
  // the note areas pin text-align left for their rows
  if (rtl) style.textAlign = 'right'
  if (item.lineHeightPx) style.lineHeight = `${item.lineHeightPx}px`
  if (item.fontSizePt) style.fontSize = `${item.fontSizePt}pt`
  // the model's face (style chain, then the entry's runs) stands in for a strut face the runs do not settle
  if (item.fontFamily && !style.fontFamily) style.fontFamily = item.fontFamily
  if (item.part && item.height !== undefined) {
    style.height = `${item.height}px`
    style.overflow = 'hidden'
  }
  return { classes: box.classes, style }
}

/** row metrics of one note entry: the reservation model's line height, the
 *  resolved base size and face (style chain, then the entry's own runs) */
export function noteRowMetrics(
  style: NoteStyleOpts,
  docGrid: DocGrid | undefined,
): { lineHeightPx: number; fontSizePt: number; fontFamily?: string } {
  const fontFamily = style.fontFamily ? cssFontFamily(style.fontFamily) : undefined
  return {
    lineHeightPx: noteLineHeightPx(docGrid, style),
    fontSizePt: style.sizeHalfPoints ? style.sizeHalfPoints / 2 : 10,
    ...(fontFamily ? { fontFamily } : {}),
  }
}

/** Note entry content: superscript number + styled runs (shared by the canvas gap area and the hidden height measurer) */
/** revision classes of a note run (the app root's rev-display-* class drives the view) */
export function noteRunClass(run: Pick<NoteRun, 'ins' | 'del'>): string | undefined {
  const cls = [run.ins && 'doc-ins', run.del && 'doc-del'].filter(Boolean).join(' ')
  return cls || undefined
}

/** the number of a note entry: raised, and its line no taller for it (Word) */
export const NOTE_MARK_STYLE = { fontSize: '0.65em', lineHeight: '0', marginInlineEnd: '0' }

export function appendNoteRuns(
  row: HTMLElement,
  it: Omit<PageNoteItem, 'height' | 'id'>,
  kind: NoteKind,
): void {
  if (staticHyphenationOn()) {
    row.classList.add(STATIC_HYPH_CLASS)
    scheduleStaticLineRules()
  }
  noteParagraphs(it).forEach(({ runs, style }, pi) => {
    const block = document.createElement('div')
    block.className = NOTE_PARA_CLASS
    Object.assign(block.style, style)
    const pieces = hyphenPieces(runs.map((run) => run.text))
    let at = 0
    for (const [k, run] of runs.entries()) {
      const start = at
      if (!run.refMark) at += run.text.length
      if (run.refMark) {
        if (pi > 0 || it.noRefMark) continue
        const sup = document.createElement('sup')
        sup.textContent = noteMarkText(kind, it.no, it.fmt)
        Object.assign(sup.style, NOTE_MARK_STYLE)
        block.append(sup)
        continue
      }
      const squeezed = squeezedPieces(run.text, start, it.squeezes?.[pi])
      if (run.markGap) {
        block.append(squeezed ? squeezeEl(run.text, squeezed[0].px ?? 0) : run.text)
        continue
      }
      const span = document.createElement('span')
      if (pieces && pieces[k].length > 1) appendPieces(span, pieces[k])
      else if (squeezed) {
        for (const { text, px } of squeezed) {
          const part = px === undefined ? document.createTextNode(text) : squeezeEl(text, px)
          span.append(part)
        }
      } else span.textContent = run.text
      const revClass = noteRunClass(run)
      if (revClass) span.className = revClass
      if (run.bold) span.style.fontWeight = '600'
      if (run.italic) span.style.fontStyle = 'italic'
      const deco = [run.underline && 'underline', run.strike && 'line-through'].filter(Boolean)
      if (deco.length > 0) span.style.textDecoration = deco.join(' ')
      if (run.color) {
        span.style.color = textColorValue(run.color)
        // dark-page twin; the authored color stays the declaration
        if (run.color !== 'auto') setDkColor(span, run.color)
      }
      if (run.sizeHalfPoints) span.style.fontSize = `${run.sizeHalfPoints / 2}pt`
      const raise = noteRunRaise(run)
      if (raise) Object.assign(span.style, raise)
      if (run.fontAscii) span.style.fontFamily = cssFontFamily(run.fontAscii)
      if (run.textOutline) span.style.webkitTextStroke = textOutlineCssValue(run.textOutline)
      if (run.caps === 'all') span.style.textTransform = 'uppercase'
      else if (run.caps === 'small') span.style.fontVariantCaps = 'small-caps'
      block.append(span)
    }
    // an empty paragraph keeps its line
    if (!block.textContent) block.append(document.createElement('br'))
    row.append(block)
  })
}

function squeezeEl(text: string, px: number): HTMLElement {
  const el = document.createElement('span')
  el.style.wordSpacing = `${-px}px`
  el.textContent = text
  return el
}

/**
 * Hidden DOM measurement of one note entry at the renderers' exact styles: the
 * char-width estimate undercounts complex scripts (a production document's Arabic notes
 * overprinted each other), so reservation and drawing share the DOM wrap truth.
 */
let noteMeasureHost: HTMLDivElement | null = null
export function measureNoteDom(
  entry: Pick<
    PageNoteItem,
    'no' | 'fmt' | 'text' | 'richParas' | 'paraFormats' | 'noRefMark' | 'markGap' | 'bidi'
  >,
  kind: NoteKind,
  widthPx: number,
  lineHeightPx: number,
  fontSizePt: number,
  fontFamily?: string,
  /** Word 2013+ layout: justified lines narrow their spaces to take one more word */
  squeeze = false,
): { height: number; squeezes?: NoteSqueeze[][] } | null {
  if (typeof document === 'undefined' || !document.body || widthPx <= 0) return null
  if (!noteMeasureHost || !noteMeasureHost.isConnected) {
    noteMeasureHost = document.createElement('div')
    noteMeasureHost.className = 'note-measure'
    noteMeasureHost.style.cssText =
      'position:absolute;left:-99999px;top:0;visibility:hidden;pointer-events:none;text-align:left;text-indent:0;'
    document.body.appendChild(noteMeasureHost)
  }
  noteMeasureHost.style.fontFamily =
    fontFamily ?? "Calibri, 'DengXian', 'Segoe UI', 'PingFang SC', 'Microsoft YaHei', sans-serif"
  noteMeasureHost.style.width = `${widthPx}px`
  noteMeasureHost.style.fontSize = `${fontSizePt}pt`
  noteMeasureHost.style.lineHeight = `${lineHeightPx}px`
  const host = noteMeasureHost
  const row = document.createElement('div')
  // the same row box as the renderers (direction and wrapping decide the wrap)
  for (const [k, v] of Object.entries(noteRowBox(entry).style)) {
    if (k.startsWith('--')) row.style.setProperty(k, v)
    else row.style[k as 'direction'] = v
  }
  const draw = (squeezes?: NoteSqueeze[][]) => {
    row.replaceChildren()
    appendNoteRuns(row, { ...entry, squeezes }, kind)
    if (!row.isConnected) host.replaceChildren(row)
    return row.children as HTMLCollectionOf<HTMLElement>
  }
  draw()
  // hyphenated text breaks where its own points say
  const squeezes =
    squeeze && !staticHyphenationOn() ? settleNoteSqueezes(noteParagraphs(entry), draw) : undefined
  const height = row.getBoundingClientRect().height
  host.replaceChildren()
  return height > 0 ? { height, ...(squeezes ? { squeezes } : {}) } : null
}

/** Footnote area at the top of a page gap (previous page's bottom): absolutely positioned in the content area, double-click an entry to edit */
export function makeGapNotesEl(
  items: PageNoteItem[],
  leftPx: number,
  widthPx: number,
  heightPx: number,
  lineHeightPx: number,
  onEdit: (id: string) => void,
  cols: NoteColumns | null = null,
): HTMLElement {
  const wrap = document.createElement('div')
  wrap.className = 'page-gap-notes'
  wrap.style.left = `${leftPx}px`
  // paper x: block gaps start at the paper edge, mid-paragraph gaps at their page's
  // edge — alignGapHfStrips re-anchors from the actual gap origin
  wrap.dataset.paperX = leftPx.toFixed(1)
  wrap.style.width = `${widthPx}px`
  wrap.style.height = `${heightPx}px`
  wrap.style.setProperty('--note-sep-h', `${noteSeparatorPx('footnote')}px`)
  wrap.style.setProperty('--note-sep-rule', `${noteSeparatorRulePx('footnote')}px`)
  // same line height as the reservation model; min-height keeps rows at the
  // reserved size while letting long entries overflow instead of clipping
  wrap.style.lineHeight = `${lineHeightPx}px`
  // the separator rule starts on the side the first note reads from
  if (items[0] && noteIsRtl(items[0])) wrap.style.direction = 'rtl'
  // in columns the rows sit in a box of the area's height, under the separator
  const host = cols ? document.createElement('div') : wrap
  if (cols) {
    host.className = noteColumnsClass(cols)
    // the separator is no wider than the first column
    wrap.style.setProperty('--note-col-w', `${noteColumnWidth(widthPx, cols)}px`)
    Object.assign(host.style, noteColumnsStyle(items, cols))
    wrap.appendChild(host)
  }
  for (const it of items) {
    const row = document.createElement('div')
    const box = noteRowBox(it)
    row.className = ['page-gap-note', ...box.classes].join(' ')
    row.title = t('appDblclickEditFootnote')
    row.dataset.noteId = it.id
    row.dataset.noteRow = 'footnote'
    if (!cols) row.style.minHeight = `${it.height}px`
    // per-note resolved style: the entry's line boxes must match its reservation
    for (const [k, v] of Object.entries(box.style)) {
      if (k.startsWith('--')) row.style.setProperty(k, v)
      else row.style[k as 'lineHeight'] = v
    }
    appendNoteRuns(row, it, 'footnote')
    row.addEventListener('dblclick', () => onEdit(it.id))
    host.appendChild(row)
  }
  return wrap
}
