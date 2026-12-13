import type { DocGrid, NoteRun } from '@genoffice/docx-engine'
import type { PageNoteItem } from '../pagination-types'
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
}): { verticalAlign: string; fontSize: string } | null {
  if (!run.vertAlign) return null
  return {
    verticalAlign: run.vertAlign === 'superscript' ? 'super' : 'sub',
    fontSize: run.sizeHalfPoints ? `${(run.sizeHalfPoints / 2) * 0.65}pt` : '0.65em',
  }
}

/** classes and inline style of one note row: the first paragraph's line box
 *  (para-layout-spec) under the reservation model's line height, size and face */
export function noteRowBox(
  item: Pick<PageNoteItem, 'richParas' | 'lineHeightPx' | 'fontSizePt' | 'fontFamily'> &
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

export function appendNoteRuns(
  row: HTMLElement,
  it: Omit<PageNoteItem, 'height' | 'id'>,
  kind: NoteKind,
): void {
  const inlineMark = hasInlineRefMark(it)
  if (!it.noRefMark && !inlineMark) {
    const sup = document.createElement('sup')
    sup.textContent = noteMarkText(kind, it.no, it.fmt)
    row.append(sup)
  }
  if (staticHyphenationOn()) {
    row.classList.add(STATIC_HYPH_CLASS)
    scheduleStaticLineRules()
  }
  if (it.richParas) {
    it.richParas.forEach((para, pi) => {
      if (pi > 0) row.append(document.createElement('br'))
      const pieces = hyphenPieces(para.map((run) => run.text))
      for (const [k, run] of para.entries()) {
        if (run.refMark) {
          if (pi > 0 || it.noRefMark) continue
          const sup = document.createElement('sup')
          sup.textContent = noteMarkText(kind, it.no, it.fmt)
          sup.style.fontSize = '0.65em'
          sup.style.marginInlineEnd = '0'
          row.append(sup)
          continue
        }
        const span = document.createElement('span')
        if (pieces && pieces[k].length > 1) appendPieces(span, pieces[k])
        else span.textContent = run.text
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
        row.append(span)
      }
    })
  } else {
    const span = document.createElement('span')
    const pieces = hyphenPieces([it.text])
    if (pieces) appendPieces(span, pieces[0])
    else span.textContent = it.text
    row.append(span)
  }
}

/**
 * Hidden DOM measurement of one note entry at the renderers' exact styles: the
 * char-width estimate undercounts complex scripts (a production document's Arabic notes
 * overprinted each other), so reservation and drawing share the DOM wrap truth.
 */
let noteMeasureHost: HTMLDivElement | null = null
export function measureNoteHeightDom(
  entry: Pick<PageNoteItem, 'no' | 'fmt' | 'text' | 'richParas' | 'noRefMark' | 'bidi'>,
  kind: NoteKind,
  widthPx: number,
  lineHeightPx: number,
  fontSizePt: number,
  fontFamily?: string,
): number | null {
  if (typeof document === 'undefined' || !document.body || widthPx <= 0) return null
  if (!noteMeasureHost || !noteMeasureHost.isConnected) {
    noteMeasureHost = document.createElement('div')
    noteMeasureHost.style.cssText =
      'position:absolute;left:-99999px;top:0;visibility:hidden;pointer-events:none;text-align:left;text-indent:0;'
    document.body.appendChild(noteMeasureHost)
  }
  noteMeasureHost.style.fontFamily =
    fontFamily ?? "Calibri, 'DengXian', 'Segoe UI', 'PingFang SC', 'Microsoft YaHei', sans-serif"
  noteMeasureHost.style.width = `${widthPx}px`
  noteMeasureHost.style.fontSize = `${fontSizePt}pt`
  noteMeasureHost.style.lineHeight = `${lineHeightPx}px`
  const row = document.createElement('div')
  // the same row box as the renderers (direction and wrapping decide the wrap)
  for (const [k, v] of Object.entries(noteRowBox(entry).style)) {
    if (k.startsWith('--')) row.style.setProperty(k, v)
    else row.style[k as 'direction'] = v
  }
  appendNoteRuns(row, entry, kind)
  // the renderers' sup style (CSS classes don't reach the detached host)
  const sup = hasInlineRefMark(entry) ? null : row.querySelector('sup')
  if (sup) {
    sup.style.fontSize = '0.65em'
    sup.style[noteIsRtl(entry) ? 'marginLeft' : 'marginRight'] = '4px'
  }
  noteMeasureHost.replaceChildren(row)
  const h = row.getBoundingClientRect().height
  noteMeasureHost.replaceChildren()
  return h > 0 ? h : null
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
