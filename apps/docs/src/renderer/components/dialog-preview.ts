/** How the dialogs' samples are laid out; the drawing itself is in DialogPreviews.tsx. */
import type { CSSProperties } from 'react'
import type { Editor } from '@tiptap/core'
import { gutterSide, type SectionInfo, type SectionSettings } from '@genoffice/docx-engine'
import { columnRuleXs, hasColumnRule } from '../editor/column-rules'
import { columnLefts } from '../editor/line-numbers'
import { pageMargins } from '../page-margins'
import { sectionColGeom, sectionVertical } from '../pagination-sections'
import type { PageNumberAlign } from './PageNumbersDialog'

export interface Bar {
  x: number
  y: number
  w: number
  h: number
}

const finite = (v: unknown): number => (Number.isFinite(Number(v)) ? Number(v) : 0)
const clamp = (v: number, lo: number, hi: number): number => Math.min(Math.max(v, lo), hi)

/* ---- Paragraph, Style ---- */

/** the sample is set smaller than the page: 11pt text comes out at 10px */
const PX_PER_PT = 0.9
/** room a line takes over its font size when single-spaced */
const LEADING = 1.4
const MAX_LINE_PX = 36
/** a wider gap would push the paragraph out of its short sheet */
const MAX_SPACE_PX = 20
/** percent of the text width: how far a negative indent reaches, and what a line keeps at least */
const REACH = 4
const MIN_LINE = 15
/** enough of the paragraph for any sheet */
const SAMPLE_CHARS = 400
/** the paragraph above ends in its second line, the one below fills the sheet;
 *  a wide character counts one, any other half */
export const NEIGHBOUR_LENGTH = { above: 115, below: 520 }
const UNSPACED = /[\u3040-\u30ff\u4e00-\u9fff]/

export interface ParagraphSample {
  /** visual, as the dialog lists it */
  align: 'left' | 'center' | 'right' | 'justify' | null
  rtl?: boolean
  /** twips; left and right are the start and end sides, as w:ind reads them */
  indentLeft?: number
  indentRight?: number
  /** twips, negative when hanging */
  firstLine?: number
  /** points */
  sizePt: number | null
  spaceBefore: number | null
  spaceAfter: number | null
  lineSpacing: number | null
  lineRule?: 'exact' | 'atLeast' | null
  lineRawTwips?: number | null
  /** twips */
  pageWidth?: number
}

/** a phrase repeated as Word fills its sample, until it is `length` wide */
export function repeatPhrase(phrase: string, length: number): string {
  const wide = UNSPACED.test(phrase)
  const one = wide ? phrase.length : (phrase.length + 1) / 2
  return Array(Math.max(1, Math.ceil(length / Math.max(1, one))))
    .fill(phrase)
    .join(wide ? '' : ' ')
}

/** the text of the paragraph the selection starts in, as much of it as a sample can show */
export function sampleTextOf(editor: Editor): string {
  const { parent } = editor.state.selection.$from
  return parent.isTextblock ? parent.textContent.trim().slice(0, SAMPLE_CHARS) : ''
}

/** the paragraph's settings on the scale of the sheet; indents are shares of the text width */
export function paragraphSampleStyle(p: ParagraphSample): CSSProperties {
  const fontSize = clamp((finite(p.sizePt) || 11) * PX_PER_PT, 7, 24)
  const single = fontSize * LEADING
  const exact = (finite(p.lineRawTwips) / 20) * PX_PER_PT
  const line =
    p.lineRule === 'exact'
      ? exact
      : p.lineRule === 'atLeast'
        ? Math.max(exact, single)
        : (finite(p.lineSpacing) || 1) * single
  const share = 100 / Math.max(1440, (finite(p.pageWidth) || 12240) - 2880)
  const start = clamp(finite(p.indentLeft) * share, -REACH, 100 - MIN_LINE)
  const end = clamp(finite(p.indentRight) * share, -REACH, 100 - MIN_LINE - start)
  const first = clamp(finite(p.firstLine) * share, -REACH - start, 100 - start - end - MIN_LINE)
  const space = (pt: number | null) => clamp(finite(pt) * PX_PER_PT, 0, MAX_SPACE_PX)
  return {
    fontSize,
    lineHeight: `${clamp(line, 5, MAX_LINE_PX)}px`,
    textAlign: p.align ?? undefined,
    textIndent: `${first}%`,
    marginInlineStart: `${start}%`,
    marginInlineEnd: `${end}%`,
    marginTop: space(p.spaceBefore),
    marginBottom: space(p.spaceAfter),
  }
}

/* ---- Document, Columns, Page Numbers ---- */

export interface PageSample extends Bar {
  pageNo: number
  lines: Bar[]
  /** the line between columns */
  rules: Bar[]
  /** the strip the gutter takes from the page */
  gutter: Bar | null
}

const PAGE_GAP = 6
/** Word's own sample: a line every 4px, paragraphs of four lines */
const PITCH = 4
const PARA_LINES = 4
/** the Columns sample is packed with even lines, so that the columns read as blocks */
const PLAIN_PITCH = 3

const LETTER = { pageWidth: 12240, pageHeight: 15840 }

/** offsets of a column's lines along the page, with the number each has in its paragraph */
function lineOffsets(room: number, vAlign: SectionSettings['vAlign'], pitch: number): number[] {
  const fits = Math.floor((room - 1) / pitch) + 1
  // a full page looks the same however it is aligned
  if (!vAlign || vAlign === 'top') return Array.from({ length: fits }, (_, i) => i * pitch)
  const count = Math.min(
    fits,
    Math.max(PARA_LINES, Math.floor((fits * 0.6) / PARA_LINES) * PARA_LINES),
  )
  const spare = room - 1 - (count - 1) * pitch
  const gaps = Math.ceil(count / PARA_LINES) - 1
  return Array.from({ length: count }, (_, i) => {
    const shift =
      vAlign === 'center'
        ? spare / 2
        : vAlign === 'bottom'
          ? spare
          : gaps > 0
            ? (spare / gaps) * Math.floor(i / PARA_LINES)
            : 0
    return i * pitch + shift
  })
}

/**
 * Pages of a section drawn to scale side by side in `box`. The section's
 * margins hold the gutter, as everywhere; `mirror` gives even pages the
 * margins of the facing page; `plain` leaves out the paragraphs.
 */
export function pageSamples(
  section: SectionSettings,
  pageNos: number[],
  box: { width: number; height: number },
  mirror = false,
  plain = false,
): PageSample[] {
  const usable = section.pageWidth > 0 && section.pageHeight > 0
  const { pageWidth, pageHeight } = usable ? section : LETTER
  const n = pageNos.length
  const scale = Math.min((box.width - PAGE_GAP * (n - 1)) / n / pageWidth, box.height / pageHeight)
  const w = Math.max(1, Math.round(pageWidth * scale))
  const h = Math.max(1, Math.round(pageHeight * scale))
  const left = Math.round((box.width - n * w - PAGE_GAP * (n - 1)) / 2)
  const y = Math.round((box.height - h) / 2)
  const flow = sectionVertical(section)

  return pageNos.map((pageNo, p) => {
    const x = left + p * (w + PAGE_GAP)
    const page: PageSample = { x, y, w, h, pageNo, lines: [], rules: [], gutter: null }

    const gutter = Math.min(Math.round(Math.max(0, finite(section.gutter)) * scale), w, h)
    if (gutter > 0) {
      const side = gutterSide(section)
      const atRight = (side === 'right') !== (mirror && pageNo % 2 === 0)
      page.gutter =
        side === 'top'
          ? { x, y, w, h: gutter }
          : { x: atRight ? x + w - gutter : x, y, w: gutter, h }
    }

    const sides = pageMargins(section, pageNo, mirror)
    const area = {
      left: x + Math.max(0, finite(sides.left)) * scale,
      right: x + w - Math.max(0, finite(sides.right)) * scale,
      top: y + Math.max(0, finite(section.marginTop)) * scale,
      bottom: y + h - Math.max(0, finite(section.marginBottom)) * scale,
    }
    const across = area.right - area.left
    const down = area.bottom - area.top
    if (across < 4 || down < 4) return page

    // vertical text runs down the page and its columns stand over each other
    const inline = flow ? down : across
    // only the proportions count here: enlarged, a column too narrow for the
    // page layout, which then falls back to one, is still drawn as one of many
    const big = (twips: number) => Math.max(0, finite(twips)) * 100
    const info = {
      settings: {
        ...section,
        pageWidth: big(flow ? pageHeight : pageWidth),
        columns: Math.max(1, finite(section.columns)),
        colSpace: big(section.colSpace ?? 720),
        colWidths: section.colWidths?.map(big),
        colSpaces: section.colSpaces?.map(big),
        marginLeft: big(flow ? section.marginTop : section.marginLeft),
        marginRight: big(flow ? section.marginBottom : section.marginRight),
      },
      sectPrXml: section.bidi && !flow ? '<w:bidi/>' : '',
    } as SectionInfo
    const { widths } = sectionColGeom(info)
    const lefts = columnLefts(info)
    const extent = Math.max(...lefts.map((at, c) => at + widths[c]))
    const fit = inline / extent
    const place = (from: number, to: number, block: number, thick = 1): Bar => {
      const [a, b] = [Math.round(from), Math.round(to)]
      const len = Math.max(1, b - a)
      if (!flow)
        return {
          x: Math.round(area.left) + a,
          y: Math.round(area.top + block),
          w: len,
          h: thick,
        }
      return {
        x: flow === 'btLr' ? Math.round(area.left + block) : Math.round(area.right - block) - thick,
        y: flow === 'btLr' ? Math.round(area.bottom) - a - len : Math.round(area.top) + a,
        w: thick,
        h: len,
      }
    }

    const offsets = lineOffsets(flow ? across : down, section.vAlign, plain ? PLAIN_PITCH : PITCH)
    lefts.forEach((at, c) => {
      const from = at * fit
      const to = (at + widths[c]) * fit
      offsets.forEach((block, i) => {
        const inPara = (c * offsets.length + i) % PARA_LINES
        const indent = !plain && inPara === 0 ? Math.min(4, (to - from) / 4) : 0
        const short = !plain && inPara === PARA_LINES - 1 ? ((to - from) * 2) / 3 : 0
        page.lines.push(
          section.bidi && !flow
            ? place(from + short, to - indent, block)
            : place(from + indent, to - short, block),
        )
      })
    })
    if (hasColumnRule(info))
      for (const at of columnRuleXs(info)) {
        const mid = Math.round(at * fit)
        page.rules.push(
          flow
            ? {
                x: Math.round(area.left),
                y: flow === 'btLr' ? Math.round(area.bottom) - mid : Math.round(area.top) + mid,
                w: Math.round(across),
                h: 1,
              }
            : {
                x: Math.round(area.left) + mid,
                y: Math.round(area.top),
                w: 1,
                h: Math.round(down),
              },
        )
      }
    return page
  })
}

/** the side of the page a number stands on: inside is the binding side, left on odd pages */
export function pageNumberSide(
  align: PageNumberAlign,
  pageNo: number,
): 'left' | 'center' | 'right' {
  if (align !== 'inside' && align !== 'outside') return align
  return (align === 'inside') === (pageNo % 2 === 1) ? 'left' : 'right'
}
