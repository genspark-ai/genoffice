/**
 * Print page assembly shared by the main process (hidden print window) and the
 * renderer's print-preview pane, so the preview is pixel-identical to the printout.
 * Pure string building — no Electron or DOM imports.
 */

import type { HandoutPageTexts, NotesPageFrames, NotesPageText } from './ipc'
import { notesMathHtml, type NotesMath } from './notes-math'

export type PrintLayout =
  'full' | 'handout2' | 'handout3' | 'handout4' | 'handout6' | 'handout9' | 'notes' | 'outline'
export type PrintOrientation = 'portrait' | 'landscape'

/** one slide of the Outline layout: its number, its title and its other text, as the Outline view lists them */
export interface PrintOutlineItem {
  number: number
  title: string
  lines: string[]
}

/** the orientation PowerPoint starts each layout in: slides across the page, everything else upright */
export const defaultPrintOrientation = (layout: PrintLayout): PrintOrientation =>
  layout === 'full' ? 'landscape' : 'portrait'

export const isHandoutLayout = (layout: PrintLayout): boolean => layout.startsWith('handout')

export interface PrintDocOptions {
  /** One image URL per slide, in print order (data: or blob: URLs) */
  srcs: string[]
  /** Slide aspect ratio (width / height); sets the page size of the 'full' layout */
  ratio: number
  layout: PrintLayout
  /** Per-slide speaker notes for the 'notes' layout (same order as srcs) */
  notes?: string[]
  /** Per-slide equations of the notes (same order as srcs): each is drawn in place of its reading */
  notesMaths?: NotesMath[][]
  /** Where the deck's notes master puts the slide image and the notes; the sheet then follows the master's page */
  notesFrames?: NotesPageFrames | null
  /** Per-slide header, date, footer and page number of the notes page (same order as srcs) */
  notesTexts?: NotesPageText[][]
  /** The handout master's page and the header, date, footer and page number of each handout page */
  handoutTexts?: HandoutPageTexts | null
  /** Paper orientation for handouts/notes pages ('full' pages always follow the slide ratio) */
  orientation?: PrintOrientation
  /** Frame slides: a thin border around full-page slides and around handout thumbnails (the notes page's slide is always framed) */
  frame?: boolean
  /** Print slide numbers on handouts: the number of each slide (same order as srcs), under its thumbnail */
  numbers?: number[]
  /** The Outline layout's text; `srcs` is not used there */
  outline?: PrintOutlineItem[]
  /** Preview mode: page gaps/shadows + page-number badges instead of a printable document */
  preview?: boolean
}

/** "1,3,5-8" → 0-based slide indices (1-based input over the whole deck); null = invalid */
export function parsePrintRange(text: string, max: number): number[] | null {
  const out = new Set<number>()
  const tokenRe = /\d+\s*[-–—~～〜]\s*\d+|\d+/g
  const parts = text.match(tokenRe) ?? []
  if (parts.length === 0) return null
  if (text.replace(tokenRe, '').replace(/[,，、;；\s]/g, '') !== '') return null
  for (const part of parts) {
    const m = /^(\d+)\s*[-–—~～〜]\s*(\d+)$|^(\d+)$/.exec(part)
    if (!m) return null
    const a = Number(m[1] ?? m[3])
    const b = Number(m[2] ?? m[3])
    if (a < 1 || b > max || a > b) return null
    for (let i = a; i <= b; i++) out.add(i - 1)
  }
  return [...out].sort((x, y) => x - y)
}

/**
 * Resolve the "current slide" print range. The dialog can outlive deck edits
 * (undo/slide delete), so a stale index yields no selection instead of a
 * crash on slides[current].hidden.
 */
export function currentRangeIndices(current: number, slideCount: number): number[] {
  return Number.isInteger(current) && current >= 0 && current < slideCount ? [current] : []
}

/** Thumbnails per printed sheet for each handout layout (1 for full/notes) */
export function printThumbnailsPerPage(layout: PrintLayout): number {
  switch (layout) {
    case 'handout2':
      return 2
    case 'handout3':
      return 3
    case 'handout4':
      return 4
    case 'handout6':
      return 6
    case 'handout9':
      return 9
    default:
      return 1
  }
}

export function printPageCount(
  slideCount: number,
  layout: PrintLayout,
  outline?: { items: readonly PrintOutlineItem[]; orientation?: PrintOrientation },
): number {
  if (layout === 'outline')
    return outlinePages(outline?.items ?? [], outline?.orientation === 'landscape').length
  return Math.ceil(slideCount / printThumbnailsPerPage(layout))
}

const OUTLINE = { marginIn: 0.75, titlePt: 12, linePt: 10, lineHeight: 1.35, gapPt: 6 }

/** text units a string takes: a full-width character counts for two */
const textUnits = (text: string): number =>
  [...text].reduce((n, ch) => n + (ch.codePointAt(0)! > 0x2e7f ? 2 : 1), 0)

/**
 * The outline cut into pages by how many lines each slide's text is taken to
 * need. The estimate errs on the long side, so a page is never overfull; a
 * slide's text stays together unless it alone is longer than a page.
 */
export function outlinePages(
  items: readonly PrintOutlineItem[],
  landscape: boolean,
): PrintOutlineItem[][] {
  const widthIn = (landscape ? A4_H : A4_W) - 2 * OUTLINE.marginIn
  const heightPt = ((landscape ? A4_W : A4_H) - 2 * OUTLINE.marginIn) * 72
  // an average character is taken as 0.6 em wide
  const perLine = (pt: number, indentIn: number) =>
    Math.max(8, Math.floor(((widthIn - indentIn) * 72) / (pt * 0.6)))
  const rows = (text: string, pt: number, indentIn: number) =>
    Math.max(1, Math.ceil(textUnits(text) / perLine(pt, indentIn)))
  const heightOf = (item: PrintOutlineItem) =>
    rows(item.title, OUTLINE.titlePt, 0.45) * OUTLINE.titlePt * OUTLINE.lineHeight +
    item.lines.reduce(
      (h, line) => h + rows(line, OUTLINE.linePt, 0.75) * OUTLINE.linePt * OUTLINE.lineHeight,
      0,
    ) +
    OUTLINE.gapPt
  const pages: PrintOutlineItem[][] = []
  let page: PrintOutlineItem[] = []
  let used = 0
  for (const item of items) {
    const h = heightOf(item)
    if (page.length > 0 && used + h > heightPt) {
      pages.push(page)
      page = []
      used = 0
    }
    page.push(item)
    used += h
  }
  if (page.length > 0) pages.push(page)
  return pages
}

/// Handout grid geometry (columns × rows), filled row by row. handout3 keeps its
/// single column of slide + ruled lines, so it is not a grid; a landscape sheet
/// lays a pair out side by side.
function handoutGrid(
  layout: PrintLayout,
  landscape: boolean,
): { cols: number; rows: number } | null {
  switch (layout) {
    case 'handout2':
      return landscape ? { cols: 2, rows: 1 } : { cols: 1, rows: 2 }
    case 'handout4':
      return { cols: 2, rows: 2 }
    case 'handout6':
      return landscape ? { cols: 3, rows: 2 } : { cols: 2, rows: 3 }
    case 'handout9':
      return { cols: 3, rows: 3 }
    default:
      return null
  }
}

/** A4 in inches; slide height for the 'full' layout follows the PDF export (7.5in) */
const A4_W = 8.27
const A4_H = 11.69
/** The portrait notes page, in inches and points: the print sheet and the Notes Page view share it. */
export const NOTES_PAGE = {
  width: A4_W,
  height: A4_H,
  padding: 0.5,
  gap: 0.3,
  fontPt: 11,
  lineHeight: 1.5,
  /** the most of the page's inner height the slide takes; the notes keep the rest */
  slideMaxShare: 0.55,
} as const
const SLIDE_H = 7.5

/**
 * PowerPoint's notes page, as fractions of the page: the slide image's box
 * (the slide is fitted inside it and centred) and the notes box under it.
 */
export const NOTES_VIEW = {
  slide: { x: 0.2, y: 0.125, w: 0.6, h: 0.3375 },
  notes: { x: 0.1, y: 0.48125, w: 0.8, h: 0.39375 },
} as const

type Fractions = { x: number; y: number; w: number; h: number }

/**
 * The slide image's and the notes' boxes as fractions of the page: where the
 * deck's notes master puts them, or PowerPoint's own places for a placeholder
 * the master does not have (and for a deck without a notes master).
 */
export function notesPageBoxes(frames?: NotesPageFrames | null): {
  slide: Fractions
  notes: Fractions
} {
  const of = (box: { x: number; y: number; cx: number; cy: number } | undefined) =>
    box && frames
      ? {
          x: box.x / frames.page.cx,
          y: box.y / frames.page.cy,
          w: box.cx / frames.page.cx,
          h: box.cy / frames.page.cy,
        }
      : undefined
  return {
    slide: of(frames?.slideImage) ?? NOTES_VIEW.slide,
    notes: of(frames?.body) ?? NOTES_VIEW.notes,
  }
}

/**
 * Fallback slide ratio (16:9) when layout state carries a corrupt ratio.
 * Ratios come from slide dimensions that can be zeroed by a failed load or
 * NaN/Infinity from a degenerate transform; emitting those into @page yields
 * NaNin/Infinityin/0in and a broken print. Bounds [0.2, 5] keep real formats
 * (4:3, 16:9, 16:10, portrait variants) exact while clamping absurd values.
 */
export const DEFAULT_PRINT_RATIO = 16 / 9
export const MIN_PRINT_RATIO = 0.2
export const MAX_PRINT_RATIO = 5

export function normalizePrintRatio(ratio: number): number {
  if (!Number.isFinite(ratio) || ratio <= 0) return DEFAULT_PRINT_RATIO
  return Math.min(Math.max(ratio, MIN_PRINT_RATIO), MAX_PRINT_RATIO)
}

/**
 * The print sheet's paper in inches — the same numbers the @page rule below
 * bakes into the document, so a silent CUPS job can size printToPDF's pages
 * to the layout instead of Chromium's Letter default. Full pages follow the
 * slide ratio; the handout/notes sheets are A4 in the chosen orientation.
 */
export function printPageSizeIn(
  layout: PrintLayout,
  orientation: PrintOrientation | undefined,
  ratio: number,
): { width: number; height: number } {
  // slides across the page print on a page of the slide's own shape; upright, on the paper
  const isFull = layout === 'full' && orientation !== 'portrait'
  const landscape = !isFull && orientation === 'landscape'
  const slideW = Math.round(normalizePrintRatio(ratio) * SLIDE_H * 1000) / 1000
  return {
    width: isFull ? slideW : landscape ? A4_H : A4_W,
    height: isFull ? SLIDE_H : landscape ? A4_W : A4_H,
  }
}

const EMU_PER_INCH = 914400
const FLEX = { l: 'flex-start', t: 'flex-start', ctr: 'center', r: 'flex-end', b: 'flex-end' }
const TEXT_ALIGN = { l: 'left', ctr: 'center', r: 'right' }
const round = (v: number) => Math.round(v * 1000) / 1000
const pct = (v: number) => `${Math.round(v * 10000) / 100}%`
const placed = (b: { x: number; y: number; w: number; h: number }) =>
  `position: absolute; left: ${pct(b.x)}; top: ${pct(b.y)}; width: ${pct(b.w)}; height: ${pct(b.h)};`

export function buildPrintDocumentHtml(options: PrintDocOptions): string {
  // a picture with no address is left out rather than taking the whole document down
  const o = { ...options, srcs: options.srcs.filter((src) => typeof src === 'string') }
  const layout = o.layout
  const isFull = layout === 'full'
  const landscape = !isFull && o.orientation === 'landscape'
  const outline =
    layout === 'outline' ? outlinePages(o.outline ?? [], o.orientation === 'landscape') : []
  const { width: pageW, height: pageH } = printPageSizeIn(layout, o.orientation, o.ratio)
  // the notes master's page, fitted on the paper and centred
  const sheet = (() => {
    const frames = layout === 'notes' ? o.notesFrames : null
    if (!frames) return null
    const w = frames.page.cx / EMU_PER_INCH
    const h = frames.page.cy / EMU_PER_INCH
    const scale = Math.min(pageW / w, pageH / h)
    return { page: frames.page, scale, w: w * scale, h: h * scale, boxes: notesPageBoxes(frames) }
  })()
  const perPage = printThumbnailsPerPage(layout)
  const esc = (x: string) =>
    x.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]!)
  const escAttr = (x: string) =>
    x.replace(
      /[&<>"']/g,
      (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]!,
    )

  // header, date, footer and page number boxes, placed as fractions of the master's page
  const pageTexts = (texts: NotesPageText[], page: { cx: number; cy: number }, scale: number) =>
    texts
      .map((t) => {
        const at = {
          x: t.box.x / page.cx,
          y: t.box.y / page.cy,
          w: t.box.cx / page.cx,
          h: t.box.cy / page.cy,
        }
        const style =
          `${placed(at)} font-size: ${round(t.sizePt * scale)}pt; ` +
          `justify-content: ${FLEX[t.align]}; align-items: ${FLEX[t.anchor]}; text-align: ${TEXT_ALIGN[t.align]};`
        return `<div class="pf" style="${style}">${esc(t.text).replace(/\n/g, '<br>')}</div>`
      })
      .join('')

  // the handout master's header, date, footer and page number: handouts and the outline carry them
  const handoutPageTexts = (page: number) => {
    const ht = o.handoutTexts
    return ht
      ? pageTexts(
          ht.pages[page] ?? [],
          ht.page,
          Math.min(pageW / (ht.page.cx / EMU_PER_INCH), pageH / (ht.page.cy / EMU_PER_INCH)),
        )
      : ''
  }

  let body: string
  if (isFull) {
    body = o.srcs.map((src) => `<div class="page full"><img src="${escAttr(src)}"></div>`).join('')
  } else if (layout === 'outline') {
    body = outline
      .map((items, page) => {
        const text = items
          .map(
            (item) =>
              `<div class="ol"><span class="ol-num">${item.number}</span>` +
              `<div class="ol-text"><div class="ol-title">${esc(item.title)}</div>` +
              item.lines.map((line) => `<div class="ol-line">${esc(line)}</div>`).join('') +
              '</div></div>',
          )
          .join('')
        return `<div class="page outline"><div class="ol-body">${text}</div>${handoutPageTexts(page)}</div>`
      })
      .join('')
  } else if (layout === 'notes') {
    // Notes page: slide on top + notes text below; with a notes master, on the master's sheet
    body = o.srcs
      .map((src, i) => {
        const page =
          `<img src="${escAttr(src)}">` +
          `<div class="note">${notesMathHtml(o.notes?.[i] ?? '', o.notesMaths?.[i] ?? [], esc)}</div>`
        if (!sheet) return `<div class="page notes">${page}</div>`
        const texts = pageTexts(o.notesTexts?.[i] ?? [], sheet.page, sheet.scale)
        return `<div class="page notes"><div class="sheet">${page}${texts}</div></div>`
      })
      .join('')
  } else {
    // Handouts: perPage thumbnails per page (with 3, ruled lines on the right for handwriting)
    const pages: string[] = []
    for (let i = 0; i < o.srcs.length; i += perPage) {
      const cells = o.srcs
        .slice(i, i + perPage)
        .map((src, k) => {
          const number = o.numbers?.[i + k]
          return (
            `<div class="cell"><div class="thumb"><img src="${escAttr(src)}">` +
            (number === undefined ? '' : `<span class="num">${number}</span>`) +
            '</div>' +
            (perPage === 3 ? '<div class="rules"></div>' : '') +
            '</div>'
          )
        })
        .join('')
      const texts = handoutPageTexts(pages.length)
      pages.push(`<div class="page handout h${perPage}">${cells}${texts}</div>`)
    }
    body = pages.join('')
  }

  // Thumbnail grids: geometry per layout/orientation/order (handout3 stays flex)
  const grid = handoutGrid(layout, landscape)
  const tracks = (n: number) => Array.from({ length: n }, () => '1fr').join(' ')
  const handoutGridCss = grid
    ? `.page.handout.h${perPage} { display: grid; grid-auto-flow: row; grid-template-columns: ${tracks(grid.cols)}; grid-template-rows: ${tracks(grid.rows)}; }`
    : ''
  const handoutTextCss = o.handoutTexts?.pages.some((texts) => texts.length > 0)
    ? '\n.page.handout { position: relative; }\n.page.handout .pf { display: flex; overflow: hidden; box-sizing: border-box; padding: 0.05in 0.1in; white-space: pre-wrap; }'
    : ''
  const frameCss = o.frame && isFull ? '.page.full > img { border: 1px solid #bbb; }' : ''
  const outlineCss = `.page.outline { position: relative; padding: ${OUTLINE.marginIn}in; }
.page.outline .pf { position: absolute; display: flex; overflow: hidden; box-sizing: border-box; padding: 0.05in 0.1in; white-space: pre-wrap; }
.page.outline .ol-body { height: 100%; overflow: hidden; }
.page.outline .ol { display: flex; gap: 0.15in; margin-bottom: ${OUTLINE.gapPt}pt; line-height: ${OUTLINE.lineHeight}; }
.page.outline .ol-num { flex: none; width: 0.3in; text-align: right; font-size: ${OUTLINE.titlePt}pt; color: #555; }
.page.outline .ol-text { flex: 1; min-width: 0; overflow-wrap: anywhere; }
.page.outline .ol-title { font-size: ${OUTLINE.titlePt}pt; font-weight: 600; }
.page.outline .ol-line { font-size: ${OUTLINE.linePt}pt; padding-left: 0.3in; }
`
  // each thumbnail sits in a column with its number under it; the frame is Frame slides' to give
  const handoutCss = `.page.handout .thumb { display: flex; flex-direction: column; align-items: center; flex: 1; min-width: 0; min-height: 0; max-height: 100%; }
.page.handout .cell img { border: ${o.frame ? '1px solid #bbb' : '0'}; min-height: 0; box-sizing: border-box; }
.page.handout .num { flex: none; font-size: 9pt; line-height: 1.4; color: #333; }
.page.handout.h3 .thumb { flex: 0 0 55%; }
.page.handout.h3 .cell img { width: 100%; }
`
  // the rules a layout adds to what every print document has had
  const layoutCss =
    layout === 'outline'
      ? outlineCss
      : isHandoutLayout(layout)
        ? handoutCss
        : isFull
          ? '.page.full > img { object-fit: contain; box-sizing: border-box; }\n'
          : ''
  // a slide too tall for its share of the notes page is scaled down to it, as on a landscape sheet
  const notesSlideCapped =
    landscape ||
    (pageW - 2 * NOTES_PAGE.padding) / normalizePrintRatio(o.ratio) >
      (pageH - 2 * NOTES_PAGE.padding) * NOTES_PAGE.slideMaxShare
  // Preview chrome (never printed): gray gaps, page shadows, PowerPoint-style page badges
  const total = layout === 'outline' ? outline.length : printPageCount(o.srcs.length, layout)
  const previewCss = o.preview
    ? `
body { counter-reset: pg; background: transparent; padding: 18px 0 6px; }
.page { counter-increment: pg; position: relative; margin: 0 auto 8px; background: #fff; box-shadow: 0 1px 5px rgba(0, 0, 0, 0.35); }
.page::after {
  content: counter(pg) ' / ${total}';
  position: absolute; left: 50%; bottom: 3%; transform: translateX(-50%);
  padding: 3px 12px; border-radius: 999px;
  background: rgba(32, 33, 36, 0.65); color: #fff;
  font-size: 10px; white-space: nowrap;
}
`
    : ''

  const flowNotesCss = `.page.notes { padding: ${NOTES_PAGE.padding}in; display: flex; flex-direction: column; }
.page.notes img { width: ${notesSlideCapped ? 'auto' : '100%'}; ${notesSlideCapped ? `max-height: ${Math.round(NOTES_PAGE.slideMaxShare * 100)}%; align-self: center;` : 'height: auto;'} border: 1px solid #bbb; }
.page.notes .note { margin-top: ${NOTES_PAGE.gap}in; font-size: ${NOTES_PAGE.fontPt}pt; line-height: ${NOTES_PAGE.lineHeight}; white-space: pre-wrap; }`
  const notesCss = sheet
    ? `.page.notes { position: relative; }
.page.notes .sheet { position: absolute; left: ${round((pageW - sheet.w) / 2)}in; top: ${round((pageH - sheet.h) / 2)}in; width: ${round(sheet.w)}in; height: ${round(sheet.h)}in; }
.page.notes img { ${placed(sheet.boxes.slide)} object-fit: contain; }
.page.notes .note { ${placed(sheet.boxes.notes)} overflow: hidden; font-size: ${NOTES_PAGE.fontPt}pt; line-height: ${NOTES_PAGE.lineHeight}; white-space: pre-wrap; }
.page.notes .pf { display: flex; overflow: hidden; box-sizing: border-box; padding: 0.05in 0.1in; white-space: pre-wrap; }`
    : flowNotesCss
  return `<!doctype html><html><head><meta charset="utf-8"><style>
@page { size: ${pageW}in ${pageH}in; margin: 0; }
html, body { margin: 0; padding: 0; font-family: -apple-system, 'Segoe UI', sans-serif; }
.page { width: ${pageW}in; height: ${pageH}in; overflow: hidden; page-break-after: always; box-sizing: border-box; }
.page:last-of-type { page-break-after: auto; }
.page > img { display: block; width: 100%; height: 100%; }
.page.handout { padding: 0.4in; gap: 0.24in; }
.page.handout.h3 { display: flex; flex-direction: column; }
${handoutGridCss}${handoutTextCss}
.page.handout .cell { display: flex; gap: 0.2in; align-items: center; flex: 1; min-width: 0; min-height: 0; }
.page.handout .cell img { border: 1px solid #bbb; object-fit: contain; max-height: 100%; }
.page.handout.h2 .cell img, .page.handout.h4 .cell img, .page.handout.h6 .cell img, .page.handout.h9 .cell img { width: 100%; height: auto; max-height: 100%; }
.page.handout.h3 .cell img { width: 55%; height: auto; }
.page.handout.h3 .rules {
  flex: 1; align-self: stretch;
  background: repeating-linear-gradient(#fff 0 0.28in, #ccc 0.28in calc(0.28in + 1px));
}
${notesCss}
${layoutCss}${frameCss}
${previewCss}
</style></head><body>${body}</body></html>`
}
