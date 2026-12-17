import type { PDFDocumentProxy } from 'pdfjs-dist'
import { foldCase, isWordChar } from '@genoffice/ui'
import { findPattern } from './redact-patterns'
import type { RedactPattern } from './redact-patterns'

/** One hit: original page + PDF user-space rects (multiple when spanning several text items) */
export interface SearchMatch {
  pageIndex: number
  rects: [number, number, number, number][]
}

export interface IndexedItem {
  start: number
  end: number
  x: number
  y: number
  w: number
  h: number
  /** Rotated run (tilted baseline) — excluded from block grouping */
  rot?: boolean
  /** pdf.js font id (e.g. 'g_d0_f7'); resolves to the run's font for edit previews */
  font?: string
}

export interface PageEntry {
  /** Original text (same length as lower; used for context excerpts) */
  text: string
  lower: string
  items: IndexedItem[]
}

export type SearchIndex = PageEntry[]

const MAX_MATCHES = 1000

/** Match modifiers for `searchInIndex`; both default off (plain case-insensitive scan) */
export interface SearchOptions {
  /** Case-sensitive matching — compare characters without folding case */
  matchCase?: boolean
  /** Whole-word matching — the hit must not continue a longer word on either side */
  wholeWord?: boolean
}

/** CJK scripts (kana, hangul, ideographs, and the punctuation/fullwidth blocks
    that travel with them): text written with these has no inter-word spaces */
const CJK_RE =
  /[\u1100-\u11FF\u2E80-\u318F\u31A0-\u31BF\u3400-\u4DBF\u4E00-\u9FFF\uA960-\uA97F\uAC00-\uD7AF\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFFEF\u{20000}-\u{2FA1F}]/u

/** Whole-word boundary check for the hit at [start, start + len) of `text`.
    CJK characters never count as word characters here: CJK scripts do not
    separate words with spaces, so there is no word boundary to assert inside
    CJK runs — a CJK neighbour acts like a delimiter and a CJK match edge
    imposes no boundary at all. That degrades whole-word matching to a plain
    search for CJK sequences (and for the CJK side of mixed text) while Latin
    runs glued into a longer word are still rejected. */
function wordBoundaryOk(text: string, start: number, len: number): boolean {
  const wordChar = (ch: string | undefined): boolean => !!ch && !CJK_RE.test(ch) && isWordChar(ch)
  const left = !wordChar(text[start - 1]) || !wordChar(text[start])
  const right = !wordChar(text[start + len]) || !wordChar(text[start + len - 1])
  return left && right
}

interface RawTextItem {
  str?: string
  transform?: number[]
  width?: number
  height?: number
  hasEOL?: boolean
  fontName?: string
}

/** One page's text + each item's char range and PDF-space box */
export async function buildPageEntry(doc: PDFDocumentProxy, pageIndex: number): Promise<PageEntry> {
  const page = await doc.getPage(pageIndex + 1)
  const content = await page.getTextContent()
  let text = ''
  const items: IndexedItem[] = []
  for (const it of content.items as RawTextItem[]) {
    if (typeof it.str !== 'string') continue
    if (it.str.length > 0) {
      // Geometry is optional; without a transform the item still contributes its
      // characters, or it is unfindable while its hasEOL newline still lands.
      if (it.transform) {
        const h = it.height || Math.hypot(it.transform[2] ?? 0, it.transform[3] ?? 0)
        // Rotation tilts the baseline (b ≠ 0). A non-zero c alone is horizontal
        // shear — synthetic italics — which stays horizontally set and must keep
        // participating in block grouping.
        const rot = Math.abs(it.transform[1] ?? 0) > h * 1e-3
        items.push({
          start: text.length,
          end: text.length + it.str.length,
          x: it.transform[4] ?? 0,
          y: it.transform[5] ?? 0,
          w: it.width ?? 0,
          h,
          ...(rot ? { rot: true } : {}),
          ...(typeof it.fontName === 'string' ? { font: it.fontName } : {}),
        })
      }
      text += it.str
    }
    if (it.hasEOL) text += '\n'
  }
  return { text, lower: foldCase(text), items }
}

/** Every page's entry, in order (built once, cached per doc by caller) */
export async function buildSearchIndex(doc: PDFDocumentProxy): Promise<SearchIndex> {
  const entries: PageEntry[] = []
  for (let i = 0; i < doc.numPages; i++) entries.push(await buildPageEntry(doc, i))
  return entries
}

/** One text extraction per page of the loaded document, shared by every consumer */
export interface SearchIndexCache {
  /** Index of the whole of `doc`; the same promise for the same document until cleared */
  get(doc: PDFDocumentProxy): Promise<SearchIndex>
  page(doc: PDFDocumentProxy, pageIndex: number): Promise<PageEntry>
  /** Drop the cached extraction (a save-reload replaces the document content) */
  clear(): void
}

const CLEANUP_EVERY_PAGES = 100

/** A second, short-lived instance of a loaded document */
export interface ScratchDocument {
  doc: PDFDocumentProxy
  close(): Promise<void>
}

/** Text is extracted once per page; only a search across the document, and the
    tools that read all of it, extract every page.
    Walking every page makes PDF.js read the whole file and keep it for as long as
    the document lives. With `openScratch` that walk runs on a second instance
    that is closed afterwards, so the document on screen keeps only what its
    viewed pages needed. Its font ids are its own: they group runs within a page
    but resolve to nothing, so `page()` never hands them out. */
export function createSearchIndexCache(
  /** null when there is none to open (the document itself is walked); a rejection fails the build */
  openScratch?: (doc: PDFDocumentProxy) => Promise<ScratchDocument | null>,
): SearchIndexCache {
  let entry: {
    doc: PDFDocumentProxy
    pages: Map<number, Promise<PageEntry>>
    whole: Promise<SearchIndex> | null
  } | null = null
  const of = (doc: PDFDocumentProxy) => {
    if (entry?.doc !== doc) entry = { doc, pages: new Map(), whole: null }
    return entry
  }
  const page = (doc: PDFDocumentProxy, pageIndex: number): Promise<PageEntry> => {
    const { pages } = of(doc)
    let built = pages.get(pageIndex)
    if (!built) {
      built = buildPageEntry(doc, pageIndex)
      pages.set(pageIndex, built)
      // a failed extraction is retried by the next caller, not remembered
      built.catch(() => pages.get(pageIndex) === built && pages.delete(pageIndex))
    }
    return built
  }
  return {
    get(doc) {
      const current = of(doc)
      current.whole ??= (async () => {
        const scratch = (await openScratch?.(doc)) ?? null
        const from = scratch?.doc ?? doc
        const entries: PageEntry[] = []
        try {
          for (let i = 0; i < doc.numPages; i++) {
            entries.push(
              await (scratch
                ? (current.pages.get(i) ?? buildPageEntry(scratch.doc, i))
                : page(doc, i)),
            )
            // pdf.js keeps every extracted page's fonts and glyphs; a refusal (a
            // page is being drawn) is made up for by the next round
            if ((i + 1) % CLEANUP_EVERY_PAGES === 0 || i + 1 === doc.numPages) {
              await from.cleanup(true).catch(() => undefined)
            }
          }
        } finally {
          await scratch?.close().catch(() => undefined)
        }
        return entries
      })()
      current.whole.catch(() => current.whole && (current.whole = null))
      return current.whole
    },
    page,
    clear() {
      entry = null
    },
  }
}

/** PDF-space boxes covering chars [s, e) of a page, interpolated within each item by char ratio */
export function rangeRects(
  items: readonly IndexedItem[],
  s: number,
  e: number,
): [number, number, number, number][] {
  const rects: [number, number, number, number][] = []
  for (const it of items) {
    if (it.end <= s || it.start >= e) continue
    const len = it.end - it.start
    const lo = (Math.max(s, it.start) - it.start) / len
    const hi = (Math.min(e, it.end) - it.start) / len
    const x1 = it.x + it.w * lo
    const x2 = it.x + it.w * hi
    if (x2 - x1 < 0.01) continue
    rects.push([x1, it.y, x2, it.y + it.h])
  }
  return rects
}

/** Full-text search with optional case/word modifiers; rects linearly interpolated within items by char ratio (approximate; bounding box for rotated glyphs) */
export function searchInIndex(
  index: SearchIndex,
  query: string,
  opts: SearchOptions = {},
): SearchMatch[] {
  const matchCase = opts.matchCase ?? false
  const wholeWord = opts.wholeWord ?? false
  const q = matchCase ? query : foldCase(query)
  if (!q) return []
  const matches: SearchMatch[] = []
  for (let pageIndex = 0; pageIndex < index.length; pageIndex++) {
    const { text, lower, items } = index[pageIndex]!
    // The sensitive path reads the original text; the insensitive path reuses
    // the precomputed fold so a search never re-folds the whole page. foldCase
    // is length-preserving, so hit offsets are valid in `text` either way.
    const hay = matchCase ? text : lower
    let from = 0
    while (matches.length < MAX_MATCHES) {
      const s = hay.indexOf(q, from)
      if (s < 0) break
      if (wholeWord && !wordBoundaryOk(text, s, q.length)) {
        from = s + 1
        continue
      }
      const e = s + q.length
      from = e
      const rects = rangeRects(items, s, e)
      if (rects.length > 0) matches.push({ pageIndex, rects })
    }
    if (matches.length >= MAX_MATCHES) break
  }
  return matches
}

export interface PatternMatch extends SearchMatch {
  pattern: RedactPattern
  text: string
  /** Part of the hit sits on a rotated run, whose interpolated box does not cover the glyphs */
  rotated?: boolean
}

/** Every hit of the given sensitive-information patterns, page by page, capped like search */
export function findPatternsInIndex(
  index: SearchIndex,
  patterns: readonly RedactPattern[],
  skipPage: (pageIndex: number) => boolean = () => false,
): PatternMatch[] {
  const matches: PatternMatch[] = []
  for (let pageIndex = 0; pageIndex < index.length; pageIndex++) {
    if (skipPage(pageIndex)) continue
    const { text, items } = index[pageIndex]!
    for (const pattern of patterns) {
      for (const [s, e] of findPattern(pattern, text)) {
        const rects = rangeRects(items, s, e)
        if (rects.length === 0) continue
        const rotated = items.some((it) => it.rot && it.end > s && it.start < e)
        matches.push({
          pageIndex,
          rects,
          pattern,
          text: text.slice(s, e),
          ...(rotated ? { rotated: true } : {}),
        })
        if (matches.length >= MAX_MATCHES) return matches
      }
    }
  }
  return matches
}

/** Pad a text box so descenders and the interpolation slack at either end are covered */
export function redactionRect([x1, y1, x2, y2]: [number, number, number, number]): [
  number,
  number,
  number,
  number,
] {
  const h = y2 - y1
  return [x1 - h * 0.1, y1 - h * 0.25, x2 + h * 0.1, y2 + h * 0.05]
}

export interface PatternMarks {
  marks: { pageIndex: number; rect: [number, number, number, number] }[]
  /** Distinct hits that produced marks */
  hits: number
  /** Hits skipped because their text is rotated */
  rotated: number
  /** Hits dropped once `room` marks were used */
  capped: boolean
}

/** Redaction marks for pattern hits, skipping rotated runs, at most `room` rects */
export function patternMarks(matches: readonly PatternMatch[], room: number): PatternMarks {
  const out: PatternMarks = { marks: [], hits: 0, rotated: 0, capped: false }
  for (const m of matches) {
    if (m.rotated) {
      out.rotated++
      continue
    }
    if (out.marks.length + m.rects.length > room) {
      out.capped = true
      break
    }
    for (const r of m.rects) out.marks.push({ pageIndex: m.pageIndex, rect: redactionRect(r) })
    out.hits++
  }
  return out
}
