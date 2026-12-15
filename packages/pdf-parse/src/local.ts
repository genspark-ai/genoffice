/**
 * The local backend's clustering: caller-extracted text layers → reading-ordered
 * paragraph blocks with per-line quads, plus a span→quad mapper for landing a
 * detect suggestion as an annotation. Deliberately conservative (the block
 * clustering in the pdf app's text editing is the same philosophy): a merged
 * paragraph is recoverable by re-running, a split one is not.
 *
 * Input convention: items are in the extractor's content order and their
 * yBottom is the line's lowest extent (for pdfjs text items that is the
 * baseline minus descender, normalized by the caller's glue), yTop the highest.
 */
import type {
  PdfParsedBlock,
  PdfParsedDoc,
  PdfParsedPage,
  PdfPageTextInput,
  PdfTextSpanItem,
} from './index'

/** a page text layer with fewer than this many non-whitespace chars reads as
 *  scanned — same threshold as the pdf app's isScannedText */
const MIN_MEANINGFUL_CHARS = 8

/** a paragraph break opens on a vertical gap this many × glyph height (the
 *  whitespace BETWEEN glyph runs, so 1.2 keeps a 1.5× leading wrapped line
 *  together while a typical paragraph's extra spacing splits) */
const PARAGRAPH_GAP_FACTOR = 1.2
/** …or an indent jump of this many × glyph height */
const PARAGRAPH_INDENT_FACTOR = 2.5
/** …or a glyph-size change of this fraction */
const PARAGRAPH_SIZE_DELTA = 0.25
/** a heading is at least this many × the page's median glyph size */
const HEADING_SIZE_FACTOR = 1.3
/** and stays short, or it is just big body text */
const HEADING_MAX_CHARS = 120
/** same-baseline runs closer than this x-gap are one line; wider is a column
 *  change and must break the line */
const COLUMN_GAP_FACTOR = 3

interface LineGroup {
  items: PdfTextSpanItem[]
  yTop: number
  yBottom: number
  size: number
  x0: number
  x1: number
  /** text span covered by the line's items */
  start: number
  end: number
}

/** Merge items into same-baseline lines, in content order. A '\n' in the page
 *  text between two items, a baseline jump, or a wide x-gap ends a line. */
function groupLines(page: PdfPageTextInput): LineGroup[] {
  const items = page.items
    .filter(
      (it) => it.end > it.start && it.size > 0 && page.text.slice(it.start, it.end).trim() !== '',
    )
    .slice()
    .sort((a, b) => a.start - b.start)
  const lines: LineGroup[] = []
  for (const it of items) {
    const prev = lines[lines.length - 1]
    const gap = prev ? it.yTop - prev.yTop : 0
    if (
      prev &&
      !page.text.slice(prev.end, it.start).includes('\n') &&
      Math.abs(gap) <= Math.max(1.5, 0.35 * Math.min(prev.size, it.size)) &&
      it.x0 - prev.x1 <= COLUMN_GAP_FACTOR * Math.max(prev.size, it.size)
    ) {
      prev.items.push(it)
      prev.yTop = Math.max(prev.yTop, it.yTop)
      prev.yBottom = Math.min(prev.yBottom, it.yBottom)
      prev.x1 = Math.max(prev.x1, it.x1)
      prev.end = it.end
      continue
    }
    lines.push({
      items: [it],
      yTop: it.yTop,
      yBottom: it.yBottom,
      size: it.size,
      x0: it.x0,
      x1: it.x1,
      start: it.start,
      end: it.end,
    })
  }
  return lines
}

/** Merge same-baseline lines' items into x-contiguous runs → one quad per run.
 *  8-number groups [x1,yTop,x2,yTop,x1,yBottom,x2,yBottom], y-up, the exact
 *  shape a MarkupInput expects. */
function lineQuads(line: LineGroup): number[][] {
  const runs: { x0: number; x1: number }[] = []
  const sorted = line.items.slice().sort((a, b) => a.x0 - b.x0)
  for (const it of sorted) {
    const last = runs[runs.length - 1]
    if (last && it.x0 - last.x1 <= 0.6 * line.size) last.x1 = Math.max(last.x1, it.x1)
    else runs.push({ x0: it.x0, x1: it.x1 })
  }
  return runs.map(
    (r) => [r.x0, line.yTop, r.x1, line.yTop, r.x0, line.yBottom, r.x1, line.yBottom] as number[],
  )
}

/** A page's median glyph size: the reference the heading heuristic measures
 *  against, so a document in 12pt body text reads a 16pt run as a heading. */
function medianSize(lines: LineGroup[]): number {
  const sizes = lines.map((l) => l.size).sort((a, b) => a - b)
  return sizes.length > 0 ? sizes[Math.floor(sizes.length / 2)] : 0
}

/** Classify a run of lines into blocks. A break opens when the text between
 *  the runs carries a blank line, or the geometry jumps (gap, indent, size). */
function clusterBlocks(page: PdfPageTextInput, lines: LineGroup[]): PdfParsedBlock[] {
  const median = medianSize(lines)
  const blocks: PdfParsedBlock[] = []
  let cur: { lines: LineGroup[]; start: number; end: number } | null = null

  const flush = () => {
    if (!cur || cur.lines.length === 0) return
    const text = page.text.slice(cur.start, cur.end)
    if (text.trim() === '') {
      cur = null
      return
    }
    const first = cur.lines[0]!
    const size = median > 0 ? first.size : 0
    const kind: PdfParsedBlock['kind'] =
      median > 0 && size >= HEADING_SIZE_FACTOR * median && text.length <= HEADING_MAX_CHARS
        ? 'heading'
        : 'paragraph'
    const quads = cur.lines.flatMap(lineQuads)
    blocks.push({ kind, text, range: [cur.start, cur.end], quads })
    cur = null
  }

  for (const line of lines) {
    if (cur) {
      const prev = cur.lines[cur.lines.length - 1]!
      const between = page.text.slice(prev.end, line.start)
      // a line break lands as a single '\n' between ANY two extracted lines;
      // a blank line is two of them, and only that splits a paragraph here
      const blankLine = between.includes('\n\n')
      const gap = prev.yBottom - line.yTop
      const ref = Math.max(prev.size, line.size)
      const indentJump = Math.abs(line.x0 - prev.x0) > PARAGRAPH_INDENT_FACTOR * ref
      const sizeJump = Math.abs(line.size - prev.size) > PARAGRAPH_SIZE_DELTA * ref
      if (!blankLine && gap < PARAGRAPH_GAP_FACTOR * ref && !indentJump && !sizeJump) {
        cur.lines.push(line)
        cur.end = Math.max(cur.end, line.end)
        continue
      }
      flush()
    }
    cur = { lines: [line], start: line.start, end: line.end }
  }
  flush()
  return blocks
}

/** Cluster one page's text layer into reading-ordered blocks. */
export function parsePageLocal(page: PdfPageTextInput): PdfParsedPage {
  const nonWs = page.text.replace(/\s/g, '').length
  const lines = groupLines(page)
  const blocks = lines.length > 0 ? clusterBlocks(page, lines) : []
  return {
    page: page.page,
    widthPt: page.widthPt ?? 0,
    heightPt: page.heightPt ?? 0,
    hasTextLayer: nonWs >= MIN_MEANINGFUL_CHARS && blocks.length > 0,
    text: page.text,
    blocks,
  }
}

/** The whole document, page order preserved. */
export function parsePagesLocal(pages: PdfPageTextInput[]): PdfParsedDoc {
  return { pages: pages.map(parsePageLocal) }
}

/**
 * Quads covering `text[a, b)` of a block's range on a page: the items whose
 * characters intersect the span contribute a proportional x-clip of their box
 * (characters are not uniformly spaced, but a per-item linear clip keeps a
 * highlight within its own glyph run instead of spilling a line-wide). Runs of
 * adjacent clipped boxes merge into one quad per contiguous stretch.
 */
export function quadsForRange(
  page: PdfPageTextInput,
  range: [number, number],
  a: number,
  b: number,
): number[][] {
  const from = range[0] + a
  const to = range[0] + b
  if (!(to > from)) return []
  const hit: { x0: number; x1: number; yTop: number; yBottom: number }[] = []
  for (const it of page.items) {
    if (it.end <= from || it.start >= to || it.size <= 0) continue
    const n = it.end - it.start
    const f0 = Math.max(0, (from - it.start) / n)
    const f1 = Math.min(1, (to - it.start) / n)
    if (f1 <= f0) continue
    const x0 = it.x0 + (it.x1 - it.x0) * f0
    const x1 = it.x0 + (it.x1 - it.x0) * f1
    if (x1 <= x0) continue
    const last = hit[hit.length - 1]
    if (last && Math.abs(last.yTop - it.yTop) < 1.5 && x0 - last.x1 <= 0.6 * it.size) {
      last.x1 = Math.max(last.x1, x1)
      last.yTop = Math.max(last.yTop, it.yTop)
      last.yBottom = Math.min(last.yBottom, it.yBottom)
      continue
    }
    hit.push({ x0, x1, yTop: it.yTop, yBottom: it.yBottom })
  }
  return hit.map((h) => [h.x0, h.yTop, h.x1, h.yTop, h.x0, h.yBottom, h.x1, h.yBottom] as number[])
}
