/** Text-box clustering over the per-page search-index items (PDF user space).
    Lines first (baseline bucketing, split at column gutters), then paragraphs
    (leading + x-overlap + font-size heuristics), then boxes: stacks of paragraphs
    on one left edge, whose paragraph starts become the box's breaks. Deliberately
    conservative: splitting a box in two is recoverable (line-level editing still
    works), merging across columns is not. */

import type { PageEntry } from './search'

export interface BlockLine {
  /** [x1, y1, x2, y2] in PDF user space (y-up) */
  rect: [number, number, number, number]
  text: string
  /** Baseline y */
  y: number
  fontSize: number
  /** Width-weighted dominant pdf.js font id — lets the drag ghost read like the page */
  font?: string
}

export interface TextBlock {
  rect: [number, number, number, number]
  /** Width-weighted dominant font size across the block's lines */
  fontSize: number
  /** Dominant baseline-to-baseline distance (fontSize × 1.2 for single-line blocks) */
  lineHeight: number
  /** How the block's lines are set against its extent. Justified text reads as
      'left' (a greedy re-wrap fills lines nearly full anyway); single-line blocks
      are 'left' — one line carries no alignment evidence. */
  align: 'left' | 'center' | 'right'
  lines: BlockLine[]
  /** Line indices that open a new paragraph inside the box (a hard break before
      them); line 0 always opens one and is not listed. Absent or empty = the box is
      one paragraph whose lines are soft wraps. */
  breaks?: number[]
}

/** A drawn rule, [x1, y1, x2, y2] in PDF user space (y-up) */
export type PageRule = readonly [number, number, number, number]

interface Frag {
  x: number
  y: number
  w: number
  h: number
  text: string
  font?: string
}

/** Left/right/center edge agreement tolerance, in font sizes */
const EDGE_TOL_EM = 0.6
/** Widest baseline gap between stacked paragraphs of one box, in font sizes of
    the larger line: 5 em still joins (50pt at 10pt, 67pt at 13.5pt), 5.2 em splits.
    The small allowance absorbs rounding in extracted baselines. */
const MAX_STACK_GAP_EM = 5.05
/** In a stack of hard lines, a line filling at least this share of the measure
    may still wrap onto the next */
const HARD_LINE_FILL = 0.8
/** Line widths within ± this (pt) of each other mark a table column */
const TABLE_WIDTH_TOL = 0.5
/** Widest first-line or hanging indent a left-set paragraph carries, in font sizes */
const MAX_INDENT_EM = 2.5

/** Bullet or enumerator opening a list item: `•`, `1.`, `(2)`, `3)`, `1、`, `（4）` */
const LIST_MARKER = /^(?:[•◦▪▫‣⁃●○■□◆◇►▶➢✓✔]|[(（]?\d{1,2}(?:[.)]\s|[）、]))/

const median = (nums: number[]): number => {
  const s = [...nums].sort((a, b) => a - b)
  return s[Math.floor(s.length / 2)]!
}

/** Lower median (even counts take the smaller middle value): the outlier re-split
    compares each lead against this baseline, and a single glued-on gap must not be
    able to raise it — with two leads the plain median IS the stray gap, which would
    make it approve itself. */
const lowMedian = (nums: number[]): number => {
  const s = [...nums].sort((a, b) => a - b)
  return s[Math.ceil(s.length / 2) - 1]!
}

/** Width-weighted dominant value, bucketed to 0.5 units so one oversized glyph
    (drop cap, inline math) doesn't skew the line/block font size */
const dominant = (pairs: [size: number, weight: number][]): number => {
  const byBucket = new Map<number, number>()
  for (const [size, weight] of pairs) {
    const b = Math.round(size * 2) / 2
    byBucket.set(b, (byBucket.get(b) ?? 0) + weight)
  }
  let best = pairs[0]![0]
  let bestW = -1
  for (const [b, w] of byBucket)
    if (w > bestW) {
      bestW = w
      best = b
    }
  return best
}

/** Estimated width of a line's first wrap-unit: CJK breaks after any character
    (one em, two with a kinsoku pull-down), Latin carries the whole word to the
    next line. 0.6 em per Latin char errs high on purpose so a ragged wrap
    before a wide word never reads as a paragraph end. */
function firstTokenWidth(text: string, fs: number): number {
  const t = text.trimStart()
  if (!t) return 0
  if (/^[\u2e80-\u9fff\uf900-\ufaff]/.test(t)) return fs * 2
  const token = /^\S+/.exec(t)![0]
  return token.length * fs * 0.6
}

const buildLine = (seg: Frag[]): BlockLine => {
  let text = ''
  let x1 = Infinity
  let y1 = Infinity
  let x2 = -Infinity
  let y2 = -Infinity
  let prev: Frag | null = null
  for (const f of seg) {
    if (prev && f.x - (prev.x + prev.w) > f.h * 0.15 && !/\s$/.test(text) && !/^\s/.test(f.text))
      text += ' '
    text += f.text
    prev = f
    x1 = Math.min(x1, f.x)
    // Item y is the baseline; drop the box bottom below it so descenders stay
    // inside the rect (hover hit-testing works on the last line's lower strip)
    y1 = Math.min(y1, f.y - f.h * 0.2)
    x2 = Math.max(x2, f.x + f.w)
    y2 = Math.max(y2, f.y + f.h)
  }
  const fontW = new Map<string, number>()
  for (const f of seg) if (f.font) fontW.set(f.font, (fontW.get(f.font) ?? 0) + f.w)
  let font: string | undefined
  let fontBest = 0
  for (const [name, w] of fontW)
    if (w > fontBest) {
      fontBest = w
      font = name
    }
  return {
    rect: [x1, y1, x2, y2],
    text,
    y: seg[0]!.y,
    fontSize: dominant(seg.map((f) => [f.h, f.w])),
    ...(font ? { font } : {}),
  }
}

interface Para {
  lines: BlockLine[]
  /** Baseline deltas between consecutive lines */
  leads: number[]
}

/** Overflow guard for paragraph reflow commits. PDF has no layout flow, so lines
    pushed past the block's bottom edge (`bottomPt`, same frame as `firstBaseline`)
    would be drawn straight over whatever sits below. True = the reflow extends
    below the block AND that space holds another block (or is unknown — `others`
    undefined fails closed); growth into empty space stays allowed. `selfRect` is
    the edited block's own entry in `others`, skipped when scanning. `baselines` are
    the reflow's per-line baselines when its paragraphs keep their own spacing
    (TextEditInput.lineBaselines); the last one is the reflow's bottom line. */
export function reflowOverflows(
  blk: { leftPt: number; firstBaseline: number; widthPt: number; bottomPt: number },
  lineCount: number,
  lineLeading: number,
  fontSizePt: number,
  others: { rect: [number, number, number, number] }[] | undefined,
  selfRect: [number, number, number, number],
  baselines?: readonly number[],
): boolean {
  const lastBaseline =
    baselines && baselines.length > 0
      ? baselines[baselines.length - 1]!
      : blk.firstBaseline - (lineCount - 1) * lineLeading
  // The block's own last baseline sits ~0.2 font sizes above the rect bottom
  // (buildLine); half that absorbs float noise without passing a real extra line
  if (lastBaseline >= blk.bottomPt - fontSizePt * 0.1) return false
  if (!others) return true
  const band = [
    blk.leftPt,
    lastBaseline - fontSizePt * 0.3,
    blk.leftPt + blk.widthPt,
    blk.bottomPt,
  ] as const
  return others.some((b) => {
    const r = b.rect
    if (
      r[0] === selfRect[0] &&
      r[1] === selfRect[1] &&
      r[2] === selfRect[2] &&
      r[3] === selfRect[3]
    )
      return false
    return (
      Math.min(r[2], band[2]) - Math.max(r[0], band[0]) > 1 &&
      Math.min(r[3], band[3]) - Math.max(r[1], band[1]) > 1
    )
  })
}

/** The page's text boxes. `rules` are the page's drawn rules: a horizontal rule
    between two lines keeps them in separate boxes. */
export function groupPageBlocks(entry: PageEntry, rules: readonly PageRule[] = []): TextBlock[] {
  const frags: Frag[] = []
  for (const it of entry.items) {
    if (it.rot || !(it.w > 0) || !(it.h > 0)) continue
    const text = entry.text.slice(it.start, it.end)
    if (!text.trim()) continue
    frags.push({ x: it.x, y: it.y, w: it.w, h: it.h, text, font: it.font })
  }
  if (frags.length === 0) return []

  // Baseline rows: top of page first (y-up), tolerance 0.3 × font size
  frags.sort((a, b) => b.y - a.y || a.x - b.x)
  const rows: Frag[][] = []
  for (const f of frags) {
    const row = rows[rows.length - 1]
    const anchor = row?.[0]
    if (row && anchor && Math.abs(f.y - anchor.y) <= Math.max(f.h, anchor.h) * 0.3) row.push(f)
    else rows.push([f])
  }

  // Split each row at horizontal gaps wider than ~a line-height (column gutters);
  // word gaps are far smaller — same threshold the DOM-side line grouping uses
  const lines: BlockLine[] = []
  for (const row of rows) {
    row.sort((a, b) => a.x - b.x)
    let seg: Frag[] = [row[0]!]
    for (let i = 1; i < row.length; i++) {
      const f = row[i]!
      const last = seg[seg.length - 1]!
      if (f.x - (last.x + last.w) > Math.max(f.h, last.h) * 1.2) {
        lines.push(buildLine(seg))
        seg = [f]
      } else seg.push(f)
    }
    lines.push(buildLine(seg))
  }

  // Paragraphs: attach each line (top→bottom) to the best-overlapping open
  // paragraph. Multiple paragraphs stay open at once so interleaved columns
  // (L, R, L, R in reading order) don't break each other's runs.
  lines.sort((a, b) => b.y - a.y || a.rect[0] - b.rect[0])
  const open: Para[] = []
  for (const ln of lines) {
    let best: Para | null = null
    let bestOv = 0
    for (const p of open) {
      const last = p.lines[p.lines.length - 1]!
      const gap = last.y - ln.y
      if (gap <= 0) continue
      const fs = Math.max(last.fontSize, ln.fontSize)
      if (Math.abs(last.fontSize - ln.fontSize) > fs * 0.1) continue
      // Bootstrap allows up to 2.5× the font size: designed CJK pages set body
      // leading around 2×, which the old 1.8× cutoff split into per-line blocks.
      // Over-merges this causes are undone by the outlier re-split below.
      const maxGap = p.leads.length ? median(p.leads) * 1.5 : fs * 2.5
      if (gap > maxGap) continue
      if (rules.length && ruleBetween(last, ln, rules)) continue
      let x1 = Infinity
      let x2 = -Infinity
      for (const l of p.lines) {
        x1 = Math.min(x1, l.rect[0])
        x2 = Math.max(x2, l.rect[2])
      }
      const ov = Math.min(x2, ln.rect[2]) - Math.max(x1, ln.rect[0])
      const narrow = Math.min(x2 - x1, ln.rect[2] - ln.rect[0])
      if (!(narrow > 0) || ov < narrow * 0.6) continue
      if (ov > bestOv) {
        bestOv = ov
        best = p
      }
    }
    if (best) {
      best.leads.push(best.lines[best.lines.length - 1]!.y - ln.y)
      best.lines.push(ln)
    } else open.push({ lines: [ln], leads: [] })
  }

  // Paragraphs inside each group, then boxes: stacks of paragraphs that share a
  // left edge, font size and column. Each box lists its paragraph starts as breaks.
  const paras = open.flatMap(splitParagraphs)
  // A table column is told apart before stacking: its lines are cells, boxes of
  // their own that neither join a stack nor take one (two columns of cells one
  // above the other must not merge into a box of mixed widths)
  const cells = new Set<Para>()
  const units = paras.flatMap((p) => {
    if (!isTableColumn([p])) return [p]
    return p.lines.map((l) => {
      const cell: Para = { lines: [l], leads: [] }
      cells.add(cell)
      return cell
    })
  })
  return stackParagraphs(units, lines, rules, cells).flatMap(splitTableColumn).map(toBlock)
}

const extent = (lines: BlockLine[]): [number, number, number, number] => {
  let x1 = Infinity
  let y1 = Infinity
  let x2 = -Infinity
  let y2 = -Infinity
  for (const l of lines) {
    x1 = Math.min(x1, l.rect[0])
    y1 = Math.min(y1, l.rect[1])
    x2 = Math.max(x2, l.rect[2])
    y2 = Math.max(y2, l.rect[3])
  }
  return [x1, y1, x2, y2]
}

const lineWidth = (l: BlockLine): number => l.rect[2] - l.rect[0]

const blockFontSize = (lines: BlockLine[]): number =>
  dominant(lines.map((l) => [l.fontSize, lineWidth(l)]))

/** Whether a drawn horizontal rule separates `upper` from the line below it: the
    rule is (near-)horizontal, sits in the space between the upper line's rect
    bottom and the lower line's rect top, and runs under both lines. An underline
    sits inside the upper line's descender strip and does not count. */
function ruleBetween(upper: BlockLine, lower: BlockLine, rules: readonly PageRule[]): boolean {
  for (const [ax, ay, bx, by] of rules) {
    const rx1 = Math.min(ax, bx)
    const rx2 = Math.max(ax, bx)
    if (Math.abs(by - ay) > Math.max(1, (rx2 - rx1) * 0.02)) continue
    const ry = (ay + by) / 2
    if (ry > upper.rect[1] || ry < lower.rect[3]) continue
    const under = (l: BlockLine) => Math.min(rx2, l.rect[2]) - Math.max(rx1, l.rect[0]) > 0
    if (under(upper) && under(lower)) return true
  }
  return false
}

/** One attachment group's paragraphs, top to bottom. A line opens a paragraph
    after a paragraph-final short line, when a wrap cannot explain it
    (startsNewParagraph), or at a leading jump. */
function splitParagraphs(p: Para): Para[] {
  const n = p.lines.length
  if (n < 2) return [p]
  let x1 = Infinity
  let x2 = -Infinity
  for (const l of p.lines) {
    x1 = Math.min(x1, l.rect[0])
    x2 = Math.max(x2, l.rect[2])
  }
  const fs = blockFontSize(p.lines)
  const leftSet = inferAlign(p.lines, x1, x2, fs) === 'left'

  // Paragraph-final short lines: adjacent paragraphs that share leading, font
  // size and x-extent (labeled footer paragraphs, stacked body paragraphs, list
  // items) are indistinguishable by leading alone. A real wrap leaves at most the
  // next line's first wrap-unit unfilled, so an internal line falling shorter
  // than that is a paragraph end, not a wrapped line. Left-set text only:
  // centered/right-set lines are ragged on the right by design. A line that a
  // wrap cannot explain starts a new paragraph too (startsNewParagraph).
  const wrapEnd = new Array<boolean>(n).fill(false)
  let start = 0
  for (let j = 1; j < n; j++) {
    const prev = p.lines[j - 1]!
    const ln = p.lines[j]!
    const shortfall = x2 - prev.rect[2]
    if (
      (leftSet && shortfall > firstTokenWidth(ln.text, ln.fontSize) + ln.fontSize * 1.5) ||
      startsNewParagraph(p.lines.slice(start, j), ln, fs, leftSet, x2)
    ) {
      wrapEnd[j] = true
      start = j
    }
  }

  // Leading jumps, judged inside each piece the pass above left: an internal gap
  // that is an outlier against the piece's own (lower-)median leading. The
  // generous bootstrap can glue a stray same-size line (a heading, a list row) to
  // the paragraph below, but real paragraphs keep a consistent leading, so a
  // boundary shows up as a jump. Two-line pieces have no consensus leading and
  // fall back to a font-size cap.
  const jump = new Array<boolean>(n).fill(false)
  start = 0
  for (let j = 1; j <= n; j++) {
    if (j < n && !wrapEnd[j]) continue
    const leads = p.leads.slice(start, j - 1)
    if (leads.length === 1) {
      // Designed leading tops out around 2× (CJK body text), so a lone gap beyond
      // that is the generous bootstrap gluing a stray line
      const size = Math.max(p.lines[start]!.fontSize, p.lines[start + 1]!.fontSize)
      if (leads[0]! > size * 2.1) jump[start + 1] = true
    } else if (leads.length > 1) {
      const med = lowMedian(leads)
      // Paragraph spacing of a third of the leading (6pt after 14pt lines) is a
      // boundary; baselines inside one paragraph drift far less
      for (let k = start + 1; k < j; k++) if (p.leads[k - 1]! > med * 1.25) jump[k] = true
    }
    start = j
  }

  // A run at one even leading where most lines end short is a stack of hard
  // lines (an address, a contact or signature block), not wrapped prose, which
  // leaves at most one short line per paragraph. Its other short lines end hard
  // too: the email under "Indonesia" in an address is one token as wide as the
  // block, so no wrap test can tell it from a wrapped long word. A line that runs
  // near the run's measure may still wrap on, as a list item does onto its
  // continuation line.
  start = 0
  for (let j = 1; j <= n; j++) {
    if (j < n && !jump[j]) continue
    let ends = 0
    for (let k = start + 1; k < j; k++) if (wrapEnd[k]) ends++
    if (ends * 2 > j - 1 - start) {
      let measure = 0
      for (let k = start; k < j; k++) measure = Math.max(measure, lineWidth(p.lines[k]!))
      for (let k = start + 1; k < j; k++)
        if (lineWidth(p.lines[k - 1]!) < measure * HARD_LINE_FILL) wrapEnd[k] = true
    }
    start = j
  }

  const parts: Para[] = []
  let cur: Para = { lines: [p.lines[0]!], leads: [] }
  for (let j = 1; j < n; j++) {
    if (wrapEnd[j] || jump[j]) {
      parts.push(cur)
      cur = { lines: [p.lines[j]!], leads: [] }
    } else {
      cur.leads.push(p.leads[j - 1]!)
      cur.lines.push(p.lines[j]!)
    }
  }
  parts.push(cur)
  return parts
}

interface Stack {
  paras: Para[]
  rect: [number, number, number, number]
  /** Left-set: only left-set paragraphs stack */
  left: boolean
  /** A table cell: stands alone */
  cell?: boolean
}

/** Stack paragraphs (top to bottom) into boxes. A paragraph joins the box above
    when its left edge matches the box's (ragged right edges do not matter), both
    are left-set, its first baseline is at most MAX_STACK_GAP_EM font sizes below
    the box's last, the font sizes agree, no drawn rule separates them, and the
    grown box would cover no other line — so a neighbouring column on the same
    baselines keeps its own box, and no box spans a heading or a column. */
function stackParagraphs(
  paras: Para[],
  lines: BlockLine[],
  rules: readonly PageRule[],
  cells: ReadonlySet<Para> = new Set(),
): Para[][] {
  const order = paras
    .map((p) => {
      const rect = extent(p.lines)
      const left = inferAlign(p.lines, rect[0], rect[2], blockFontSize(p.lines)) === 'left'
      return { p, rect, left }
    })
    .sort((a, b) => b.p.lines[0]!.y - a.p.lines[0]!.y || a.rect[0] - b.rect[0])
  const owner = new Map<BlockLine, Stack>()
  const stacks: Stack[] = []
  for (const { p, rect, left } of order) {
    const first = p.lines[0]!
    let best: Stack | null = null
    let bestGap = Infinity
    for (const s of stacks) {
      if (!left || !s.left || s.cell || cells.has(p)) continue
      const lastPara = s.paras[s.paras.length - 1]!
      const last = lastPara.lines[lastPara.lines.length - 1]!
      const gap = last.y - first.y
      const fs = Math.max(last.fontSize, first.fontSize)
      if (!(gap > 0) || gap > fs * MAX_STACK_GAP_EM || gap >= bestGap) continue
      // Mixed sizes stay apart: rebuilding a box redraws it at one font size, so
      // a heading merged into its body would come back at the body's size
      if (Math.abs(last.fontSize - first.fontSize) > fs * 0.1) continue
      if (Math.abs(s.rect[0] - rect[0]) > fs * EDGE_TOL_EM) continue
      if (rules.length && ruleBetween(last, first, rules)) continue
      const x1 = Math.min(s.rect[0], rect[0])
      const x2 = Math.max(s.rect[2], rect[2])
      const top = s.paras[0]!.lines[0]!.y
      const bottom = p.lines[p.lines.length - 1]!.y
      const covers = lines.some((l) => {
        const o = owner.get(l)
        if (o === s || p.lines.includes(l)) return false
        const tol = l.fontSize * 0.3
        return (
          l.y < top + tol &&
          l.y > bottom - tol &&
          Math.min(x2, l.rect[2]) - Math.max(x1, l.rect[0]) > 0
        )
      })
      if (covers) continue
      best = s
      bestGap = gap
    }
    if (best) {
      best.paras.push(p)
      best.rect = [
        Math.min(best.rect[0], rect[0]),
        Math.min(best.rect[1], rect[1]),
        Math.max(best.rect[2], rect[2]),
        Math.max(best.rect[3], rect[3]),
      ]
      for (const l of p.lines) owner.set(l, best)
    } else {
      const s: Stack = { paras: [p], rect, left, ...(cells.has(p) ? { cell: true } : {}) }
      stacks.push(s)
      for (const l of p.lines) owner.set(l, s)
    }
  }
  return stacks.map((s) => s.paras)
}

/** Narrower than this (in font sizes), equal-width lines read as table cells even
    when they could pass for wraps; prose wrapped to one width runs much wider */
const TABLE_CELL_MAX_EM = 12

/** A stack of two or more lines that all share one width is a table column, not
    text: each line becomes its own box. One differing width keeps the stack. A
    paragraph wrapped full to its measure (justified, CJK) also has equal widths:
    it stays one box unless its lines are cell-narrow or already read as separate
    paragraphs. */
function splitTableColumn(paras: Para[]): Para[][] {
  if (!isTableColumn(paras)) return [paras]
  return paras.flatMap((p) => p.lines).map((l) => [{ lines: [l], leads: [] }])
}

function isTableColumn(paras: Para[]): boolean {
  const lines = paras.flatMap((p) => p.lines)
  if (lines.length < 2) return false
  const widths = lines.map(lineWidth)
  if (Math.max(...widths) - Math.min(...widths) > TABLE_WIDTH_TOL * 2) return false
  const fs = Math.max(...lines.map((l) => l.fontSize))
  const wrapped = paras.length === 1
  return !(wrapped && widths[0]! >= fs * TABLE_CELL_MAX_EM)
}

function toBlock(paras: Para[]): TextBlock {
  const lines = paras.flatMap((p) => p.lines)
  const rect = extent(lines)
  const fontSize = blockFontSize(lines)
  const breaks: number[] = []
  let at = 0
  for (const p of paras) {
    if (at > 0) breaks.push(at)
    at += p.lines.length
  }
  // Dominant leading: the paragraphs' own line pitch; a box of one-line
  // paragraphs (an address) has only the pitch between them
  const inner = paras.flatMap((p) => p.leads)
  const all = lines.slice(1).map((l, i) => lines[i]!.y - l.y)
  const leads = inner.length ? inner : all
  return {
    rect,
    fontSize,
    lineHeight: leads.length ? median(leads) : fontSize * 1.2,
    // Paragraphs stack only on a shared left edge, so a box of several is left-set
    align: paras.length > 1 ? 'left' : inferAlign(lines, rect[0], rect[2], fontSize),
    lines,
    ...(breaks.length ? { breaks } : {}),
  }
}

/** Whether `ln` cannot be a wrapped continuation of the paragraph `lines` (top to
    bottom): it opens a list item, it follows a lone first line set in another font
    that also stops short of the block's right edge `x2` by more than `ln`'s first
    word (a same-size heading; a full first line in another font is a bold lead-in,
    or one face pdf.js gave two font ids), or, in left-set text, its left edge
    leaves the paragraph's body edge (the second line's: the first may be indented
    or hung). The first two do not depend on the alignment: wrapped list items
    justified to one right edge read as right-set. */
function startsNewParagraph(
  lines: BlockLine[],
  ln: BlockLine,
  fontSize: number,
  leftSet: boolean,
  x2: number,
): boolean {
  if (LIST_MARKER.test(ln.text.trimStart())) return true
  const first = lines[0]!
  const headingShortfall = x2 - first.rect[2] > firstTokenWidth(ln.text, ln.fontSize)
  if (lines.length === 1 && first.font && ln.font && first.font !== ln.font && headingShortfall) {
    return true
  }
  if (!leftSet) return false
  if (lines.length === 1) return Math.abs(ln.rect[0] - first.rect[0]) > fontSize * MAX_INDENT_EM
  return Math.abs(ln.rect[0] - lines[1]!.rect[0]) > fontSize * EDGE_TOL_EM
}

/** Which edge the lines agree on BEST. Left check skips the first line (indent);
    right check skips the last (a paragraph's short closing line); center uses
    every line. Similar-width centered/right lines share the left edge within the
    tolerance too, so passing the left check alone is not enough — the smallest
    deviation wins, with left taking ties (justified text agrees on every edge,
    and 'left' is the lossless default: reflow keeps x1 without lineXOffsets). */
function inferAlign(
  lines: BlockLine[],
  x1: number,
  x2: number,
  fontSize: number,
): 'left' | 'center' | 'right' {
  if (lines.length < 2) return 'left'
  const tol = fontSize * EDGE_TOL_EM
  const mid = (x1 + x2) / 2
  // Skipping leaves a two-line block with a single left/right witness whose edge
  // defines the block extent (deviation 0 by construction), so left would always
  // win — two-line blocks check every line and get an explicit indent carve-out
  const two = lines.length === 2
  const dev = (sel: (l: BlockLine) => number, skip: (i: number) => boolean) =>
    Math.max(...lines.map((l, i) => (!two && skip(i) ? 0 : Math.abs(sel(l)))))
  const leftDev = dev(
    (l) => l.rect[0] - x1,
    (i) => i === 0,
  )
  const rightDev = dev(
    (l) => x2 - l.rect[2],
    (i) => i === lines.length - 1,
  )
  const centerDev = dev(
    (l) => (l.rect[0] + l.rect[2]) / 2 - mid,
    () => false,
  )
  if (leftDev <= tol && leftDev <= centerDev && leftDev <= rightDev) return 'left'
  if (two && rightDev <= tol) {
    // A small left-edge shift with flush right edges is a first-line indent or a
    // hanging indent — a left-set paragraph either way, not right alignment
    const shift = Math.abs(lines[0]!.rect[0] - lines[1]!.rect[0])
    if (shift > tol && shift <= fontSize * MAX_INDENT_EM) return 'left'
  }
  if (centerDev <= tol && centerDev <= rightDev) return 'center'
  if (!two) {
    // Hanging indent: first line flush at the block edge, every body line flush at
    // one small common inset. The skip-first left check reads the inset as leftDev
    // and flush right edges would then win as 'right'. Runs after the center check:
    // a geometry that centering fully explains stays centered (a longest-first
    // centered block with similar-width followers is indistinguishable otherwise).
    const rest = lines.slice(1)
    const restX1 = Math.min(...rest.map((l) => l.rect[0]))
    const restDev = Math.max(...rest.map((l) => l.rect[0] - restX1))
    const inset = restX1 - x1
    if (
      lines[0]!.rect[0] - x1 <= tol &&
      restDev <= tol &&
      inset > tol &&
      inset <= fontSize * MAX_INDENT_EM
    ) {
      return 'left'
    }
  }
  if (rightDev <= tol) return 'right'
  return 'left'
}
