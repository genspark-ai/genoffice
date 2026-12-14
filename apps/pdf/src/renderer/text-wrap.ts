/** Greedy line breaking for paragraph (block) text edits: Latin breaks at word
    boundaries, CJK after any character, with basic kinsoku (no closing punctuation
    at a line start, no opening bracket at a line end). Measurement goes through
    canvas measureText in the same CSS family the editor previews with — renderer
    metrics are the project's source of truth for text width (hb wasm mismeasures
    AAT faces). */

import { foldRadicals } from '../shared/radicals'

const CJK = /[⺀-〿぀-ヿㇰ-ㇿ㐀-䶿一-鿿豈-﫿＀-￯가-힯]/

/** Must not start a line: closing brackets/quotes, CJK and Latin sentence punctuation */
const NO_LINE_START = new Set('，。、；：！？）】」』〉》〕…‥·—～ヽヾゝゞ々ー%％℃,.;:!?)]}"\'’”°')
/** Must not end a line: opening brackets/quotes */
const NO_LINE_END = new Set('（【「『〈《〔([{“‘')

/** Latin marks that close or follow a word; an opening bracket is not one */
const isLatinPunct = (ch: string): boolean =>
  NO_LINE_START.has(ch) && (ch.charCodeAt(0) < 0x2000 || '\u2019\u201d'.includes(ch))

/** Breakable units: whitespace runs, single CJK chars, Latin words. Latin punctuation
    inside or after a word stays in it ("3.14", "don't", "world."), so a break never
    splits a word at its punctuation */
function tokenize(text: string): string[] {
  const units: string[] = []
  let word = ''
  const flush = () => {
    if (word) units.push(word)
    word = ''
  }
  for (const ch of text) {
    if (/\s/.test(ch)) {
      flush()
      if (units.length > 0 && units[units.length - 1] === ' ') continue
      units.push(' ')
    } else if (isLatinPunct(ch) && (word || opensWord(ch, units))) {
      word += ch
    } else if (CJK.test(ch) || NO_LINE_START.has(ch) || NO_LINE_END.has(ch)) {
      flush()
      units.push(ch)
    } else {
      word += ch
    }
  }
  flush()
  return units
}

/** A straight quote after a space or at the very start opens the word that follows */
const opensWord = (ch: string, units: string[]): boolean =>
  (ch === '"' || ch === "'") && (units.length === 0 || units[units.length - 1] === ' ')

/** Where the last unit of a line starts: one CJK character, or the whole Latin word */
function lastUnitStart(line: string): number {
  const chars = Array.from(line)
  let i = chars.length - 1
  if (i >= 0 && !CJK.test(chars[i]!)) {
    while (i > 0 && !/\s/.test(chars[i - 1]!) && !CJK.test(chars[i - 1]!)) i--
  }
  return chars.slice(0, Math.max(i, 0)).join('').length
}

let ctx: CanvasRenderingContext2D | null = null
const widthCache = new Map<string, number>()

/** Text width in PDF pt for the given effective font size and CSS family;
    cssStyle is a CSS font-shorthand prefix like 'bold' / 'italic' / 'italic bold' */
export function measurePt(
  text: string,
  fontSizePt: number,
  cssFamily: string,
  cssStyle = '',
): number {
  if (!ctx) ctx = document.createElement('canvas').getContext('2d')
  if (!ctx) return text.length * fontSizePt * 0.5
  const font = `${cssStyle} 100px ${cssFamily}`.trim()
  if (ctx.font !== font) ctx.font = font
  let w = 0
  for (const ch of text) {
    const key = `${cssStyle}\u0000${cssFamily}\u0000${ch}`
    let cw = widthCache.get(key)
    if (cw === undefined) {
      cw = ctx.measureText(ch).width
      widthCache.set(key, cw)
    }
    w += cw
  }
  return (w / 100) * fontSizePt
}

/**
 * Wrap one paragraph (no '\n' inside) to the given width. Returns at least one line.
 * A unit longer than the whole width is hard-broken by character.
 */
export function wrapText(
  text: string,
  widthPt: number,
  fontSizePt: number,
  cssFamily: string,
  cssStyle = '',
): string[] {
  const w = (s: string) => measurePt(s, fontSizePt, cssFamily, cssStyle)
  const units = tokenize(text.trim())
  const lines: string[] = []
  let line = ''
  const push = () => {
    if (line.trim()) lines.push(line.trim())
    line = ''
  }
  for (let i = 0; i < units.length; i++) {
    let u = units[i]!
    if (u === ' ' && !line) continue
    if (line && w(line + u) > widthPt && u !== ' ') {
      if (NO_LINE_START.has(u)) {
        // Pull the last unit down with the punctuation instead of starting a line with it
        const at = lastUnitStart(line)
        const tail = line.slice(at)
        // A lone word has nothing to give up: the mark hangs at its end rather than
        // splitting the word or starting the next line
        if (line.slice(0, at).trim()) {
          line = line.slice(0, at)
          push()
          line = tail
        }
      } else {
        // Never leave an opening bracket dangling at the line end
        const last = line.trimEnd()
        if (last && NO_LINE_END.has(last[last.length - 1]!)) {
          line = last.slice(0, -1)
          push()
          line = last[last.length - 1]!
        } else push()
      }
    }
    // Hard-break a single unit wider than the block (URLs, very narrow blocks), by code point
    let chars = Array.from(u)
    while (w(u) > widthPt && chars.length > 1) {
      let k = 1
      while (k < chars.length && w(line + chars.slice(0, k + 1).join('')) <= widthPt) k++
      line += chars.slice(0, k).join('')
      push()
      chars = chars.slice(k)
      u = chars.join('')
    }
    line += u
  }
  push()
  return lines.length > 0 ? lines : ['']
}

/** pdf.js sometimes extracts CJK through a font cmap that yields radical-block
    codepoints (U+2E80-2FDF, e.g. U+2F83 for U+81EA, U+2EE6 for U+9E1F) where the page
    really draws unified ideographs — and PDFium extracts those. Fold each radical to
    its unified equivalent (visually identical) so block drafts edit and write back
    real ideographs: retained radical variants between two folded edits would
    otherwise reach the rebuild font as undrawable characters. NFKC alone is not
    enough — the Radicals Supplement (U+2E80-2EFF) has no decompositions — so this
    goes through the shared RADICAL_EQUIV table first. */
export function unifyRadicals(s: string): string {
  // Gate covers everything foldRadicals maps (radical blocks AND CJK Strokes
  // U+31C0-31E3) — the engine folds strokes too, so both sides must agree
  return /[\u2e80-\u2fdf\u31c0-\u31e3]/.test(s)
    ? foldRadicals(s).replace(/[\u2e80-\u2fdf]/g, (ch) => ch.normalize('NFKC'))
    : s
}

/** Non-whitespace code units of `s` (radical-folded) with their original indices —
    splice matching must ignore synthesized/joined spaces and radical variants.
    Folds are pushed unit by unit (an astral fold becomes two surrogate entries
    sharing one original index), so an unfolded needle aligns with an
    already-folded haystack that carries the surrogates as separate units. */
function nonSpaceMap(s: string): { chars: string[]; idx: number[] } {
  const chars: string[] = []
  const idx: number[] = []
  for (let i = 0; i < s.length; i++) {
    if (/\s/.test(s[i]!)) continue
    const folded = unifyRadicals(s[i]!)
    for (let k = 0; k < folded.length; k++) {
      chars.push(folded[k]!)
      idx.push(i)
    }
  }
  return { chars, idx }
}

const indexOfSub = (hay: string[], needle: string[], from: number): number => {
  if (needle.length === 0) return -1
  outer: for (let i = Math.max(0, from); i + needle.length <= hay.length; i++) {
    for (let j = 0; j < needle.length; j++) if (hay[i + j] !== needle[j]) continue outer
    return i
  }
  return -1
}

/** Fold pending line edits into a block's joined paragraph text: each edit's
    oldText is located whitespace-insensitively (line joins differ in synthesized
    spaces) and replaced by its newText as committed. `hint` is the edit's rough
    non-space offset within the block (from the edited line's position), used to
    prefer the right occurrence when a paragraph repeats itself. Returns null when
    any oldText cannot be found or two edits overlap — the caller then keeps the
    unfolded behavior. When `outRanges` is given, it receives the [start,end)
    range each edit's (radical-folded) newText occupies inside the returned
    string, in input-edit order — callers use this to carry the edits'
    selection styles onto the folded paragraph. */
export function spliceBlockText(
  blockText: string,
  edits: { oldText: string; newText: string; hint?: number }[],
  outRanges?: [number, number][],
): string | null {
  const hay = nonSpaceMap(blockText)
  const ranges: { start: number; end: number; newText: string; editIdx: number }[] = []
  for (const [editIdx, e] of edits.entries()) {
    const needle = nonSpaceMap(e.oldText).chars
    // From the hinted line start first; a crossing-span oldText that begins on the
    // previous line (or a stale hint) falls back to the first occurrence anywhere
    let at = indexOfSub(hay.chars, needle, e.hint ?? 0)
    if (at < 0) at = indexOfSub(hay.chars, needle, 0)
    if (at < 0) return null
    ranges.push({
      start: hay.idx[at]!,
      end: hay.idx[at + needle.length - 1]! + 1,
      newText: unifyRadicals(e.newText),
      editIdx,
    })
  }
  ranges.sort((a, b) => a.start - b.start)
  for (let i = 1; i < ranges.length; i++) {
    if (ranges[i]!.start < ranges[i - 1]!.end) return null
  }
  let out = ''
  let pos = 0
  for (const r of ranges) {
    out += blockText.slice(pos, r.start)
    if (outRanges) outRanges[r.editIdx] = [out.length, out.length + r.newText.length]
    out += r.newText
    pos = r.end
  }
  return out + blockText.slice(pos)
}

/** Map a [start,end) code-unit range of one visual line's raw text to the offsets of
    the same characters inside the block's joined paragraph text. Whitespace differs
    between the two (line joins synthesize/drop spaces, the DOM line synthesizes gap
    spaces), so alignment goes through the folded non-space sequences, like
    spliceBlockText. A range covering only whitespace collapses to a caret. null =
    the line cannot be located inside the block text. */
export function mapLineRangeToBlock(
  blockText: string,
  lineText: string,
  start: number,
  end: number,
): [number, number] | null {
  const hay = nonSpaceMap(blockText)
  const needle = nonSpaceMap(lineText)
  if (needle.chars.length === 0) return null
  const at = indexOfSub(hay.chars, needle.chars, 0)
  if (at < 0) return null
  // Non-space ranks of the line covered by [start,end)
  let k1 = 0
  while (k1 < needle.idx.length && needle.idx[k1]! < start) k1++
  let k2 = k1
  while (k2 < needle.idx.length && needle.idx[k2]! < end) k2++
  if (k1 >= k2) {
    const caret =
      k1 < needle.idx.length ? hay.idx[at + k1]! : hay.idx[at + needle.chars.length - 1]! + 1
    return [caret, caret]
  }
  return [hay.idx[at + k1]!, hay.idx[at + k2 - 1]! + 1]
}

/** Join a block's extracted lines back into one logical paragraph string: a space at
    Latin boundaries, nothing between CJK (their hard breaks carry no space) */
export function joinBlockLines(lines: string[]): string {
  let out = ''
  for (const line of lines) {
    const t = line.trim()
    if (!t) continue
    if (out) {
      const a = out[out.length - 1]!
      const b = t[0]!
      out += CJK.test(a) && CJK.test(b) ? '' : ' '
    }
    out += t
  }
  return unifyRadicals(out)
}

/** The box's lines grouped into its paragraphs: a new group opens at every index
    listed in `breaks` (line 0 always opens one). No breaks = one group. */
export function blockParagraphLines<T>(lines: readonly T[], breaks?: readonly number[]): T[][] {
  const at = new Set(breaks ?? [])
  const out: T[][] = []
  for (const [i, l] of lines.entries()) {
    if (i === 0 || at.has(i) || out.length === 0) out.push([l])
    else out[out.length - 1]!.push(l)
  }
  return out
}

/** A box's logical text: each paragraph's lines joined like joinBlockLines, the
    paragraphs joined by '\n' (the hard breaks the box keeps). A box without breaks
    reads exactly as joinBlockLines over all its lines. */
export function blockText(block: {
  lines: readonly { text: string }[]
  breaks?: readonly number[]
}): string {
  return blockParagraphLines(block.lines, block.breaks)
    .map((p) => joinBlockLines(p.map((l) => l.text)))
    .join('\n')
}

/** Baseline distance between consecutive paragraphs of a box: entry k-1 runs from
    paragraph k-1's last baseline down to paragraph k's first (PDF pt, positive
    downward). Empty for a one-paragraph box. */
export function blockParagraphGaps(block: {
  lines: readonly { y: number }[]
  breaks?: readonly number[]
}): number[] {
  const paras = blockParagraphLines(block.lines, block.breaks)
  const gaps: number[] = []
  for (let k = 1; k < paras.length; k++) {
    const prev = paras[k - 1]!
    gaps.push(prev[prev.length - 1]!.y - paras[k]![0]!.y)
  }
  return gaps
}

/**
 * Baselines (PDF y-up) of a reflowed box, one per wrapped line. `lineCounts[k]` is
 * the wrapped line count of the draft's paragraph k ('\n'-separated; 0 = empty, it
 * draws nothing and takes no room). The first drawn line sits on `firstBaseline`;
 * lines inside a paragraph step `lineLeading`; paragraph k opens `gaps[k-1]` below
 * the last line drawn before it, so a paragraph that grows pushes the ones below
 * it down by the lines it gained and one that shrinks pulls them up. Paragraphs
 * past the box's own (no gap known) step one lineLeading. `gaps` are in the
 * reflow's own scale (callers scale them with the font size, like lineLeading).
 */
export function paragraphBaselines(
  lineCounts: readonly number[],
  firstBaseline: number,
  lineLeading: number,
  gaps: readonly number[] = [],
): number[] {
  const out: number[] = []
  let prev: number | undefined
  for (const [k, n] of lineCounts.entries()) {
    if (n <= 0) continue
    const y0 = prev === undefined ? firstBaseline : prev - (gaps[k - 1] ?? lineLeading)
    for (let i = 0; i < n; i++) out.push(y0 - i * lineLeading)
    prev = out[out.length - 1]
  }
  return out
}

/** One drawn line of a box paragraph: its text, its x offset from the box's left
    edge and its drop below the paragraph's first baseline (PDF pt, positive
    downward; 0 for the first line) */
export interface BoxLine {
  text: string
  x: number
  dy: number
}

/** A paragraph of a box as the page draws it: its logical text (one paragraph of
    blockText) and its lines with their own breaks, indents and spacing */
export interface BoxParagraph {
  text: string
  lines: BoxLine[]
}

/** A box's paragraphs with each line's own text, x offset from the box's left edge
    and baseline drop inside its paragraph */
export function blockParagraphs(block: {
  rect: readonly number[]
  lines: readonly { text: string; y: number; rect: readonly number[] }[]
  breaks?: readonly number[]
}): BoxParagraph[] {
  return blockParagraphLines(block.lines, block.breaks).map((p) => ({
    text: joinBlockLines(p.map((l) => l.text)),
    lines: p.map((l) => ({
      text: joinBlockLines([l.text]),
      x: l.rect[0]! - block.rect[0]!,
      dy: p[0]!.y - l.y,
    })),
  }))
}

/** Each source paragraph's [first, end) range of committed lines, assigned by
    non-space character counts (a wrap only moves whitespace); an empty paragraph
    gets an empty range. undefined = the two texts do not line up. */
function commitParagraphRanges(
  source: string,
  lines: readonly string[],
): [number, number][] | undefined {
  const count = (s: string) => s.replace(/\s+/g, '').length
  const out: [number, number][] = []
  let li = 0
  for (const p of source.split('\n')) {
    let need = count(p)
    const first = li
    while (need > 0 && li < lines.length) need -= count(lines[li++]!)
    if (need !== 0) return undefined
    out.push([first, li])
  }
  if (li !== lines.length && lines.slice(li).some((l) => count(l) > 0)) return undefined
  return out
}

/** Paragraph gaps (see paragraphBaselines) recovered from a committed paragraph edit:
    its logical text (`source`, '\n' between paragraphs), the wrapped lines it
    committed (`newText`) and their baselines. Lines are assigned to paragraphs by
    their non-space character counts (a wrap only moves whitespace). undefined =
    the two texts do not line up, or there are no baselines to read. */
export function paragraphGapsFromCommit(
  source: string,
  newText: string,
  baselines: readonly number[] | undefined,
  lineLeading: number,
): number[] | undefined {
  if (!baselines || baselines.length === 0) return undefined
  const lines = newText.split('\n')
  if (lines.length !== baselines.length) return undefined
  const ranges = commitParagraphRanges(source, lines)
  if (!ranges) return undefined
  const gaps: number[] = []
  let prevLast: number | undefined
  for (const [k, [first, end]] of ranges.entries()) {
    if (end === first) {
      if (k > 0) gaps.push(lineLeading)
      continue
    }
    if (k > 0) gaps.push(prevLast === undefined ? lineLeading : prevLast - baselines[first]!)
    prevLast = baselines[end - 1]
  }
  return gaps
}

/** The paragraphs of a committed paragraph edit as it lays them out (see
    blockParagraphs): its source paragraphs, the committed lines of each with their
    x offsets and baseline drops. `dyScale` converts the drops (e.g. back to the
    original font size). undefined = the texts do not line up or there are no
    baselines. */
export function paragraphsFromCommit(
  source: string,
  newText: string,
  baselines: readonly number[] | undefined,
  xOffsets: readonly number[] | undefined,
  dyScale = 1,
): BoxParagraph[] | undefined {
  if (!baselines || baselines.length === 0) return undefined
  const lines = newText.split('\n')
  if (lines.length !== baselines.length) return undefined
  const ranges = commitParagraphRanges(source, lines)
  if (!ranges) return undefined
  const paras = source.split('\n')
  return ranges.map(([first, end], k) => ({
    text: paras[k]!,
    lines: lines.slice(first, end).map((text, j) => ({
      text,
      x: xOffsets?.[first + j] ?? 0,
      dy: (baselines[first]! - baselines[first + j]!) * dyScale,
    })),
  }))
}

const squashWs = (s: string) => s.replace(/\s+/g, '')
const normWs = (s: string) => s.replace(/\s+/g, ' ').trim()

/**
 * Which original paragraph each edited paragraph continues, by content: the
 * longest common subsequence of the whitespace-squashed texts anchors the
 * paragraphs that kept their text, and between two anchors the remaining new and
 * old paragraphs pair up in order as edits. A new paragraph left over is an
 * insertion (undefined); an old one left over was deleted.
 */
export function matchParagraphs(
  oldTexts: readonly string[],
  newTexts: readonly string[],
): (number | undefined)[] {
  const a = oldTexts.map(squashWs)
  const b = newTexts.map(squashWs)
  const n = a.length
  const m = b.length
  // lcs[i][j] = LCS length of a[i..] and b[j..]
  const lcs = Array.from({ length: n + 1 }, () => new Array<number>(m + 1).fill(0))
  for (let i = n - 1; i >= 0; i--)
    for (let j = m - 1; j >= 0; j--)
      lcs[i]![j] =
        a[i] === b[j] ? lcs[i + 1]![j + 1]! + 1 : Math.max(lcs[i + 1]![j]!, lcs[i]![j + 1]!)
  const anchors: [number, number][] = []
  for (let i = 0, j = 0; i < n && j < m;) {
    if (a[i] === b[j]) anchors.push([i++, j++])
    else if (lcs[i + 1]![j]! >= lcs[i]![j + 1]!) i++
    else j++
  }
  const out: (number | undefined)[] = new Array<number | undefined>(m).fill(undefined)
  let oi = 0
  let nj = 0
  for (const [ai, bj] of [...anchors, [n, m] as [number, number]]) {
    // Pair the unmatched stretch before this anchor in order
    for (let k = 0; nj + k < bj && oi + k < ai; k++) out[nj + k] = oi + k
    if (ai < n) out[bj] = ai
    oi = ai + 1
    nj = bj + 1
  }
  return out
}

/**
 * Lay out an edited box of several paragraphs. Each new paragraph is matched to the
 * original one it continues (`map`, new index -> original index; matchParagraphs
 * by default). A paragraph whose text is unchanged and whose original lines are
 * given (`base.lines`) comes back as it was drawn — its own line breaks, x offsets
 * and inter-line spacing; any other paragraph is wrapped by `wrap`, its lines
 * stepping `lineLeading` (x null: the caller aligns them). A mapped paragraph keeps
 * the gap that stood above it in the original box, an inserted one opens one
 * lineLeading below the line before it, and a deleted paragraph's space closes.
 * The first drawn line sits exactly on `firstBaseline`; empty paragraphs draw
 * nothing and take no room. `base.gaps` are in the layout's own scale (see
 * paragraphBaselines).
 */
export function layoutBoxParagraphs(
  paras: readonly string[],
  base: {
    texts: readonly string[]
    gaps: readonly number[]
    lines?: readonly (readonly BoxLine[])[]
  },
  wrap: (p: string) => string[],
  firstBaseline: number,
  lineLeading: number,
  map: readonly (number | undefined)[] = matchParagraphs(base.texts, paras),
): { lines: string[]; xs: (number | null)[]; baselines: number[] } {
  const lines: string[] = []
  const xs: (number | null)[] = []
  const baselines: number[] = []
  let prev: number | undefined
  for (const [k, p] of paras.entries()) {
    if (!p.trim()) continue
    const o = map[k]
    const kept =
      o !== undefined && base.lines?.[o]?.length && normWs(base.texts[o] ?? '') === normWs(p)
        ? base.lines[o]!
        : undefined
    const y0 =
      prev === undefined
        ? firstBaseline
        : prev - (o !== undefined && o > 0 ? (base.gaps[o - 1] ?? lineLeading) : lineLeading)
    if (kept) {
      for (const l of kept) {
        lines.push(l.text)
        xs.push(l.x)
        baselines.push(y0 - l.dy)
      }
    } else {
      for (const [i, l] of wrap(p).entries()) {
        lines.push(l)
        xs.push(null)
        baselines.push(y0 - i * lineLeading)
      }
    }
    prev = baselines[baselines.length - 1]
  }
  return { lines, xs, baselines }
}
