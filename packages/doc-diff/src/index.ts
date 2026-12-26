/**
 * Text extraction and diff for GenOffice document version history.
 *
 * Turns any tracked document's bytes into comparable text (via
 * `@genoffice/file-parse`, which already handles docx/pptx/xlsx/pdf/doc/ppt and
 * plain text), then produces a unified diff a version-history UI can render:
 * line-level hunks with added/removed/unchanged lines, plus word-level
 * highlighting inside changed lines. No external diff library — the LCS is the
 * same hand-rolled algorithm the repo already uses for PDF page comparison.
 */

import {
  docToText,
  docxToText,
  pdfToText,
  pptToText,
  pptxToText,
  xlsxToText,
} from '@genoffice/file-parse'

// ────────────────────────────────────────────────────────────
// Text extraction
// ────────────────────────────────────────────────────────────

/** The document formats we can extract comparable text from. */
export type DocFormat =
  'docx' | 'doc' | 'pptx' | 'ppt' | 'xlsx' | 'pdf' | 'md' | 'html' | 'whiteboard' | 'text'

/**
 * Infer the format from a file path's extension. Unknown extensions fall back
 * to `text` so a plain-text file still diffs sensibly.
 */
export function formatFromPath(filePath: string): DocFormat {
  const ext = filePath.slice(filePath.lastIndexOf('.') + 1).toLowerCase()
  switch (ext) {
    case 'docx':
    case 'docm':
      return 'docx'
    case 'doc':
      return 'doc'
    case 'pptx':
    case 'pptm':
      return 'pptx'
    case 'ppt':
      return 'ppt'
    case 'xlsx':
    case 'xlsm':
    case 'xls':
      return 'xlsx'
    case 'pdf':
      return 'pdf'
    case 'md':
    case 'markdown':
      return 'md'
    case 'html':
    case 'htm':
      return 'html'
    case 'whiteboard':
      return 'whiteboard'
    default:
      return 'text'
  }
}

/**
 * Extract comparable text from document bytes. Returns `null` when the format
 * is not extractable or extraction fails, so callers can fall back to a
 * binary-diff message instead of throwing.
 */
export async function extractText(bytes: Uint8Array, format: DocFormat): Promise<string | null> {
  try {
    switch (format) {
      case 'docx':
        return await docxToText(bytes)
      case 'doc':
        return await docToText(bytes)
      case 'pptx':
        return await pptxToText(bytes)
      case 'ppt':
        return await pptToText(bytes)
      case 'xlsx':
        return await xlsxToText(bytes)
      case 'pdf':
        return await pdfToText(bytes)
      case 'md':
      case 'html':
      case 'whiteboard':
      case 'text':
        // Plain text: decode UTF-8, strip a BOM if present.
        return new TextDecoder('utf-8', { fatal: false }).decode(bytes).replace(/^\uFEFF/, '')
    }
  } catch {
    return null
  }
}

// ────────────────────────────────────────────────────────────
// Line-level unified diff
// ────────────────────────────────────────────────────────────

/** A single line in a diff hunk. */
export interface DiffLine {
  /** 'same' = unchanged, 'add' = only in the new version, 'del' = only in the old */
  kind: 'same' | 'add' | 'del'
  /** the line's text (without the leading marker) */
  text: string
  /** 1-based line number in the old version, or null for added lines */
  oldLine: number | null
  /** 1-based line number in the new version, or null for deleted lines */
  newLine: number | null
  /** word-level segments for changed lines (null for unchanged) */
  words?: DiffWord[]
}

/** A word-level segment within a changed line. */
export interface DiffWord {
  /** 'same' = unchanged, 'add' = only in new, 'del' = only in old */
  kind: 'same' | 'add' | 'del'
  text: string
}

/** A hunk: a run of context lines around a cluster of changes. */
export interface DiffHunk {
  oldStart: number
  oldLines: number
  newStart: number
  newLines: number
  lines: DiffLine[]
}

/** The full diff of two texts. */
export interface TextDiff {
  /** true when the two texts are identical */
  equal: boolean
  /** hunks with surrounding context; empty when equal */
  hunks: DiffHunk[]
  /** total added lines */
  addedCount: number
  /** total removed lines */
  removedCount: number
  /** true when the inputs were too large to diff line-by-line */
  truncated?: boolean
  /** set by callers that also compared the raw content: true when the bytes
   *  differ even though the extracted text is identical (formatting/images/
   *  metadata edits) */
  contentChanged?: boolean
}

/** Lines of context shown around each change cluster in a hunk. */
const CONTEXT_LINES = 3
/** Past this many changed-middle lines per side, skip the line diff and report
 *  wholesale change (the LCS table is quadratic: 2k × 2k ≈ 16 MB, bounded so
 *  the versions poll can never spike memory on hostile/large documents). */
const MAX_DIFF_LINES = 2000

/** Split text into lines, keeping trailing empty lines out. */
function splitLines(text: string): string[] {
  const lines = text.split('\n')
  // A trailing newline produces a final empty string that is not a real line.
  if (lines.length > 0 && lines[lines.length - 1] === '') lines.pop()
  return lines
}

interface Keep {
  text: string
  aIndex: number
  bIndex: number
}

/** Longest common subsequence as kept-line triplets, monotonic in both sides. */
function lcs(a: string[], b: string[]): Keep[] {
  const rows = a.length
  const cols = b.length
  const width = cols + 1
  const table = new Int32Array((rows + 1) * width)
  for (let i = rows - 1; i >= 0; i--) {
    for (let j = cols - 1; j >= 0; j--) {
      table[i * width + j] =
        a[i] === b[j]
          ? table[(i + 1) * width + j + 1]! + 1
          : Math.max(table[(i + 1) * width + j]!, table[i * width + j + 1]!)
    }
  }
  const out: Keep[] = []
  let i = 0
  let j = 0
  while (i < rows && j < cols) {
    if (a[i] === b[j]) {
      out.push({ text: a[i]!, aIndex: i, bIndex: j })
      i++
      j++
    } else if (table[(i + 1) * width + j]! >= table[i * width + j + 1]!) {
      i++
    } else {
      j++
    }
  }
  return out
}

/** Word-level diff of two strings: split on whitespace boundaries, LCS the tokens. */
function diffWords(oldLine: string, newLine: string): DiffWord[] {
  // Tokenize keeping whitespace attached to the preceding word so reassembly
  // is exact: "hello world" -> ["hello ", "world"].
  const tokenize = (s: string): string[] => s.match(/\S+\s*|\s+/g) ?? []
  const a = tokenize(oldLine)
  const b = tokenize(newLine)
  const kept = lcs(a, b)
  const out: DiffWord[] = []
  let ai = 0
  let bi = 0
  const push = (kind: DiffWord['kind'], text: string) => {
    const last = out[out.length - 1]
    if (last && last.kind === kind) last.text += text
    else out.push({ kind, text })
  }
  for (const keep of kept) {
    while (ai < keep.aIndex) push('del', a[ai++]!)
    while (bi < keep.bIndex) push('add', b[bi++]!)
    push('same', a[ai++]!)
    bi++
  }
  while (ai < a.length) push('del', a[ai++]!)
  while (bi < b.length) push('add', b[bi++]!)
  return out
}

/** Pair up del/add runs inside a change cluster for word-level highlighting. */
function pairWords(lines: DiffLine[]): void {
  // Walk the lines; for each run of consecutive del/add, pair them up by index
  // and compute word diffs for the paired ones. Unpaired tails stay whole-line.
  let i = 0
  while (i < lines.length) {
    if (lines[i]!.kind === 'same') {
      i++
      continue
    }
    // collect the run of non-same lines
    const run: DiffLine[] = []
    while (i < lines.length && lines[i]!.kind !== 'same') run.push(lines[i++]!)
    const dels = run.filter((l) => l.kind === 'del')
    const adds = run.filter((l) => l.kind === 'add')
    const pairCount = Math.min(dels.length, adds.length)
    for (let k = 0; k < pairCount; k++) {
      dels[k]!.words = diffWords(dels[k]!.text, adds[k]!.text)
      adds[k]!.words = dels[k]!.words
    }
  }
}

/**
 * Compute a unified diff between two texts. Lines are compared exactly (no
 * whitespace normalization) so a version diff shows real changes; word-level
 * highlighting is added inside paired del/add runs.
 *
 * `ignoreTrailingNumbers` (every versions comparison passes it): TOC/index/
 * list lines carry a trailing page number, and the layout rewrites it after
 * any edit — the file's numbers stand until then. One keystroke would
 * otherwise surface as hundreds of "changed" lines that are only the
 * renumbering (measured: 1 character in a 156-page report → 211 of 212
 * changed lines were trailing-number-only). With the option, lines are
 * compared with their trailing digit run normalized, so that derivative noise
 * drops out; a real edit to a trailing number is minor by the same token and
 * stays hidden. The emitted lines keep their original text.
 */
export function diffTexts(
  oldText: string,
  newText: string,
  opts?: { ignoreTrailingNumbers?: boolean },
): TextDiff {
  const a = splitLines(oldText)
  const b = splitLines(newText)

  if (oldText === newText) {
    return { equal: true, hunks: [], addedCount: 0, removedCount: 0 }
  }

  const ignoreTrailing = opts?.ignoreTrailingNumbers === true
  const keyOf = (l: string): string => (ignoreTrailing ? l.replace(/\d+\s*$/, '#') : l)

  // Trim the identical head/tail before running the quadratic LCS: a typical
  // save edits a few lines in the middle of a long document, and diffing the
  // whole thing cost O(n²) time + memory on every versions poll.
  let prefix = 0
  while (prefix < a.length && prefix < b.length && keyOf(a[prefix]!) === keyOf(b[prefix]!)) prefix++
  let suffix = 0
  while (
    suffix < a.length - prefix &&
    suffix < b.length - prefix &&
    keyOf(a[a.length - 1 - suffix]!) === keyOf(b[b.length - 1 - suffix]!)
  ) {
    suffix++
  }
  const aMid = a.slice(prefix, a.length - suffix)
  const bMid = b.slice(prefix, b.length - suffix)

  // Size cap on the changed middle: past it report wholesale change instead
  // of burning quadratic time/memory.
  if (aMid.length > MAX_DIFF_LINES || bMid.length > MAX_DIFF_LINES) {
    return {
      equal: false,
      hunks: [],
      addedCount: b.length,
      removedCount: a.length,
      truncated: true,
    }
  }

  // The LCS runs on the normalized keys; every emitted line (same/del/add)
  // takes the original text, as before.
  const kept = lcs(aMid.map(keyOf), bMid.map(keyOf))

  // Build the raw line sequence with old/new line numbers.
  const raw: DiffLine[] = []
  for (let i = 0; i < prefix; i++) {
    raw.push({ kind: 'same', text: a[i]!, oldLine: i + 1, newLine: i + 1 })
  }
  let ai = 0
  let bi = 0
  for (const keep of kept) {
    while (ai < keep.aIndex) {
      raw.push({ kind: 'del', text: aMid[ai]!, oldLine: prefix + ai + 1, newLine: null })
      ai++
    }
    while (bi < keep.bIndex) {
      raw.push({ kind: 'add', text: bMid[bi]!, oldLine: null, newLine: prefix + bi + 1 })
      bi++
    }
    raw.push({
      kind: 'same',
      text: aMid[ai]!,
      oldLine: prefix + ai + 1,
      newLine: prefix + bi + 1,
    })
    ai++
    bi++
  }
  while (ai < aMid.length) {
    raw.push({ kind: 'del', text: aMid[ai]!, oldLine: prefix + ai + 1, newLine: null })
    ai++
  }
  while (bi < bMid.length) {
    raw.push({ kind: 'add', text: bMid[bi]!, oldLine: null, newLine: prefix + bi + 1 })
    bi++
  }
  for (let s = 0; s < suffix; s++) {
    const oi = a.length - suffix + s
    const ni = b.length - suffix + s
    raw.push({ kind: 'same', text: a[oi]!, oldLine: oi + 1, newLine: ni + 1 })
  }

  // Group into hunks: each change cluster plus CONTEXT_LINES of context on each side.
  const hunks: DiffHunk[] = []
  let addedCount = 0
  let removedCount = 0
  for (const line of raw) {
    if (line.kind === 'add') addedCount++
    if (line.kind === 'del') removedCount++
  }

  // Find change clusters (indices into raw where kind !== 'same').
  const changeIdx: number[] = []
  for (let i = 0; i < raw.length; i++) {
    if (raw[i]!.kind !== 'same') changeIdx.push(i)
  }
  if (changeIdx.length === 0) {
    return { equal: true, hunks: [], addedCount: 0, removedCount: 0 }
  }

  // Merge clusters that are within 2*CONTEXT_LINES of each other.
  const clusters: Array<[number, number]> = []
  let start = changeIdx[0]!
  let end = changeIdx[0]!
  for (let k = 1; k < changeIdx.length; k++) {
    const idx = changeIdx[k]!
    if (idx - end <= CONTEXT_LINES * 2) {
      end = idx
    } else {
      clusters.push([start, end])
      start = idx
      end = idx
    }
  }
  clusters.push([start, end])

  for (const [cStart, cEnd] of clusters) {
    const from = Math.max(0, cStart - CONTEXT_LINES)
    const to = Math.min(raw.length - 1, cEnd + CONTEXT_LINES)
    const lines = raw.slice(from, to + 1)
    pairWords(lines)
    // Count old/new line spans for the hunk header.
    let oldStart = 0
    let newStart = 0
    let oldLines = 0
    let newLines = 0
    for (const line of lines) {
      if (line.oldLine !== null && oldStart === 0) oldStart = line.oldLine
      if (line.newLine !== null && newStart === 0) newStart = line.newLine
      if (line.kind !== 'add') oldLines++
      if (line.kind !== 'del') newLines++
    }
    hunks.push({
      oldStart: oldStart || 1,
      oldLines,
      newStart: newStart || 1,
      newLines,
      lines,
    })
  }

  return { equal: false, hunks, addedCount, removedCount }
}

/** Render a diff as a unified-diff string (git-diff style) for copy/debug. */
export function formatUnifiedDiff(diff: TextDiff, oldLabel = 'old', newLabel = 'new'): string {
  if (diff.equal) return ''
  if (diff.truncated) {
    return `diff --git a/${oldLabel} b/${newLabel}\n(wholesale change: ${diff.removedCount} lines removed, ${diff.addedCount} added; too large for line diff)`
  }
  const out: string[] = [`--- a/${oldLabel}`, `+++ b/${newLabel}`]
  for (const hunk of diff.hunks) {
    out.push(`@@ -${hunk.oldStart},${hunk.oldLines} +${hunk.newStart},${hunk.newLines} @@`)
    for (const line of hunk.lines) {
      const marker = line.kind === 'add' ? '+' : line.kind === 'del' ? '-' : ' '
      out.push(marker + line.text)
    }
  }
  return out.join('\n')
}
