/**
 * The text path on the wasm core (packages/core-wasm/rust/src/pdf): the same
 * answers as the TypeScript in chars.ts / lines.ts / words.ts / spans.ts /
 * units.ts, computed in Rust. Chars cross as numbers (string fields interned
 * here); the answers name chars by index, and this file rebuilds the objects
 * the TypeScript would have made — the same char objects, the same shared
 * box objects, the same property order.
 *
 * What stays in TypeScript, always: input with right-to-left text or Arabic
 * presentation forms (normalizeArabicForms / bidi-js), combining-mark
 * clustering (cheap, and it mints the char objects downstream code keeps),
 * and any input the core declines (NaN numbers) or cannot take (a trap).
 * Small inputs stay in TypeScript too: below the thresholds below, copying
 * the chars across costs more than the work.
 */
import { pdfCoreReady, runPdfCore } from '../../../core-wasm/src/pdf'
import type { Rect } from '../geometry'
import type { Line, PdfChar, Span } from '../ir'
import type { UnicodeScript } from '../script'
import { clusterCombiningMarks, type RawLine } from './lines'
import { isBoldChar } from './spans'
import type { LineUnit } from './units'

/**
 * 'auto': wasm above the size thresholds; 'ts': never; 'wasm': whenever the
 * input qualifies, whatever its size (the differential tests use both ends)
 */
export type TextCoreMode = 'auto' | 'ts' | 'wasm'

let mode: TextCoreMode = 'auto'

/** test hook: pick the engine for the text path */
export function setTextCoreMode(next: TextCoreMode): void {
  mode = next
}

/** calls the core answered (tests check the core path really ran) */
export const textCoreStats = { answered: 0 }

/** fewest chars for which the core beats the TypeScript (measured in
 * Chromium; below them copying the chars across costs more than the work) */
const MIN_CHARS = { prepare: 32, lines: 16, units: 16 } as const
/** most chars the core takes: past ~200k one call's memory (records, answer)
 * runs to hundreds of MB, and growing a wasm memory that large costs more
 * than the Rust saves — the TypeScript is as fast there */
const MAX_CHARS = 100_000

/** a document with at least this many chars pays the module's one-time
 * compile (~8 ms in Chromium) back within its own analysis (~2 µs saved a
 * char); lighter documents use the core only once one has compiled it */
const COMPILE_MIN_CHARS = 5000

function useCore(kind: keyof typeof MIN_CHARS, n: number): boolean {
  if (mode === 'ts' || n === 0) return false
  if (mode === 'wasm') return pdfCoreReady(true)
  return n >= MIN_CHARS[kind] && n <= MAX_CHARS && pdfCoreReady(false)
}

/**
 * Called once a document's chars are extracted, before its analysis: a
 * text-heavy document compiles the core; a light one uses it only if an
 * earlier document did (identical answers either way).
 */
export function readyTextCore(totalChars: number): void {
  if (mode !== 'ts' && totalChars >= COMPILE_MIN_CHARS) pdfCoreReady(true)
}

function counted<T>(answer: T | null): T | null {
  if (answer !== null) textCoreStats.answered++
  return answer
}

// ── records (layouts mirror rust/src/pdf/text.rs and prepare.rs) ──

const TEXT_STRIDE = 23
const PREPARE_STRIDE = 11

const F_GENERATED = 1
const F_HYPHEN = 2
const F_TEXT = 4
const F_NOTEREF = 8
const F_BOLD = 16

const SCRIPTS: readonly UnicodeScript[] = [
  'common',
  'latin',
  'cjk',
  'hangul',
  'kana',
  'thai',
  'arabic',
  'hebrew',
]
const ARABIC = 6
const HEBREW = 7

const isArabicPresentationForm = (code: number): boolean =>
  (code >= 0xfb50 && code <= 0xfdff) || (code >= 0xfe70 && code <= 0xfeff)

/** undefined / false / true; anything else is not a record field */
function tri(v: boolean | undefined): number {
  return v === undefined ? 0 : v === false ? 1 : v === true ? 2 : -1
}

class Interner {
  private readonly ids = new Map<unknown, number>()
  id(v: unknown): number {
    let id = this.ids.get(v)
    if (id === undefined) this.ids.set(v, (id = this.ids.size + 1))
    return id
  }
}

/** a text-path call's chars, as records; script ids beyond the fixed table
 * are this call's own */
class TextRecords {
  readonly scripts: unknown[] = [...SCRIPTS]
  private readonly scriptIds = new Map<unknown, number>(SCRIPTS.map((s, i) => [s, i]))
  readonly bold: Uint8Array

  constructor(readonly chars: readonly PdfChar[]) {
    this.bold = new Uint8Array(chars.length)
  }

  /** false when the chars must stay in TypeScript (RTL, odd field values) */
  fill(out: Float64Array): boolean {
    const families = new Interner()
    const colors = new Interner()
    const highlights = new Interner()
    const hrefs = new Interner()
    const boldFamily = new Map<unknown, boolean>()
    const chars = this.chars
    for (let i = 0; i < chars.length; i++) {
      const c = chars[i]!
      let script = this.scriptIds.get(c.script)
      if (script === undefined) {
        script = this.scripts.length
        this.scripts.push(c.script)
        this.scriptIds.set(c.script, script)
      }
      if (script === ARABIC || script === HEBREW || isArabicPresentationForm(c.code)) return false
      const italic = tri(c.italic)
      const invisible = tri(c.invisible)
      const underline = tri(c.underline)
      const strike = tri(c.strike)
      if (italic < 0 || invisible < 0 || underline < 0 || strike < 0) return false
      let familyBold = boldFamily.get(c.fontFamily)
      if (familyBold === undefined) {
        familyBold = isBoldChar({ fontWeight: 0, fontFamily: c.fontFamily } as PdfChar)
        boldFamily.set(c.fontFamily, familyBold)
      }
      const bold = c.fontWeight >= 600 || familyBold
      this.bold[i] = bold ? 1 : 0
      const o = i * TEXT_STRIDE
      const b = c.box
      const l = c.looseBox
      out[o] = b.x0
      out[o + 1] = b.y0
      out[o + 2] = b.x1
      out[o + 3] = b.y1
      out[o + 4] = l.x0
      out[o + 5] = l.y0
      out[o + 6] = l.x1
      out[o + 7] = l.y1
      out[o + 8] = c.originX
      out[o + 9] = c.originY
      out[o + 10] = c.fontSize
      out[o + 11] = c.hscale ?? 1
      out[o + 12] = c.code
      out[o + 13] =
        (c.isGenerated ? F_GENERATED : 0) |
        (c.isHyphen ? F_HYPHEN : 0) |
        (c.text.length > 0 ? F_TEXT : 0) |
        (c.noteRef !== undefined ? F_NOTEREF : 0) |
        (bold ? F_BOLD : 0)
      out[o + 14] = script
      out[o + 15] = families.id(c.fontFamily)
      out[o + 16] = colors.id(c.color)
      out[o + 17] = c.highlight === undefined ? 0 : highlights.id(c.highlight)
      out[o + 18] = c.href === undefined ? 0 : hrefs.id(c.href)
      out[o + 19] = italic
      out[o + 20] = invisible
      out[o + 21] = underline
      out[o + 22] = strike
    }
    return true
  }
}

/** a box from the answer: a char's own box object, or a new rect */
function boxAt(a: Float64Array, p: number, chars: readonly PdfChar[]): Rect {
  const shared = a[p]!
  if (shared >= 0) return chars[shared]!.box
  return { x0: a[p + 1]!, y0: a[p + 2]!, x1: a[p + 3]!, y1: a[p + 4]! }
}

const dirOfScript = (script: unknown): 'rtl' | 'ltr' =>
  script === 'arabic' || script === 'hebrew' ? 'rtl' : 'ltr'

/** the noteRef span buildSpans makes for a footnote anchor char */
function noteSpan(c: PdfChar, bold: boolean): Span {
  return {
    text: c.text,
    box: c.box,
    fontSize: c.fontSize,
    fontFamily: c.fontFamily,
    bold,
    italic: c.italic,
    color: c.color,
    dir: dirOfScript(c.script),
    script: c.script,
    noteRef: c.noteRef,
  }
}

/**
 * `analyzeChars` on the core; null when the chars stay in TypeScript.
 */
export function analyzeCharsCore(input: readonly PdfChar[]): Line[] | null {
  if (!useCore('lines', input.length)) return null
  // no RTL / presentation forms (checked while filling): normalizeArabicForms
  // would hand back these very objects
  const chars = clusterCombiningMarks(input)
  const records = new TextRecords(chars)
  return counted(
    runPdfCore(
      'pdf_lines',
      chars.length * TEXT_STRIDE,
      chars.length,
      // presentation forms fold away in clustering's input only: check it too
      (out) => !input.some((c) => isArabicPresentationForm(c.code)) && records.fill(out),
      (a) => {
        const lines: Line[] = []
        let p = 0
        const nLines = a[p++]!
        for (let li = 0; li < nLines; li++) {
          const box = boxAt(a, p, chars)
          p += 5
          const baseline = a[p++]!
          const endsWithHyphen = a[p++] === 1
          const nSpans = a[p++]!
          const spans: Span[] = []
          for (let si = 0; si < nSpans; si++) {
            if (a[p++] === 1) {
              const at = a[p++]!
              spans.push(noteSpan(chars[at]!, records.bold[at] === 1))
              continue
            }
            const at = a[p++]!
            const anchor = chars[at]!
            const spanBox: Rect = { x0: a[p]!, y0: a[p + 1]!, x1: a[p + 2]!, y1: a[p + 3]! }
            p += 4
            const script = records.scripts[a[p++]!] as UnicodeScript
            const charScale = a[p++]!
            const charSpacing = a[p++]!
            const nTokens = a[p++]!
            let text = ''
            for (let t = 0; t < nTokens; t++) {
              const token = a[p++]!
              text += token < 0 ? ' ' : chars[token]!.text
            }
            const span: Span = {
              text,
              box: spanBox,
              fontSize: anchor.fontSize,
              fontFamily: anchor.fontFamily,
              bold: records.bold[at] === 1,
              italic: anchor.italic,
              color: anchor.color,
              dir: dirOfScript(script),
              script,
            }
            if (anchor.highlight) span.highlight = anchor.highlight
            if (anchor.underline) span.underline = true
            if (anchor.strike) span.strike = true
            if (anchor.invisible) span.invisible = true
            if (anchor.href !== undefined) span.href = anchor.href
            if (!Number.isNaN(charScale)) span.charScale = charScale
            if (!Number.isNaN(charSpacing)) span.charSpacingPt = charSpacing
            spans.push(span)
          }
          lines.push({ spans, box, baseline, endsWithHyphen })
        }
        return lines
      },
    ),
  )
}

/**
 * `splitIntoUnits(groupIntoLines(clusterCombiningMarks(normalizeArabicForms(chars))))`
 * on the core, with the raw lines; null when the chars stay in TypeScript.
 */
export function lineUnitsCore(
  input: readonly PdfChar[],
): { rawLines: RawLine[]; units: LineUnit[] } | null {
  if (!useCore('units', input.length)) return null
  const chars = clusterCombiningMarks(input)
  const records = new TextRecords(chars)
  return counted(
    runPdfCore(
      'pdf_units',
      chars.length * TEXT_STRIDE,
      chars.length,
      (out) => !input.some((c) => isArabicPresentationForm(c.code)) && records.fill(out),
      (a) => {
        let p = 0
        const pick = (): PdfChar[] => {
          const n = a[p++]!
          const out: PdfChar[] = new Array<PdfChar>(n)
          for (let k = 0; k < n; k++) out[k] = chars[a[p++]!]!
          return out
        }
        const rawLines: RawLine[] = []
        const nRaw = a[p++]!
        for (let li = 0; li < nRaw; li++) {
          const lineChars = pick()
          const box = boxAt(a, p, chars)
          p += 5
          const baseline = a[p++]!
          const endsWithHyphen = a[p++] === 1
          rawLines.push({ chars: lineChars, baseline, box, endsWithHyphen })
        }
        const units: LineUnit[] = []
        const nUnits = a[p++]!
        for (let ui = 0; ui < nUnits; ui++) {
          const lineIndex = a[p++]!
          const unitChars = pick()
          const box = boxAt(a, p, chars)
          p += 5
          const baseline = a[p++]!
          const wordCount = a[p++]!
          const fontSize = a[p++]!
          units.push({ chars: unitChars, box, baseline, lineIndex, wordCount, fontSize })
        }
        return { rawLines, units }
      },
    ),
  )
}

/**
 * `dedupeDoubleDrawnChars(chars)` then `calibrateFontSizes(chars)` on the
 * core, applied to `chars` in place exactly as the TypeScript does; false
 * when the chars stay in TypeScript (nothing changed then).
 */
export function prepareCharsCore(chars: PdfChar[]): boolean {
  if (!useCore('prepare', chars.length)) return false
  const done = counted(
    runPdfCore(
      'pdf_prepare',
      chars.length * PREPARE_STRIDE,
      chars.length,
      (out) => {
        const families = new Interner()
        for (let i = 0; i < chars.length; i++) {
          const c = chars[i]!
          const o = i * PREPARE_STRIDE
          out[o] = c.box.x0
          out[o + 1] = c.box.y0
          out[o + 2] = c.box.x1
          out[o + 3] = c.box.y1
          out[o + 4] = c.looseBox.y0
          out[o + 5] = c.looseBox.y1
          out[o + 6] = c.fontSize
          out[o + 7] = c.code
          out[o + 8] =
            (c.isGenerated ? 1 : 0) |
            (c.text.trim() === '' ? 2 : 0) |
            (c.textObjId !== undefined ? 4 : 0)
          out[o + 9] = c.textObjId ?? 0
          // calibration groups by the template-literal form of the family
          out[o + 10] = families.id(`${c.fontFamily}`)
        }
        return true
      },
      (a) => {
        let p = 0
        const kept = a[p++]!
        if (kept !== chars.length) {
          for (let w = 0; w < kept; w++) chars[w] = chars[a[p++]!]!
          chars.length = kept
        } else p += kept
        const assigned = a[p++]!
        for (let k = 0; k < assigned; k++) {
          chars[a[p]!]!.fontSize = a[p + 1]!
          p += 2
        }
        return true
      },
    ),
  )
  return done === true
}
