import { readFileSync } from 'node:fs'
import { PDFDict, PDFDocument, PDFName, PDFRawStream, decodePDFRawStream } from 'pdf-lib'
import { fontCoversText } from './font-cmap'
import { findFontCovering, findSystemFont, installedFamilies, isTruetype } from './font-locate'
import {
  familyName,
  isItalicFace,
  renameInstance,
  variationFor,
  weightClass,
} from './font-instance'
import { identityCffCharset, subsetTtf } from './font-subset'
import { tableOffset } from './font-cmap'
import { pdfiumWasmPath } from './wasm-path'
import type {
  TextEditFailure,
  TextEditInput,
  TextEditValidation,
  TextInsertFailure,
  TextInsertInput,
} from '../shared/ipc'
import { SYNTHETIC_BOLD_STROKE_EM, systemFontFamily } from '../shared/ipc'
import { foldRadicals } from '../shared/radicals'
import { UNREAD_CHAR, repairUnread } from '../shared/unread-chars'
import { chainLayers } from '../shared/x-layers'
import {
  SHARED_TEMPLATE_REASON,
  chainIsExclusive,
  formDrawTree,
  liftOutOfForms,
  transformRect,
  walkPageText,
} from './form-text'
import type { FormChain, FormDrawTree } from './form-text'

export const FPDF_PAGEOBJ_TEXT = 1
const FPDF_FONT_TYPE1 = 1
const FPDF_FONT_TRUETYPE = 2
const FPDF_TEXTRENDERMODE_FILL_STROKE = 2
const FPDF_TEXTRENDERMODE_FILL_STROKE_CLIP = 6
/** render mode 3: the run draws nothing (the OCR bake layer's invisible form) */
const FPDF_TEXTRENDERMODE_INVISIBLE = 3
const FPDF_LINEJOIN_ROUND = 1

/** Emscripten module surface we call into (raw FPDF_* exports + heap access) */
export interface Pdfium {
  HEAPU8: Uint8Array
  HEAP32: Int32Array
  HEAPF32: Float32Array
  HEAPF64: Float64Array
  _malloc(size: number): number
  _free(ptr: number): void
  _PDFiumExt_Init(): void
  _PDFiumExt_OpenFileWriter(): number
  _PDFiumExt_SaveAsCopy(doc: number, writer: number): number
  _PDFiumExt_GetFileWriterSize(writer: number): number
  _PDFiumExt_GetFileWriterData(writer: number, buf: number, size: number): number
  _PDFiumExt_CloseFileWriter(writer: number): void
  _FPDF_LoadMemDocument(ptr: number, size: number, password: number): number
  _FPDF_CloseDocument(doc: number): void
  _FPDFAnnot_CountAttachmentPoints(annot: number): number
  _FPDFAnnot_GetAttachmentPoints(annot: number, index: number, points: number): number
  _FPDF_LoadPage(doc: number, index: number): number
  _FPDF_ClosePage(page: number): void
  _FPDF_GetPageCount(doc: number): number
  _FPDFText_LoadPage(page: number): number
  _FPDFText_ClosePage(textPage: number): void
  _FPDFText_CountChars(textPage: number): number
  /** embedpdf's build drops buffer_size: it copies exactly `count` chars into `buffer` */
  _FPDFText_GetText(textPage: number, startIndex: number, count: number, buffer: number): number
  _FPDF_GetMetaText(doc: number, tag: number, buffer: number, bufferLen: number): number
  _FPDFText_GetTextObject(textPage: number, index: number): number
  /** 1 when pdfium synthesized the char (a space standing for a layout gap) */
  _FPDFText_IsGenerated(textPage: number, index: number): number
  /** Tight glyph box (doubles): left, right, bottom, top */
  _FPDFText_GetCharBox(
    textPage: number,
    index: number,
    left: number,
    right: number,
    bottom: number,
    top: number,
  ): number
  _FPDFText_GetLooseCharBox(textPage: number, index: number, rect: number): number
  _FPDFText_GetCharOrigin(textPage: number, index: number, x: number, y: number): number
  _FPDFText_LoadFont(doc: number, data: number, size: number, fontType: number, cid: number): number
  _FPDFText_LoadStandardFont(doc: number, fontName: number): number
  _FPDFText_SetText(textObj: number, text: number): number
  _FPDFPage_CountObjects(page: number): number
  _FPDFPage_GetObject(page: number, index: number): number
  _FPDFPage_RemoveObject(page: number, obj: number): number
  _FPDFPage_InsertObject(page: number, obj: number): void
  _FPDFPage_InsertObjectAtIndex?(page: number, obj: number, index: number): number
  _FPDFPage_GenerateContent(page: number): number
  _FPDFPageObj_GetType(obj: number): number
  _FPDFFormObj_CountObjects(form: number): number
  _FPDFFormObj_GetObject(form: number, index: number): number
  _FPDFFormObj_RemoveObject(form: number, obj: number): number
  _FPDFPageObj_Destroy(obj: number): void
  _FPDFPageObj_GetBounds(obj: number, l: number, b: number, r: number, t: number): number
  _FPDFImageObj_GetImageDataRaw(obj: number, buffer: number, buflen: number): number
  _FPDFPageObj_GetMatrix(obj: number, matrix: number): number
  _FPDFPageObj_SetMatrix(obj: number, matrix: number): number
  _FPDFPageObj_GetFillColor(obj: number, r: number, g: number, b: number, a: number): number
  _FPDFPageObj_SetFillColor(obj: number, r: number, g: number, b: number, a: number): number
  _FPDFPageObj_GetStrokeColor(obj: number, r: number, g: number, b: number, a: number): number
  _FPDFPageObj_SetStrokeColor(obj: number, r: number, g: number, b: number, a: number): number
  _FPDFPageObj_GetStrokeWidth(obj: number, width: number): number
  _FPDFPageObj_SetStrokeWidth(obj: number, width: number): number
  _FPDFPageObj_SetLineJoin(obj: number, join: number): number
  _FPDFPageObj_CreateNewRect(x: number, y: number, width: number, height: number): number
  _FPDFPath_SetDrawMode(path: number, fillMode: number, stroke: number): number
  _FPDFTextObj_GetTextRenderMode(obj: number): number
  _FPDFTextObj_SetTextRenderMode(obj: number, mode: number): number
  _FPDFPageObj_CreateTextObj(doc: number, font: number, size: number): number
  _FPDFTextObj_GetText(obj: number, textPage: number, buf: number, len: number): number
  _FPDFTextObj_GetFont(obj: number): number
  _FPDFTextObj_GetFontSize(obj: number, size: number): number
  _FPDFFont_GetIsEmbedded(font: number): number
  _FPDFFont_GetFontData(font: number, buffer: number, buflen: number, outBuflen: number): number
  _FPDFFont_GetGlyphWidth(font: number, glyph: number, fontSize: number, width: number): number
  _FPDFFont_GetBaseFontName(font: number, buffer: number, buflen: number): number
  _FPDFFont_GetFamilyName(font: number, buffer: number, buflen: number): number
  _FPDFPageObj_Transform(
    obj: number,
    a: number,
    b: number,
    c: number,
    d: number,
    e: number,
    f: number,
  ): void
  _FPDFPageObj_NewImageObj(doc: number): number
  _FPDFImageObj_SetBitmap(pages: number, count: number, obj: number, bitmap: number): number
  _FPDFImageObj_GetRenderedBitmap(doc: number, page: number, obj: number): number
  _FPDFBitmap_CreateEx(w: number, h: number, format: number, buf: number, stride: number): number
  _FPDFBitmap_FillRect(
    bitmap: number,
    left: number,
    top: number,
    width: number,
    height: number,
    color: number,
  ): void
  _FPDF_RenderPageBitmap(
    bitmap: number,
    page: number,
    startX: number,
    startY: number,
    sizeX: number,
    sizeY: number,
    rotate: number,
    flags: number,
  ): void
  _FPDF_GetPageWidthF(page: number): number
  _FPDF_GetPageHeightF(page: number): number
  _FPDFBitmap_Destroy(bitmap: number): void
  _FPDFBitmap_GetBuffer(bitmap: number): number
  _FPDFBitmap_GetWidth(bitmap: number): number
  _FPDFBitmap_GetHeight(bitmap: number): number
  _FPDFBitmap_GetStride(bitmap: number): number
  // Annotation access (annot-delete.ts); EPDF_* are embedpdf extensions
  _FPDFPage_GetAnnotCount(page: number): number
  _FPDFPage_GetAnnot(page: number, index: number): number
  _FPDF_PageToDevice(
    page: number,
    startX: number,
    startY: number,
    sizeX: number,
    sizeY: number,
    rotate: number,
    pageX: number,
    pageY: number,
    deviceX: number,
    deviceY: number,
  ): number
  _FPDFPage_CloseAnnot(annot: number): void
  _FPDFPage_RemoveAnnot(page: number, index: number): number
  _FPDFPage_CreateAnnot(page: number, subtype: number): number
  _FPDFAnnot_SetRect(annot: number, rect: number): number
  _FPDFAnnot_SetColor(
    annot: number,
    type: number,
    r: number,
    g: number,
    b: number,
    a: number,
  ): number
  _EPDFAnnot_SetColor(annot: number, type: number, r: number, g: number, b: number): number
  _FPDFAnnot_GetSubtype(annot: number): number
  _FPDFAnnot_GetRect(annot: number, rect: number): number
  _FPDFAnnot_GetStringValue(annot: number, key: number, buffer: number, buflen: number): number
  _EPDFPage_GetAnnotByObjectNumber(page: number, objNum: number): number
  _EPDF_RenderAnnotBitmap(
    bitmap: number,
    page: number,
    annot: number,
    mode: number,
    matrix: number,
    flags: number,
  ): number
  _EPDFPage_RemoveAnnotByObjectNumber(page: number, objNum: number): number
  /** EmbedPDF 2.15.1 native redaction extension. */
  _EPDFAnnot_ApplyRedaction(page: number, annot: number): number
}

let pdfiumPromise: Promise<Pdfium> | null = null

/** Load the wasm bytes ourselves: the bundled main process must not rely on
    emscripten's __dirname-based lookup (shell bundles this file with no runtime deps) */
export function loadPdfium(): Promise<Pdfium> {
  pdfiumPromise ??= (async () => {
    const { init } = (await import('@embedpdf/pdfium')) as unknown as {
      init(overrides: object): Promise<{ pdfium: Pdfium } | Pdfium>
    }
    const raw = readFileSync(pdfiumWasmPath())
    // Exact slice: Buffer.buffer may be a shared pool larger than the file
    const wasmBinary = raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength)
    // thisProgram: emscripten synthesizes an environ whose `_` entry defaults
    // to process.argv[1] and writes it through ASCII-asserting stringToAscii,
    // so a non-ASCII path in argv — a CJK checkout running vitest, or a
    // document path handed to the packaged app by a file association —
    // aborts the runtime at first use. Every other synthetic entry is a
    // hardcoded ASCII constant; a fixed ASCII program name defuses the
    // only variable one.
    const wrapped = await init({ wasmBinary, thisProgram: 'genoffice-pdf' })
    const m = ('pdfium' in wrapped ? wrapped.pdfium : wrapped) as Pdfium
    m._PDFiumExt_Init()
    return m
  })()
  return pdfiumPromise
}

/** Fallback font files for rebuilt runs, tried first; must be single-face sfnt (no .ttc).
    arialuni.ttf only exists where legacy Office installed it — modern Windows relies on
    the system-face lookup below (inserted text has no original font to inherit, so a
    missing fallback used to fail EVERY Insert Text save on Windows). */
const FALLBACK_FONT_PATHS = [
  '/System/Library/Fonts/Supplemental/Arial Unicode.ttf',
  'C:\\Windows\\Fonts\\arialuni.ttf',
  '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
]

/** [PostScript name, family] fallbacks resolved through the installed-font index
    (which extracts single faces from .ttc collections). Latin faces lead so plain
    Latin text keeps a neutral look; CJK/Hangul faces follow and win only when the
    text needs their coverage (each candidate is coverage-gated). */
const FALLBACK_SYSTEM_FACES: readonly (readonly [string, string])[] = [
  ['ArialMT', 'Arial'],
  ['SegoeUI', 'Segoe UI'],
  ['Helvetica', 'Helvetica'],
  ['MicrosoftYaHei', 'Microsoft YaHei'],
  ['SimSun', 'SimSun'],
  ['PingFangSC-Regular', 'PingFang SC'],
  ['HiraginoSans-W3', 'Hiragino Sans'],
  ['YuGothic-Regular', 'Yu Gothic'],
  ['MSGothic', 'MS Gothic'],
  ['MalgunGothic', 'Malgun Gothic'],
  ['AppleSDGothicNeo-Regular', 'Apple SD Gothic Neo'],
  ['NotoSansCJKsc-Regular', 'Noto Sans CJK SC'],
  ['DejaVuSans', 'DejaVu Sans'],
  ['LiberationSans-Regular', 'Liberation Sans'],
]

/** Tried first for a serif run, so a missing glyph is not drawn sans in the middle of it */
const FALLBACK_SERIF_FACES: readonly (readonly [string, string])[] = [
  ['TimesNewRomanPSMT', 'Times New Roman'],
  ['HiraMinProN-W3', 'Hiragino Mincho ProN'],
  ['YuMin-Medium', 'YuMincho'],
  ['STSongti-SC-Regular', 'Songti SC'],
  ['SimSun', 'SimSun'],
  ['MS-Mincho', 'MS Mincho'],
  ['Batang', 'Batang'],
  ['NotoSerifCJKsc-Regular', 'Noto Serif CJK SC'],
  ['DejaVuSerif', 'DejaVu Serif'],
  ['LiberationSerif', 'Liberation Serif'],
]

export const isSerifFontName = (name: string): boolean =>
  !/sans|gothic|grotesk/i.test(name) &&
  /serif|mincho|yumin|hiramin|mingliu|song|simsun|times|garamond|georgia|minion|palatino|cambria|batang|myungjo|myeongjo/i.test(
    name,
  )

const fallbackPathCache = new Map<string, Buffer | null>()

function readFallbackPath(p: string): Buffer | null {
  let bytes = fallbackPathCache.get(p)
  if (bytes === undefined) {
    try {
      bytes = readFileSync(p)
    } catch {
      bytes = null
    }
    fallbackPathCache.set(p, bytes)
  }
  return bytes
}

/** First fallback face whose cmap covers `drawn`; when no curated candidate does,
    scan the whole installed-font index — the browser preview resolves per-char
    fallback across every installed font, so text the user already SEES must find
    an embeddable face too. Null only when nothing monochrome covers the text
    (color-emoji faces display but cannot embed as PDF text). */
export function fallbackFontFor(drawn: string, serif = false): Buffer | null {
  for (const [ps, family] of serif ? FALLBACK_SERIF_FACES : []) {
    const bytes = findSystemFont(ps, family)
    if (bytes && fontCoversText(bytes, drawn)) return bytes
  }
  for (const p of FALLBACK_FONT_PATHS) {
    const bytes = readFallbackPath(p)
    if (bytes && fontCoversText(bytes, drawn)) return bytes
  }
  for (const [ps, family] of FALLBACK_SYSTEM_FACES) {
    const bytes = findSystemFont(ps, family)
    if (bytes && fontCoversText(bytes, drawn)) return bytes
  }
  return findFontCovering(drawn)
}

export type EditFontStyle = 'regular' | 'bold' | 'italic' | 'bolditalic'

/** Font files for the user-selectable rebuild fonts by style, first readable wins
    (single-face sfnt only) */
const EDIT_FONT_PATHS: Record<string, Record<EditFontStyle, string[]>> = {
  arial: {
    regular: [
      '/System/Library/Fonts/Supplemental/Arial.ttf',
      'C:\\Windows\\Fonts\\arial.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
    ],
    bold: [
      '/System/Library/Fonts/Supplemental/Arial Bold.ttf',
      'C:\\Windows\\Fonts\\arialbd.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf',
    ],
    italic: [
      '/System/Library/Fonts/Supplemental/Arial Italic.ttf',
      'C:\\Windows\\Fonts\\ariali.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf',
    ],
    bolditalic: [
      '/System/Library/Fonts/Supplemental/Arial Bold Italic.ttf',
      'C:\\Windows\\Fonts\\arialbi.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSans-BoldItalic.ttf',
    ],
  },
  times: {
    regular: [
      '/System/Library/Fonts/Supplemental/Times New Roman.ttf',
      'C:\\Windows\\Fonts\\times.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf',
    ],
    bold: [
      '/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf',
      'C:\\Windows\\Fonts\\timesbd.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf',
    ],
    italic: [
      '/System/Library/Fonts/Supplemental/Times New Roman Italic.ttf',
      'C:\\Windows\\Fonts\\timesi.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSerif-Italic.ttf',
    ],
    bolditalic: [
      '/System/Library/Fonts/Supplemental/Times New Roman Bold Italic.ttf',
      'C:\\Windows\\Fonts\\timesbi.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationSerif-BoldItalic.ttf',
    ],
  },
  courier: {
    regular: [
      '/System/Library/Fonts/Supplemental/Courier New.ttf',
      'C:\\Windows\\Fonts\\cour.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf',
    ],
    bold: [
      '/System/Library/Fonts/Supplemental/Courier New Bold.ttf',
      'C:\\Windows\\Fonts\\courbd.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationMono-Bold.ttf',
    ],
    italic: [
      '/System/Library/Fonts/Supplemental/Courier New Italic.ttf',
      'C:\\Windows\\Fonts\\couri.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationMono-Italic.ttf',
    ],
    bolditalic: [
      '/System/Library/Fonts/Supplemental/Courier New Bold Italic.ttf',
      'C:\\Windows\\Fonts\\courbi.ttf',
      '/usr/share/fonts/truetype/liberation/LiberationMono-BoldItalic.ttf',
    ],
  },
}

const editFontCache = new Map<string, Buffer | null>()

const STYLE_WORD: Record<EditFontStyle, string> = {
  regular: 'Regular',
  bold: 'Bold',
  italic: 'Italic',
  bolditalic: 'BoldItalic',
}

/** PostScript-style name of the face an edit font id asks for: an installed family's
    style lookup key, and what a variable face of it is pinned to ('Inter-Bold') */
const editFontQuery = (id: string, style: EditFontStyle): string => {
  const family = systemFontFamily(id)
  return family ? `${family}-${STYLE_WORD[style]}` : ''
}

function loadEditFont(id: string, style: EditFontStyle = 'regular'): Buffer | null {
  const key = `${id}#${style}`
  let cached = editFontCache.get(key)
  if (cached === undefined) {
    cached = null
    const family = systemFontFamily(id)
    // An installed family resolves through the font index: the face whose style
    // tokens best match (a variable file answers for every weight)
    if (family) cached = findSystemFont(editFontQuery(id, style), family)
    for (const p of family ? [] : (EDIT_FONT_PATHS[id]?.[style] ?? [])) {
      try {
        cached = readFileSync(p)
        break
      } catch {
        /* try next */
      }
    }
    editFontCache.set(key, cached)
  }
  return cached
}

/** Edit-font ids that resolve to a readable font file on this machine */
export function listEditFonts(): string[] {
  return Object.keys(EDIT_FONT_PATHS).filter((id) => loadEditFont(id) !== null)
}

/** Every installed family, for the font menu (picked ones travel as systemFontId) */
export function listFontFamilies(): string[] {
  return installedFamilies()
}

/** Can this machine draw `text` into the PDF at all? Mirrors rebuildFontBytes'
    resolution for an insert (the chosen edit font, else any fallback face), so the
    renderer can reject an undrawable insert at confirm time instead of at save. */
export function canDrawText(text: string, font?: string, bold = false, italic = false): boolean {
  const drawn = text.replace(/\n/g, '')
  if (font) {
    const style: EditFontStyle =
      bold && italic ? 'bolditalic' : bold ? 'bold' : italic ? 'italic' : 'regular'
    for (const s of style === 'regular' ? (['regular'] as const) : ([style, 'regular'] as const)) {
      const bytes = loadEditFont(font, s)
      if (bytes && fontCoversText(bytes, drawn)) return true
    }
  }
  return fallbackFontFor(drawn) !== null
}

/** Whitespace-insensitive, radical- and NFKC-folded comparison key. pdf.js and pdfium
    disagree on compatibility codepoints — some fonts' cmaps yield radical-block
    codepoints (Kangxi U+2F00, which NFKC decomposes, and the Radicals Supplement
    U+2E80, which it does not) where pdfium extracts unified ideographs — and on
    synthesized spaces; both engines' text must land on the same key or every
    whole-line match fails on such documents. */
export const norm = (s: string) => foldRadicals(s).normalize('NFKC').replace(/\s+/g, '')

/** NFKC-fold `raw` keeping maps from each folded unit back to its source char's start
    and end index. Whitespace runs collapse to one ' ' unit when keepSpaces, else
    disappear. */
export function foldMap(
  raw: string,
  keepSpaces = false,
): { units: string[]; idx: number[]; end: number[] } {
  const units: string[] = []
  const idx: number[] = []
  const end: number[] = []
  let i = 0
  let inWs = false
  for (const ch of raw) {
    if (/\s/.test(ch)) {
      if (keepSpaces && !inWs) {
        units.push(' ')
        idx.push(i)
        end.push(i + ch.length)
      }
      inWs = true
    } else {
      inWs = false
      for (const u of foldRadicals(ch).normalize('NFKC')) {
        if (/\s/.test(u)) continue
        units.push(u)
        idx.push(i)
        end.push(i + ch.length)
      }
    }
    i += ch.length
  }
  idx.push(raw.length)
  return { units, idx, end }
}

/** Splice the user's replacement into the engine's own text: the untouched prefix and
    suffix keep the engine's original codepoints (writing back pdf.js-extracted variants
    would silently transliterate unedited text), only the changed middle comes from
    newText as typed. Boundary whitespace retained on both sides follows the engine —
    a renderer-synthesized gap space must not become a real space in the rebuilt run.
    Precondition: norm(engineRaw) === norm(oldText). */
export function spliceIntoEngine(engineRaw: string, oldText: string, newText: string): string {
  const oldK = foldMap(oldText, true)
  const newK = foldMap(newText, true)
  const eng = foldMap(engineRaw)
  // Common prefix/suffix of old vs new in space-keeping folded units
  let p = 0
  const maxP = Math.min(oldK.units.length, newK.units.length)
  while (p < maxP && oldK.units[p] === newK.units[p]) p++
  let s = 0
  const maxS = maxP - p
  while (
    s < maxS &&
    oldK.units[oldK.units.length - 1 - s] === newK.units[newK.units.length - 1 - s]
  )
    s++
  // Multi-line replacements (block reflow) must not take the plain prefix/suffix cut:
  // the retained regions would come from the engine join, which has no '\n's and no
  // separator chars between joined line objects, so the reflow's line breaks (and
  // Latin between-line spaces) would vanish and rebuildRun would draw one overflowing
  // line. Rebuild line by line instead.
  if (newText.includes('\n')) return spliceLines(engineRaw, eng, newK, p, s, newText)
  const nonSpace = (units: string[]) => units.filter((u) => u !== ' ').length
  // Map retained counts onto the engine's space-free fold; back off while a cut would
  // split a raw char whose fold expanded to several units (ligatures)
  for (;;) {
    const np = nonSpace(oldK.units.slice(0, p))
    const ns = nonSpace(oldK.units.slice(oldK.units.length - s))
    const splitsEng =
      (np > 0 && eng.idx[np] === eng.idx[np - 1]) ||
      (ns > 0 && eng.idx[eng.units.length - ns] === eng.idx[eng.units.length - ns - 1])
    const splitsNew =
      (p > 0 && newK.idx[p] === newK.idx[p - 1]) ||
      (s > 0 && newK.idx[newK.units.length - s] === newK.idx[newK.units.length - s - 1])
    if (!splitsEng && !splitsNew) {
      // Retained boundary space (present in old and new alike): cut past it on the
      // engine side so the engine's own spacing survives, and start the typed middle
      // after new's copy of it. A non-space boundary cuts right at the char edge.
      const prefixEndsSpace = p > 0 && oldK.units[p - 1] === ' '
      const suffixStartsSpace = s > 0 && oldK.units[oldK.units.length - s] === ' '
      const engPrefixEnd = p === 0 ? 0 : prefixEndsSpace ? eng.idx[np]! : eng.end[np - 1]!
      const engSuffixStart =
        s === 0
          ? engineRaw.length
          : suffixStartsSpace || ns === 0
            ? eng.end[eng.units.length - ns - 1]!
            : eng.idx[eng.units.length - ns]!
      return (
        engineRaw.slice(0, engPrefixEnd) +
        newText.slice(newK.idx[p]!, newK.idx[newK.units.length - s]!) +
        engineRaw.slice(engSuffixStart)
      )
    }
    if (p > 0) p--
    else if (s > 0) s--
    else return newText
  }
}

/** Per-line splice for multi-line replacements: each line of newText whose folded
    units all sit inside the retained prefix/suffix is rebuilt from the engine's own
    codepoints, every other line stays as typed. `p`/`s` are the unit counts of the
    old↔new common prefix/suffix from spliceIntoEngine. */
function spliceLines(
  engineRaw: string,
  eng: ReturnType<typeof foldMap>,
  newK: ReturnType<typeof foldMap>,
  p: number,
  s: number,
  newText: string,
): string {
  // The engine fold keeps no spaces, so every unit is non-space and the engine's
  // non-space unit count matches oldText's (norm-equality precondition)
  const E = eng.units.length
  const nsPos: number[] = [] // newK unit index of each non-space unit, by rank
  for (let k = 0; k < newK.units.length; k++) if (newK.units[k] !== ' ') nsPos.push(k)
  const N = nsPos.length
  const out: string[] = []
  let k = 0 // walking unit cursor in newK
  let rank = 0 // non-space units consumed so far
  let off = 0 // raw offset of the current line in newText
  for (const line of newText.split('\n')) {
    const lineEnd = off + line.length
    // Skip the collapsed whitespace unit of the preceding '\n' (attributed to neither line)
    while (k < newK.units.length && newK.idx[k]! < off) {
      if (newK.units[k] !== ' ') rank++
      k++
    }
    const kStart = k
    const g1 = rank
    while (k < newK.units.length && newK.idx[k]! < lineEnd) {
      if (newK.units[k] !== ' ') rank++
      k++
    }
    const g2 = rank
    off = lineEnd + 1
    const inPrefix = k <= p
    const inSuffix = kStart >= newK.units.length - s
    if (g2 === g1 || (!inPrefix && !inSuffix)) {
      out.push(line)
      continue
    }
    // Prefix units map 1:1 onto engine ranks; suffix units sit `E - N` ranks later
    const shift = inPrefix ? 0 : E - N
    out.push(engineLineText(engineRaw, eng, nsPos, g1 + shift, g2 + shift, g1) ?? line)
  }
  return out.join('\n')
}

/** Engine-raw text for engine unit ranks [e1, e2); null when the line boundary would
    split a raw char whose fold expanded to several units (ligatures). `g1` is the
    new-text rank of e1, used to restore spaces the engine's line join ran together. */
function engineLineText(
  engineRaw: string,
  eng: ReturnType<typeof foldMap>,
  nsPos: number[],
  e1: number,
  e2: number,
  g1: number,
): string | null {
  if (e1 > 0 && eng.idx[e1]! < eng.end[e1 - 1]!) return null
  if (e2 < eng.units.length && eng.idx[e2]! < eng.end[e2 - 1]!) return null
  let out = ''
  for (let e = e1; e < e2; e++) {
    if (e > e1) {
      if (eng.idx[e]! < eng.end[e - 1]!) continue // same raw char (fold expansion)
      const gap = engineRaw.slice(eng.end[e - 1]!, eng.idx[e]!)
      out += gap
      // The new text separates these units but the engine join put nothing between
      // them (adjacent line objects): a reflow moved a word across the old break, so
      // restore the space the visual line break used to stand for
      const g = g1 + (e - e1)
      if (!/\s/.test(gap) && nsPos[g]! - nsPos[g - 1]! > 1) out += ' '
    }
    out += engineRaw.slice(eng.idx[e]!, eng.end[e]!)
  }
  return out
}

/** Rebuild a paragraph replacement keeping the engine's own codepoints for the
    unchanged head and tail. spliceIntoEngine keeps the engine's raw text (per-line
    for multi-line replacements) — right for single-run edits, wrong for paragraphs:
    engine text joined across a block's objects carries no spaces or breaks at line
    seams, so an unchanged head/tail would collapse the reflowed lines and glue seam
    words together. Here newText's whitespace and '\n' structure survive in full;
    only the non-space codepoints of the unchanged units are swapped back to the
    engine's (Kangxi-radical extraction variants must not be written back).
    Precondition: norm(engineRaw) === norm(oldText). */
export function mergeEngineCodepoints(engineRaw: string, oldText: string, newText: string): string {
  const oldU = foldMap(oldText)
  const newU = foldMap(newText)
  const eng = foldMap(engineRaw)
  if (eng.units.length !== oldU.units.length) return newText
  let p = 0
  const maxP = Math.min(oldU.units.length, newU.units.length)
  while (p < maxP && oldU.units[p] === newU.units[p]) p++
  let s = 0
  const maxS = maxP - p
  while (
    s < maxS &&
    oldU.units[oldU.units.length - 1 - s] === newU.units[newU.units.length - 1 - s]
  )
    s++
  // Back off boundaries that would split a raw char whose fold expanded to several
  // units (ligatures): emitting the engine's whole glyph for a partially-retained
  // unit span would keep an extra letter or drop a typed one
  const splits = (fm: ReturnType<typeof foldMap>, i: number) =>
    i > 0 && i < fm.units.length && fm.idx[i]! < fm.end[i - 1]!
  while (p > 0 && (splits(eng, p) || splits(newU, p))) p--
  while (s > 0 && (splits(eng, eng.units.length - s) || splits(newU, newU.units.length - s))) s--
  const total = newU.units.length
  const engShift = eng.units.length - total
  let out = ''
  let k = 0
  let engEnd = 0
  for (const ch of newText) {
    if (/\s/.test(ch)) {
      out += ch
      continue
    }
    const m = [...ch.normalize('NFKC')].filter((u) => !/\s/.test(u)).length
    if (m === 0) {
      out += ch
      continue
    }
    const inPrefix = k + m <= p
    const inSuffix = k >= total - s
    if (inPrefix || inSuffix) {
      const at = inPrefix ? k : k + engShift
      const rawStart = eng.idx[at]!
      const rawEnd = eng.end[at + m - 1]!
      // Overlap guard: an engine ligature spans several units; emit its raw char once
      out += engineRaw.slice(Math.max(rawStart, engEnd), rawEnd)
      engEnd = Math.max(engEnd, rawEnd)
    } else {
      out += ch
    }
    k += m
  }
  return out
}

interface PageTextObj {
  obj: number
  /** Page object index; for text inside a Form XObject, its top-level ancestor's */
  index: number
  text: string
  font: number
  /** [x1, y1, x2, y2] */
  bounds: [number, number, number, number]
  /** Enclosing Form XObjects, outermost first; empty for page-owned text */
  chain: FormChain
  ordinals: readonly number[]
  /** Loose box of each char of `text` (page space), when the page's chars line up
      with it one to one — tells apart two equal stretches of one object (two
      "$5.00" cells of a row drawn as one object) */
  chars?: Rect[]
}

/**
 * The codepoints pdfium puts in place of a hyphen it folded into a line break:
 * U+FFFE from the textpage read (`FPDFText_GetText`), U+0002 from the per-object
 * read (`FPDFTextObj_GetText`). Neither can be a painted character.
 */
const HYPHEN_MARKERS = ['\u0002', '\uFFFE'] as const

function replaceMarkers(s: string, replacement: string): string {
  let out = s
  for (const marker of HYPHEN_MARKERS) out = out.replaceAll(marker, replacement)
  return out
}

/**
 * Restore the hyphen and the break the marker stands for. Every consumer that
 * reads whole page text — extraction, search, save verification — compares
 * against the hyphen the page really draws and the line boundary the break
 * names, and got a noncharacter instead.
 */
export const restoreLineHyphens = (s: string): string => replaceMarkers(s, '-\n')

/**
 * Restore just the hyphen. One object's text ends where its own glyphs end — the
 * break falls between objects — and the page char list carries one entry for the
 * hyphen glyph, so keeping one codepoint here is what holds the advance/origin
 * attribution 1:1 (see `cpLen` below).
 */
const restoreObjectHyphens = (s: string): string => replaceMarkers(s, '-')

/** Two-pass read: FPDFTextObj_GetText's length argument and return value are BYTES
 *  including the 2-byte NUL terminator, and a too-small buffer is left untouched
 *  (not truncated) — a fixed buffer would silently yield garbage for long runs. */
function readTextObject(m: Pdfium, obj: number, textPage: number): string {
  const len = m._FPDFTextObj_GetText(obj, textPage, 0, 0)
  if (len <= 2) return ''
  const buf = m._malloc(len)
  if (!buf) return ''
  try {
    m._FPDFTextObj_GetText(obj, textPage, buf, len)
    return restoreObjectHyphens(Buffer.from(m.HEAPU8.buffer, buf, len - 2).toString('utf16le'))
  } finally {
    m._free(buf)
  }
}

function collectTextObjects(m: Pdfium, page: number, textPage: number): PageTextObj[] {
  const out: PageTextObj[] = []
  const bl = m._malloc(4)
  const bb = m._malloc(4)
  const br = m._malloc(4)
  const bt = m._malloc(4)
  walkPageText(m, page, FPDF_PAGEOBJ_TEXT, ({ obj, chain, ordinals, topIndex, toPage }) => {
    const text = readTextObject(m, obj, textPage)
    if (!m._FPDFPageObj_GetBounds(obj, bl, bb, br, bt)) return
    const local: [number, number, number, number] = [
      m.HEAPF32[bl >> 2]!,
      m.HEAPF32[bb >> 2]!,
      m.HEAPF32[br >> 2]!,
      m.HEAPF32[bt >> 2]!,
    ]
    out.push({
      obj,
      index: topIndex,
      text,
      font: m._FPDFTextObj_GetFont(obj),
      bounds: chain.length > 0 ? transformRect(local, toPage) : local,
      chain,
      ordinals,
    })
  })
  for (const p of [bl, bb, br, bt]) m._free(p)
  // One pass over the page's chars: each page-owned object's char boxes, in order
  const boxes = new Map<number, Rect[]>()
  for (const t of out) if (t.chain.length === 0) boxes.set(t.obj, [])
  const r = m._malloc(16)
  try {
    const total = m._FPDFText_CountChars(textPage)
    for (let i = 0; i < total; i++) {
      const list = boxes.get(m._FPDFText_GetTextObject(textPage, i))
      if (!list) continue
      if (!m._FPDFText_GetLooseCharBox(textPage, i, r)) {
        list.push([0, 0, 0, 0])
        continue
      }
      const [left, top, right, bottom] = Array.from(m.HEAPF32.subarray(r >> 2, (r >> 2) + 4))
      list.push([left!, bottom!, right!, top!])
    }
  } finally {
    m._free(r)
  }
  for (const t of out) {
    const list = boxes.get(t.obj)
    if (list && list.length === t.text.length) t.chars = list
  }
  return out
}

/** Lazy per-document census of how often each Form XObject is painted; only built
    when an edit resolves to template text */
type FormExclusive = (pageIndex: number, t: PageTextObj) => Promise<boolean>

function formExclusivity(bytes: Uint8Array): FormExclusive {
  let tree: Promise<FormDrawTree> | null = null
  return async (pageIndex, t) => {
    if (t.chain.length === 0) return true
    tree ??= formDrawTree(bytes)
    return chainIsExclusive(await tree, pageIndex, t.ordinals)
  }
}

/** Pull template-owned matches out to page level so the page-owned edit path can
    remove/rewrite them. `objects` is in stream order and every lift lands right
    after the same parent, so lifting back-to-front keeps the original order across
    all edits. Returns the objects whose lift failed; page indices are refreshed
    either way, since any lift that did succeed renumbered the page. */
function liftMatches(
  m: Pdfium,
  page: number,
  matches: Set<PageTextObj>,
  objects: PageTextObj[],
): Map<PageTextObj, string> {
  const failed = new Map<PageTextObj, string>()
  const lifted = objects.filter((t) => matches.has(t) && t.chain.length > 0)
  if (lifted.length === 0) return failed
  for (const t of lifted.reverse()) {
    try {
      liftOutOfForms(m, page, t.obj, t.chain)
      t.chain = []
    } catch (err) {
      failed.set(t, errMsg(err))
    }
  }
  const idx = new Map<number, number>()
  const count = m._FPDFPage_CountObjects(page)
  for (let i = 0; i < count; i++) idx.set(m._FPDFPage_GetObject(page, i), i)
  for (const o of objects) {
    const i = idx.get(o.obj)
    if (i !== undefined) o.index = i
  }
  return failed
}

type Rect = readonly [number, number, number, number]

function overlapArea(a: Rect, b: Rect): number {
  const w = Math.min(a[2], b[2]) - Math.max(a[0], b[0])
  const h = Math.min(a[3], b[3]) - Math.max(a[1], b[1])
  return w > 0 && h > 0 ? w * h : 0
}

/** Overlap area ÷ object area; edits address whole objects, so partial bleed from
    neighboring lines must not capture them */
const overlapRatio = (o: Rect, r: Rect) =>
  overlapArea(o, r) / Math.max((o[2] - o[0]) * (o[3] - o[1]), 1e-6)

/** Overlap area ÷ edit-rect area: how much of the edited span sits inside the object */
const rectCoverage = (o: Rect, r: Rect) =>
  overlapArea(o, r) / Math.max((r[2] - r[0]) * (r[3] - r[1]), 1e-6)

function utf16Ptr(m: Pdfium, str: string): number {
  const bytes = Buffer.from(`${str}\0`, 'utf16le')
  const p = m._malloc(bytes.length)
  m.HEAPU8.set(bytes, p)
  return p
}

/** SetText re-encodes against the object's existing font. Only safe when the replacement
    is ASCII and every char is provably in the embedded subset (i.e. already drawn somewhere
    with the same font). CJK subset CID fonts fail even for in-subset chars (broken cmaps),
    so anything non-ASCII always goes the rebuild path. Style overrides, alignment offsets
    and multi-line replacements also rebuild: they need new objects (or a new matrix), not
    just re-encoded text. */
function canReuseFont(
  edit: TextEditInput,
  newText: string,
  matches: PageTextObj[],
  all: PageTextObj[],
  whole: boolean,
): boolean {
  if (matches.length !== 1) return false
  // A reveal rebuilds the run as visible text: the in-place path only rewrites
  // the glyphs, so the run would keep its invisible rendering (mode 3, white
  // fill) and the reveal would show nothing.
  if (edit.reveal === true) return false
  if (edit.newFontSize !== undefined || edit.newColor !== undefined || edit.newFont !== undefined)
    return false
  // Selection-level styles split the line into several objects: always rebuild
  const runs = editStyleRuns(edit)
  if (runs && runs.length > 0) return false
  // Centered/right blocks reposition every line: SetText keeps the object's own
  // matrix, so a shorter replacement would stay at the old x instead of re-centering
  if (edit.lineXOffsets !== undefined) return false
  // Likewise a listed baseline away from the block origin moves the line
  if (edit.lineBaselines?.[0] !== undefined && edit.lineBaselines[0] !== edit.origin?.[1])
    return false
  // Italic swaps the face: the object's existing font cannot draw it. Bold on the
  // original face is a stroke on the object itself — but only when the object IS the
  // edited text, else the untouched rest of the container would embolden too
  if (edit.newItalic || (edit.newBold && (edit.newFont || !whole))) return false
  if (!/^[\x20-\x7e]*$/.test(newText)) return false
  const font = matches[0]!.font
  const charset = new Set<string>()
  for (const o of all) if (o.font === font) for (const ch of o.text) charset.add(ch)
  return [...newText].every((ch) => ch === ' ' || charset.has(ch))
}

/** The text objects an edit resolves to, plus the full replacement for them
    (fragment edits expand to the container object's text with the fragment spliced in) */
interface PlannedMatch {
  matches: PageTextObj[]
  newText: string
  /** True when the matched objects ARE the edited text (not a fragment of a larger
      run); only then may position overrides (origin/lineLeading) be honored */
  whole: boolean
  /** A fragment inside one container object: its [start, end) in the container's
      text and the replacement for that stretch alone */
  fragment?: { start: number; end: number; text: string }
  /** The engine's own text of the matched objects, when it reads glyphs the edit's
      text could not (the editor shows this instead) */
  engineText?: string
}

/** Split same-baseline objects into z-stacked layers: an earlier multi-line edit that
    overflowed onto the next line leaves two runs drawn over each other, and a whole-line
    rect then captures both. Objects joining one visual line never overlap horizontally,
    so chaining by x-extent recovers the individual layers. */
function xLayers(objs: PageTextObj[]): PageTextObj[][] {
  const sorted = [...objs].sort((a, b) => a.bounds[0] - b.bounds[0])
  const heights = sorted.map((o) => o.bounds[3] - o.bounds[1]).sort((a, b) => a - b)
  const tieMargin = (heights[heights.length >> 1] ?? 0) * 0.5
  const assign = chainLayers(
    sorted.map((o) => ({ left: o.bounds[0], right: o.bounds[2] })),
    tieMargin,
  )
  const layers: PageTextObj[][] = []
  sorted.forEach((o, i) => {
    ;(layers[assign[i]!] ??= []).push(o)
  })
  return layers
}

/** Subarray search over folded units (indexOf on joined strings would return UTF-16
    offsets, which drift from unit offsets on astral codepoints) */
function indexOfUnits(hay: string[], needle: string[]): number {
  if (needle.length === 0) return -1
  outer: for (let i = 0; i + needle.length <= hay.length; i++) {
    for (let j = 0; j < needle.length; j++) if (hay[i + j] !== needle[j]) continue outer
    return i
  }
  return -1
}

/** Joined text of a candidate object set, x-order (how the renderer reads a line) */
const joinX = (objs: PageTextObj[]) =>
  [...objs]
    .sort((a, b) => a.bounds[0] - b.bounds[0])
    .map((o) => o.text)
    .join('')

/** Objects in visual reading order — rows top→bottom (≥50% vertical overlap joins
    a row), x within each row. How a multi-line paragraph edit reads its lines; plain
    x-order interleaves them and stream order is not guaranteed. */
function readingOrder(objs: PageTextObj[]): PageTextObj[] {
  const sorted = [...objs].sort((a, b) => b.bounds[3] - a.bounds[3])
  const rows: PageTextObj[][] = []
  for (const o of sorted) {
    const row = rows[rows.length - 1]
    const first = row?.[0]
    const overlap = first
      ? Math.min(first.bounds[3], o.bounds[3]) - Math.max(first.bounds[1], o.bounds[1])
      : 0
    if (
      first &&
      overlap >= 0.5 * Math.min(first.bounds[3] - first.bounds[1], o.bounds[3] - o.bounds[1])
    ) {
      row.push(o)
    } else rows.push([o])
  }
  return rows.flatMap((row) => [...row].sort((a, b) => a.bounds[0] - b.bounds[0]))
}

const joinRows = (objs: PageTextObj[]): string =>
  readingOrder(objs)
    .map((o) => o.text)
    .join('')

/**
 * Text-first rescue: the rect is only a hint here, not a filter. The renderer's rect
 * comes from pdf.js layout boxes, which can sit a few points inside the engine's ink
 * bounds — on a line built from many text objects the edge objects then fail the
 * primary path's ≥50%-containment test and the whole-line join never equals oldText.
 * Instead, order every object merely touching a slightly padded rect by reading order,
 * search their joined folded units for oldText's units, and pick the occurrence whose
 * union bounds best overlap the edit rect (disambiguates repeated text; bleed from
 * neighboring lines falls outside the occurrence and is skipped naturally). The match
 * may start or end mid-object — the uncovered head/tail of the edge objects is kept
 * verbatim around the replacement, like the single-container fragment path.
 */
/** The occurrence of `target` (folded units) in one object's text that sits on the
    edit rect: an object can carry the same text twice (two "$5.00" cells of one row),
    and the first occurrence is then the wrong one half the time. Falls back to the
    first occurrence when the object's char boxes are unknown. */
function bestOccurrence(
  o: PageTextObj,
  eng: { units: string[]; idx: number[]; end: number[] },
  target: string[],
  rect: Rect,
): number {
  let at = indexOfUnits(eng.units, target)
  if (at < 0 || !o.chars) return at
  let best = at
  let bestScore = -1
  while (at >= 0) {
    const start = eng.idx[at]!
    const end = eng.end[at + target.length - 1]!
    let score = 0
    for (let k = start; k < end; k++) {
      const c = o.chars[k]
      if (c) score += overlapArea(c, rect)
    }
    if (score > bestScore) {
      bestScore = score
      best = at
    }
    const next = indexOfUnits(eng.units.slice(at + 1), target)
    at = next < 0 ? -1 : at + 1 + next
  }
  return best
}

/** Union of an object's char boxes over raw [start, end); null when unknown */
function occurrenceBounds(o: PageTextObj, start: number, end: number): Rect | null {
  if (!o.chars) return null
  let x1 = Infinity
  let y1 = Infinity
  let x2 = -Infinity
  let y2 = -Infinity
  for (let k = start; k < end; k++) {
    const c = o.chars[k]
    if (!c || c[2] <= c[0]) continue
    x1 = Math.min(x1, c[0])
    y1 = Math.min(y1, c[1])
    x2 = Math.max(x2, c[2])
    y2 = Math.max(y2, c[3])
  }
  return x2 > x1 ? [x1, y1, x2, y2] : null
}

function matchByText(objects: PageTextObj[], edit: TextEditInput): PlannedMatch | null {
  const target = foldMap(edit.oldText)
  if (target.units.length === 0) return null
  const pad = Math.max(2, edit.fontSize * 0.2)
  const r: Rect = [edit.rect[0] - pad, edit.rect[1] - pad, edit.rect[2] + pad, edit.rect[3] + pad]
  const touching = readingOrder(objects.filter((o) => overlapArea(o.bounds, r) > 0))
  if (touching.length === 0) return null
  const joined = touching.map((o) => o.text).join('')
  const eng = foldMap(joined)
  // Which object each folded unit came from, plus each object's raw span in `joined`
  // (per-object folds concatenate to the joined fold: folding is per-character)
  const objAt: number[] = []
  const rawStartOf: number[] = []
  const rawEndOf: number[] = []
  let rawOff = 0
  for (const [i, o] of touching.entries()) {
    rawStartOf.push(rawOff)
    rawOff += o.text.length
    rawEndOf.push(rawOff)
    for (let k = foldMap(o.text).units.length; k > 0; k--) objAt.push(i)
  }
  let best: { at: number; score: number } | null = null
  let at = indexOfUnits(eng.units, target.units)
  while (at >= 0) {
    const endU = at + target.units.length - 1
    const set = touching.slice(objAt[at]!, objAt[endU]! + 1)
    // Inside one object, score the occurrence's own glyphs: the object's bounds are
    // the same for every occurrence and would always pick the first
    const own =
      set.length === 1
        ? occurrenceBounds(
            set[0]!,
            eng.idx[at]! - rawStartOf[objAt[at]!]!,
            eng.end[endU]! - rawStartOf[objAt[at]!]!,
          )
        : null
    const b = own ?? matchBounds(set)
    const score = overlapArea(b, edit.rect) / Math.max((b[2] - b[0]) * (b[3] - b[1]), 1e-6)
    if (score > 0 && (!best || score > best.score)) best = { at, score }
    const next = indexOfUnits(eng.units.slice(at + 1), target.units)
    at = next < 0 ? -1 : at + 1 + next
  }
  if (!best) return null
  const endU = best.at + target.units.length - 1
  const set = touching.slice(objAt[best.at]!, objAt[endU]! + 1)
  // Raw text the matched objects contribute, and the matched stretch inside it
  const setStart = rawStartOf[objAt[best.at]!]!
  const setEnd = rawEndOf[objAt[endU]!]!
  const setRaw = joined.slice(setStart, setEnd)
  const rawStart = eng.idx[best.at]!
  // End of the last matched unit, not the next unit's start: the gap between them is
  // boundary whitespace belonging to the untouched suffix (see the container path)
  const rawEnd = eng.end[endU]!
  const whole = norm(setRaw) === norm(edit.oldText)
  if (whole) {
    return {
      matches: set,
      newText:
        edit.newText === ''
          ? ''
          : edit.lineLeading !== undefined
            ? mergeEngineCodepoints(setRaw, edit.oldText, edit.newText)
            : spliceIntoEngine(setRaw, edit.oldText, edit.newText),
      whole: true,
    }
  }
  // Paragraph rebuilds position their lines at the block corner (origin/lineLeading);
  // apply strips those overrides from fragment matches, which would rebuild the block
  // at the anchor and drag the edge objects' surrounding text into the block run.
  // Fail closed like before instead of degrading the layout silently.
  if (edit.origin !== undefined || edit.lineLeading !== undefined) return null
  const fragment = spliceIntoEngine(joined.slice(rawStart, rawEnd), edit.oldText, edit.newText)
  return {
    matches: set,
    newText: joined.slice(setStart, rawStart) + fragment + joined.slice(rawEnd, setEnd),
    whole: false,
    ...(set.length === 1
      ? { fragment: { start: rawStart - setStart, end: rawEnd - setStart, text: fragment } }
      : {}),
  }
}

/** Two folded texts of one run read by different extractors: same length (4+ chars),
    differing only where the edited text has unread chars, plus at most a tenth of
    the chars (at least one) read differently */
export function nearlySameText(engine: string, edited: string): boolean {
  const x = [...engine]
  const y = [...edited]
  if (x.length !== y.length || x.length < 4) return false
  let differ = 0
  let unread = 0
  for (let i = 0; i < x.length; i++) {
    if (x[i] === y[i]) continue
    if (UNREAD_CHAR.test(y[i]!)) unread++
    else differ++
  }
  return differ + unread > 0 && differ <= Math.max(1, Math.floor(x.length / 10))
}

/**
 * Resolve an edit to concrete text objects. Primary rule: objects sitting mostly inside
 * the edit's rect whose joined text equals oldText — tried in content-stream order, then
 * x-order, then per x-layer (stacked runs from an earlier overflowing edit). Fallback for
 * granularity mismatches (pdf.js splits one PDF text object into several spans at column
 * gaps / kerning breaks): a single object containing most of the rect gets the fragment
 * spliced into its text — the whole object is then rewritten, so surrounding text
 * survives with the new content. Last resort is matchByText: a text-first search over
 * objects merely touching the rect, rescuing rects that clip edge objects below the
 * containment threshold. All comparisons are NFKC-folded (norm) and the replacement
 * is spliced against the engine's own text to keep unedited codepoints.
 */
function matchEdit(
  objects: PageTextObj[],
  edit: TextEditInput,
  /** Editor probe only: also accept a run whose glyphs the editor's text dropped
      outright — the editor then takes the engine's text before anything is typed.
      Save never does, so a committed edit is validated without it */
  locateOnly = false,
): PlannedMatch | { reason: string } {
  // A replacement with no printable characters deletes the matched run: normalize
  // whitespace-only forms to '' so the splice helpers (which treat '\n' structurally)
  // never see them and the apply path removes the objects without drawing anything back
  if (edit.newText.trim() === '' && edit.newText !== '') edit = { ...edit, newText: '' }
  const oldKey = norm(edit.oldText)
  const matches = objects.filter((o) => overlapRatio(o.bounds, edit.rect) >= 0.5)
  const candidates: PageTextObj[][] = [matches]
  if (matches.length > 1) candidates.push(...xLayers(matches))
  for (const set of candidates) {
    if (set.length === 0) continue
    const streamJoin = set.map((o) => o.text).join('')
    for (const joined of [streamJoin, joinX(set), joinRows(set)]) {
      if (norm(joined) === oldKey) {
        return {
          matches: set,
          // Paragraph rebuilds keep newText's line/space structure (engine text has
          // none at line seams); single-run edits keep the engine's raw text
          newText:
            edit.newText === ''
              ? ''
              : edit.lineLeading !== undefined
                ? mergeEngineCodepoints(joined, edit.oldText, edit.newText)
                : spliceIntoEngine(joined, edit.oldText, edit.newText),
          whole: true,
        }
      }
    }
  }
  // The same run read two ways: the page view's extractor and the engine can
  // disagree on a glyph or two of one font (pdf.js reads a parenthesis the font's
  // ToUnicode leaves out as U+0000, or drops it). Objects whose text differs from
  // the edit's only in such glyphs are the edited run; the splice keeps the engine's
  // own codepoints wherever the user changed nothing. The page view's rect can stop
  // short of a glyph it could not read (a closing parenthesis past its right edge),
  // so the objects merely touching the rect are tried as well.
  const pad = Math.max(2, edit.fontSize * 0.2)
  const near: Rect = [
    edit.rect[0] - pad,
    edit.rect[1] - pad,
    edit.rect[2] + pad,
    edit.rect[3] + pad,
  ]
  const touching = readingOrder(objects.filter((o) => overlapArea(o.bounds, near) > 0))
  for (const set of [...candidates, touching]) {
    if (set.length === 0) continue
    const streamJoin = set.map((o) => o.text).join('')
    for (const joined of [streamJoin, joinX(set), joinRows(set)]) {
      const same = nearlySameText(norm(joined), oldKey)
      if (!same && !(locateOnly && repairUnread(edit.oldText, joined) !== null)) continue
      return {
        matches: set,
        engineText: joined,
        newText:
          edit.newText === ''
            ? ''
            : edit.lineLeading !== undefined
              ? mergeEngineCodepoints(joined, edit.oldText, edit.newText)
              : spliceIntoEngine(joined, edit.oldText, edit.newText),
        whole: true,
      }
    }
  }
  const container = objects
    .map((o) => ({ o, cover: rectCoverage(o.bounds, edit.rect) }))
    .filter((c) => c.cover >= 0.5)
    .sort((a, b) => b.cover - a.cover)[0]?.o
  if (container) {
    const raw = container.text
    const eng = foldMap(raw)
    const target = foldMap(edit.oldText)
    const at = bestOccurrence(container, eng, target.units, edit.rect)
    if (at >= 0) {
      const rawStart = eng.idx[at]!
      // Slice to the END of the last matched unit, not the next unit's start: the gap
      // between them is boundary whitespace that belongs to the untouched suffix. Folding
      // it into the fragment let a style-only edit (oldText === newText) eat the space —
      // spliceIntoEngine's retained suffix is empty then, so the gap survived nowhere.
      const rawEnd = eng.end[at + target.units.length - 1]!
      const fragment = spliceIntoEngine(raw.slice(rawStart, rawEnd), edit.oldText, edit.newText)
      return {
        matches: [container],
        newText: raw.slice(0, rawStart) + fragment + raw.slice(rawEnd),
        whole: false,
        fragment: { start: rawStart, end: rawEnd, text: fragment },
      }
    }
  }
  const rescued = matchByText(objects, edit)
  if (rescued) return rescued
  return { reason: 'the edited text could not be located on the page' }
}

const readHeapU32 = (m: Pdfium, ptr: number) =>
  m.HEAPU8[ptr]! +
  m.HEAPU8[ptr + 1]! * 0x100 +
  m.HEAPU8[ptr + 2]! * 0x10000 +
  m.HEAPU8[ptr + 3]! * 0x1000000

/** Decoded font-program bytes of an embedded font, null when not embedded/readable */
function embeddedFontData(m: Pdfium, font: number): Buffer | null {
  if (!font || !m._FPDFFont_GetIsEmbedded(font)) return null
  const lenPtr = m._malloc(4)
  try {
    if (!m._FPDFFont_GetFontData(font, 0, 0, lenPtr)) return null
    const len = readHeapU32(m, lenPtr)
    if (!len) return null
    const buf = m._malloc(len)
    try {
      if (!m._FPDFFont_GetFontData(font, buf, len, lenPtr)) return null
      return Buffer.from(m.HEAPU8.subarray(buf, buf + len))
    } finally {
      m._free(buf)
    }
  } finally {
    m._free(lenPtr)
  }
}

/** UTF-8 string via a two-pass FPDFFont_Get*Name call (returned length includes the NUL) */
function fontString(m: Pdfium, read: (buf: number, len: number) => number): string {
  const len = read(0, 0)
  if (len <= 1) return ''
  const buf = m._malloc(len)
  try {
    read(buf, len)
    return Buffer.from(m.HEAPU8.subarray(buf, buf + len - 1)).toString()
  } finally {
    m._free(buf)
  }
}

const STANDARD_LATIN_FONTS = new Set([
  'Helvetica',
  'Helvetica-Bold',
  'Helvetica-Oblique',
  'Helvetica-BoldOblique',
  'Times-Roman',
  'Times-Bold',
  'Times-Italic',
  'Times-BoldItalic',
  'Courier',
  'Courier-Bold',
  'Courier-Oblique',
  'Courier-BoldOblique',
])

const WIN_ANSI_HIGH = '€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ'

export function winAnsiCovers(text: string): boolean {
  for (const ch of text) {
    const cp = ch.codePointAt(0)!
    if ((cp >= 0x20 && cp <= 0x7e) || (cp >= 0xa0 && cp <= 0xff)) continue
    if (!WIN_ANSI_HIGH.includes(ch)) return false
  }
  return true
}

export function keptStandardFont(
  name: string,
  embedded: boolean,
  edit: Pick<TextEditInput, 'newFont' | 'newItalic'>,
  drawn: string,
): string | null {
  if (embedded || edit.newFont || edit.newItalic) return null
  if (!STANDARD_LATIN_FONTS.has(name)) return null
  return winAnsiCovers(drawn) ? name : null
}

function loadStandardFont(m: Pdfium, doc: number, name: string): number {
  const ptr = m._malloc(name.length + 1)
  try {
    for (let i = 0; i < name.length; i++) m.HEAPU8[ptr + i] = name.charCodeAt(i)
    m.HEAPU8[ptr + name.length] = 0
    return m._FPDFText_LoadStandardFont(doc, ptr)
  } finally {
    m._free(ptr)
  }
}

class UndrawableTextError extends Error {}

/** Subset an installed face at the style `ps` names. A variable face is instanced
    there and renamed `name`, so the PDF's BaseFont — and the next edit of the run,
    which reads it — says the weight the run is drawn in. */
async function subsetAtStyle(face: Buffer, drawn: string, ps: string, name = ps): Promise<Buffer> {
  const pins = variationFor(face, ps)
  const sub = await subsetTtf(face, drawn, pins)
  // hb-subset falls back unpinned on a face it cannot instance: keep that one's name
  return pins && tableOffset(sub, 'fvar') < 0 ? renameInstance(sub, name) : sub
}

/** The PostScript name of a run's face with an italic toggle on: 'Inter-SemiBold' →
    'Inter-SemiBoldItalic', 'Inter-Regular' → 'Inter-Italic' */
const italicName = (ps: string): string => {
  const base = ps.replace(/Regular$/i, '')
  return base.endsWith('-') || !base.includes('-')
    ? `${base.replace(/-$/, '')}-Italic`
    : `${base}Italic`
}

/** Style words a static instance appends to its legacy family name */
const FAMILY_STYLE_WORDS =
  /\b(regular|italic|oblique|thin|hairline|(extra|ultra) ?light|light|book|medium|(semi|demi|extra|ultra) ?bold|bold|black|heavy)\b/gi

/** The installed face of a document font. A static instance cut from a variable
    family names its family with the weight ("Inter SemiBold", BaseFont
    Inter-SemiBold) while the installed variable file answers only to "Inter":
    when the names as given miss, retry the family without its style words and
    the PostScript name's family part. */
function findInstalledFace(ps: string, family: string): Buffer | null {
  const upright = !/italic|oblique/i.test(ps)
  // A weight word alone ties the family's upright and italic variable files; an
  // upright run asks again with Regular so the slant does not come along
  const keepUpright = (face: Buffer, f: string): Buffer =>
    upright && isItalicFace(face) ? (findSystemFont(`${ps}-Regular`, f) ?? face) : face
  const direct = findSystemFont(ps, family)
  if (direct) return keepUpright(direct, family)
  const bare = family.replace(FAMILY_STYLE_WORDS, ' ').replace(/\s+/g, ' ').trim()
  const dash = ps.indexOf('-')
  const psFamily = dash > 0 ? ps.slice(0, dash) : ''
  for (const f of [bare, psFamily]) {
    if (!f || f === family) continue
    const face = findSystemFont(ps, f)
    if (face) return keepUpright(face, f)
  }
  return null
}

/** A fragment match rewrites its container, which the paragraph position overrides would drag */
const unplaced = (edit: TextEditInput, whole: boolean): TextEditInput =>
  whole
    ? edit
    : {
        ...edit,
        origin: undefined,
        lineLeading: undefined,
        lineXOffsets: undefined,
        lineBaselines: undefined,
      }

const runPsName = (m: Pdfium, font: number): string =>
  fontString(m, (b, l) => m._FPDFFont_GetBaseFontName(font, b, l)).replace(/^[A-Z]{6}\+/, '')

const runIsSerif = (m: Pdfium, font: number): boolean =>
  !!font &&
  isSerifFontName(
    `${runPsName(m, font)} ${fontString(m, (b, l) => m._FPDFFont_GetFamilyName(font, b, l))}`,
  )

/** Mirrors the faces resolveRebuildFont tries before the fallback */
function keptFaces(
  m: Pdfium,
  fonts: readonly number[],
  edit: TextEditInput,
): (text: string) => boolean {
  const present = (faces: (Buffer | null)[]) => faces.filter((f): f is Buffer => f !== null)
  if (edit.newFont) {
    const styles: EditFontStyle[] = ['regular', 'bold', 'italic', 'bolditalic']
    const chosen = present(styles.map((s) => loadEditFont(edit.newFont!, s)))
    return (text) => chosen.some((f) => fontCoversText(f, text))
  }
  const own = fonts.map((font) => {
    const ps = runPsName(m, font)
    const family = fontString(m, (b, l) => m._FPDFFont_GetFamilyName(font, b, l))
    const named = (name: string) => (name || family ? findInstalledFace(name, family) : null)
    // An italic rebuild draws in the family's installed italic face when it has one
    const italic = edit.newItalic
      ? [
          named(`${ps}-italic`),
          named(`${ps.replace(/bolditalic|bold|italic|oblique/gi, '')}-italic`),
        ]
      : []
    return {
      ps,
      embedded: !!m._FPDFFont_GetIsEmbedded(font),
      faces: present([embeddedFontData(m, font), named(ps), ...italic]),
    }
  })
  return (text) =>
    own.some(
      (o) =>
        keptStandardFont(o.ps, o.embedded, edit, text) !== null ||
        o.faces.some((f) => fontCoversText(f, text)),
    )
}

/** Chars the run already showed count as drawable unless a restyle redraws all of it */
function substituteFor(
  m: Pdfium,
  objects: PageTextObj[],
  plan: PlannedMatch,
  edit: TextEditInput,
): TextEditValidation['substitute'] {
  const { matches, newText, whole } = plan
  if (edit.translate || !newText.trim()) return undefined
  const eff = unplaced(edit, whole)
  if (canReuseFont(eff, newText, matches, objects, whole)) return undefined
  // A fragment the save may split off its container can keep its font too
  if (plan.fragment && canReuseFont(eff, plan.fragment.text, matches, objects, true)) {
    return undefined
  }
  // The save picks faces per styled stretch, so a face named here could be wrong: miss the note instead
  if (
    editStyleRuns(edit)?.some(
      (r) => r.font !== undefined || r.bold !== undefined || r.italic !== undefined,
    )
  ) {
    return undefined
  }
  const restyled =
    edit.reveal === true ||
    edit.newFontSize !== undefined ||
    edit.newFont !== undefined ||
    !!edit.newBold ||
    !!edit.newItalic
  const shown = new Set(restyled ? '' : matches.map((t) => t.text).join(''))
  const fonts = [...new Set(matches.map((t) => t.font).filter((f) => f))]
  const drawn = newText.replace(/\s/g, '')
  const typed = [...new Set(drawn)].filter((ch) => !shown.has(ch))
  const draws = keptFaces(m, fonts, edit)
  // A chosen font draws the whole text or none of it; the run's own faces go by char
  const chars = (
    edit.newFont ? (draws(typed.join('')) ? [] : typed) : typed.filter((ch) => !draws(ch))
  ).join('')
  if (!chars) return undefined
  const serif = !edit.newFont && fonts.some((f) => runIsSerif(m, f))
  const face = fallbackFontFor(drawn, serif) ?? fallbackFontFor(chars, serif)
  const name = face && familyName(face)
  return name ? { chars, face: name } : undefined
}

/** Rebuild font plus whether bold must be synthesized by stroking. A bold toggle on
    "keep original" never swaps the face: the same glyphs with a thin same-color
    stroke keep every advance, so the surrounding layout survives (a bold face file
    reflows the line). Only an explicit edit-font choice loads a real bold variant. */
async function resolveRebuildFont(
  m: Pdfium,
  font: number,
  edit: TextEditInput,
  newText: string,
  /** Throw UndrawableTextError instead of reaching for a generic fallback face */
  ownFaceOnly = false,
): Promise<{ bytes: Buffer; syntheticBold: boolean }> {
  const drawn = newText.replace(/\n/g, '')
  // The run's own face being bold only matters when that face is kept
  const wantBold = !!edit.newBold && (!!edit.newFont || !(font && faceIsBold(m, font)))
  const done = (bytes: Buffer) => ({ bytes, syntheticBold: wantBold })
  const style: EditFontStyle =
    edit.newFont && wantBold && edit.newItalic
      ? 'bolditalic'
      : edit.newFont && wantBold
        ? 'bold'
        : edit.newItalic
          ? 'italic'
          : 'regular'
  if (edit.newFont) {
    // Style variant first, base face as the degrade (never fail the edit over style)
    for (const s of style === 'regular' ? (['regular'] as const) : ([style, 'regular'] as const)) {
      const chosen = loadEditFont(edit.newFont, s)
      if (chosen && fontCoversText(chosen, drawn)) {
        const sub = await subsetAtStyle(chosen, drawn, editFontQuery(edit.newFont, s))
        // A family lookup hands back its nearest face, which may lack the weight:
        // the face's own weight class says whether bold still needs the stroke
        const weight = weightClass(sub)
        const gotBold = weight !== null ? weight >= 600 : s === 'bold' || s === 'bolditalic'
        let bytes: Buffer
        try {
          // An installed family may be CFF-flavored: same viewer fix as the fallbacks
          bytes = identityCffCharset(sub)
        } catch {
          if (!isTruetype(sub)) continue
          bytes = sub
        }
        return { bytes, syntheticBold: wantBold && !gotBold }
      }
    }
  } else if (font) {
    if (style !== 'regular') {
      // Style override on "keep original": the embedded subset is the base face, so
      // ask the installed index for the family's matching variant — appending the
      // style word to the PS name merges with any tokens it already carries
      const ps = fontString(m, (b, l) => m._FPDFFont_GetBaseFontName(font, b, l)).replace(
        /^[A-Z]{6}\+/,
        '',
      )
      const family = fontString(m, (b, l) => m._FPDFFont_GetFamilyName(font, b, l))
      if (ps || family) {
        // The combined query merges inherited and requested tokens; when the combined
        // face is missing they tie, and the ranker may hand back the original face —
        // a silent no-op for the toggle. Detect that (byte-equal to the plain-PS
        // lookup) and retry with the requested style alone, so the user's latest
        // toggle wins over the run's inherited style.
        // The style the rebuilt run is drawn in: the run's own tokens plus the toggle,
        // whichever lookup finds the face (a variable face is pinned to it)
        const query = `${ps}-${style}`
        let sys = findInstalledFace(query, family)
        const original = findInstalledFace(ps, family)
        // A run whose face already carries the requested style makes the combined
        // lookup legitimately return that face — that is a hit, not a no-op
        const psTokens = (ps.toLowerCase().match(/bolditalic|bold|italic|oblique/g) ?? []).flatMap(
          (t) => (t === 'bolditalic' ? ['bold', 'italic'] : t === 'oblique' ? ['italic'] : [t]),
        )
        const wanted = style === 'bolditalic' ? ['bold', 'italic'] : [style]
        const alreadyStyled = wanted.every((t) => psTokens.includes(t))
        // One variable file answering both lookups still draws the style through its
        // slant/italic axis: only a static face handed back unchanged is a no-op
        const sameStyle = (a: Buffer, aPs: string, b: Buffer, bPs: string) =>
          a.equals(b) &&
          JSON.stringify(variationFor(a, aPs)) === JSON.stringify(variationFor(b, bPs))
        if (!alreadyStyled && sys && original && sameStyle(sys, query, original, ps)) {
          const stripped = ps.replace(/bolditalic|bold|italic|oblique/gi, '')
          const alt = findInstalledFace(`${stripped}-${style}`, family)
          sys = alt && !sameStyle(alt, query, original, ps) ? alt : null
        }
        if (sys && fontCoversText(sys, drawn)) {
          try {
            return done(
              identityCffCharset(
                await subsetAtStyle(sys, drawn, query, style === 'italic' ? italicName(ps) : query),
              ),
            )
          } catch {
            /* charset not rewritable: degrade to the base face below */
          }
        }
      }
    }
    const embedded = embeddedFontData(m, font)
    // Already a subset: re-subsetting a GID-remapped face buys nothing and risks breakage.
    // Bare-CFF font programs (FontFile3 without an sfnt wrapper) have no cmap and fail
    // the coverage check, falling through to the name lookup.
    if (embedded && fontCoversText(embedded, drawn)) {
      try {
        return done(identityCffCharset(embedded))
      } catch {
        /* charset not rewritable: try the installed face instead */
      }
    }
    const ps = fontString(m, (b, l) => m._FPDFFont_GetBaseFontName(font, b, l)).replace(
      /^[A-Z]{6}\+/,
      '',
    )
    const family = fontString(m, (b, l) => m._FPDFFont_GetFamilyName(font, b, l))
    if (ps || family) {
      // An installed variable face draws its default instance unless pinned to the
      // style the PDF names (Inter-SemiBold from a single Inter variable file)
      const sys = findInstalledFace(ps, family)
      if (sys && fontCoversText(sys, drawn)) {
        try {
          return done(identityCffCharset(await subsetAtStyle(sys, drawn, ps)))
        } catch {
          /* charset not rewritable: fall back */
        }
      }
    }
  }
  if (ownFaceOnly) throw new UndrawableTextError('the face cannot draw the replacement')
  const fallback = fallbackFontFor(drawn, !edit.newFont && runIsSerif(m, font))
  // No face covers the text (emoji, rare CJK extensions — or a machine with none of
  // the fallback fonts): embedding missing glyphs would fail read-back verification
  // and block the whole save — reject this one edit instead (it is reported as
  // skipped with this reason, everything else saves)
  if (!fallback) {
    throw new UndrawableTextError('the replacement contains characters no available font can draw')
  }
  // The full-index scan can land on a variable face: draw it at the run's weight
  const runPs =
    font && !edit.newFont ? fontString(m, (b, l) => m._FPDFFont_GetBaseFontName(font, b, l)) : ''
  const sub = await subsetTtf(fallback, drawn, variationFor(fallback, runPs))
  try {
    // CFF-flavored fallbacks (e.g. PingFang) need the charset rewrite for viewer
    // compat; a no-op for TrueType faces
    return done(identityCffCharset(sub))
  } catch {
    // TrueType subsets never needed the rewrite, so the raw subset is safe. A CFF
    // subset without it can save fine yet render BLANK in viewers that resolve CID
    // through the charset (Acrobat) — reject this edit (reported as skipped with
    // this reason) instead of embedding bytes that look saved but display nothing.
    if (isTruetype(sub)) return done(sub)
    throw new Error('the fallback font for this text could not be embedded')
  }
}

/** The run's own face already carries weight (by PostScript name): stroking it again
    would over-embolden, and a bold toggle on it is a no-op today as well */
function faceIsBold(m: Pdfium, font: number): boolean {
  const ps = fontString(m, (b, l) => m._FPDFFont_GetBaseFontName(font, b, l))
  return /bold|black|heavy|semibold|demibold|extrabold|ultrabold/i.test(ps)
}

/** Stroke attributes carried over from the edited run, so a re-edit of a synthetic-bold
    run (or an authored outline) keeps its look. `sameAsFill` = the stroke tracked the
    fill color, so a recolor moves both. */
interface InheritedStroke {
  mode: number
  color: readonly [number, number, number, number]
  width: number
  sameAsFill: boolean
}

function readStroke(m: Pdfium, obj: number): InheritedStroke | null {
  const mode = m._FPDFTextObj_GetTextRenderMode(obj)
  if (mode !== FPDF_TEXTRENDERMODE_FILL_STROKE && mode !== FPDF_TEXTRENDERMODE_FILL_STROKE_CLIP)
    return null
  const ptr = m._malloc(36)
  try {
    if (!m._FPDFPageObj_GetStrokeColor(obj, ptr, ptr + 4, ptr + 8, ptr + 12)) return null
    const color = [0, 4, 8, 12].map((o) => m.HEAPU8[ptr + o]!) as [number, number, number, number]
    const width = m._FPDFPageObj_GetStrokeWidth(obj, ptr + 16) ? m.HEAPF32[(ptr + 16) >> 2]! : 0
    const hasFill = m._FPDFPageObj_GetFillColor(obj, ptr + 20, ptr + 24, ptr + 28, ptr + 32)
    const sameAsFill = !!hasFill && [20, 24, 28].every((o, i) => m.HEAPU8[ptr + o] === color[i])
    return { mode, color, width, sameAsFill }
  } finally {
    m._free(ptr)
  }
}

/** Fill+stroke the glyphs: bold without touching the face or the advances */
function strokeObject(
  m: Pdfium,
  obj: number,
  color: readonly [number, number, number, number],
  width: number,
  mode = FPDF_TEXTRENDERMODE_FILL_STROKE,
): void {
  m._FPDFTextObj_SetTextRenderMode(obj, mode)
  m._FPDFPageObj_SetStrokeColor(obj, color[0], color[1], color[2], color[3])
  m._FPDFPageObj_SetStrokeWidth(obj, width)
  m._FPDFPageObj_SetLineJoin(obj, FPDF_LINEJOIN_ROUND)
}

/** `emPt` = rendered em in page units (font size × matrix scale) */
const syntheticBoldWidth = (emPt: number) => emPt * SYNTHETIC_BOLD_STROKE_EM

function fillColorOf(m: Pdfium, obj: number): readonly [number, number, number, number] {
  const ptr = m._malloc(16)
  try {
    if (!m._FPDFPageObj_GetFillColor(obj, ptr, ptr + 4, ptr + 8, ptr + 12)) return [0, 0, 0, 255]
    const c = [0, 4, 8, 12].map((o) => m.HEAPU8[ptr + o]!) as [number, number, number, number]
    if (c[3] === 0) c[3] = 255
    return c
  } finally {
    m._free(ptr)
  }
}

function renderedEm(m: Pdfium, obj: number): number {
  const ptr = m._malloc(24)
  try {
    const size = m._FPDFTextObj_GetFontSize(obj, ptr) ? m.HEAPF32[ptr >> 2]! : 1
    if (!m._FPDFPageObj_GetMatrix(obj, ptr)) return size
    return size * Math.hypot(m.HEAPF32[ptr >> 2]!, m.HEAPF32[(ptr >> 2) + 1]!)
  } finally {
    m._free(ptr)
  }
}

/** Extra leading between stacked lines, multiple of the font size (matches the preview CSS) */
const LINE_GAP = 1.2

type Rgb = readonly [number, number, number]

/** Selection-level style of one planned char; every field absent = inherit the
    whole-edit override (newColor / newFont / newFontSize / newBold / newItalic),
    which in turn inherits the original run. */
export interface RunStyle {
  color?: Rgb
  font?: string
  size?: number
  bold?: boolean
  italic?: boolean
  /** Engine-internal: the pdfium font of the original text the char came from */
  srcFace?: number
}

/** Identity key for segmentation — style objects are compared by value, not reference
    (overlaying preserved colors under user runs builds fresh objects per char) */
const styleKeyOf = (s: RunStyle | null): string =>
  s
    ? [
        s.color ? s.color.join(',') : '',
        s.font ?? '',
        s.size ?? '',
        s.bold === undefined ? '' : s.bold ? 1 : 0,
        s.italic === undefined ? '' : s.italic ? 1 : 0,
        s.srcFace ?? '',
      ].join('|')
    : ''

/** True when the style needs its own face or size — such chars can never ride on a
    kept (merely translated) object; only pure fill overrides can. */
const styledBeyondColor = (s: RunStyle | null): boolean =>
  !!s &&
  (s.font !== undefined || s.size !== undefined || s.bold !== undefined || s.italic !== undefined)

/** The edit's selection-level runs: styleRuns, or legacy colorRuns from older senders */
const editStyleRuns = (
  edit: Pick<TextEditInput, 'colorRuns' | 'styleRuns'>,
): NonNullable<TextEditInput['styleRuns']> | undefined => edit.styleRuns ?? edit.colorRuns

/** Per-code-unit segment styles for the engine's planned text, aligned from the user's
    newText through the NFKC fold: the splice swaps unedited codepoints back to engine
    variants and a fragment match wraps container text around the replacement, so raw
    offsets do not transfer. null = no run styling applies (or unalignable — the caller
    degrades to a uniform rebuild). */
export function plannedCharStyles(
  edit: Pick<TextEditInput, 'newText' | 'colorRuns' | 'styleRuns'>,
  plannedText: string,
): (RunStyle | null)[] | null {
  const runs = editStyleRuns(edit)
  if (!runs || runs.length === 0) return null
  const user = foldMap(edit.newText)
  const planned = foldMap(plannedText)
  const off = indexOfUnits(planned.units, user.units)
  if (off < 0) return null
  // One style object per run so same-run chars group by reference too
  const styles = runs.map((r): RunStyle => ({
    color: r.color,
    font: r.font,
    size: r.size,
    bold: r.bold,
    italic: r.italic,
  }))
  const styleAt = (i: number): RunStyle | null => {
    for (const [ri, r] of runs.entries()) if (i >= r.start && i < r.end) return styles[ri]!
    return null
  }
  const out: (RunStyle | null)[] = new Array<RunStyle | null>(plannedText.length).fill(null)
  for (let u = 0; u < user.units.length; u++) {
    const s = styleAt(user.idx[u]!)
    if (!s) continue
    const p = u + off
    for (let k = planned.idx[p]!; k < planned.end[p]!; k++) out[k] = s
  }
  // Whitespace carries no ink and no fold unit: attach it to the preceding char's
  // segment so a styled word keeps its trailing space
  for (let k = 1; k < out.length; k++) {
    if (out[k] === null && plannedText[k] !== '\n' && /\s/.test(plannedText[k]!)) {
      out[k] = out[k - 1]!
    }
  }
  return out.some((s) => s !== null) ? out : null
}

/** Per-code-unit fill colors of `targetText` inherited from the matched objects.
    The rebuild removes and repaints every matched object, so colors an earlier
    edit saved into the run (selection colors = one object per color) must ride
    along or the next edit silently flattens them to the anchor color. Alignment
    is by folded unit rank: the planned text keeps the engine's units for the
    unchanged head and tail, so common prefix/suffix units pair 1:1 with the
    engine's and inherit their object's color; the edited middle stays null (the
    base color, or the user's explicit runs overlaid by the caller). null when
    the matches all share one fill — nothing worth preserving. */
function matchCharColors(
  m: Pdfium,
  matches: PageTextObj[],
  targetText: string,
): (Rgb | null)[] | null {
  if (matches.length < 2) return null
  const colPtr = m._malloc(16)
  const byKey = new Map<string, Rgb>()
  const colorOf = new Map<PageTextObj, Rgb | null>()
  try {
    for (const t of matches) {
      if (!m._FPDFPageObj_GetFillColor(t.obj, colPtr, colPtr + 4, colPtr + 8, colPtr + 12)) {
        colorOf.set(t, null)
        continue
      }
      const rgb = [0, 4, 8].map((off) => m.HEAPU8[colPtr + off]!) as unknown as Rgb
      const key = rgb.join(',')
      // Canonical instance per RGB so segmentLine's reference grouping merges
      // adjacent same-color spans that came from different objects
      const c = byKey.get(key) ?? rgb
      byKey.set(key, c)
      colorOf.set(t, c)
    }
  } finally {
    m._free(colPtr)
  }
  if (byKey.size <= 1) return null
  const engUnits: string[] = []
  const engColors: (Rgb | null)[] = []
  for (const t of readingOrder(matches)) {
    const units = foldMap(t.text).units
    const c = colorOf.get(t) ?? null
    for (const u of units) {
      engUnits.push(u)
      engColors.push(c)
    }
  }
  const tgt = foldMap(targetText)
  let p = 0
  const maxP = Math.min(tgt.units.length, engUnits.length)
  while (p < maxP && tgt.units[p] === engUnits[p]) p++
  let s = 0
  const maxS = maxP - p
  while (s < maxS && tgt.units[tgt.units.length - 1 - s] === engUnits[engUnits.length - 1 - s]) s++
  const shift = engUnits.length - tgt.units.length
  const out: (Rgb | null)[] = new Array<Rgb | null>(targetText.length).fill(null)
  let any = false
  for (let u = 0; u < tgt.units.length; u++) {
    const c = u < p ? engColors[u]! : u >= tgt.units.length - s ? engColors[u + shift]! : null
    if (!c) continue
    for (let k = tgt.idx[u]!; k < tgt.end[u]!; k++) out[k] = c
    any = true
  }
  return any ? out : null
}

/**
 * The face each char of `targetText` is drawn in, as a pdfium font, or null for the
 * run's own face `base`. A char outside the edited stretch keeps the face of the
 * original object it came from; typed text takes the face of the text it joins: the
 * char before it on its line, at a line start the one after. Null when every char
 * draws in `base`.
 */
function matchCharFaces(
  matches: PageTextObj[],
  targetText: string,
  base: number,
): (number | null)[] | null {
  if (matches.every((t) => t.font === matches[0]!.font)) return null
  const engUnits: string[] = []
  const engFaces: number[] = []
  for (const t of readingOrder(matches)) {
    for (const u of foldMap(t.text).units) {
      engUnits.push(u)
      engFaces.push(t.font)
    }
  }
  const tgt = foldMap(targetText)
  let p = 0
  const maxP = Math.min(tgt.units.length, engUnits.length)
  while (p < maxP && tgt.units[p] === engUnits[p]) p++
  let s = 0
  const maxS = maxP - p
  while (s < maxS && tgt.units[tgt.units.length - 1 - s] === engUnits[engUnits.length - 1 - s]) s++
  const shift = engUnits.length - tgt.units.length
  const out: (number | null)[] = new Array<number | null>(targetText.length).fill(null)
  for (let u = 0; u < tgt.units.length; u++) {
    const f = u < p ? engFaces[u]! : u >= tgt.units.length - s ? engFaces[u + shift]! : null
    if (f === null) continue
    for (let k = tgt.idx[u]!; k < tgt.end[u]!; k++) out[k] = f
  }
  // Typed text and spaces join their neighbour on the line
  let lineStart = 0
  for (const line of targetText.split('\n')) {
    const lineEnd = lineStart + line.length
    let prev: number | null = null
    for (let k = lineStart; k < lineEnd; k++) {
      if (out[k] === null) out[k] = prev
      else prev = out[k]!
    }
    let next: number | null = null
    for (let k = lineEnd - 1; k >= lineStart; k--) {
      if (out[k] === null) out[k] = next
      else next = out[k]!
    }
    lineStart = lineEnd + 1
  }
  for (let k = 0; k < out.length; k++) if (out[k] === base) out[k] = null
  return out.some((f) => f !== null) ? out : null
}

/** User selection styles overlaid on the run's own preserved colors (a styled range
    without an explicit color keeps the preserved fill underneath); whitespace joins
    the preceding char's segment (it carries no ink of its own). */
function overlayStyles(
  baseColors: (Rgb | null)[] | null,
  over: (RunStyle | null)[] | null,
  text: string,
): (RunStyle | null)[] | null {
  if (!baseColors && !over) return null
  const out: (RunStyle | null)[] = new Array<RunStyle | null>(text.length).fill(null)
  const colorOnly = new Map<Rgb, RunStyle>()
  for (let k = 0; k < text.length; k++) {
    const b = baseColors?.[k] ?? null
    const o = over?.[k] ?? null
    if (o) {
      out[k] = o.color === undefined && b ? { ...o, color: b } : o
    } else if (b) {
      let s = colorOnly.get(b)
      if (!s) colorOnly.set(b, (s = { color: b }))
      out[k] = s
    }
  }
  for (let k = 1; k < out.length; k++) {
    if (out[k] === null && text[k] !== '\n' && /\s/.test(text[k]!)) out[k] = out[k - 1]!
  }
  return out.some((s) => s !== null) ? out : null
}

interface LineSeg {
  text: string
  style: RunStyle | null
  /** Text-space x of the segment start in PDF pt (each preceding segment measured
      with its own face and size) */
  xPt: number
}

/** Split one rebuilt line at style boundaries, positioning each segment by the advance
    of the text before it. `advancePt` measures one codepoint in text-space pt with the
    face and size that will actually draw it — from the loaded PDFium font, not the raw
    font bytes: embedded subsets routinely strip cmap/hmtx, which made a bytes-parsing
    measurement fail and silently discard the selection styling. A char that still
    cannot be measured degrades to a single base-style segment — a uniform line beats
    guessed positions. */
function segmentLine(
  line: string,
  styles: (RunStyle | null)[] | null,
  advancePt: (cp: number, style: RunStyle | null) => number | null,
): LineSeg[] {
  const whole: LineSeg[] = [{ text: line, style: null, xPt: 0 }]
  if (!styles) return whole
  // Group per codepoint (advances count surrogate pairs once) by per-code-unit style
  const groups: { text: string; style: RunStyle | null; key: string }[] = []
  let cu = 0
  for (const ch of line) {
    const s = styles[cu] ?? null
    const key = styleKeyOf(s)
    const last = groups[groups.length - 1]
    if (last && last.key === key) last.text += ch
    else groups.push({ text: ch, style: s, key })
    cu += ch.length
  }
  if (groups.length <= 1) {
    return groups.length ? groups.map((g) => ({ text: g.text, style: g.style, xPt: 0 })) : whole
  }
  const segs: LineSeg[] = []
  let x = 0
  for (const g of groups) {
    segs.push({ text: g.text, style: g.style, xPt: x })
    for (const ch of g.text) {
      const a = advancePt(ch.codePointAt(0)!, g.style)
      if (a === null) return whole
      x += a
    }
  }
  return segs
}

/** One original text object the rebuild keeps (translated, not redrawn) */
interface KeepPlanObj {
  src: PageTextObj
  /** Code-unit range in newText this object's characters cover */
  startK: number
  endK: number
  /** Advance width in page units (sum of the chars' loose boxes) */
  advW: number
  /** Original baseline origin of the first char (page space) */
  origX: number
  origY: number
  /** Fill override for the whole object; null = keep its own fill */
  color: Rgb | null
  /** Whitespace glyphs the object itself draws before / after its first / last
      non-space char (inside advW, outside startK..endK): the neighbouring redrawn
      stretch must not draw or advance over them again */
  leadingWs: number
  trailingWs: number
}

/** Signal to abandon the object-preserving build and fall back to a full redraw */
class PreserveAbort extends Error {}

/** Detect whitespace edits at the boundaries of the user's change. The keep-plan
    alignment works on space-free folded units, so a space-only edit (deleting the
    gap in "phon e") changes no unit at all: every object would land in the common
    prefix/suffix, be kept verbatim, and be re-placed at its original spacing —
    silently undoing the edit (space chars the objects carry would survive too).
    Diff old/new with spaces kept; when the first (last) divergence sits on a space
    unit, report how many non-space units before (after) it may still be kept — one
    less than the full common run, so the glyph adjacent to the edited seam is
    redrawn, which closes/opens the gap and drops any removed space chars.
    Returns null when the texts are identical or no boundary touches whitespace. */
export function wsEditClamp(
  oldText: string,
  newText: string,
): { headNS: number | null; tailNS: number | null } | null {
  const o = foldMap(oldText, true)
  const n = foldMap(newText, true)
  let pw = 0
  const maxPw = Math.min(o.units.length, n.units.length)
  while (pw < maxPw && o.units[pw] === n.units[pw]) pw++
  if (pw === o.units.length && pw === n.units.length) return null
  let sw = 0
  const maxSw = maxPw - pw
  while (sw < maxSw && o.units[o.units.length - 1 - sw] === n.units[n.units.length - 1 - sw]) sw++
  // Boundary units come from the diverging window only. A pure insertion leaves one
  // side's window empty (pw + sw covers it entirely); indexing that side would read
  // a RETAINED unit — a space in the unchanged prefix/suffix then faked a
  // "whitespace edit" and clamped the seam-adjacent glyph into the redraw, which
  // fails outright when that glyph is undrawable (PUA icon runs).
  const winUnit = (fm: { units: string[] }, i: number): string | undefined =>
    pw < fm.units.length - sw ? fm.units[i] : undefined
  const headWs = winUnit(o, pw) === ' ' || winUnit(n, pw) === ' '
  const tailWs =
    winUnit(o, o.units.length - 1 - sw) === ' ' || winUnit(n, n.units.length - 1 - sw) === ' '
  if (!headWs && !tailWs) return null
  const nonSpace = (units: string[], from: number, to: number) => {
    let c = 0
    for (let i = from; i < to; i++) if (units[i] !== ' ') c++
    return c
  }
  return {
    headNS: headWs ? nonSpace(o.units, 0, pw) - 1 : null,
    tailNS: tailWs ? nonSpace(o.units, o.units.length - sw, o.units.length) - 1 : null,
  }
}

/**
 * Which matched objects can survive the rebuild untouched. A full redraw flattens
 * mixed weights/faces into one located font — unrecoverable for Chrome-print docs
 * whose per-glyph Type3 fonts carry no metadata to even detect bold from. So align
 * the objects against the rebuilt text by folded unit rank and keep every object
 * whose characters all sit in the unchanged head/tail and land on one output line;
 * kept objects are merely translated, only the edited middle is redrawn. Geometry
 * comes from the pre-edit text page (char → object, loose-box advances).
 */
function buildKeepPlan(
  m: Pdfium,
  textPage: number,
  matches: PageTextObj[],
  newText: string,
  charStyles: (RunStyle | null)[] | null,
  newColor: Rgb | undefined,
  edit: Pick<TextEditInput, 'oldText' | 'newText'>,
): KeepPlanObj[] | null {
  const charsOf = new Map<number, number[]>(matches.map((t) => [t.obj, []]))
  const total = m._FPDFText_CountChars(textPage)
  for (let i = 0; i < total; i++) {
    charsOf.get(m._FPDFText_GetTextObject(textPage, i))?.push(i)
  }
  const rectPtr = m._malloc(16)
  const xPtr = m._malloc(8)
  const yPtr = m._malloc(8)
  try {
    const ordered = readingOrder(matches)
    const engUnits: string[] = []
    const unitCount: number[] = []
    const geo: ({
      origX: number
      origY: number
      advW: number
      leadingWs: number
      trailingWs: number
    } | null)[] = []
    for (const t of ordered) {
      const chars = charsOf.get(t.obj) ?? []
      let g: (typeof geo)[number] = null
      // The object's page chars must correspond 1:1 to its extracted codepoints,
      // or advance/origin attribution would silently drift. pdfium appends a
      // synthesized space to the extracted text when a layout gap follows the
      // object (the page char list carries only the real chars), so the trimmed
      // form is accepted too — critical for icon glyphs (PUA codepoints no
      // installed font could redraw), which otherwise land in the redraw text
      // and fail the whole edit on font coverage.
      const cpLen = [...t.text].length
      const trimmedCpLen = [...t.text.replace(/\s+$/, '')].length
      if (chars.length > 0 && (chars.length === cpLen || chars.length === trimmedCpLen)) {
        let advW = 0
        for (const ci of chars) {
          if (!m._FPDFText_GetLooseCharBox(textPage, ci, rectPtr)) {
            advW = NaN
            break
          }
          advW += m.HEAPF32[(rectPtr >> 2) + 2]! - m.HEAPF32[rectPtr >> 2]!
        }
        if (Number.isFinite(advW) && m._FPDFText_GetCharOrigin(textPage, chars[0]!, xPtr, yPtr)) {
          const wsCount = (re: RegExp) => [...(t.text.match(re)?.[0] ?? '')].length
          g = {
            origX: m.HEAPF64[xPtr >> 3]!,
            origY: m.HEAPF64[yPtr >> 3]!,
            advW,
            leadingWs: wsCount(/^\s+/),
            // A synthesized trailing space (trimmed match) is not among the
            // object's chars, so it adds nothing to advW
            trailingWs: chars.length === cpLen ? wsCount(/\s+$/) : 0,
          }
        }
      }
      geo.push(g)
      const units = foldMap(t.text).units
      unitCount.push(units.length)
      engUnits.push(...units)
    }
    const tgt = foldMap(newText)
    let p = 0
    const maxP = Math.min(tgt.units.length, engUnits.length)
    while (p < maxP && tgt.units[p] === engUnits[p]) p++
    // Whitespace-only boundary edits change no fold unit, so p/s alone would keep
    // (and re-place at original spacing) the very objects whose gap the user edited.
    // Clamp the kept regions past the units adjacent to each whitespace-edited seam;
    // fragment matches align the user's units into the container's fold first (off).
    // The head clamp must land before the suffix scan: a space-only edit leaves the
    // unit sequences identical, p covers everything, and s would be capped at 0.
    const ws = wsEditClamp(edit.oldText, edit.newText)
    const oldUnits = ws ? foldMap(edit.oldText).units : []
    const off = !ws
      ? -1
      : engUnits.length === oldUnits.length
        ? 0
        : indexOfUnits(engUnits, oldUnits)
    if (ws && off >= 0 && ws.headNS !== null) p = Math.min(p, Math.max(0, off + ws.headNS))
    let s = 0
    const maxS = maxP - p
    while (s < maxS && tgt.units[tgt.units.length - 1 - s] === engUnits[engUnits.length - 1 - s])
      s++
    if (ws && off >= 0 && ws.tailNS !== null) {
      const extra = engUnits.length - off - oldUnits.length
      s = Math.min(s, Math.max(0, extra + ws.tailNS))
    }
    const shift = engUnits.length - tgt.units.length
    const out: KeepPlanObj[] = []
    let a = 0
    let prevEnd = -1
    for (const [oi, t] of ordered.entries()) {
      const b = a + unitCount[oi]!
      const g = geo[oi]
      const inPrefix = b <= p
      const inSuffix = a >= engUnits.length - s
      if (g && b > a && (inPrefix || inSuffix)) {
        const ua = inPrefix ? a : a - shift
        const startK = tgt.idx[ua]!
        const endK = tgt.end[(inPrefix ? b : b - shift) - 1]!
        if (startK >= prevEnd && endK > startK && !newText.slice(startK, endK).includes('\n')) {
          // Fill override must be uniform across the object, or it needs a split.
          // Face/size overrides can never apply to a kept object at all — a range
          // styled beyond color always redraws (color = undefined skips the keep).
          let color: Rgb | null | undefined = newColor ?? null
          if (!newColor && charStyles) {
            const colorKey = (k: number) => {
              const c = (charStyles[k] ?? null)?.color
              return c ? c.join(',') : ''
            }
            const first = charStyles[startK] ?? null
            color = first?.color ?? null
            for (let k = startK; k < endK; k++) {
              if (styledBeyondColor(charStyles[k] ?? null) || colorKey(k) !== colorKey(startK)) {
                color = undefined
                break
              }
            }
          }
          if (color !== undefined) {
            out.push({
              src: t,
              startK,
              endK,
              advW: g.advW,
              origX: g.origX,
              origY: g.origY,
              color,
              leadingWs: g.leadingWs,
              trailingWs: g.trailingWs,
            })
            prevEnd = endK
          }
        }
      }
      a = b
    }
    return out.length > 0 ? out : null
  } finally {
    for (const ptr of [rectPtr, xPtr, yPtr]) m._free(ptr)
  }
}

async function rebuildRun(
  m: Pdfium,
  doc: number,
  page: number,
  edit: TextEditInput,
  matches: PageTextObj[],
  newText: string,
  textPage: number,
): Promise<boolean> {
  const anchor = matches.reduce((a, b) => (b.bounds[0] < a.bounds[0] ? b : a))
  // An invisible anchor (the OCR bake layer) must not reappear as white glyphs
  // after an edit: the redraw keeps its render mode unless the edit reveals.
  const anchorRenderMode = m._FPDFTextObj_GetTextRenderMode(anchor.obj)
  const matPtr = m._malloc(24)
  const sizePtr = m._malloc(4)
  const colPtr = m._malloc(16)
  const widthPtr = m._malloc(4)
  try {
    m._FPDFPageObj_GetMatrix(anchor.obj, matPtr)
    let matrix = Array.from(m.HEAPF32.subarray(matPtr >> 2, (matPtr >> 2) + 6))
    let fontSize = edit.fontSize
    if (m._FPDFTextObj_GetFontSize(anchor.obj, sizePtr)) fontSize = m.HEAPF32[sizePtr >> 2]!
    if (edit.newFontSize !== undefined && edit.newFontSize > 0) fontSize = edit.newFontSize
    if (edit.origin) {
      // Paragraph rebuild: the renderer measured wrap width, leading and x offsets
      // in PDF user space, so write in user space too — identity matrix at the
      // origin and the renderer's effective size. The anchor's own matrix may carry
      // scale (Tf ~ 1 conventions), which would re-scale the user-space leading and
      // offsets and spread lines apart.
      matrix = [1, 0, 0, 1, edit.origin[0], edit.origin[1]]
      fontSize =
        edit.newFontSize !== undefined && edit.newFontSize > 0 ? edit.newFontSize : edit.fontSize
    }
    const hasColor = m._FPDFPageObj_GetFillColor(
      anchor.obj,
      colPtr,
      colPtr + 4,
      colPtr + 8,
      colPtr + 12,
    )
    // An invisible run's stored fill is white (the bake picks it to survive grey
    // paper and photos); revealing without an explicit color reads as black
    const color: readonly [number, number, number, number] = edit.newColor
      ? [edit.newColor[0], edit.newColor[1], edit.newColor[2], 255]
      : edit.reveal === true
        ? [0, 0, 0, 255]
        : hasColor
          ? ([0, 4, 8, 12].map((off) => m.HEAPU8[colPtr + off]!) as [
              number,
              number,
              number,
              number,
            ])
          : [0, 0, 0, 255]
    // Some producers (Chrome print) leave the object's fill alpha reading as 0 while
    // the glyphs render opaque (the RGB part reads fine). Inheriting that raw 0 drew
    // the rebuilt run fully transparent — visible text must never become invisible.
    if (color[3] === 0) (color as [number, number, number, number])[3] = 255

    // Colors already in the matched run survive underneath the user's selection
    // styles; an explicit whole-edit newColor means "repaint uniformly" and wins.
    const keepColors =
      edit.newColor || edit.reveal === true ? null : matchCharColors(m, matches, newText)
    const charStyles = overlayStyles(keepColors, plannedCharStyles(edit, newText), newText)

    // Object-preserving mode. Whole-edit face/size/style overrides mean "restyle
    // everything" and take the full-redraw path; so does a rotated/skewed matrix
    // (the cursor walk below only models horizontal text). Selection-level style
    // runs are fine: buildKeepPlan redraws any object their ranges touch.
    // A reveal edit rebuilds as visible text, so it always takes the redraw path
    // (the keep plan would translate the original invisible objects as they are)
    const styleOverride =
      edit.reveal === true ||
      edit.newFontSize !== undefined ||
      edit.newFont !== undefined ||
      edit.newBold ||
      edit.newItalic
    const axisAligned =
      Math.abs(matrix[1]!) < 1e-4 && Math.abs(matrix[2]!) < 1e-4 && matrix[0]! > 0 && matrix[3]! > 0
    const keeps =
      !styleOverride && axisAligned
        ? buildKeepPlan(m, textPage, matches, newText, charStyles, edit.newColor, edit)
        : null
    // Each char keeps the face of the original text it came from, and typed text
    // the face of the text it joins: a box that mixes faces ("Bill to" SemiBold
    // over a Regular address) would otherwise redraw every line in the anchor's
    // face. A face, weight or slant picked for the whole edit restyles everything.
    const restyled =
      edit.reveal === true || edit.newFont !== undefined || edit.newBold || edit.newItalic
    const srcFaces = restyled ? null : matchCharFaces(matches, newText, anchor.font)
    const keptAt = (k: number): boolean => !!keeps?.some((kp) => k >= kp.startK && k < kp.endK)

    // Subset the rebuild font to the text it draws only: requiring coverage for kept
    // glyphs (e.g. Type3 PUA codepoints) would fail edits that never touch them, nor
    // for the chars another face draws
    const redrawOnly = (skipKept: boolean): string => {
      let text = ''
      for (let k = 0; k < newText.length; k++)
        if (!(skipKept && keptAt(k)) && (srcFaces?.[k] ?? null) === null) text += newText[k]
      return text
    }

    let font = 0
    let fontSynth = false
    let anyCff = false
    const loadFont = async (
      styleEdit: TextEditInput,
      text: string,
      base: number = anchor.font,
      ownFaceOnly = false,
    ): Promise<{ font: number; synth: boolean }> => {
      const standard = base
        ? keptStandardFont(
            fontString(m, (b, l) => m._FPDFFont_GetBaseFontName(base, b, l)),
            !!m._FPDFFont_GetIsEmbedded(base),
            styleEdit,
            (text.trim() ? text : 'x').replace(/\n/g, ''),
          )
        : null
      if (standard) {
        const f = loadStandardFont(m, doc, standard)
        if (!f) throw new Error('FPDFText_LoadStandardFont failed')
        return { font: f, synth: !!styleEdit.newBold && !faceIsBold(m, base) }
      }
      const { bytes: fontBytes, syntheticBold } = await resolveRebuildFont(
        m,
        base,
        styleEdit,
        text.trim() ? text : 'x',
        ownFaceOnly,
      )
      const fontPtr = m._malloc(fontBytes.length)
      m.HEAPU8.set(fontBytes, fontPtr)
      const f = m._FPDFText_LoadFont(
        doc,
        fontPtr,
        fontBytes.length,
        isTruetype(fontBytes) ? FPDF_FONT_TRUETYPE : FPDF_FONT_TYPE1,
        1,
      )
      m._free(fontPtr)
      if (!f) throw new Error('FPDFText_LoadFont failed')
      anyCff = anyCff || !isTruetype(fontBytes)
      return { font: f, synth: syntheticBold }
    }
    const loadRebuild = async (text: string) => {
      ;({ font, synth: fontSynth } = await loadFont(edit, text))
    }
    // One rebuild font per source face, subset to the chars it draws (kept ones left
    // out while objects are kept). A face that cannot draw its chars itself (a small
    // subset, nothing installed) leaves them to the run's own face, which drew them
    // before — never to a generic fallback. Loaded before the run's face, whose
    // subset must then cover those chars.
    const faceFonts = new Map<number, { font: number; synth: boolean }>()
    const loadFaces = async (skipKept: boolean) => {
      faceFonts.clear()
      if (!srcFaces) return
      const byFace = new Map<number, string>()
      for (let k = 0; k < newText.length; k++) {
        const f = srcFaces[k] ?? null
        if (f === null || (skipKept && keptAt(k))) continue
        byFace.set(f, (byFace.get(f) ?? '') + newText[k])
      }
      for (const [f, text] of byFace) {
        try {
          faceFonts.set(f, await loadFont(edit, text, f, true))
        } catch (err) {
          if (!(err instanceof UndrawableTextError)) throw err
          for (let k = 0; k < srcFaces.length; k++) if (srcFaces[k] === f) srcFaces[k] = null
        }
      }
    }
    await loadFaces(true)
    const inherited = readStroke(m, anchor.obj)
    await loadRebuild(redrawOnly(!!keeps))

    // Effective face/size of a segment style: explicit run fields over the whole-edit
    // overrides (which rebuildFontBytes resolves against the original run)
    const faceOf = (s: RunStyle | null) => ({
      font: s?.font ?? edit.newFont,
      bold: s?.bold ?? !!edit.newBold,
      italic: s?.italic ?? !!edit.newItalic,
    })
    const faceKeyOf = (s: RunStyle | null) => {
      const f = faceOf(s)
      return `${f.font ?? ''}|${f.bold ? 1 : 0}|${f.italic ? 1 : 0}`
    }
    const baseFaceKey = faceKeyOf(null)
    const sizeOf = (s: RunStyle | null) => (s?.size !== undefined && s.size > 0 ? s.size : fontSize)

    // One extra font per distinct non-base face among the styled chars, subset to
    // exactly the text that face draws (styled ranges are never kept, so the set is
    // known up front and survives a PreserveAbort re-load of the base font)
    const styleFonts = new Map<string, { font: number; synth: boolean }>()
    if (charStyles) {
      const byFace = new Map<string, { style: RunStyle; text: string }>()
      for (let k = 0; k < newText.length; k++) {
        const s = charStyles[k] ?? null
        if (!s) continue
        const fk = faceKeyOf(s)
        if (fk === baseFaceKey) continue
        const e = byFace.get(fk)
        if (e) e.text += newText[k]!
        else byFace.set(fk, { style: s, text: newText[k]! })
      }
      for (const [fk, { style, text }] of byFace) {
        const face = faceOf(style)
        styleFonts.set(
          fk,
          await loadFont(
            { ...edit, newFont: face.font, newBold: face.bold, newItalic: face.italic },
            text,
          ),
        )
      }
    }
    // The styles the chars are drawn with: the user's, with each char's source face
    const withFaces = (): (RunStyle | null)[] | null => {
      if (!srcFaces || !srcFaces.some((f) => f !== null && faceFonts.has(f))) return charStyles
      return Array.from(newText, (_, k) => {
        const s = charStyles?.[k] ?? null
        const f = srcFaces[k] ?? null
        return f === null || !faceFonts.has(f) ? s : { ...s, srcFace: f }
      })
    }
    let drawStyles = withFaces()
    const sourceFont = (s: RunStyle | null) =>
      s?.srcFace !== undefined ? faceFonts.get(s.srcFace) : undefined
    const fontFor = (s: RunStyle | null): number =>
      styleFonts.get(faceKeyOf(s))?.font ?? sourceFont(s)?.font ?? font
    const synthFor = (s: RunStyle | null): boolean =>
      styleFonts.get(faceKeyOf(s))?.synth ?? sourceFont(s)?.synth ?? fontSynth

    // Advance of one codepoint in text-space pt, measured with the face and size that
    // will draw it (same unicode→charcode mapping FPDFText_SetText uses)
    const advancePt = (cp: number, s: RunStyle | null): number | null =>
      m._FPDFFont_GetGlyphWidth(fontFor(s), cp, 1, widthPtr)
        ? m.HEAPF32[widthPtr >> 2]! * sizeOf(s)
        : null

    const lineHeight = edit.lineLeading ?? fontSize * LINE_GAP
    const [baseX, baseY] = edit.origin ?? [matrix[4]!, matrix[5]!]
    // Text-space drop of each '\n' line below the first baseline. A uniform leading
    // by default; listed baselines (a box of several paragraphs, each gap kept) are
    // page-space y values, a missing entry one leading below the line before it.
    // Converted back through the matrix's y scale, identity for origin edits.
    const listed = Math.abs(matrix[3]!) > 1e-4 ? edit.lineBaselines : undefined
    const lineYs: number[] = []
    if (listed) {
      newText.split('\n').forEach((_, i) => {
        lineYs.push(listed[i] ?? (i === 0 ? baseY : lineYs[i - 1]! - lineHeight * matrix[3]!))
      })
    }
    const lineDrop = (lineIdx: number): number =>
      listed ? (baseY - lineYs[lineIdx]!) / matrix[3]! : lineIdx * lineHeight
    const newObjs: number[] = []
    const moves: { obj: number; dx: number; dy: number; color: Rgb | null }[] = []
    // Per new object: the kept object preceding it in text order (0 = none), so
    // redrawn fragments can be inserted next to their kept neighbors — otherwise
    // stream-order extraction (copy/paste, pdftotext) reads jumbled text
    const segAnchors: number[] = []
    let lastKeptObj = 0

    const makeSeg = (text: string, x: number, y: number, style: RunStyle | null) => {
      const newObj = m._FPDFPageObj_CreateTextObj(doc, fontFor(style), sizeOf(style))
      const textPtr = utf16Ptr(m, text)
      const ok = m._FPDFText_SetText(newObj, textPtr)
      m._free(textPtr)
      if (!ok) {
        m._FPDFPageObj_Destroy(newObj)
        throw new Error('FPDFText_SetText failed on rebuilt object')
      }
      const lineMatrix = [...matrix]
      lineMatrix[4] = x
      lineMatrix[5] = y
      m.HEAPF32.set(lineMatrix, matPtr >> 2)
      m._FPDFPageObj_SetMatrix(newObj, matPtr)
      const c: readonly [number, number, number, number] = style?.color
        ? [style.color[0], style.color[1], style.color[2], 255]
        : color
      m._FPDFPageObj_SetFillColor(newObj, c[0], c[1], c[2], c[3])
      // An invisible anchor stays invisible unless the edit reveals it: a stroke
      // would put the run in fill+stroke (mode 2) and surface the bake layer's
      // white glyphs on the scanned page.
      const invisibleAnchor =
        anchorRenderMode === FPDF_TEXTRENDERMODE_INVISIBLE && edit.reveal !== true
      if (edit.reveal === true) {
        // explicit reveal: the rebuilt run draws (mode 0 is the default)
      } else if (invisibleAnchor) {
        m._FPDFTextObj_SetTextRenderMode(newObj, FPDF_TEXTRENDERMODE_INVISIBLE)
      }
      const emPt = sizeOf(style) * Math.hypot(matrix[0]!, matrix[1]!)
      if (!invisibleAnchor) {
        if (synthFor(style)) strokeObject(m, newObj, c, syntheticBoldWidth(emPt))
        else if (inherited?.sameAsFill)
          strokeObject(m, newObj, c, syntheticBoldWidth(emPt), inherited.mode)
        else if (inherited)
          strokeObject(m, newObj, inherited.color, inherited.width, inherited.mode)
      }
      newObjs.push(newObj)
      segAnchors.push(lastKeptObj)
    }

    // Full redraw: one text object per line (several when selection styles split
    // it), stepping down one leading per line from the anchor baseline or origin
    // (or onto each line's listed baseline)
    const buildRedraw = () => {
      let lineStart = 0
      for (const [lineIdx, line] of newText.split('\n').entries()) {
        const lineStyles = drawStyles ? drawStyles.slice(lineStart, lineStart + line.length) : null
        lineStart += line.length + 1
        if (!line) continue
        const drop = lineDrop(lineIdx)
        for (const seg of segmentLine(line, lineStyles, advancePt)) {
          if (!seg.text) continue
          // Segment offset is a text-space advance: map it through the matrix's x axis
          const segX = seg.xPt
          makeSeg(
            seg.text,
            baseX + (edit.lineXOffsets?.[lineIdx] ?? 0) + matrix[0]! * segX - matrix[2]! * drop,
            baseY + matrix[1]! * segX - matrix[3]! * drop,
            seg.style,
          )
        }
      }
    }

    // Preserving build: walk each output line with a page-space cursor — kept
    // objects become translations to the cursor, edited stretches are drawn with
    // the rebuild font. Consecutive kept objects carry their ORIGINAL spacing, so
    // untouched (even justified) text keeps its exact layout.
    const buildPreserved = (plan: KeepPlanObj[]) => {
      const sorted = [...plan].sort((a, b) => a.startK - b.startK)
      let ki = 0
      let lineStart = 0
      // Advances/leadings are text-space (Tf) values; map through the matrix's
      // axis scales to walk in page space (scale 1 for origin edits)
      const xScale = matrix[0]!
      const advOf = (ch: string, s: RunStyle | null): number => {
        const a = advancePt(ch.codePointAt(0)!, s)
        if (a !== null) return a * xScale
        if (/\s/.test(ch)) return sizeOf(s) * xScale * 0.28
        throw new PreserveAbort()
      }
      for (const [lineIdx, line] of newText.split('\n').entries()) {
        const lineEnd = lineStart + line.length
        const baseline = baseY - lineDrop(lineIdx) * matrix[3]!
        let cursor = baseX + (edit.lineXOffsets?.[lineIdx] ?? 0)
        let prev: { keep: KeepPlanObj; placedX: number } | null = null
        let k = lineStart
        while (k < lineEnd) {
          const keep = ki < sorted.length && sorted[ki]!.startK === k ? sorted[ki]! : null
          if (keep) {
            if (
              prev &&
              Math.abs(keep.origY - prev.keep.origY) < 0.5 &&
              keep.origX > prev.keep.origX &&
              /^\s*$/.test(newText.slice(prev.keep.endK, keep.startK))
            ) {
              cursor = prev.placedX + (keep.origX - prev.keep.origX)
            }
            moves.push({
              obj: keep.src.obj,
              dx: cursor - keep.origX,
              dy: baseline - keep.origY,
              color: keep.color,
            })
            lastKeptObj = keep.src.obj
            prev = { keep, placedX: cursor }
            cursor += keep.advW
            k = keep.endK
            ki++
            continue
          }
          const runEnd = ki < sorted.length ? Math.min(sorted[ki]!.startK, lineEnd) : lineEnd
          if (runEnd <= k) throw new PreserveAbort()
          // Spaces a kept neighbour draws itself ("Date " kept before "paid") are
          // already in the cursor: drawing them again would open a double gap
          const leadingSpaces = newText.slice(k, runEnd).match(/^\s*/)![0].length
          if (prev && prev.keep.endK === k) k += Math.min(prev.keep.trailingWs, leadingSpaces)
          const next = ki < sorted.length && sorted[ki]!.startK === runEnd ? sorted[ki]! : null
          const trailingSpaces = newText.slice(k, runEnd).match(/\s*$/)![0].length
          const drawEnd = next ? runEnd - Math.min(next.leadingWs, trailingSpaces) : runEnd
          const runText = newText.slice(k, drawEnd)
          if (runText.trim()) {
            const runStyles = drawStyles ? drawStyles.slice(k, drawEnd) : null
            for (const seg of segmentLine(runText, runStyles, advancePt)) {
              if (!seg.text.trim()) continue
              makeSeg(seg.text, cursor + seg.xPt * xScale, baseline, seg.style)
            }
            prev = null
          }
          let cu = k
          for (const ch of runText) {
            cursor += advOf(ch, drawStyles?.[cu] ?? null)
            cu += ch.length
          }
          k = runEnd
        }
        lineStart = lineEnd + 1
      }
      if (ki !== sorted.length) throw new PreserveAbort()
    }

    // All new objects are built before anything is removed or moved, so a failure
    // here leaves the page untouched (the edit is then skipped, not half-applied).
    try {
      if (keeps) {
        try {
          buildPreserved(keeps)
        } catch (err) {
          if (!(err instanceof PreserveAbort)) throw err
          for (const o of newObjs) m._FPDFPageObj_Destroy(o)
          newObjs.length = 0
          moves.length = 0
          segAnchors.length = 0
          lastKeptObj = 0
          // The redraw-only subsets lack the kept glyphs; the fallback draws them
          await loadFaces(false)
          drawStyles = withFaces()
          await loadRebuild(redrawOnly(false))
          buildRedraw()
        }
      } else {
        buildRedraw()
      }
    } catch (err) {
      for (const o of newObjs) m._FPDFPageObj_Destroy(o)
      throw err
    }

    const kept = new Set(moves.map((v) => v.obj))
    for (const v of moves) {
      m._FPDFPageObj_GetMatrix(v.obj, matPtr)
      m.HEAPF32[(matPtr >> 2) + 4] += v.dx
      m.HEAPF32[(matPtr >> 2) + 5] += v.dy
      m._FPDFPageObj_SetMatrix(v.obj, matPtr)
      if (v.color) {
        // a synthetic-bold stroke tracks the fill: recolor both (read before the fill changes)
        const st = readStroke(m, v.obj)
        m._FPDFPageObj_SetFillColor(v.obj, v.color[0]!, v.color[1]!, v.color[2]!, 255)
        if (st?.sameAsFill)
          m._FPDFPageObj_SetStrokeColor(v.obj, v.color[0]!, v.color[1]!, v.color[2]!, 255)
      }
    }
    const removed = matches.filter((t) => !kept.has(t.obj))
    for (const t of removed) {
      m._FPDFPage_RemoveObject(page, t.obj)
      m._FPDFPageObj_Destroy(t.obj)
    }
    if (kept.size > 0 && newObjs.length > 0 && m._FPDFPage_InsertObjectAtIndex) {
      // Keep the content stream in reading order: each redrawn fragment goes right
      // after its kept predecessor (anchorless fragments lead the run). Indices are
      // post-removal; groups insert back-to-front so earlier anchors stay valid.
      const idxOf = new Map<number, number>()
      const count = m._FPDFPage_CountObjects(page)
      for (let i = 0; i < count; i++) idxOf.set(m._FPDFPage_GetObject(page, i), i)
      const runStart = Math.min(
        ...matches.filter((t) => kept.has(t.obj)).map((t) => idxOf.get(t.obj) ?? 0),
      )
      const groups: { at: number; objs: number[] }[] = []
      for (const [i, newObj] of newObjs.entries()) {
        const anchor = segAnchors[i]!
        const at = anchor && idxOf.has(anchor) ? idxOf.get(anchor)! + 1 : runStart
        const g = groups[groups.length - 1]
        if (g && g.at === at) g.objs.push(newObj)
        else groups.push({ at, objs: [newObj] })
      }
      groups.sort((a, b) => b.at - a.at)
      for (const g of groups) {
        for (const [j, newObj] of g.objs.entries()) {
          m._FPDFPage_InsertObjectAtIndex(page, newObj, g.at + j)
        }
      }
    } else {
      // Full redraw: insert where the removed run began — the run's minimum index
      // is the only position still valid after the removals shift everything else
      const insertAt = removed.length > 0 ? Math.min(...removed.map((t) => t.index)) : -1
      for (const [i, newObj] of newObjs.entries()) {
        if (insertAt >= 0 && m._FPDFPage_InsertObjectAtIndex) {
          m._FPDFPage_InsertObjectAtIndex(page, newObj, insertAt + i)
        } else {
          m._FPDFPage_InsertObject(page, newObj)
        }
      }
    }
    return anyCff
  } finally {
    for (const p of [matPtr, sizePtr, colPtr, widthPtr]) m._free(p)
  }
}

/** PDFium's FPDF_FONT_TYPE1 load path files a CFF-flavored sfnt under /FontFile — the
    Type1-program slot — which poppler/mupdf/Acrobat reject (blank glyphs). Relabel such
    programs as /FontFile3 with Subtype /OpenType (PDF 1.6), the correct slot for them.
    Only descriptors whose embedded program actually starts with the OTTO tag are touched,
    so genuine Type1 fonts from the original document pass through untouched. */
async function relabelOpenTypeFontFiles(bytes: Uint8Array): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes)
  let touched = false
  for (const [, obj] of doc.context.enumerateIndirectObjects()) {
    if (!(obj instanceof PDFDict)) continue
    if (obj.get(PDFName.of('Type')) !== PDFName.of('FontDescriptor')) continue
    const ff = obj.get(PDFName.of('FontFile'))
    if (!ff) continue
    const stream = doc.context.lookup(ff)
    if (!(stream instanceof PDFRawStream)) continue
    let program: Uint8Array
    try {
      program = decodePDFRawStream(stream).decode()
    } catch {
      continue
    }
    if (Buffer.from(program.subarray(0, 4)).toString('latin1') !== 'OTTO') continue
    obj.delete(PDFName.of('FontFile'))
    obj.set(PDFName.of('FontFile3'), ff)
    stream.dict.set(PDFName.of('Subtype'), PDFName.of('OpenType'))
    touched = true
  }
  return touched ? doc.save({ useObjectStreams: false }) : bytes
}

export function saveDoc(m: Pdfium, doc: number): Uint8Array {
  const writer = m._PDFiumExt_OpenFileWriter()
  try {
    if (!m._PDFiumExt_SaveAsCopy(doc, writer)) throw new Error('PDFium SaveAsCopy failed')
    const size = m._PDFiumExt_GetFileWriterSize(writer)
    const buf = m._malloc(size)
    m._PDFiumExt_GetFileWriterData(writer, buf, size)
    const out = Uint8Array.from(m.HEAPU8.subarray(buf, buf + size))
    m._free(buf)
    return out
  } finally {
    m._PDFiumExt_CloseFileWriter(writer)
  }
}

/** The wasm instance is a shared singleton with global heap state; edits must not interleave */
let applyChain: Promise<unknown> = Promise.resolve()

/** Serialize a pdfium operation behind every previously queued one (shared with image-edit) */
export function chainPdfium<T>(fn: () => Promise<T>): Promise<T> {
  const run = applyChain.then(fn)
  applyChain = run.then(
    () => undefined,
    () => undefined,
  )
  return run
}

const errMsg = (err: unknown) => (err instanceof Error ? err.message : String(err))

export interface TextEditsResult {
  bytes: Uint8Array
  /** Edits that could not be applied; everything else is in `bytes`. One stale edit
      must not block the whole save (it used to make every save fail until removed). */
  skipped: TextEditFailure[]
}

export interface TextInsertsResult {
  bytes: Uint8Array
  skipped: TextInsertFailure[]
}

/** Rewrite page content streams per the edits and return the new document bytes plus
    the edits that no longer match the document (skipped, reported to the caller). */
export function applyTextEdits(
  bytes: Uint8Array,
  edits: TextEditInput[],
): Promise<TextEditsResult> {
  return chainPdfium(() => applyTextEditsInner(bytes, edits))
}

/** Text-space axes that keep inserted glyphs upright after the page's final /Rotate. */
export function textInsertAxes(rotate = 0): readonly [number, number, number, number] {
  switch (((rotate % 360) + 360) % 360) {
    case 90:
      return [0, 1, -1, 0]
    case 180:
      return [-1, 0, 0, -1]
    case 270:
      return [0, -1, 1, 0]
    default:
      return [1, 0, 0, 1]
  }
}

/**
 * A strong right-to-left letter: Hebrew (incl. the presentation forms), Arabic
 * (incl. the presentation forms) and the RTL scripts that sit between them —
 * Syriac, Thaana, NKo, Samaritan, Mandaic and Arabic Extended-A/B.
 */
const RTL_LETTER = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/u

/**
 * The line in the order pdfium must be handed it. `FPDFText_SetText` lays a text
 * object's glyphs out left to right in the order it receives, so a Hebrew phrase
 * passed in logical order reads mirrored on the page (and extracts mirrored,
 * which then fails save verification). When every letter of the line is RTL and
 * the line holds no digits — bidi leaves pure-RTL text as one run, and digits
 * would stay left-to-right inside it — reverse the grapheme clusters. Mixed
 * directions and numbers are left untouched: they need a full bidi pass.
 */
export function visualLine(line: string): string {
  const letters = line.match(/\p{L}/gu)
  if (!letters || !letters.every((ch) => RTL_LETTER.test(ch))) return line
  if (/\p{N}/u.test(line)) return line
  const clusters = line.match(/.\p{M}*/gsu) ?? []
  // a reversed bracket keeps facing its content only if it is swapped for its pair
  return clusters
    .reverse()
    .map((cluster) => MIRRORED[cluster] ?? cluster)
    .join('')
}

const MIRRORED: Record<string, string> = {
  '(': ')',
  ')': '(',
  '[': ']',
  ']': '[',
  '{': '}',
  '}': '{',
  '<': '>',
  '>': '<',
  '\u00ab': '\u00bb',
  '\u00bb': '\u00ab',
}

/** every character an insert draws: its lines as written and as visualLine reorders them,
 *  since a swapped bracket is a character the written line may not hold */
const drawnText = (text: string): string =>
  text
    .split('\n')
    .map((line) => line + visualLine(line))
    .join('')

/** Insert new searchable text objects without matching/removing existing page content. */
export function applyTextInserts(
  bytes: Uint8Array,
  inserts: TextInsertInput[],
): Promise<TextInsertsResult> {
  return chainPdfium(async () => {
    const m = await loadPdfium()
    const skipped: TextInsertFailure[] = []
    return withDocument(m, bytes, async (doc) => {
      const pageCount = m._FPDF_GetPageCount(doc)
      let appliedTotal = 0
      let embeddedCff = false
      const byPage = new Map<number, { input: TextInsertInput; editIndex: number }[]>()
      inserts.forEach((input, editIndex) => {
        if (input.pageIndex < 0 || input.pageIndex >= pageCount) {
          skipped.push({ editIndex, pageIndex: input.pageIndex, reason: 'page does not exist' })
          return
        }
        byPage.set(input.pageIndex, [...(byPage.get(input.pageIndex) ?? []), { input, editIndex }])
      })
      // One resolved face per (font, bold, italic) across the request: the OCR
      // bake sends hundreds of same-face lines, and resolving per insert
      // subsetted and loaded a font per line — a 40-page scan wrote on the
      // order of 2000 font objects. The subset covers the merged text of every
      // line sharing the face, so each line still has its glyphs.
      const faceKeyOf = (input: TextInsertInput): string =>
        `${input.font ?? ''}|${input.bold ? 1 : 0}|${input.italic ? 1 : 0}`
      const faces = new Map<string, { input: TextInsertInput; editIndex: number }[]>()
      for (const pageInserts of byPage.values())
        for (const entry of pageInserts) {
          const key = faceKeyOf(entry.input)
          faces.set(key, [...(faces.get(key) ?? []), entry])
        }
      const faceCache = new Map<
        string,
        { font: number; truetype: boolean; syntheticBold: boolean; failed?: string }
      >()
      const unsupportedInserts = new Set<number>()
      for (const [key, entries] of faces) {
        let group = entries
        const first = group[0]!.input
        const merged = group.map(({ input }) => drawnText(input.text)).join('')
        const pseudoEdit: TextEditInput = {
          pageIndex: 0,
          rect: [0, 0, 0, 0],
          oldText: '',
          newText: merged,
          fontSize: first.fontSize,
          newFontSize: first.fontSize,
          newColor: first.color,
          newFont: first.font,
          newBold: first.bold,
          newItalic: first.italic,
        }
        try {
          let resolved: { bytes: Buffer; syntheticBold: boolean }
          try {
            resolved = await resolveRebuildFont(m, 0, pseudoEdit, merged)
          } catch (err) {
            if (!(err instanceof UndrawableTextError)) throw err
            // Diagnose coverage only on the failed path. Keep the drawable lines
            // together so a single unsupported insert does not discard their face.
            const drawable = group.filter(({ input }) =>
              canDrawText(input.text, input.font, input.bold, input.italic),
            )
            if (drawable.length === group.length) throw err
            const drawableIndexes = new Set(drawable.map(({ editIndex }) => editIndex))
            for (const { input, editIndex } of group) {
              if (drawableIndexes.has(editIndex)) continue
              unsupportedInserts.add(editIndex)
              skipped.push({ editIndex, pageIndex: input.pageIndex, reason: errMsg(err) })
            }
            group = drawable
            if (!group.length) continue
            const text = group.map(({ input }) => drawnText(input.text)).join('')
            resolved = await resolveRebuildFont(m, 0, { ...pseudoEdit, newText: text }, text)
          }
          const { bytes: fontBytes, syntheticBold } = resolved
          const fontPtr = m._malloc(fontBytes.length)
          m.HEAPU8.set(fontBytes, fontPtr)
          const font = m._FPDFText_LoadFont(
            doc,
            fontPtr,
            fontBytes.length,
            isTruetype(fontBytes) ? FPDF_FONT_TRUETYPE : FPDF_FONT_TYPE1,
            1,
          )
          m._free(fontPtr)
          if (!font) throw new Error('FPDFText_LoadFont failed')
          faceCache.set(key, { font, truetype: isTruetype(fontBytes), syntheticBold })
        } catch (err) {
          const reason = errMsg(err)
          faceCache.set(key, { font: 0, truetype: true, syntheticBold: false, failed: reason })
          for (const { input, editIndex } of group)
            skipped.push({ editIndex, pageIndex: input.pageIndex, reason })
        }
      }
      for (const [pageIndex, pageInserts] of byPage) {
        const page = m._FPDF_LoadPage(doc, pageIndex)
        if (!page) throw new Error(`could not load page ${pageIndex + 1}`)
        let applied = 0
        try {
          for (const { input, editIndex } of pageInserts) {
            if (unsupportedInserts.has(editIndex)) continue
            const text = input.text.trim()
            if (!text) {
              skipped.push({ editIndex, pageIndex, reason: 'empty inserted text' })
              continue
            }
            const face = faceCache.get(faceKeyOf(input))
            if (!face || face.failed) continue // recorded as skipped with the face
            const created: number[] = []
            try {
              const font = face.font
              const matrixPtr = m._malloc(24)
              try {
                const leading = input.lineLeading ?? input.fontSize * LINE_GAP
                const [a, b, c, d] = textInsertAxes(input.rotate)
                for (const [lineIndex, line] of input.text.split('\n').entries()) {
                  if (!line) continue
                  const obj = m._FPDFPageObj_CreateTextObj(doc, font, input.fontSize)
                  const textPtr = utf16Ptr(m, visualLine(line))
                  const ok = m._FPDFText_SetText(obj, textPtr)
                  m._free(textPtr)
                  if (!ok) {
                    m._FPDFPageObj_Destroy(obj)
                    throw new Error('FPDFText_SetText failed on inserted object')
                  }
                  const offset = input.lineXOffsets?.[lineIndex] ?? 0
                  const drop = lineIndex * leading
                  m.HEAPF32.set(
                    [
                      a,
                      b,
                      c,
                      d,
                      input.origin[0] + a * offset - c * drop,
                      input.origin[1] + b * offset - d * drop,
                    ],
                    matrixPtr >> 2,
                  )
                  m._FPDFPageObj_SetMatrix(obj, matrixPtr)
                  m._FPDFPageObj_SetFillColor(
                    obj,
                    input.color[0],
                    input.color[1],
                    input.color[2],
                    255,
                  )
                  if (input.invisible) {
                    // render mode 3 (invisible): the standard OCR-layer form.
                    // White fill still shows on grey paper, photos and dark
                    // headers, and lights up under selection.
                    m._FPDFTextObj_SetTextRenderMode(obj, 3)
                  }
                  if (face.syntheticBold && !input.invisible)
                    strokeObject(
                      m,
                      obj,
                      [input.color[0], input.color[1], input.color[2], 255],
                      syntheticBoldWidth(input.fontSize),
                    )
                  created.push(obj)
                }
              } finally {
                m._free(matrixPtr)
              }
              for (const obj of created) m._FPDFPage_InsertObject(page, obj)
              if (!face.truetype) embeddedCff = true
              applied++
            } catch (err) {
              for (const obj of created) m._FPDFPageObj_Destroy(obj)
              skipped.push({ editIndex, pageIndex, reason: errMsg(err) })
            }
          }
          if (applied > 0 && !m._FPDFPage_GenerateContent(page)) {
            throw new Error(`could not regenerate page ${pageIndex + 1}`)
          }
          appliedTotal += applied
        } finally {
          m._FPDF_ClosePage(page)
        }
      }
      if (appliedTotal === 0) return { bytes, skipped }
      const saved = saveDoc(m, doc)
      return { bytes: embeddedCff ? await relabelOpenTypeFontFiles(saved) : saved, skipped }
    })
  })
}

/** Dry-run matching for pending edits (no mutation). Lets the renderer reject a bad edit
    when it is made (not at save) and cover the matched run's real ink in the preview. */
export function validateTextEdits(
  bytes: Uint8Array,
  edits: TextEditInput[],
  probe = false,
): Promise<TextEditValidation[]> {
  return chainPdfium(() => validateTextEditsInner(bytes, edits, probe))
}

export async function withDocument<T>(
  m: Pdfium,
  bytes: Uint8Array,
  fn: (doc: number) => Promise<T>,
  password?: string,
): Promise<T> {
  const docPtr = m._malloc(bytes.length)
  m.HEAPU8.set(bytes, docPtr)
  let pwPtr = 0
  if (password) {
    const pw = Buffer.from(password, 'utf8')
    pwPtr = m._malloc(pw.length + 1)
    m.HEAPU8.set(pw, pwPtr)
    m.HEAPU8[pwPtr + pw.length] = 0
  }
  const doc = m._FPDF_LoadMemDocument(docPtr, bytes.length, pwPtr)
  if (pwPtr) m._free(pwPtr)
  if (!doc) {
    m._free(docPtr)
    throw new Error('PDFium could not load the document')
  }
  try {
    return await fn(doc)
  } finally {
    m._FPDF_CloseDocument(doc)
    m._free(docPtr)
  }
}

function groupByPage(
  m: Pdfium,
  doc: number,
  edits: TextEditInput[],
  outOfRange: (edit: TextEditInput) => void,
): Map<number, TextEditInput[]> {
  const pageCount = m._FPDF_GetPageCount(doc)
  const byPage = new Map<number, TextEditInput[]>()
  for (const e of edits) {
    if (e.pageIndex < 0 || e.pageIndex >= pageCount) {
      outOfRange(e)
      continue
    }
    byPage.set(e.pageIndex, [...(byPage.get(e.pageIndex) ?? []), e])
  }
  return byPage
}

/** Apply one page's edits to the loaded page in place (no save). Returns the count
    applied; unmatched or failed edits go to `skip`. */
/** Glyph origins further apart than this (pt) from where the previous glyph's advance
    ends were placed by the producer (a TJ gap, a kerned pair), not by the font */
const PLACED_APART_PT = 0.05

/**
 * A fragment edit inside one text object whose glyphs the producer placed apart —
 * table cells drawn as one object with TJ gaps between columns, kerned pairs —
 * would rewrite the whole object as one string and pull every cell together. Split
 * it instead: each untouched stretch becomes an object of its own at its glyphs'
 * original origins (same face, size, fill, render mode and stroke), the fragment an
 * object of its own, so only the fragment changes. Returns the fragment's object
 * (still holding its original text) for the edit to rewrite, 'deleted' when the
 * replacement is empty, or null when the object is fine to rewrite whole or cannot
 * be split faithfully (in a form, rotated, chars not 1:1 with its text, a stretch
 * the face cannot re-encode).
 */
function splitAroundFragment(
  m: Pdfium,
  doc: number,
  page: number,
  textPage: number,
  t: PageTextObj,
  frag: { start: number; end: number; text: string },
): PageTextObj | 'deleted' | null {
  if (t.chain.length > 0) return null
  const buf = m._malloc(48)
  const created: number[] = []
  try {
    m._FPDFPageObj_GetMatrix(t.obj, buf)
    const matrix = Array.from(m.HEAPF32.subarray(buf >> 2, (buf >> 2) + 6))
    if (Math.abs(matrix[1]!) > 1e-4 || Math.abs(matrix[2]!) > 1e-4) return null
    if (!(matrix[0]! > 0 && matrix[3]! > 0)) return null
    const chars: number[] = []
    const total = m._FPDFText_CountChars(textPage)
    for (let i = 0; i < total; i++)
      if (m._FPDFText_GetTextObject(textPage, i) === t.obj) chars.push(i)
    if (chars.length !== t.text.length || chars.length === 0) return null
    const gen: boolean[] = []
    const ox: number[] = []
    const oy: number[] = []
    const adv: number[] = []
    for (const ci of chars) {
      gen.push(m._FPDFText_IsGenerated(textPage, ci) === 1)
      if (!m._FPDFText_GetCharOrigin(textPage, ci, buf, buf + 8)) return null
      ox.push(m.HEAPF64[buf >> 3]!)
      oy.push(m.HEAPF64[(buf + 8) >> 3]!)
      if (!m._FPDFText_GetLooseCharBox(textPage, ci, buf + 16)) return null
      adv.push(m.HEAPF32[((buf + 16) >> 2) + 2]! - m.HEAPF32[(buf + 16) >> 2]!)
    }
    // Cut at the fragment's edges, at synthesized gap chars (dropped: they are not
    // glyphs) and wherever a glyph is not where the previous one's advance ends.
    // A gap inside the fragment does not cut: the fragment is rewritten as one object
    const pieces: { start: number; end: number }[] = []
    let cur: { start: number; end: number } | null = null
    for (let k = 0; k < chars.length; k++) {
      const inFrag = k >= frag.start && k < frag.end
      const placedApart =
        cur !== null &&
        !inFrag &&
        (Math.abs(ox[k]! - (ox[k - 1]! + adv[k - 1]!)) > PLACED_APART_PT ||
          Math.abs(oy[k]! - oy[k - 1]!) > PLACED_APART_PT)
      if ((gen[k] && !inFrag) || k === frag.start || k === frag.end || placedApart) {
        if (cur) pieces.push(cur)
        cur = null
      }
      if (gen[k] && !inFrag) continue
      cur = cur ? { start: cur.start, end: k + 1 } : { start: k, end: k + 1 }
    }
    if (cur) pieces.push(cur)
    // No gap between columns: rewriting the whole object is how a word inside a line
    // is edited (kerned pairs alone would shatter every such line into pieces)
    if (!gen.some(Boolean)) return null

    const fontSize = m._FPDFTextObj_GetFontSize(t.obj, buf) ? m.HEAPF32[buf >> 2]! : 0
    if (!(fontSize > 0)) return null
    const fill = m._FPDFPageObj_GetFillColor(t.obj, buf, buf + 4, buf + 8, buf + 12)
      ? [0, 4, 8, 12].map((o) => m.HEAPU8[buf + o]!)
      : null
    const mode = m._FPDFTextObj_GetTextRenderMode(t.obj)
    const stroke = readStroke(m, t.obj)
    const fragText = t.text.slice(frag.start, frag.end)
    let fragObj = 0
    for (const p of pieces) {
      const isFrag = p.start >= frag.start && p.end <= frag.end
      if (isFrag && frag.text.trim() === '') continue
      const text = isFrag ? fragText : t.text.slice(p.start, p.end)
      const obj = m._FPDFPageObj_CreateTextObj(doc, t.font, fontSize)
      if (!obj) throw new Error('could not split the text object')
      created.push(obj)
      const ptr = utf16Ptr(m, text)
      const ok = m._FPDFText_SetText(obj, ptr)
      m._free(ptr)
      if (!ok) throw new Error('could not split the text object')
      m.HEAPF32.set([matrix[0]!, 0, 0, matrix[3]!, ox[p.start]!, oy[p.start]!], buf >> 2)
      m._FPDFPageObj_SetMatrix(obj, buf)
      if (fill) m._FPDFPageObj_SetFillColor(obj, fill[0]!, fill[1]!, fill[2]!, fill[3]!)
      if (stroke) strokeObject(m, obj, stroke.color, stroke.width, stroke.mode)
      else if (mode !== 0) m._FPDFTextObj_SetTextRenderMode(obj, mode)
      // The face must re-encode the stretch where it was: the piece's ink spans the
      // same glyph boxes the original drew (a glyph it could not map draws nothing)
      if (!isFrag) {
        const box = (ci: number) =>
          m._FPDFText_GetCharBox(textPage, ci, buf + 16, buf + 24, buf + 32, buf + 40)
            ? [m.HEAPF64[(buf + 16) >> 3]!, m.HEAPF64[(buf + 24) >> 3]!]
            : null
        const first = box(chars[p.start]!)
        const last = box(chars[p.end - 1]!)
        if (!first || !last || !m._FPDFPageObj_GetBounds(obj, buf, buf + 4, buf + 8, buf + 12))
          return abort()
        const tol = Math.max(0.5, fontSize * matrix[0]! * 0.05)
        if (
          Math.abs(m.HEAPF32[buf >> 2]! - first[0]!) > tol ||
          Math.abs(m.HEAPF32[(buf + 8) >> 2]! - last[1]!) > tol
        )
          return abort()
      }
      if (isFrag) fragObj = obj
    }
    const at = t.index
    m._FPDFPage_RemoveObject(page, t.obj)
    m._FPDFPageObj_Destroy(t.obj)
    for (const [i, obj] of created.entries()) {
      if (m._FPDFPage_InsertObjectAtIndex) m._FPDFPage_InsertObjectAtIndex(page, obj, at + i)
      else m._FPDFPage_InsertObject(page, obj)
    }
    if (!fragObj) return 'deleted'
    m._FPDFPageObj_GetBounds(fragObj, buf, buf + 4, buf + 8, buf + 12)
    return {
      obj: fragObj,
      index: at + created.indexOf(fragObj),
      text: fragText,
      font: t.font,
      bounds: [0, 1, 2, 3].map((k) => m.HEAPF32[(buf >> 2) + k]!) as [
        number,
        number,
        number,
        number,
      ],
      chain: [],
      ordinals: [],
    }
  } catch (err) {
    for (const obj of created) m._FPDFPageObj_Destroy(obj)
    throw err
  } finally {
    m._free(buf)
  }

  function abort(): null {
    for (const obj of created) m._FPDFPageObj_Destroy(obj)
    created.length = 0
    return null
  }
}

async function applyPageEdits(
  m: Pdfium,
  doc: number,
  page: number,
  textPage: number,
  pageIndex: number,
  pageEdits: TextEditInput[],
  skip: (edit: TextEditInput, reason: string) => void,
  exclusive: FormExclusive,
): Promise<{ applied: number; embeddedCff: boolean }> {
  let embeddedCff = false
  const objects = collectTextObjects(m, page, textPage)
  // Two edits resolving to the same object would double-remove it; first claim wins
  const claimed = new Set<number>()
  let planned: {
    edit: TextEditInput
    matches: PageTextObj[]
    newText: string
    whole: boolean
    fragment?: { start: number; end: number; text: string }
  }[] = []
  for (const edit of pageEdits) {
    const res = matchEdit(objects, edit)
    if ('reason' in res) {
      skip(edit, res.reason)
    } else if (res.matches.some((t) => claimed.has(t.obj))) {
      skip(edit, 'overlaps another pending text edit')
    } else {
      const verdicts = await Promise.all(res.matches.map((t) => exclusive(pageIndex, t)))
      if (verdicts.includes(false)) {
        skip(edit, SHARED_TEMPLATE_REASON)
        continue
      }
      for (const t of res.matches) claimed.add(t.obj)
      planned.push({ edit, ...res })
    }
  }
  // Template text is lifted before anything is sorted or removed: the lift inserts
  // page objects, which renumbers everything after the template
  const unlifted = liftMatches(m, page, new Set(planned.flatMap((p) => p.matches)), objects)
  if (unlifted.size > 0) {
    planned = planned.filter((p) => {
      const bad = p.matches.find((t) => unlifted.has(t))
      if (bad) skip(p.edit, unlifted.get(bad)!)
      return !bad
    })
  }
  // Descending object order keeps pending InsertObjectAtIndex targets valid
  planned.sort((a, b) => b.matches[0]!.index - a.matches[0]!.index)
  let applied = 0
  for (const plan of planned) {
    const { edit, whole } = plan
    let { matches, newText } = plan
    // Pure move: translate the matched objects in page space and keep every
    // glyph as it is — no font resolution, no rebuild. Only a whole match may
    // move (a fragment's container carries surrounding text that must stay put).
    if (edit.translate) {
      if (!whole) {
        skip(edit, 'the text block cannot be moved as one unit')
        continue
      }
      const [dx, dy] = edit.translate
      for (const t of matches) m._FPDFPageObj_Transform(t.obj, 1, 0, 0, 1, dx, dy)
      applied++
      continue
    }
    // Deletion: an empty (or whitespace-only) planned replacement removes the
    // matched objects outright — no font resolution, nothing to rebuild
    if (newText.trim() === '') {
      for (const t of matches) {
        m._FPDFPage_RemoveObject(page, t.obj)
        m._FPDFPageObj_Destroy(t.obj)
      }
      applied++
      continue
    }
    // A fragment match rewrites its whole container run; the paragraph position
    // overrides would drag the container's surrounding text to the block corner
    const eff = unplaced(edit, whole)
    // Unless the container places its glyphs apart (table cells in one object):
    // then it splits, and only the fragment's own object is rewritten
    let wholeNow = whole
    if (!whole && plan.fragment && matches.length === 1) {
      try {
        const split = splitAroundFragment(m, doc, page, textPage, matches[0]!, plan.fragment)
        if (split === 'deleted') {
          applied++
          continue
        }
        if (split) {
          matches = [split]
          newText = plan.fragment.text
          wholeNow = true
        }
      } catch (err) {
        skip(edit, errMsg(err))
        continue
      }
    }
    try {
      if (canReuseFont(eff, newText, matches, objects, wholeNow)) {
        const obj = matches[0]!.obj
        const textPtr = utf16Ptr(m, newText)
        const ok = m._FPDFText_SetText(obj, textPtr)
        m._free(textPtr)
        if (!ok) throw new Error('FPDFText_SetText failed')
        // A stroke turns an invisible run (render mode 3) into fill+stroke, which
        // surfaces the bake layer's white glyphs on the scanned page.
        const invisible = m._FPDFTextObj_GetTextRenderMode(obj) === FPDF_TEXTRENDERMODE_INVISIBLE
        if (eff.newBold && !faceIsBold(m, matches[0]!.font) && !readStroke(m, obj) && !invisible) {
          strokeObject(m, obj, fillColorOf(m, obj), syntheticBoldWidth(renderedEm(m, obj)))
        }
      } else {
        embeddedCff =
          (await rebuildRun(m, doc, page, eff, matches, newText, textPage)) || embeddedCff
      }
      applied++
    } catch (err) {
      skip(edit, errMsg(err))
    }
  }
  return { applied, embeddedCff }
}

/** Preview-time erase: each probe is applied as a deletion on the already-loaded page,
    so a render of it shows the page without the runs being edited (a fragment probe
    rewrites its container with just the fragment gone). Nothing is saved. Returns
    per-probe success; a false entry means the run is still drawn. */
export async function eraseTextRuns(
  m: Pdfium,
  doc: number,
  page: number,
  pageIndex: number,
  bytes: Uint8Array,
  probes: TextEditInput[],
): Promise<boolean[]> {
  const textPage = m._FPDFText_LoadPage(page)
  try {
    const edits = probes.map((p) => ({ ...p, newText: '', translate: undefined }))
    const failed = new Set<TextEditInput>()
    const { applied } = await applyPageEdits(
      m,
      doc,
      page,
      textPage,
      pageIndex,
      edits,
      (e) => failed.add(e),
      formExclusivity(bytes),
    )
    if (applied > 0) m._FPDFPage_GenerateContent(page)
    return edits.map((e) => !failed.has(e))
  } finally {
    m._FPDFText_ClosePage(textPage)
  }
}

async function applyTextEditsInner(
  bytes: Uint8Array,
  edits: TextEditInput[],
): Promise<TextEditsResult> {
  const m = await loadPdfium()
  const skipped: TextEditFailure[] = []
  const skip = (edit: TextEditInput, reason: string) =>
    skipped.push({ pageIndex: edit.pageIndex, oldText: edit.oldText, reason })

  return withDocument(m, bytes, async (doc) => {
    const byPage = groupByPage(m, doc, edits, (e) => skip(e, 'page does not exist'))
    const exclusive = formExclusivity(bytes)
    let appliedTotal = 0
    let embeddedCff = false
    for (const [pageIndex, pageEdits] of byPage) {
      const page = m._FPDF_LoadPage(doc, pageIndex)
      if (!page) throw new Error(`could not load page ${pageIndex + 1}`)
      const textPage = m._FPDFText_LoadPage(page)
      try {
        const res = await applyPageEdits(
          m,
          doc,
          page,
          textPage,
          pageIndex,
          pageEdits,
          skip,
          exclusive,
        )
        embeddedCff = res.embeddedCff || embeddedCff
        if (res.applied > 0 && !m._FPDFPage_GenerateContent(page)) {
          throw new Error(`could not regenerate page ${pageIndex + 1}`)
        }
        appliedTotal += res.applied
      } finally {
        m._FPDFText_ClosePage(textPage)
        m._FPDF_ClosePage(page)
      }
    }
    // Nothing applied → return the input bytes untouched (skip the pdfium round-trip)
    if (appliedTotal === 0) return { bytes, skipped }
    const saved = saveDoc(m, doc)
    return { bytes: embeddedCff ? await relabelOpenTypeFontFiles(saved) : saved, skipped }
  })
}

/** Union of the matched objects' ink bounds */
function matchBounds(matches: PageTextObj[]): [number, number, number, number] {
  return matches
    .slice(1)
    .reduce(
      (u, t) => [
        Math.min(u[0], t.bounds[0]),
        Math.min(u[1], t.bounds[1]),
        Math.max(u[2], t.bounds[2]),
        Math.max(u[3], t.bounds[3]),
      ],
      [...matches[0]!.bounds] as [number, number, number, number],
    )
}

async function validateTextEditsInner(
  bytes: Uint8Array,
  edits: TextEditInput[],
  probe: boolean,
): Promise<TextEditValidation[]> {
  const m = await loadPdfium()
  return withDocument(m, bytes, async (doc) => {
    const results: TextEditValidation[] = edits.map(() => ({ reason: null }))
    const indexOf = new Map(edits.map((e, i) => [e, i]))
    const exclusive = formExclusivity(bytes)
    const byPage = groupByPage(m, doc, edits, (e) => {
      results[indexOf.get(e)!] = { reason: 'page does not exist' }
    })
    for (const [pageIndex, pageEdits] of byPage) {
      const page = m._FPDF_LoadPage(doc, pageIndex)
      if (!page) {
        for (const e of pageEdits)
          results[indexOf.get(e)!] = { reason: `could not load page ${pageIndex + 1}` }
        continue
      }
      const textPage = m._FPDFText_LoadPage(page)
      const colPtr = m._malloc(16)
      try {
        const objects = collectTextObjects(m, page, textPage)
        for (const e of pageEdits) {
          const res = matchEdit(objects, e, probe)
          if ('reason' in res) {
            results[indexOf.get(e)!] = { reason: res.reason }
            continue
          }
          // Same gates the apply path enforces: a move must own its objects outright,
          // and template text may only be edited where the template is painted once
          if (e.translate && !res.whole) {
            results[indexOf.get(e)!] = { reason: 'the text block cannot be moved as one unit' }
            continue
          }
          const verdicts = await Promise.all(res.matches.map((t) => exclusive(pageIndex, t)))
          if (verdicts.includes(false)) {
            results[indexOf.get(e)!] = { reason: SHARED_TEMPLATE_REASON }
            continue
          }
          // Fragment edits resolve to their whole container object; covering all of it
          // would blank the surrounding text the preview doesn't redraw. Keep the edit
          // rect's x-span there and take only the ink's vertical extent.
          const b = matchBounds(res.matches)
          const whole = norm(res.matches.map((t) => t.text).join('')) === norm(e.oldText)
          // Colors an earlier edit saved into the run, in oldText offsets: whole
          // matches share oldText's folded units, so ranks map straight across.
          // Editors seed their selection-color state from these so the colors
          // show while editing and the commit repaints them explicitly.
          const kept = whole ? matchCharColors(m, res.matches, e.oldText) : null
          const runs: { start: number; end: number; c: Rgb }[] = []
          if (kept) {
            for (let k = 0; k < kept.length; k++) {
              const c = kept[k]
              if (!c) continue
              const last = runs[runs.length - 1]
              if (last && last.end === k && last.c === c) last.end = k + 1
              else runs.push({ start: k, end: k + 1, c })
            }
          }
          // Base ink of the run (first object in reading order), so the editor can
          // display the document's actual color even when the run is uniform
          const first = readingOrder(res.matches)[0]!
          const baseColor = m._FPDFPageObj_GetFillColor(
            first.obj,
            colPtr,
            colPtr + 4,
            colPtr + 8,
            colPtr + 12,
          )
            ? ([m.HEAPU8[colPtr]!, m.HEAPU8[colPtr + 4]!, m.HEAPU8[colPtr + 8]!] as [
                number,
                number,
                number,
              ])
            : undefined
          results[indexOf.get(e)!] = {
            reason: null,
            bounds: whole ? b : [e.rect[0], b[1], e.rect[2], b[3]],
            colorRuns:
              runs.length > 0
                ? runs.map((r) => ({
                    start: r.start,
                    end: r.end,
                    color: [r.c[0], r.c[1], r.c[2]] as [number, number, number],
                  }))
                : undefined,
            baseColor,
            // The matched run draws nothing (render mode 3): the OCR bake layer's
            // invisible form. The reveal toggle follows this, not the session:
            // a scan that was recognized, saved and reopened carries the layer.
            invisible: res.matches.some(
              (t) => m._FPDFTextObj_GetTextRenderMode(t.obj) === FPDF_TEXTRENDERMODE_INVISIBLE,
            ),
            ...(res.engineText !== undefined ? { engineText: res.engineText } : {}),
          }
          const substitute = probe ? undefined : substituteFor(m, objects, res, e)
          if (substitute) results[indexOf.get(e)!]!.substitute = substitute
        }
      } finally {
        m._free(colPtr)
        m._FPDFText_ClosePage(textPage)
        m._FPDF_ClosePage(page)
      }
    }
    return results
  })
}

/**
 * PDFium builds one shared text page for the whole page. When two text objects
 * paint the same origin and share a prefix, that text page keeps the first
 * object's string and gives the second only its distinct tail ("abc" + "d" for
 * a pair of abc/abd objects), so FPDFTextObj_GetText on the shared text page
 * cannot report what the second object really carries. Reading an object with
 * the other page-owned objects removed from a temporarily rebuilt page gives the
 * complete string; every object is put back before returning.
 */
function isolatedPageObjectText(m: Pdfium, page: number, objects: readonly number[]): string {
  let out = ''
  // empty the page once and put one object back at a time: removing the
  // others around each target is quadratic, seconds on a per-glyph page
  for (const obj of objects) m._FPDFPage_RemoveObject(page, obj)
  try {
    for (const target of objects) {
      m._FPDFPage_InsertObject(page, target)
      const isolatedTextPage = m._FPDFText_LoadPage(page)
      try {
        if (isolatedTextPage) out += readTextObject(m, target, isolatedTextPage)
      } finally {
        if (isolatedTextPage) m._FPDFText_ClosePage(isolatedTextPage)
        m._FPDFPage_RemoveObject(page, target)
      }
    }
  } finally {
    for (const obj of objects) m._FPDFPage_InsertObject(page, obj)
  }
  return out
}

/**
 * Read-back verification: confirm every applied edit's replacement text is actually
 * extractable from the produced bytes. Runs on the final output (after the pdf-lib
 * round-trip), before it reaches disk — a failure aborts the save with the original
 * file untouched and the edits still pending, instead of silently losing work.
 * `pageIndex` here is the edit's page in the *final* document (caller remaps).
 */
export function verifyTextEdits(
  bytes: Uint8Array,
  edits: { pageIndex: number; newText: string }[],
  /** the password when the saved output is encrypted again */
  password?: string,
): Promise<{ pageIndex: number; reason: string }[]> {
  return chainPdfium(async () => {
    const m = await loadPdfium()
    // the saved output carries its protection again: verification opens it with
    // the same password the save just wrote, or every edit reads as missing
    const open = <T>(fn: (doc: number) => Promise<T>) => withDocument(m, bytes, fn, password)
    return open(async (doc) => {
      const failures: { pageIndex: number; reason: string }[] = []
      const pageCount = m._FPDF_GetPageCount(doc)
      const byPage = new Map<number, string[]>()
      for (const e of edits) {
        if (e.pageIndex < 0 || e.pageIndex >= pageCount) {
          failures.push({ pageIndex: e.pageIndex, reason: 'page missing from saved output' })
          continue
        }
        byPage.set(e.pageIndex, [...(byPage.get(e.pageIndex) ?? []), e.newText])
      }
      for (const [pageIndex, texts] of byPage) {
        const page = m._FPDF_LoadPage(doc, pageIndex)
        if (!page) {
          for (const _ of texts)
            failures.push({ pageIndex, reason: 'page unreadable in saved output' })
          continue
        }
        let textPage = m._FPDFText_LoadPage(page)
        try {
          // NFC on both sides: ToUnicode CMaps canonicalize singleton codepoints (e.g.
          // compatibility ideograph U+F900 extracts as U+8C48) — the glyph on the page is
          // right, only the reverse mapping differs, and that must not abort the save
          const canon = (s: string) => norm(s.normalize('NFC'))
          const objects = collectTextObjects(m, page, textPage)
          const pageText = canon(objects.map((o) => o.text).join(''))
          // The object-preserving rebuild can leave a reflowed line contiguous
          // only visually, not in stream order — accept either
          const visualText = canon(joinRows(objects))
          // Last resort for overlapping objects: only rebuild the page when a
          // line is genuinely absent from the shared text page, so normal saves
          // never pay for the per-object reads.
          let isolated: string | null = null
          const isolatedCanon = (): string => {
            if (isolated === null) {
              m._FPDFText_ClosePage(textPage)
              textPage = 0
              const pageOwned = objects.filter((o) => o.chain.length === 0).map((o) => o.obj)
              isolated = canon(isolatedPageObjectText(m, page, pageOwned))
            }
            return isolated
          }
          for (const newText of texts) {
            // Every non-empty line must be extractable (rebuilt runs are one object per line)
            const missing = newText
              .split('\n')
              .map(canon)
              .filter(
                (l) =>
                  l.length > 0 &&
                  !pageText.includes(l) &&
                  !visualText.includes(l) &&
                  !isolatedCanon().includes(l),
              )
            if (missing.length > 0) {
              const snippet = missing[0]!.slice(0, 20)
              failures.push({
                pageIndex,
                reason: `replacement text missing from saved output ("${snippet}")`,
              })
            }
          }
        } finally {
          if (textPage) m._FPDFText_ClosePage(textPage)
          m._FPDF_ClosePage(page)
        }
      }
      return failures
    })
  })
}
