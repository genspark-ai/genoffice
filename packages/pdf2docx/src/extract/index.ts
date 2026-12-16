/**
 * Extraction layer — the ONLY layer that talks to PDFium. Produces plain data
 * (chars, images, page geometry, quality flags) for the pure-geometry analysis
 * layer. No filesystem access; the initialized wasm module comes from the caller.
 */
import { detectVectorRegions } from '../analyze/vector'
import type { Rect } from '../geometry'
import {
  bboxOfPoints,
  coversBox,
  intersectArea,
  maxOf,
  minOf,
  overlapRatio,
  printContentBox,
  rectArea,
} from '../geometry'
import type { PdfChar, PageRender, RawPath, RawSubpath } from '../ir'
import { encodeRaster, jpegIfSmaller } from './raster'
import { pageAnchorName } from '../ir'
import { isEastAsianScript, scriptOf } from '../script'
import type { PdfiumModule } from './pdfium'
import {
  BITMAP_FORMAT_BGR,
  BITMAP_FORMAT_BGRA,
  BITMAP_FORMAT_BGRX,
  BITMAP_FORMAT_GRAY,
  FPDF_ANNOT_WIDGET,
  FPDF_FORMFIELD_CHECKBOX,
  FPDF_FORMFIELD_RADIOBUTTON,
  FPDF_FORMFIELD_TEXT,
  FPDF_FORMFLAG_TEXT_MULTILINE,
  FPDF_FORMFLAG_TEXT_PASSWORD,
  FPDF_PAGEOBJ_FORM,
  FPDF_PAGEOBJ_IMAGE,
  FPDF_PAGEOBJ_PATH,
  FPDF_PAGEOBJ_SHADING,
  FPDF_PAGEOBJ_TEXT,
  FPDF_SEGMENT_BEZIERTO,
  FPDF_SEGMENT_MOVETO,
  PDFACTION_GOTO,
  PDFACTION_URI,
  perCharCalls,
  withAlloc,
} from './pdfium'
import { familyFromPsName, italicFromPsName, SUBSET_PREFIX, weightFromPsName } from './fontname'
import type { PsNameWeight } from './fontname'
import { encodeRgbaPng } from './png'

export { withPdfDocument, openPdfDocument, withAlloc, PdfLoadError } from './pdfium'
export type { PdfiumModule, PdfLoadErrorCode, OpenPdfDocument } from './pdfium'
export { encodeRgbaPng } from './png'
export { familyFromPsName } from './fontname'

export interface ExtractedImage {
  /** placement box on the page (PDF points) */
  box: Rect
  data: Uint8Array
  mime: 'image/png' | 'image/jpeg'
  pixelWidth: number
  pixelHeight: number
  /** source paint order (top-level page-object index, P16 A) */
  z?: number
  /** rasterized pattern fill (P35), not a picture the author placed */
  synthetic?: true
}

export interface ExtractedPage {
  index: number
  widthPt: number
  heightPt: number
  rotation: number
  chars: PdfChar[]
  images: ExtractedImage[]
  /** raw page path objects (table-line / shading raw material) */
  paths: RawPath[]
  degraded: boolean
  degradedReason?: string
  scanned: boolean
  hasStructTree: boolean
  render?: PageRender
  /** vector-illustration regions rasterized into `images` (their chars/paths are dropped) */
  vectorRegions: Rect[]
  /** searchable scan: the invisible OCR layer was flipped visible and the scan bitmap dropped (P27) */
  ocrTextRecovered?: boolean
  /** graphics-dominant searchable scan: exported as its full-page render (P29 B) */
  ocrImageKept?: boolean
  /** extraction lost ALL visible body text with nothing carrying it (P27 guard input) */
  textLost?: boolean
  /** cell-data mode: rotated chars dropped instead of a vertical-text degrade */
  rotatedDropped?: number
  /** extracted in cell-data mode (xlsx) — analysis may relax table gates */
  cellData?: boolean
  /** share of bad (U+FFFD / private-use) code points among text chars (P4 confidence input) */
  badUnicodeRatio: number
  /**
   * page-covering background stack (gradient shading / raster wallpaper)
   * rendered to a bitmap (P9 B) — the rebuild layer pins it behind the text
   * as a full-page behindDoc float. Absent on plain (white / flat-fill) pages.
   */
  bgRender?: PageRender
  /**
   * print content box (P35): all ink sits inside uniform page margins
   * (browser/driver prints). Background rules measure page-covering fills
   * against it — a body wash never reaches the paper edge on such pages.
   */
  contentBox?: Rect
  /**
   * non-page-covering gradient shadings rasterized transparent (P19): slide
   * title bars / accent strips. Consumed ONLY by the canvas rebuild path —
   * flow pages drop them exactly as before.
   */
  decorImages?: ExtractedImage[]
}

export interface ExtractOptions {
  /** raster scale for full-page fallback renders (pixels per PDF point), default 2 */
  renderScale?: number
  /**
   * rasterize vector-illustration regions and drop the text they cover
   * (default true). The xlsx exporter turns this off: it cannot carry images,
   * so swallowed text (CAD title blocks, chart labels, bordered tables
   * misdetected as art) would be lost outright — kept text flows through the
   * normal block/table analysis instead.
   */
  rasterizeVectorRegions?: boolean
  /**
   * cell-data mode (xlsx): a vertical-text page ships its horizontal chars
   * (rotated map/floor-plan labels dropped — they cannot become cells) rather
   * than degrading wholesale; a fully rotated page still falls through to the
   * content-lost guard.
   */
  cellData?: boolean
}

/** ToUnicode quality gate: this share of bad code points marks the page degraded */
const BAD_UNICODE_RATIO = 0.15
/** minimum sample size before the bad-unicode ratio is trusted */
const BAD_UNICODE_MIN_CHARS = 10
// ── mojibake gate ──
// A ToUnicode map that is present but WRONG yields real code points, so the
// U+FFFD/PUA ratio above never fires: a Type3 font with a bogus map voices
// CJK as "¯?vxwn~·Ï¯¿²xvå", UTF-8 CJK read as Latin-1 as "å¤§æ–‡æœ¬". Both
// pile up Latin-1 symbols (¯ ¿ ² » ¾, U+00A0–00BF) next to accented letters
// (U+00C0–00FF) in shares no real language reaches: measured 0.10–0.35 and
// 0.15–0.37 on the broken pages, ≤0.05 symbols on every legitimate page
// (Korean dot-leader TOCs score 0.87 symbols but 0 accents).
/** minimum sample before the mojibake shares mean anything */
const MOJIBAKE_MIN_CHARS = 40
/** share of U+00A0–00BF symbol code points */
const MOJIBAKE_SYMBOL_SHARE = 0.08
/** share of U+00C0–00FF accented letters */
const MOJIBAKE_ACCENT_SHARE = 0.15

/** text whose decoded code points cannot be a real language (see above) */
export function looksLikeMojibake(codes: readonly number[]): boolean {
  if (codes.length < MOJIBAKE_MIN_CHARS) return false
  let symbols = 0
  let accents = 0
  for (const code of codes) {
    if (code >= 0xa0 && code <= 0xbf) symbols++
    else if (code >= 0xc0 && code <= 0xff) accents++
  }
  return (
    symbols / codes.length >= MOJIBAKE_SYMBOL_SHARE &&
    accents / codes.length >= MOJIBAKE_ACCENT_SHARE
  )
}
/** |angle| above this (radians, ~15°) counts a char as rotated/vertical */
const ANGLED_CHAR_RAD = 0.26
/** share of rotated chars that triggers the vertical-text fallback */
const ANGLED_RATIO = 0.3
/** one ±90° angle owning this share of text chars ⇒ page-rotated sheet, not
 * mixed rotated labels (real rotated sheets measure ~100%, CAD pages ≤34%) */
const QUARTER_TURN_RATIO = 0.9
/** image covering this share of the page + no text ⇒ scanned page */
const SCANNED_IMAGE_COVER = 0.8
/** "no text layer" threshold for scanned detection */
const SCANNED_MAX_CHARS = 2
/** content is on-page when it reaches within this many points of the page box (P14) */
const PAGE_CLIP_TOL_PT = 0.01

const utf8Decoder = new TextDecoder()

function toHexColor(r: number, g: number, b: number): string {
  const hex = (v: number) => v.toString(16).padStart(2, '0').toUpperCase()
  return hex(r) + hex(g) + hex(b)
}

const isWhitespaceCode = (code: number): boolean =>
  code === 0x20 || code === 0xa0 || code === 0x0d || code === 0x0a || code === 0x09

const isBadUnicode = (code: number): boolean =>
  code === 0xfffd || code === 0xfffe || (code >= 0xe000 && code <= 0xf8ff) || isControlCode(code)

/** C0/C1 control code (not tab/newline/CR): never real text — a broken
 * ToUnicode map voicing raw glyph ids (mojibake headings render as tofu) */
const isControlCode = (code: number): boolean =>
  (code < 0x20 && code !== 0x09 && code !== 0x0a && code !== 0x0d) || (code >= 0x7f && code <= 0x9f)

interface FontInfo {
  family: string
  italic: boolean
  /** explicit weight declared by the PS name's style tokens (the family name
   * no longer carries them); overrides the descriptor's StemV-derived weight */
  nameWeight: PsNameWeight
}

/** PDF FontDescriptor flags bit 7 (value 64) = italic */
const FONT_FLAG_ITALIC = 1 << 6

/**
 * PDFium's built-in stand-in faces (Chromium's renames of the Foxit fonts):
 * a font the PDF does not embed is loaded as one of these, and its family
 * name is the stand-in's, not the font the PDF names (Helvetica, Arial).
 */
const PDFIUM_STANDIN_FAMILY =
  /^(?:Chrom|Chrome|Foxit) ?(?:Sans|Serif|Fixed|Symbol|Dingbats)(?: ?(?:OTF|PS))?$/i

/** the embedded font's real family name (FPDFFont_GetFamilyName), '' when absent */
function readFontFamilyName(m: PdfiumModule, textPage: number, index: number): string {
  const obj = m._FPDFText_GetTextObject(textPage, index)
  if (!obj) return ''
  const font = m._FPDFTextObj_GetFont(obj)
  if (!font) return ''
  const needed = m._FPDFFont_GetFamilyName(font, 0, 0)
  if (needed <= 1) return ''
  return withAlloc(m, needed, (buf) => {
    m._FPDFFont_GetFamilyName(font, buf, needed)
    return utf8Decoder
      .decode(m.HEAPU8.subarray(buf, buf + needed - 1))
      .replace(SUBSET_PREFIX, '')
      .trim()
  })
}

function readCharFontInfo(m: PdfiumModule, textPage: number, index: number): FontInfo | null {
  return withAlloc(m, 4, (flagsPtr) => {
    const needed = m._FPDFText_GetFontInfo(textPage, index, 0, 0, flagsPtr)
    if (needed <= 0) return null
    return withAlloc(m, needed, (buf) => {
      m._FPDFText_GetFontInfo(textPage, index, buf, needed, flagsPtr)
      // buffer is UTF-8 with a trailing NUL; usually the PostScript name
      const psName = utf8Decoder
        .decode(m.HEAPU8.subarray(buf, buf + needed - 1))
        .replace(SUBSET_PREFIX, '')
      const flags = m.HEAPU32[flagsPtr >> 2]! | 0
      const italic =
        (flags & FONT_FLAG_ITALIC) !== 0 ||
        /italic|oblique/i.test(psName) ||
        italicFromPsName(psName)
      const nameWeight = weightFromPsName(psName)
      // rFonts needs the FAMILY name — a PS name makes Word substitute fonts.
      // Subset fonts often carry the PS name even in their name table, so the
      // heuristic runs over GetFamilyName's answer too (space-containing real
      // family names pass through untouched).
      // a stand-in face's family is not the PDF's font: its own name decides
      const loaded = readFontFamilyName(m, textPage, index)
      const family = familyFromPsName(
        loaded && !PDFIUM_STANDIN_FAMILY.test(loaded) ? loaded : psName,
      )
      return { family, italic, nameWeight }
    })
  })
}

// ── invisible-glyph verification (P20) ──
// Word's hidden formatting marks (section/page-break labels) can arrive as Type 3 glyphs
// with broken bounding boxes: the text layer extracts them but no renderer
// paints a single pixel. Chars with an EMPTY font family are the suspects;
// a tiny region render confirms — no dark ink where a dark glyph should be
// means the char is invisible in the source and rides to the docx as
// w:vanish. Direction is conservative: any ink found keeps the char visible.

/** per-page cap on verification renders (cost guard) */
const INKLESS_MAX_CLUSTERS = 12
/** suspects darker than this luminance are verifiable against "no dark ink" */
const INKLESS_MAX_LUMINANCE = 0.5
/** only chars set well below the page's median size are suspects — hidden
 * formatting marks are tiny (6.5pt vs 10.5pt body); body text never qualifies
 * and footnote refs merely cost one verification render each */
const INKLESS_MAX_SIZE_RATIO = 0.7
/** a rendered pixel darker than this channel value counts as ink */
const INK_CHANNEL_MAX = 120
const INKLESS_RENDER_SCALE = 3

function luminanceOfHex(hex: string): number {
  const v = parseInt(hex, 16)
  if (Number.isNaN(v)) return 0
  const r = (v >> 16) & 0xff
  const g = (v >> 8) & 0xff
  const b = v & 0xff
  return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255
}

function markInklessChars(m: PdfiumModule, page: number, chars: PdfChar[]): void {
  const sizes = chars
    .filter((c) => c.code > 0x20 && c.fontSize > 0)
    .map((c) => c.fontSize)
    .sort((a, b) => a - b)
  if (sizes.length === 0) return
  const medianSize = sizes[Math.floor(sizes.length / 2)]!
  const suspects = chars.filter(
    (c) =>
      c.code > 0x20 &&
      c.fontSize > 0 &&
      c.fontSize <= INKLESS_MAX_SIZE_RATIO * medianSize &&
      luminanceOfHex(c.color) <= INKLESS_MAX_LUMINANCE &&
      c.box.x1 > c.box.x0 &&
      c.box.y1 > c.box.y0,
  )
  if (suspects.length === 0) return
  // cluster line-wise: same baseline band, no wild x jumps
  suspects.sort((a, b) => b.originY - a.originY || a.box.x0 - b.box.x0)
  const clusters: PdfChar[][] = []
  for (const c of suspects) {
    const last = clusters[clusters.length - 1]
    const tail = last?.[last.length - 1]
    if (
      tail !== undefined &&
      Math.abs(tail.originY - c.originY) <= 2 &&
      c.box.x0 - tail.box.x1 <= 24
    ) {
      last!.push(c)
    } else {
      clusters.push([c])
    }
  }
  for (const cluster of clusters.slice(0, INKLESS_MAX_CLUSTERS)) {
    const region: Rect = {
      x0: Math.min(...cluster.map((c) => c.box.x0)) - 1,
      x1: Math.max(...cluster.map((c) => c.box.x1)) + 1,
      y0: Math.min(...cluster.map((c) => c.box.y0)) - 1,
      y1: Math.max(...cluster.map((c) => c.box.y1)) + 1,
    }
    if (regionHasDarkInk(m, page, region)) continue
    for (const c of cluster) c.invisible = true
  }
}

/** render the region and report whether any pixel reads as dark ink */
function regionHasDarkInk(m: PdfiumModule, page: number, region: Rect): boolean {
  const pageWidthPt = m._FPDF_GetPageWidthF(page)
  const pageHeightPt = m._FPDF_GetPageHeightF(page)
  const width = Math.max(1, Math.round((region.x1 - region.x0) * INKLESS_RENDER_SCALE))
  const height = Math.max(1, Math.round((region.y1 - region.y0) * INKLESS_RENDER_SCALE))
  const bitmap = m._FPDFBitmap_Create(width, height, 0)
  if (!bitmap) return true // cannot verify → keep visible
  try {
    m._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)
    m._FPDF_RenderPageBitmap(
      bitmap,
      page,
      Math.round(-region.x0 * INKLESS_RENDER_SCALE),
      Math.round(-(pageHeightPt - region.y1) * INKLESS_RENDER_SCALE),
      Math.round(pageWidthPt * INKLESS_RENDER_SCALE),
      Math.round(pageHeightPt * INKLESS_RENDER_SCALE),
      0,
      0,
    )
    const px = bitmapToRgba(m, bitmap)
    if (!px) return true
    for (let i = 0; i < px.rgba.length; i += 4) {
      if (
        px.rgba[i]! <= INK_CHANNEL_MAX &&
        px.rgba[i + 1]! <= INK_CHANNEL_MAX &&
        px.rgba[i + 2]! <= INK_CHANNEL_MAX
      )
        return true
    }
    return false
  } finally {
    m._FPDFBitmap_Destroy(bitmap)
  }
}

function readChars(m: PdfiumModule, textPage: number): PdfChar[] {
  const t = perCharCalls(m)
  const count = m._FPDFText_CountChars(textPage)
  const chars: PdfChar[] = []
  if (count <= 0) return chars

  // 8-byte-aligned scratch: 4 doubles for the char box, 2 for the origin,
  // 4 uints for the color, 4 floats for the loose box, 6 for the matrix
  const d4 = m._malloc(4 * 8)
  const d2 = m._malloc(2 * 8)
  const u4 = m._malloc(4 * 4)
  const f4 = m._malloc(4 * 4)
  const f6 = m._malloc(6 * 4)
  // font info is per text object; chars of one object share it
  const fontCache = new Map<number, FontInfo | null>()
  const objSerial = new Map<number, number>()
  // render mode is per text object too (invisible text = PDF Tr 3/7, the way
  // Word exports hidden formatting marks like section-break labels)
  const renderModeCache = new Map<number, number>()
  const objAttrs = new Map<number, { color: string; fontSize: number; weight: number }>()
  const matrixCache = new Map<number, { hscale: number; vscale: number; angle: number }>()
  let lastFont: FontInfo = { family: '', italic: false, nameWeight: null }
  try {
    for (let i = 0; i < count; i++) {
      const code = t._FPDFText_GetUnicode(textPage, i)
      if (!t._FPDFText_GetCharBox(textPage, i, d4, d4 + 8, d4 + 16, d4 + 24)) continue
      const box: Rect = {
        x0: m.HEAPF64[d4 >> 3]!,
        x1: m.HEAPF64[(d4 >> 3) + 1]!,
        y0: m.HEAPF64[(d4 >> 3) + 2]!,
        y1: m.HEAPF64[(d4 >> 3) + 3]!,
      }
      // FS_RECTF: left, top, right, bottom
      let looseBox = box
      if (t._FPDFText_GetLooseCharBox(textPage, i, f4)) {
        looseBox = {
          x0: m.HEAPF32[f4 >> 2]!,
          y1: m.HEAPF32[(f4 >> 2) + 1]!,
          x1: m.HEAPF32[(f4 >> 2) + 2]!,
          y0: m.HEAPF32[(f4 >> 2) + 3]!,
        }
      }
      let originX = box.x0
      let originY = box.y0
      if (t._FPDFText_GetCharOrigin(textPage, i, d2, d2 + 8)) {
        originX = m.HEAPF64[d2 >> 3]!
        originY = m.HEAPF64[(d2 >> 3) + 1]!
      }
      const obj = t._FPDFText_GetTextObject(textPage, i)
      let serial = objSerial.get(obj)
      if (serial === undefined) {
        serial = objSerial.size
        objSerial.set(obj, serial)
      }
      let font = fontCache.get(obj)
      if (font === undefined) {
        font = readCharFontInfo(m, textPage, i)
        fontCache.set(obj, font)
      }
      if (font) lastFont = font
      let renderMode = renderModeCache.get(obj)
      if (renderMode === undefined) {
        renderMode = obj ? m._FPDFTextObj_GetTextRenderMode(obj) : -1
        renderModeCache.set(obj, renderMode)
      }
      // FPDF_TEXTRENDERMODE_INVISIBLE = 3; mode 7 adds a clip path on top
      const invisible = renderMode === 3 || renderMode === 7
      const isGenerated = t._FPDFText_IsGenerated(textPage, i) === 1

      // fill color, font size and weight are the text object's (fpdf_text.cpp
      // reads them off charinfo.text_object()): one query per object, not per
      // char. Chars without an object keep the per-char calls.
      let attrs = obj ? objAttrs.get(obj) : undefined
      if (attrs === undefined) {
        let color = '000000'
        if (m._FPDFText_GetFillColor(textPage, i, u4, u4 + 4, u4 + 8, u4 + 12)) {
          color = toHexColor(
            m.HEAPU32[u4 >> 2]!,
            m.HEAPU32[(u4 >> 2) + 1]!,
            m.HEAPU32[(u4 >> 2) + 2]!,
          )
        }
        attrs = {
          color,
          fontSize: m._FPDFText_GetFontSize(textPage, i),
          weight: m._FPDFText_GetFontWeight(textPage, i),
        }
        if (obj) objAttrs.set(obj, attrs)
      }
      // the char matrix is the object's text matrix for its own chars and the
      // form matrix for the spaces PDFium generates inside it (cpdf_textpage.cpp):
      // one per (object, generated)
      const matrixKey = obj * 2 + (isGenerated ? 1 : 0)
      let geometry = obj ? matrixCache.get(matrixKey) : undefined
      if (geometry === undefined) {
        // horizontal squeeze (PDF Tz / docx w:w) shows up as matrix a ≠ d;
        // the matrix also scales the nominal font size into page space (Chromium
        // print PDFs use size 16 with a 0.75 matrix for an effective 12pt)
        let hscale = 1
        let vscale = 1
        if (m._FPDFText_GetMatrix(textPage, i, f6)) {
          const base = f6 >> 2
          const sx = Math.hypot(m.HEAPF32[base]!, m.HEAPF32[base + 1]!)
          const sy = Math.hypot(m.HEAPF32[base + 2]!, m.HEAPF32[base + 3]!)
          if (sx > 0 && sy > 0) {
            hscale = sx / sy
            vscale = sy
          }
        }
        // some producers land a hair below 0 and PDFium reports ~2π; wrap to
        // (-π, π] here or the vertical-text gate reads upright text as rotated
        const angle = normalizeAngle(m._FPDFText_GetCharAngle(textPage, i))
        geometry = { hscale, vscale, angle }
        if (obj) matrixCache.set(matrixKey, geometry)
      }
      const { color, weight } = attrs
      const { hscale, vscale } = geometry

      const info = font ?? lastFont
      chars.push({
        code,
        // malformed/crafted PDFs surface sentinels above Unicode's ceiling
        // (0xFFFFFFFF, 0x110000); degrade to '' like other malformed chars —
        // fromCodePoint would throw RangeError on them
        text: code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : '',
        box,
        looseBox,
        originX,
        originY,
        angle: geometry.angle,
        hscale,
        fontSize: attrs.fontSize * vscale,
        // an explicit PS-name style outranks the descriptor weight in BOTH
        // directions: PDFium derives that weight from /StemV, and producers
        // write StemV values that read as bold on declared-Roman faces (P21 A)
        fontWeight:
          info.nameWeight === 'bold'
            ? Math.max(weight, 700)
            : info.nameWeight === 'regular'
              ? 400
              : weight > 0
                ? weight
                : 400,
        fontFamily: info.family,
        italic: info.italic,
        color,
        isGenerated,
        ...(invisible ? { invisible: true } : {}),
        isHyphen: t._FPDFText_IsHyphen(textPage, i) === 1,
        script: scriptOf(code),
        pdfCharIndex: i,
        textObjId: serial,
      })
    }
  } finally {
    for (const p of [d4, d2, u4, f4, f6]) m._free(p)
  }
  return chars
}

/** Copy a PDFium bitmap out of the heap as tightly-packed RGBA. */
function bitmapToRgba(
  m: PdfiumModule,
  bitmap: number,
): { rgba: Uint8Array; width: number; height: number } | null {
  const width = m._FPDFBitmap_GetWidth(bitmap)
  const height = m._FPDFBitmap_GetHeight(bitmap)
  const stride = m._FPDFBitmap_GetStride(bitmap)
  const format = m._FPDFBitmap_GetFormat(bitmap)
  const buffer = m._FPDFBitmap_GetBuffer(bitmap)
  if (width <= 0 || height <= 0 || !buffer) return null

  const rgba = new Uint8Array(width * height * 4)
  const heap = m.HEAPU8
  for (let y = 0; y < height; y++) {
    const rowIn = buffer + y * stride
    const rowOut = y * width * 4
    if (format === BITMAP_FORMAT_BGRA || format === BITMAP_FORMAT_BGRX) {
      for (let x = 0; x < width; x++) {
        const src = rowIn + x * 4
        const dst = rowOut + x * 4
        rgba[dst] = heap[src + 2]!
        rgba[dst + 1] = heap[src + 1]!
        rgba[dst + 2] = heap[src]!
        rgba[dst + 3] = format === BITMAP_FORMAT_BGRA ? heap[src + 3]! : 255
      }
    } else if (format === BITMAP_FORMAT_BGR) {
      for (let x = 0; x < width; x++) {
        const src = rowIn + x * 3
        const dst = rowOut + x * 4
        rgba[dst] = heap[src + 2]!
        rgba[dst + 1] = heap[src + 1]!
        rgba[dst + 2] = heap[src]!
        rgba[dst + 3] = 255
      }
    } else if (format === BITMAP_FORMAT_GRAY) {
      for (let x = 0; x < width; x++) {
        const v = heap[rowIn + x]!
        const dst = rowOut + x * 4
        rgba[dst] = v
        rgba[dst + 1] = v
        rgba[dst + 2] = v
        rgba[dst + 3] = 255
      }
    } else {
      return null
    }
  }
  return { rgba, width, height }
}

function readImages(
  m: PdfiumModule,
  doc: number,
  page: number,
  /** objects below this index are baked into the background stack (P9 B/P16 B) */
  skipBelowIndex = 0,
  /** pre-extraction drop test — skipping here saves the decode itself (P28):
   * a searchable scan's page-covering tiles would only be filtered out again */
  skipBox?: (box: Rect) => boolean,
  /** page /Rotate in quarter turns: GetRenderedBitmap ignores it, so the pixels
   * turn here to land upright in the display-space box (P27) */
  rotation = 0,
  /** the page's index, for flattening a see-through image onto what it covers */
  pageIndex = -1,
): ExtractedImage[] {
  const images: ExtractedImage[] = []
  const count = m._FPDFPage_CountObjects(page)
  const f6 = m._malloc(6 * 4)
  const readMatrix = (obj: number): Matrix => {
    if (!m._FPDFPageObj_GetMatrix(obj, f6)) return IDENTITY
    const base = f6 >> 2
    return [
      m.HEAPF32[base]!,
      m.HEAPF32[base + 1]!,
      m.HEAPF32[base + 2]!,
      m.HEAPF32[base + 3]!,
      m.HEAPF32[base + 4]!,
      m.HEAPF32[base + 5]!,
    ]
  }
  // slide/report exporters wrap page art in form XObjects (P29 E) — a
  // top-level-only walk ships those pages imageless. Nested boxes come from
  // the composed matrix over the image's unit square. The walk carries the
  // accumulated clip region and the nearest readable constant alpha (P34):
  // a photo drawn through `/GS gs` with ca 0.15 is a pale wash on the page,
  // and emitting its raw pixels ships it back at full saturation.
  const visit = (
    obj: number,
    parent: Matrix | null,
    depth: number,
    z: number,
    clip: Rect | null,
    gsAlpha: number,
  ): void => {
    const type = m._FPDFPageObj_GetType(obj)
    const ownClip = objectClipBox(m, obj)
    if (ownClip) {
      const mapped = mapRectByMatrix(parent ?? IDENTITY, ownClip)
      clip = clip === null ? mapped : intersectRects(clip, mapped)
      if (clip === null) return // fully clipped out
    }
    if (type === FPDF_PAGEOBJ_FORM) {
      if (
        depth >= FORM_RECURSION_MAX ||
        typeof m._FPDFFormObj_CountObjects !== 'function' ||
        typeof m._FPDFFormObj_GetObject !== 'function'
      ) {
        return
      }
      const formMatrix = composeMatrix(parent ?? IDENTITY, readMatrix(obj))
      const alpha = objectFillAlpha(m, obj) ?? gsAlpha
      const children = m._FPDFFormObj_CountObjects(obj)
      for (let c = 0; c < children; c++) {
        const child = m._FPDFFormObj_GetObject!(obj, c)
        if (child) visit(child, formMatrix, depth + 1, z, clip, alpha)
      }
      return
    }
    if (type !== FPDF_PAGEOBJ_IMAGE) return
    const own = readMatrix(obj)
    const composed = parent === null ? own : composeMatrix(parent, own)
    // GetRenderedBitmap draws in the object's own frame; an enclosing form
    // that flips an axis (Skia wraps svg content in a y-flipping form and
    // pre-flips the image matrix to compensate) leaves those pixels mirrored
    // relative to the page
    const mirror = parent === null ? NO_MIRROR : mirrorBetweenFrames(own, composed)
    let box: Rect
    if (parent === null) {
      if (!m._FPDFPageObj_GetBounds(obj, f6, f6 + 4, f6 + 8, f6 + 12)) return
      box = {
        x0: m.HEAPF32[f6 >> 2]!,
        y0: m.HEAPF32[(f6 >> 2) + 1]!,
        x1: m.HEAPF32[(f6 >> 2) + 2]!,
        y1: m.HEAPF32[(f6 >> 2) + 3]!,
      }
    } else {
      const [a, b, c, d, e, f] = composed
      const xs = [e, a + e, c + e, a + c + e]
      const ys = [f, b + f, d + f, b + d + f]
      box = {
        x0: minOf(xs),
        y0: minOf(ys),
        x1: maxOf(xs),
        y1: maxOf(ys),
      }
    }
    if (rectArea(box) <= 0) return
    const alpha = objectFillAlpha(m, obj) ?? gsAlpha
    if (alpha <= IMAGE_MIN_ALPHA) return // invisible ghost (soft-shadow plates)
    // visible extent = bounds ∩ clip; crop the pixels to match when the clip
    // meaningfully shrinks the box (a page-covering photo clipped to its hero
    // band would otherwise land squashed into the band)
    let cropBox: Rect | null = null
    if (clip !== null) {
      const visible = intersectRects(box, clip)
      if (visible === null) return
      const shrinks =
        visible.x0 - box.x0 > CLIP_SHRINK_MIN_PT ||
        visible.y0 - box.y0 > CLIP_SHRINK_MIN_PT ||
        box.x1 - visible.x1 > CLIP_SHRINK_MIN_PT ||
        box.y1 - visible.y1 > CLIP_SHRINK_MIN_PT
      // fraction-cropping the render assumes the bitmap spans the box without
      // rotation — skew/rotation keeps the old uncropped behavior
      const [ma, mb, mc, md] = composed
      const axisAligned = Math.abs(mb) + Math.abs(mc) < 1e-3 * (Math.abs(ma) + Math.abs(md))
      if (shrinks && axisAligned) cropBox = visible
    }
    if (skipBox !== undefined && skipBox(cropBox ?? box)) return
    const crop: CropWindow | null = cropBox
      ? {
          left: (cropBox.x0 - box.x0) / (box.x1 - box.x0),
          right: (box.x1 - cropBox.x1) / (box.x1 - box.x0),
          top: (box.y1 - cropBox.y1) / (box.y1 - box.y0),
          bottom: (cropBox.y0 - box.y0) / (box.y1 - box.y0),
        }
      : null
    // a top-level image on an unrotated page can be flattened onto what it
    // covers (renderUnderImage): only there do object indexes give its depth
    const flatten: FlattenTarget | null =
      parent === null && rotation === 0 && pageIndex >= 0
        ? { pageIndex, z, region: cropBox ?? box }
        : null
    const image = extractImagePayload(
      m,
      doc,
      page,
      obj,
      box,
      crop,
      alpha,
      rotation,
      mirror,
      flatten,
    )
    if (image) images.push({ ...image, ...(cropBox ? { box: cropBox } : {}), z })
  }
  try {
    for (let i = skipBelowIndex; i < count; i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (obj) visit(obj, null, 0, i, null, 255)
    }
  } finally {
    m._free(f6)
  }
  return images
}

function imageFilters(m: PdfiumModule, obj: number): string[] {
  const count = m._FPDFImageObj_GetImageFilterCount(obj)
  const filters: string[] = []
  for (let i = 0; i < count; i++) {
    const needed = m._FPDFImageObj_GetImageFilter(obj, i, 0, 0)
    if (needed <= 0) continue
    withAlloc(m, needed, (buf) => {
      m._FPDFImageObj_GetImageFilter(obj, i, buf, needed)
      filters.push(utf8Decoder.decode(m.HEAPU8.subarray(buf, buf + needed - 1)))
    })
  }
  return filters
}

/** alpha below this marks a pixel as meaningfully transparent (rounding-safe) */
const ALPHA_OPAQUE_MIN = 250

function rgbaHasTransparency(rgba: Uint8Array): boolean {
  for (let i = 3; i < rgba.length; i += 4) {
    if (rgba[i]! < ALPHA_OPAQUE_MIN) return true
  }
  return false
}

/** re-rendered transparent images cap at this size per dimension (px) */
const RERENDER_MAX_PX = 4096
/** natural resolution must beat the device-size render by this much to re-render */
const RERENDER_MIN_GAIN = 1.3
/**
 * total-pixel ceiling for one image render: GetRenderedBitmap follows the
 * object matrix, and a scan tile placed with a huge matrix asks the wasm heap
 * for gigabytes (hard 2GiB limit) — the alloc fails and the image silently
 * vanishes. Beyond the cap the matrix is pre-scaled DOWN instead (a
 * downsampled embed always beats a dropped one).
 */
const RENDER_MAX_TOTAL_PX = 24_000_000

/**
 * Render the image object through PDFium (transforms + soft masks applied).
 * GetRenderedBitmap sizes its output from the object matrix (device size); for
 * a transparent image that PNG is the ONLY payload we can emit, so when the
 * natural pixel size is clearly larger the matrix is temporarily scaled up to
 * render near natural resolution, then restored.
 */
function renderImageObjRgba(
  m: PdfiumModule,
  doc: number,
  page: number,
  obj: number,
  scale: number,
): { rgba: Uint8Array; width: number; height: number } | null {
  // clamp the requested scale so the output stays under the total-pixel cap
  const extents = withAlloc(m, 6 * 4, (f6) => {
    if (!m._FPDFPageObj_GetMatrix(obj, f6)) return null
    const v = m.HEAPF32.subarray(f6 >> 2, (f6 >> 2) + 6)
    return { w: Math.hypot(v[0]!, v[1]!), h: Math.hypot(v[2]!, v[3]!) }
  })
  if (extents !== null) {
    const outPx = extents.w * extents.h * scale * scale
    if (outPx > RENDER_MAX_TOTAL_PX) {
      scale = Math.sqrt(RENDER_MAX_TOTAL_PX / Math.max(1, extents.w * extents.h))
    }
  }
  const restore =
    scale !== 1
      ? withAlloc(m, 6 * 4, (f6) => {
          if (!m._FPDFPageObj_GetMatrix(obj, f6)) return null
          const base = f6 >> 2
          const orig = Array.from(m.HEAPF32.subarray(base, base + 6)) as number[]
          // scale extents only (a,b,c,d) — the bitmap size follows the
          // transformed bbox extents, translation does not matter
          for (let i = 0; i < 4; i++) m.HEAPF32[base + i] = orig[i]! * scale
          m._FPDFPageObj_SetMatrix(obj, f6)
          return orig
        })
      : null
  try {
    const bitmap = m._FPDFImageObj_GetRenderedBitmap(doc, page, obj)
    if (!bitmap) return null
    try {
      return bitmapToRgba(m, bitmap)
    } finally {
      m._FPDFBitmap_Destroy(bitmap)
    }
  } finally {
    if (restore) {
      withAlloc(m, 6 * 4, (f6) => {
        const base = f6 >> 2
        for (let i = 0; i < 6; i++) m.HEAPF32[base + i] = restore[i]!
        m._FPDFPageObj_SetMatrix(obj, f6)
      })
    }
  }
}

/**
 * Component count from a JPEG's SOF segment, or 0 when unparseable. Word
 * renders 4-component (CMYK/YCCK) JPEGs as black/inverted slabs, so only
 * 1- and 3-component streams may embed raw — others re-encode via the
 * rendered RGBA (P29 A).
 */
export function jpegSofComponents(data: Uint8Array): number {
  if (data.length < 4 || data[0] !== 0xff || data[1] !== 0xd8) return 0
  let i = 2
  while (i + 3 < data.length) {
    if (data[i] !== 0xff) return 0
    const marker = data[i + 1]!
    if (marker === 0xd8 || (marker >= 0xd0 && marker <= 0xd7)) {
      i += 2
      continue
    }
    if (marker === 0xda || marker === 0xd9) return 0 // hit scan data without a SOF
    const len = (data[i + 2]! << 8) | data[i + 3]!
    if (len < 2) return 0
    const isSof =
      marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc
    if (isSof) return i + 9 < data.length ? data[i + 9]! : 0
    i += 2 + len
  }
  return 0
}

/**
 * Filters that only wrap the bytes for transport (text-safe or compressed)
 * and leave a JPEG intact underneath: ReportLab writes every JPEG as
 * ASCII85Decode + DCTDecode, some producers as FlateDecode + DCTDecode.
 * Abbreviated names are the ones inline images use.
 */
const TRANSPORT_FILTERS = new Set([
  'ASCIIHexDecode',
  'AHx',
  'ASCII85Decode',
  'A85',
  'FlateDecode',
  'Fl',
  'LZWDecode',
  'LZW',
  'RunLengthDecode',
  'RL',
])

/** a DCT image whose stream is the JPEG itself, or the JPEG under transport filters */
export function isJpegFilterChain(filters: readonly string[]): boolean {
  const last = filters[filters.length - 1]
  return (
    (last === 'DCTDecode' || last === 'DCT') &&
    filters.slice(0, -1).every((f) => TRANSPORT_FILTERS.has(f))
  )
}

/**
 * Raw JPEG passthrough for a DCT image object; null = not eligible. With
 * transport filters ahead of DCTDecode, PDFium's decoded data stops at the
 * image decoder, so it is the JPEG file: embedding that keeps the photo's own
 * compression, where re-encoding its pixels as PNG made a 15 MB PDF of photos
 * a 99 MB .docx.
 */
function tryRawJpeg(
  m: PdfiumModule,
  obj: number,
  box: Rect,
  naturalW: number,
  naturalH: number,
  wrapped: boolean,
): ExtractedImage | null {
  const read = wrapped
    ? (buf: number, len: number) => m._FPDFImageObj_GetImageDataDecoded(obj, buf, len)
    : (buf: number, len: number) => m._FPDFImageObj_GetImageDataRaw(obj, buf, len)
  const size = read(0, 0)
  if (size <= 0 || naturalW <= 0 || naturalH <= 0) return null
  const data = withAlloc(m, size, (buf) => {
    read(buf, size)
    return Uint8Array.from(m.HEAPU8.subarray(buf, buf + size))
  })
  // what the filters left must be a JPEG file (SOI marker); anything else
  // takes the PNG path
  if (data[0] !== 0xff || data[1] !== 0xd8 || data[2] !== 0xff) return null
  const components = jpegSofComponents(data)
  if (components !== 1 && components !== 3) return null
  return { box, data, mime: 'image/jpeg', pixelWidth: naturalW, pixelHeight: naturalH }
}

/** where a top-level image sits: its page, paint index and visible region */
interface FlattenTarget {
  pageIndex: number
  z: number
  region: Rect
}

/**
 * The image's visible region as the page paints it, image included, with
 * nothing drawn above it: a SECOND instance of the page drops every object
 * after the image, and every text object before it (that text stays
 * editable in the document; baked into the picture it would show twice).
 * Renders `scale` pixels per point; null when the render is refused.
 */
function renderUnderImage(
  m: PdfiumModule,
  doc: number,
  target: FlattenTarget,
  scale: number,
): { rgba: Uint8Array; width: number; height: number } | null {
  const { region } = target
  const regionPx = (region.x1 - region.x0) * (region.y1 - region.y0) * scale * scale
  if (regionPx > RENDER_MAX_TOTAL_PX) {
    scale = Math.sqrt(RENDER_MAX_TOTAL_PX / Math.max(1, regionPx / (scale * scale)))
  }
  const width = Math.max(1, Math.min(RERENDER_MAX_PX, Math.round((region.x1 - region.x0) * scale)))
  const height = Math.max(1, Math.min(RERENDER_MAX_PX, Math.round((region.y1 - region.y0) * scale)))
  const page = m._FPDF_LoadPage(doc, target.pageIndex)
  if (!page) return null
  try {
    const total = m._FPDFPage_CountObjects(page)
    for (let i = total - 1; i >= 0; i--) {
      if (i === target.z) continue
      const obj = m._FPDFPage_GetObject(page, i)
      if (!obj) continue
      if (i < target.z && m._FPDFPageObj_GetType(obj) !== FPDF_PAGEOBJ_TEXT) continue
      if (m._FPDFPage_RemoveObject(page, obj)) m._FPDFPageObj_Destroy(obj)
    }
    const pageWidthPt = m._FPDF_GetPageWidthF(page)
    const pageHeightPt = m._FPDF_GetPageHeightF(page)
    const sx = width / (region.x1 - region.x0)
    const sy = height / (region.y1 - region.y0)
    const bitmap = m._FPDFBitmap_Create(width, height, 0)
    if (!bitmap) return null
    try {
      m._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)
      m._FPDF_RenderPageBitmap(
        bitmap,
        page,
        Math.round(-region.x0 * sx),
        Math.round(-(pageHeightPt - region.y1) * sy),
        Math.round(pageWidthPt * sx),
        Math.round(pageHeightPt * sy),
        0,
        0,
      )
      return bitmapToRgba(m, bitmap)
    } finally {
      m._FPDFBitmap_Destroy(bitmap)
    }
  } finally {
    m._FPDF_ClosePage(page)
  }
}

function extractImagePayload(
  m: PdfiumModule,
  doc: number,
  page: number,
  obj: number,
  box: Rect,
  crop: CropWindow | null = null,
  gsAlpha = 255,
  rotation = 0,
  mirror: Mirror = { x: false, y: false },
  flatten: FlattenTarget | null = null,
): ExtractedImage | null {
  const [naturalW, naturalH] = withAlloc(m, 8, (p) => {
    return m._FPDFImageObj_GetImagePixelSize(obj, p, p + 4)
      ? [m.HEAPU32[p >> 2]!, m.HEAPU32[(p >> 2) + 1]!]
      : [0, 0]
  })

  // Render first (transforms + soft masks applied) — the alpha channel decides
  // the payload. A masked image embedded as its bare base stream shows the
  // matte (usually black) where the PDF was transparent (P9 A).
  let px = renderImageObjRgba(m, doc, page, obj, 1)
  const transparent = px !== null && rgbaHasTransparency(px.rgba)

  // DCT-encoded OPAQUE images: the stream (under any transport filters) IS a
  // JPEG file — embed it as-is at natural resolution. (Transparent JPEGs must
  // carry their mask via PNG; a cropped or constant-alpha-washed image needs
  // pixel surgery — P34.)
  const filters = imageFilters(m, obj)
  const needsSurgery =
    crop !== null || gsAlpha < IMAGE_OPAQUE_ALPHA || rotation !== 0 || mirror.x || mirror.y
  if (!transparent && !needsSurgery && isJpegFilterChain(filters)) {
    const raw = tryRawJpeg(m, obj, box, naturalW, naturalH, filters.length > 1)
    if (raw) return raw
  }

  if (!px) return null
  // a see-through image (clipped to a shape, soft-masked, washed by a
  // constant alpha) can only travel as a PNG with an alpha channel: a
  // photo that way is several times its JPEG. Drawn together with what it
  // covers it is opaque and looks the same, so it can go as JPEG.
  if (flatten !== null && (transparent || gsAlpha < IMAGE_OPAQUE_ALPHA)) {
    const pxPerPt = Math.max(
      naturalW / Math.max(1e-3, box.x1 - box.x0),
      naturalH / Math.max(1e-3, box.y1 - box.y0),
    )
    const flat = renderUnderImage(m, doc, flatten, Math.min(Math.max(pxPerPt, 1), 4))
    if (flat) {
      const encoded = encodeRaster(flat.rgba, flat.width, flat.height)
      if (encoded.mime === 'image/jpeg') {
        return { box: flatten.region, ...encoded, pixelWidth: flat.width, pixelHeight: flat.height }
      }
    }
  }
  // PNG-payload image rendered well below its natural resolution → re-render
  // scaled up so the PNG keeps the source detail (the raw passthrough above
  // already carries full resolution for eligible JPEGs). Either axis counts:
  // a scan drawn with a quarter-turn matrix maps its tall side onto the
  // device width, and judging the width alone halved its resolution.
  const gain = Math.max(naturalW / Math.max(1, px.width), naturalH / Math.max(1, px.height))
  if (gain > RERENDER_MIN_GAIN) {
    const scale = Math.min(
      gain,
      RERENDER_MAX_PX / Math.max(1, px.width),
      RERENDER_MAX_PX / Math.max(1, px.height),
    )
    if (scale > 1) px = renderImageObjRgba(m, doc, page, obj, scale) ?? px
  }
  if (mirror.x || mirror.y) px = mirrorRgba(px, mirror)
  if (crop !== null) {
    px = cropRgba(px, crop)
    if (!px) return null
  }
  if (gsAlpha < IMAGE_OPAQUE_ALPHA) {
    // constant alpha rides the graphics state, not the pixels — bake it into
    // the PNG so Word composites the same pale wash the PDF shows (P34)
    const rgba = px.rgba
    for (let i = 3; i < rgba.length; i += 4) rgba[i] = (rgba[i]! * gsAlpha + 127) >> 8
  }
  if (rotation !== 0) px = rotateRgbaQuarter(px, rotation)
  return {
    box,
    ...encodeRaster(px.rgba, px.width, px.height),
    pixelWidth: px.width,
    pixelHeight: px.height,
  }
}

/** FS_MATRIX as a tuple: page = (a·x + c·y + e, b·x + d·y + f) */
type Matrix = [number, number, number, number, number, number]
const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0]

/** outer ∘ inner: apply `inner` first, then `outer` */
function composeMatrix(outer: Matrix, inner: Matrix): Matrix {
  const [oa, ob, oc, od, oe, of_] = outer
  const [ia, ib, ic, id, ie, if_] = inner
  return [
    oa * ia + oc * ib,
    ob * ia + od * ib,
    oa * ic + oc * id,
    ob * ic + od * id,
    oa * ie + oc * if_ + oe,
    ob * ie + od * if_ + of_,
  ]
}

/** bbox of `r` mapped through `mat` (bbox of the four transformed corners) */
function mapRectByMatrix(mat: Matrix, r: Rect): Rect {
  const [a, b, c, d, e, f] = mat
  const xs = [
    a * r.x0 + c * r.y0 + e,
    a * r.x1 + c * r.y0 + e,
    a * r.x0 + c * r.y1 + e,
    a * r.x1 + c * r.y1 + e,
  ]
  const ys = [
    b * r.x0 + d * r.y0 + f,
    b * r.x1 + d * r.y0 + f,
    b * r.x0 + d * r.y1 + f,
    b * r.x1 + d * r.y1 + f,
  ]
  return { x0: minOf(xs), y0: minOf(ys), x1: maxOf(xs), y1: maxOf(ys) }
}

/** rect intersection; null when empty */
function intersectRects(a: Rect, b: Rect): Rect | null {
  const x0 = Math.max(a.x0, b.x0)
  const y0 = Math.max(a.y0, b.y0)
  const x1 = Math.min(a.x1, b.x1)
  const y1 = Math.min(a.y1, b.y1)
  return x1 > x0 && y1 > y0 ? { x0, y0, x1, y1 } : null
}

// ── clip-region bounds (P34) ──
// Object bounds routinely lie about the painted extent: a card's accent bar
// is authored as a card-sized rect CLIPPED to its top sliver, and reading the
// bare bounds turns it into a giant slab over the card. A clip region is the
// INTERSECTION of its paths, so intersecting the per-path bboxes yields a
// safe outer bound on where the object can paint.

/**
 * Bounds of the object's clip region, in the space the object is placed in
 * (page space for top-level objects, the form's space for form children —
 * map through the PARENT matrix, not the object's own). null = no usable
 * clip info (keep the object as-is); bezier control points overshoot their
 * curve so the box only ever errs OUTWARD, never cutting real paint.
 */
function objectClipBox(m: PdfiumModule, obj: number): Rect | null {
  if (
    typeof m._FPDFPageObj_GetClipPath !== 'function' ||
    typeof m._FPDFClipPath_CountPaths !== 'function' ||
    typeof m._FPDFClipPath_CountPathSegments !== 'function' ||
    typeof m._FPDFClipPath_GetPathSegment !== 'function'
  ) {
    return null
  }
  const clip = m._FPDFPageObj_GetClipPath(obj)
  if (!clip) return null
  const paths = m._FPDFClipPath_CountPaths(clip)
  if (paths <= 0) return null
  return withAlloc(m, 2 * 4, (f2) => {
    let box: Rect | null = null
    for (let p = 0; p < paths; p++) {
      const segs = m._FPDFClipPath_CountPathSegments!(clip, p)
      if (segs <= 0) return null // unreadable path — no safe claim about the region
      let x0 = Infinity
      let y0 = Infinity
      let x1 = -Infinity
      let y1 = -Infinity
      for (let s = 0; s < segs; s++) {
        const seg = m._FPDFClipPath_GetPathSegment!(clip, p, s)
        if (!seg || !m._FPDFPathSegment_GetPoint(seg, f2, f2 + 4)) continue
        const px = m.HEAPF32[f2 >> 2]!
        const py = m.HEAPF32[(f2 >> 2) + 1]!
        if (px < x0) x0 = px
        if (py < y0) y0 = py
        if (px > x1) x1 = px
        if (py > y1) y1 = py
      }
      if (x0 > x1) return null
      box = box === null ? { x0, y0, x1, y1 } : intersectRects(box, { x0, y0, x1, y1 })
      if (box === null) return { x0: 0, y0: 0, x1: 0, y1: 0 } // empty region — nothing paints
    }
    return box
  })
}

/**
 * General-state fill alpha (0–255) the object paints with, or null when the
 * color API has nothing for it. PDFium composes the parse-time graphics state
 * down into form children, so a readable value already includes ancestors —
 * a NEARER readable value replaces (never multiplies) an inherited one.
 */
function objectFillAlpha(m: PdfiumModule, obj: number): number | null {
  return withAlloc(m, 4 * 4, (u4) =>
    m._FPDFPageObj_GetFillColor(obj, u4, u4 + 4, u4 + 8, u4 + 12)
      ? m.HEAPU32[(u4 >> 2) + 3]!
      : null,
  )
}

/** images at/below this composed constant alpha are invisible ghosts (drop) */
const IMAGE_MIN_ALPHA = 20
/** … and below this they carry the wash into their PNG alpha channel (P34) */
const IMAGE_OPAQUE_ALPHA = 250
/** per-edge clip shrink below this is rounding noise, not a real crop (pt) */
const CLIP_SHRINK_MIN_PT = 1

/** fractional crop window measured from the page-space top-left of the box */
interface CropWindow {
  left: number
  top: number
  right: number
  bottom: number
}

/** rotate a bitmap by `turns` clockwise quarter turns (PDF /Rotate semantics) */
export function rotateRgbaQuarter(
  px: { rgba: Uint8Array; width: number; height: number },
  turns: number,
): { rgba: Uint8Array; width: number; height: number } {
  const t = ((turns % 4) + 4) % 4
  if (t === 0) return px
  const { width: w, height: h, rgba } = px
  const ow = t === 2 ? w : h
  const oh = t === 2 ? h : w
  const out = new Uint8Array(rgba.length)
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const ox = t === 1 ? h - 1 - y : t === 2 ? w - 1 - x : y
      const oy = t === 1 ? x : t === 2 ? h - 1 - y : w - 1 - x
      const si = (y * w + x) * 4
      const di = (oy * ow + ox) * 4
      out[di] = rgba[si]!
      out[di + 1] = rgba[si + 1]!
      out[di + 2] = rgba[si + 2]!
      out[di + 3] = rgba[si + 3]!
    }
  }
  return { rgba: out, width: ow, height: oh }
}

/** which axes of a rendered image run opposite to the page (mirroring form matrix) */
export interface Mirror {
  x: boolean
  y: boolean
}

const NO_MIRROR: Mirror = { x: false, y: false }

/**
 * Axes along which the render frame (the image's own matrix) runs opposite to
 * the page frame (the composed matrix). Only axis-aligned frames can mirror: a
 * rotated form leaves both diagonals near zero, which is no sign flip at all.
 */
export function mirrorBetweenFrames(own: Matrix, composed: Matrix): Mirror {
  const aligned = (mt: Matrix) =>
    Math.abs(mt[1]) + Math.abs(mt[2]) < 1e-3 * (Math.abs(mt[0]) + Math.abs(mt[3]))
  if (!aligned(own) || !aligned(composed)) return NO_MIRROR
  return { x: own[0] * composed[0] < 0, y: own[3] * composed[3] < 0 }
}

/** mirror an RGBA render along the flagged axes so row 0 / column 0 face the page's top-left */
export function mirrorRgba(
  px: { rgba: Uint8Array; width: number; height: number },
  mirror: Mirror,
): { rgba: Uint8Array; width: number; height: number } {
  if (!mirror.x && !mirror.y) return px
  const { width: w, height: h, rgba } = px
  const out = new Uint8Array(rgba.length)
  for (let y = 0; y < h; y++) {
    const sy = mirror.y ? h - 1 - y : y
    if (!mirror.x) {
      out.set(rgba.subarray(sy * w * 4, (sy + 1) * w * 4), y * w * 4)
      continue
    }
    for (let x = 0; x < w; x++) {
      const si = (sy * w + (w - 1 - x)) * 4
      const di = (y * w + x) * 4
      out[di] = rgba[si]!
      out[di + 1] = rgba[si + 1]!
      out[di + 2] = rgba[si + 2]!
      out[di + 3] = rgba[si + 3]!
    }
  }
  return { rgba: out, width: w, height: h }
}

/** crop an RGBA render to a fractional window (row 0 = page-space top) */
export function cropRgba(
  px: { rgba: Uint8Array; width: number; height: number },
  crop: CropWindow,
): { rgba: Uint8Array; width: number; height: number } | null {
  const x0 = Math.max(0, Math.min(px.width, Math.round(crop.left * px.width)))
  const x1 = Math.max(0, Math.min(px.width, Math.round((1 - crop.right) * px.width)))
  const y0 = Math.max(0, Math.min(px.height, Math.round(crop.top * px.height)))
  const y1 = Math.max(0, Math.min(px.height, Math.round((1 - crop.bottom) * px.height)))
  const w = x1 - x0
  const h = y1 - y0
  if (w <= 0 || h <= 0) return null
  const rgba = new Uint8Array(w * h * 4)
  for (let y = 0; y < h; y++) {
    const src = ((y0 + y) * px.width + x0) * 4
    rgba.set(px.rgba.subarray(src, src + w * 4), y * w * 4)
  }
  return { rgba, width: w, height: h }
}

/** nested form XObjects deeper than this are ignored (malformed/pathological) */
const FORM_RECURSION_MAX = 4

/**
 * Read page path objects as raw polylines in page space (object matrix
 * applied). Bezier subpaths are kept but flagged; the analysis layer's shape
 * normalization decides what becomes a Stroke/Fill and what is ignored.
 * Form XObjects are entered recursively (P14 C): PowerPoint's PDF export
 * wraps divider lines in forms, and a top-level-only walk never sees them.
 */
function readPaths(m: PdfiumModule, page: number, skipBelowIndex = 0): RawPath[] {
  const paths: RawPath[] = []
  const count = m._FPDFPage_CountObjects(page)
  // scratch: 6 matrix floats / 2 point floats / 4 color uints / 2 drawmode ints share buffers
  const f6 = m._malloc(6 * 4)
  const u4 = m._malloc(4 * 4)

  const readMatrix = (obj: number): Matrix => {
    if (!m._FPDFPageObj_GetMatrix(obj, f6)) return IDENTITY
    const base = f6 >> 2
    return [
      m.HEAPF32[base]!,
      m.HEAPF32[base + 1]!,
      m.HEAPF32[base + 2]!,
      m.HEAPF32[base + 3]!,
      m.HEAPF32[base + 4]!,
      m.HEAPF32[base + 5]!,
    ]
  }

  const visit = (
    obj: number,
    parent: Matrix,
    depth: number,
    z: number,
    clip: Rect | null,
  ): void => {
    const type = m._FPDFPageObj_GetType(obj)
    // the accumulated clip region bounds where this object can paint (P34)
    const ownClip = objectClipBox(m, obj)
    if (ownClip) {
      const mapped = mapRectByMatrix(parent, ownClip)
      clip = clip === null ? mapped : intersectRects(clip, mapped)
      if (clip === null) return // fully clipped out
    }
    if (type === FPDF_PAGEOBJ_FORM) {
      if (
        depth >= FORM_RECURSION_MAX ||
        typeof m._FPDFFormObj_CountObjects !== 'function' ||
        typeof m._FPDFFormObj_GetObject !== 'function'
      ) {
        return
      }
      // children live in the form's own space; its matrix maps into `parent`
      const formMatrix = composeMatrix(parent, readMatrix(obj))
      const children = m._FPDFFormObj_CountObjects(obj)
      for (let i = 0; i < children; i++) {
        const child = m._FPDFFormObj_GetObject!(obj, i)
        if (child) visit(child, formMatrix, depth + 1, z, clip)
      }
      return
    }
    if (type !== FPDF_PAGEOBJ_PATH) return

    let filled = false
    let stroked = false
    if (m._FPDFPath_GetDrawMode(obj, u4, u4 + 4)) {
      filled = (m.HEAPU32[u4 >> 2]! | 0) !== 0
      stroked = m.HEAPU32[(u4 >> 2) + 1]! !== 0
    }
    if (!filled && !stroked) return // invisible (clip-only) path

    const [ma, mb, mc, md, me, mf] = composeMatrix(parent, readMatrix(obj))

    const readColor = (fn: (o: number, r: number, g: number, b: number, a: number) => number) => {
      if (!fn(obj, u4, u4 + 4, u4 + 8, u4 + 12)) return '000000'
      return toHexColor(m.HEAPU32[u4 >> 2]!, m.HEAPU32[(u4 >> 2) + 1]!, m.HEAPU32[(u4 >> 2) + 2]!)
    }
    let fillAlpha = 255
    const fillColor = (() => {
      if (!m._FPDFPageObj_GetFillColor(obj, u4, u4 + 4, u4 + 8, u4 + 12)) return '000000'
      fillAlpha = m.HEAPU32[(u4 >> 2) + 3]! // P10 C: translucent fills are glows, not shading
      return toHexColor(m.HEAPU32[u4 >> 2]!, m.HEAPU32[(u4 >> 2) + 1]!, m.HEAPU32[(u4 >> 2) + 2]!)
    })()
    const strokeColor = readColor(m._FPDFPageObj_GetStrokeColor.bind(m))
    let strokeWidth = 1
    if (m._FPDFPageObj_GetStrokeWidth(obj, f6)) strokeWidth = m.HEAPF32[f6 >> 2]!
    // scale the stroke width along with the object transform
    strokeWidth *= Math.sqrt(Math.abs(ma * md - mb * mc)) || 1

    const subpaths: RawSubpath[] = []
    let current: RawSubpath | null = null
    const segCount = m._FPDFPath_CountSegments(obj)
    for (let s = 0; s < segCount; s++) {
      const seg = m._FPDFPath_GetPathSegment(obj, s)
      if (!seg) continue
      const type = m._FPDFPathSegment_GetType(seg)
      if (!m._FPDFPathSegment_GetPoint(seg, f6, f6 + 4)) continue
      const px = m.HEAPF32[f6 >> 2]!
      const py = m.HEAPF32[(f6 >> 2) + 1]!
      const point = { x: ma * px + mc * py + me, y: mb * px + md * py + mf }
      if (type === FPDF_SEGMENT_MOVETO || !current) {
        current = { points: [point], closed: false, hasCurves: false, lineTo: [false] }
        subpaths.push(current)
      } else {
        current.points.push(point)
        current.lineTo!.push(type !== FPDF_SEGMENT_BEZIERTO && type !== FPDF_SEGMENT_MOVETO)
        if (type === FPDF_SEGMENT_BEZIERTO) current.hasCurves = true
      }
      if (m._FPDFPathSegment_GetClose(seg)) current.closed = true
    }
    if (subpaths.length === 0) return
    paths.push({
      subpaths,
      filled,
      stroked,
      fillColor,
      strokeColor,
      strokeWidth,
      fillAlpha,
      z,
      ...(depth > 0 ? { fromForm: true } : {}),
      ...(clip !== null ? { clipBox: clip } : {}),
    })
  }

  try {
    for (let i = skipBelowIndex; i < count; i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (obj) visit(obj, IDENTITY, 0, i, null)
    }
  } finally {
    m._free(f6)
    m._free(u4)
  }
  return paths
}

// ── searchable-scan OCR overlay recovery (P27) ──
// OCR tools stamp the recognized text over the scan as render-mode-3
// (invisible) glyphs. Dropping that layer silently empties the page, so when
// nearly ALL body text is invisible AND a page-covering image is present the
// page is a searchable scan: the OCR text is the page's real content.

/** minimum body chars before the OCR-overlay verdict is trusted */
const OCR_OVERLAY_MIN_CHARS = 20
/** visible body chars a page must have had before wholesale loss trips the guard */
const TEXT_LOST_MIN_CHARS = 10
/** share of invisible body chars that marks the page a searchable scan */
const OCR_OVERLAY_MIN_SHARE = 0.8
/** an image covering this share of the page area counts as the scan layer */
const OCR_SCAN_IMAGE_COVER = 0.8
/** char boxes shorter than this × fontSize are degenerate (OCR junk boxes) */
const OCR_BOX_MIN_H_RATIO = 0.3
/** nominal font sizes below this are OCR placeholders, resynth from box height */
const OCR_MIN_FONT_SIZE = 2
/** tight glyph boxes run about this share of an em (cap-height-ish) */
const OCR_BOX_EM_RATIO = 0.72
/** this many page-covering tiles mark a searchable scan graphics-dominant (P29 B) */
const OCR_GRAPHICS_MIN_TILES = 3

/** page-covering raw image objects: how many, and the topmost one's object index */
function pageCoveringImageStats(
  m: PdfiumModule,
  page: number,
  widthPt: number,
  heightPt: number,
): { count: number; topIndex: number } {
  const pageArea = widthPt * heightPt
  if (pageArea <= 0) return { count: 0, topIndex: -1 }
  return withAlloc(m, 16, (f4) => {
    const total = m._FPDFPage_CountObjects(page)
    let count = 0
    let topIndex = -1
    for (let i = 0; i < total; i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (m._FPDFPageObj_GetType(obj) !== FPDF_PAGEOBJ_IMAGE) continue
      if (!m._FPDFPageObj_GetBounds(obj, f4, f4 + 4, f4 + 8, f4 + 12)) continue
      const w = Math.min(m.HEAPF32[(f4 >> 2) + 2]!, widthPt) - Math.max(m.HEAPF32[f4 >> 2]!, 0)
      const h =
        Math.min(m.HEAPF32[(f4 >> 2) + 3]!, heightPt) - Math.max(m.HEAPF32[(f4 >> 2) + 1]!, 0)
      if (w > 0 && h > 0 && (w * h) / pageArea >= OCR_SCAN_IMAGE_COVER) {
        count++
        topIndex = i
      }
    }
    return { count, topIndex }
  })
}

/**
 * Flip a searchable scan's OCR layer visible. OCR geometry is sloppy in both
 * directions — pr-136-style zero-height boxes next to sane font sizes, and
 * jpeg2000-style 1pt nominal sizes next to sane boxes — so each char gets the
 * broken half resynthesized from the intact one. Returns true when the page
 * was recovered (caller drops the scan image and surfaces a warning).
 */
function recoverOcrOverlay(
  m: PdfiumModule,
  page: number,
  chars: PdfChar[],
  widthPt: number,
  heightPt: number,
): boolean {
  const body = chars.filter((c) => !c.isGenerated && !isWhitespaceCode(c.code))
  if (body.length < OCR_OVERLAY_MIN_CHARS) return false
  const invisible = body.filter((c) => c.invisible).length
  if (invisible / body.length < OCR_OVERLAY_MIN_SHARE) return false
  if (pageCoveringImageStats(m, page, widthPt, heightPt).count === 0) return false

  for (const c of chars) {
    if (c.invisible) delete c.invisible
    if (isWhitespaceCode(c.code)) continue
    const boxH = c.box.y1 - c.box.y0
    if (c.fontSize < OCR_MIN_FONT_SIZE && boxH >= OCR_MIN_FONT_SIZE) {
      c.fontSize = boxH / OCR_BOX_EM_RATIO
    } else if (c.fontSize >= OCR_MIN_FONT_SIZE && boxH < OCR_BOX_MIN_H_RATIO * c.fontSize) {
      // rebuild the tight box around the origin: ~0.8 em ascent, ~0.2 descent
      c.box = {
        x0: c.box.x0,
        x1: c.box.x1,
        y0: c.originY - 0.2 * c.fontSize,
        y1: c.originY + 0.8 * c.fontSize,
      }
      c.looseBox = c.box
    }
  }
  return true
}

// ── full-page background stack (P9 B) ──

/** a background-layer object must cover this share of BOTH page dimensions */
const BG_LAYER_DIM_COVER = 0.9
/**
 * beyond the z-order prefix the bar is higher (P16 B): a ~92%-cover white
 * CONTENT card over a photo must not extend the stack — only true full-bleed
 * washes/wallpapers do, or the card's own text would leave the flow
 */
const BG_EXT_DIM_COVER = 0.96
/** raster scale for background renders (px per pt) — backgrounds are soft imagery */
const BG_RENDER_SCALE = 1.5

/** stack path fills at/below this alpha are tints, not the page's background */
const BG_FILL_MIN_ALPHA = 128
/** every fill channel at/above this is the default paper tone, not a background */
const BG_FILL_WHITE_MIN = 0xf2

/**
 * The page's background stack: everything below (and including) the LAST
 * page-covering paint object (path fill / image / gradient shading).
 * `count` is the stack length; `rasterIndices` marks the page-covering
 * members a flat w:background color cannot carry — shadings/images, and
 * (P10 B) opaque non-white vector fills: w:background is one color per
 * DOCUMENT, so a lone colored page (deck cover, closing slide) loses its
 * wash unless it rides a per-page behindDoc render.
 *
 * The stack is not required to be a z-order prefix (P16 B): slide templates
 * leave wallpaper + junk furniture at the bottom and designers blank them
 * with a page wash drawn later; the wash's ExtGState transparency is
 * invisible to the object API, so only a true composite render (which also
 * bakes the buried furniture, occluded exactly as authored) is faithful.
 * Without a page-covering raster member the stack never extends past plain
 * washes — `rasterIndices` stays empty and the caller keeps the page as-is.
 */
/** a non-prefix page-covering image this transparent is a watermark overlay, not a wash */
const OVERLAY_TRANSPARENT_SHARE = 0.5

/** share of meaningfully transparent pixels in the image object's own render */
function imageTransparentShare(m: PdfiumModule, doc: number, page: number, obj: number): number {
  const px = renderImageObjRgba(m, doc, page, obj, 1)
  if (!px) return 0
  let transparent = 0
  let sampled = 0
  for (let i = 3; i < px.rgba.length; i += 16) {
    sampled++
    if (px.rgba[i]! < ALPHA_OPAQUE_MIN) transparent++
  }
  return sampled > 0 ? transparent / sampled : 0
}

/** a background-wrapper form may carry at most this many furniture text objects */
const BG_FORM_MAX_TEXT_OBJS = 10

/**
 * Background-wrapper form profile: paint children plus its (few) furniture
 * text objects. Gradient washes hide inside XObjects together with the
 * template's header/footer text — those text handles get buried into the
 * background bake with the rest of the form. A form carrying MORE text is a
 * content wrapper (some generators wrap the whole page) and stays out: baking
 * it would turn the body into pixels. Returns null when not admissible.
 */
function formBgProfile(
  m: PdfiumModule,
  form: number,
  depth = 0,
): { paints: number; textHandles: number[] } | null {
  if (
    depth > 3 ||
    typeof m._FPDFFormObj_CountObjects !== 'function' ||
    typeof m._FPDFFormObj_GetObject !== 'function'
  ) {
    return null
  }
  const children = m._FPDFFormObj_CountObjects(form)
  if (children === 0 || children > 64) return null
  let paints = 0
  const textHandles: number[] = []
  for (let i = 0; i < children; i++) {
    const child = m._FPDFFormObj_GetObject(form, i)
    if (!child) return null
    const type = m._FPDFPageObj_GetType(child)
    if (type === FPDF_PAGEOBJ_TEXT) {
      textHandles.push(child)
      if (textHandles.length > BG_FORM_MAX_TEXT_OBJS) return null
    } else if (type === FPDF_PAGEOBJ_FORM) {
      const sub = formBgProfile(m, child, depth + 1)
      if (sub === null) return null
      paints += sub.paints
      textHandles.push(...sub.textHandles)
      if (textHandles.length > BG_FORM_MAX_TEXT_OBJS) return null
    } else {
      paints++
    }
  }
  return paints > 0 ? { paints, textHandles } : null
}

function detectBackgroundStack(
  m: PdfiumModule,
  doc: number,
  page: number,
  widthPt: number,
  heightPt: number,
  contentBox: Rect | null,
): {
  count: number
  rasterIndices: number[]
  formTextHandles: Set<number>
  /** every raster member is a white-reporting fill — probe the bake first */
  suspectOnly: boolean
} {
  const total = m._FPDFPage_CountObjects(page)
  const pageBox: Rect = { x0: 0, y0: 0, x1: widthPt, y1: heightPt }
  const rasterIndices: number[] = []
  const formTextHandles = new Set<number>()
  let count = 0
  let sureCount = 0
  let inPrefix = true
  withAlloc(m, 4 * 4, (f4) => {
    for (let i = 0; i < total; i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      const type = m._FPDFPageObj_GetType(obj)
      // a path with no visible ink (Skia exporters park page-covering alpha-0
      // bounding rects high in the z-order) cannot occlude anything — it must
      // neither ride the stack (it would pull live content under it into the
      // "buried" purge) nor break the prefix
      if (type === FPDF_PAGEOBJ_PATH && !pathPaintsInk(m, obj, f4)) continue
      // a page-covering background-wrapper FORM in the bottom prefix joins the
      // stack (gradient washes hide inside XObjects); above live content it
      // could be a watermark riding on text, so only the prefix admits forms
      const formProfile = type === FPDF_PAGEOBJ_FORM && inPrefix ? formBgProfile(m, obj) : null
      const isPaint =
        type === FPDF_PAGEOBJ_PATH || type === FPDF_PAGEOBJ_IMAGE || type === FPDF_PAGEOBJ_SHADING
      if (
        (!isPaint && formProfile === null) ||
        !m._FPDFPageObj_GetBounds(obj, f4, f4 + 4, f4 + 8, f4 + 12)
      ) {
        inPrefix = false
        continue
      }
      const bounds: Rect = {
        x0: m.HEAPF32[f4 >> 2]!,
        y0: m.HEAPF32[(f4 >> 2) + 1]!,
        x1: m.HEAPF32[(f4 >> 2) + 2]!,
        y1: m.HEAPF32[(f4 >> 2) + 3]!,
      }
      const cover = inPrefix ? BG_LAYER_DIM_COVER : BG_EXT_DIM_COVER
      // a fill covering the print content box occludes everything on such a
      // page just like a full-bleed wash does (the margins carry no ink)
      if (
        !coversBox(bounds, pageBox, cover) &&
        !(contentBox !== null && coversBox(bounds, contentBox, cover))
      ) {
        inPrefix = false
        continue
      }
      // a page-covering image drawn OVER the content that is mostly
      // transparent pixels is a watermark riding on top, not a background
      // wash — extending the stack would bury the live text under it (P27)
      if (
        !inPrefix &&
        type === FPDF_PAGEOBJ_IMAGE &&
        imageTransparentShare(m, doc, page, obj) > OVERLAY_TRANSPARENT_SHARE
      ) {
        continue
      }
      const sureRaster = type !== FPDF_PAGEOBJ_PATH || pathIsColoredFill(m, obj, f4)
      // pattern/gradient fills voice the white fallback color through the
      // color API, indistinguishable from a real white wash here — a
      // bottom-prefix one is a raster SUSPECT: the caller probe-bakes the
      // stack and deactivates it when the result is near-white (plain page)
      const suspect = !sureRaster && inPrefix && pathIsOpaqueFill(m, obj, f4)
      const raster = sureRaster || suspect
      // plain (near-white / translucent) washes only ride the stack when a
      // raster member is already below them — alone they never pull
      // mid-stack content into the bake
      if (inPrefix || raster || rasterIndices.length > 0) count = i + 1
      if (raster) {
        rasterIndices.push(i)
        if (sureRaster) sureCount++
      }
      if (formProfile !== null && raster) {
        for (const h of formProfile.textHandles) formTextHandles.add(h)
      }
    }
  })
  return { count, rasterIndices, formTextHandles, suspectOnly: sureCount === 0 }
}

/**
 * Print content box (P35): the bottom-most opaque fill whose bounds frame the
 * page's ink inside uniform margins. Alpha-0 page-covering rects (Skia
 * bounding artifacts) lay no ink and neither widen the ink nor qualify.
 */
function pageContentBox(
  m: PdfiumModule,
  page: number,
  widthPt: number,
  heightPt: number,
): Rect | null {
  const total = m._FPDFPage_CountObjects(page)
  const boxes: Rect[] = []
  const fills: Rect[] = []
  withAlloc(m, 4 * 4, (f4) => {
    for (let i = 0; i < total; i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (!obj) continue
      const type = m._FPDFPageObj_GetType(obj)
      const isPath = type === FPDF_PAGEOBJ_PATH
      if (isPath && !pathPaintsInk(m, obj, f4)) continue
      if (!m._FPDFPageObj_GetBounds(obj, f4, f4 + 4, f4 + 8, f4 + 12)) continue
      const box: Rect = {
        x0: m.HEAPF32[f4 >> 2]!,
        y0: m.HEAPF32[(f4 >> 2) + 1]!,
        x1: m.HEAPF32[(f4 >> 2) + 2]!,
        y1: m.HEAPF32[(f4 >> 2) + 3]!,
      }
      if (box.x1 <= box.x0 || box.y1 <= box.y0) continue
      boxes.push(box)
      if (isPath && pathIsOpaqueFill(m, obj, f4)) fills.push(box)
    }
  })
  // the wash is drawn early: the first (bottom-z) opaque fill that frames the ink wins
  for (const f of fills) {
    const box = printContentBox(f, boxes, widthPt, heightPt)
    if (box) return box
  }
  return null
}

// ── pattern-filled paths (P35) ──
// CSS gradients print as PATHS filled with a shading/tiling PATTERN. PDFium's
// color API cannot voice a pattern: CPDF_ColorState::SetPattern reports a
// shading pattern as white and a colored tiling pattern as 0xBFBFBF, so the
// gradient cover/card reached the fill pool as a plain white/grey rectangle
// and was dropped (or shaded flat grey). Paths reporting exactly those
// fallback colors are probed with a tiny render of the object alone; the ones
// whose pixels disagree with the reported color rasterize transparent into
// the image stream and leave the path stream.

/** PDFium's pattern fallback colors (channel value, all three equal) */
const PATTERN_FALLBACK_CHANNELS = new Set([0xff, 0xbf])
/** smaller fills are bullets/rules — never gradients worth a bitmap */
const PATTERN_MIN_AREA_PT2 = 400
/** thinner strips are text-line highlights/underlines — a flow-breaking image buys nothing */
const PATTERN_MIN_DIM_PT = 12
/** probe render longest side (px) — enough to tell a gradient from a flat fill */
const PATTERN_PROBE_PX = 24
/** a probe pixel this far from the reported color (any channel) is not that color */
const PATTERN_COLOR_TOL = 24
/** probe pixels below this alpha are unpainted */
const PATTERN_PROBE_MIN_ALPHA = 8
/** the object must actually paint this share of its own bounds to be judged */
const PATTERN_PROBE_MIN_COVER = 0.05
/** per page, largest candidates first */
const PATTERN_MAX_PROBES = 48
const PATTERN_RENDER_SCALE = 1.5
const PATTERN_RENDER_MAX_PX = 4_000_000

/** render one top-level object alone, transparent, cropped to `region` at `scale` */
function renderObjectAloneRgba(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  index: number,
  region: Rect,
  scale: number,
): { rgba: Uint8Array; width: number; height: number } | null {
  const page = m._FPDF_LoadPage(doc, pageIndex)
  if (!page) return null
  try {
    const total = m._FPDFPage_CountObjects(page)
    for (let i = total - 1; i >= 0; i--) {
      if (i === index) continue
      const obj = m._FPDFPage_GetObject(page, i)
      if (obj && m._FPDFPage_RemoveObject(page, obj)) m._FPDFPageObj_Destroy(obj)
    }
    const pageWidthPt = m._FPDF_GetPageWidthF(page)
    const pageHeightPt = m._FPDF_GetPageHeightF(page)
    const width = Math.max(1, Math.round((region.x1 - region.x0) * scale))
    const height = Math.max(1, Math.round((region.y1 - region.y0) * scale))
    const bitmap = m._FPDFBitmap_Create(width, height, 1)
    if (!bitmap) return null
    try {
      m._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0x00000000)
      m._FPDF_RenderPageBitmap(
        bitmap,
        page,
        Math.round(-region.x0 * scale),
        Math.round(-(pageHeightPt - region.y1) * scale),
        Math.round(pageWidthPt * scale),
        Math.round(pageHeightPt * scale),
        0,
        0,
      )
      return bitmapToRgba(m, bitmap)
    } finally {
      m._FPDFBitmap_Destroy(bitmap)
    }
  } finally {
    m._FPDF_ClosePage(page)
  }
}

/**
 * Probe verdict: 'flat' = the object really is the reported color (a plain
 * white card — stays a path); 'pattern' = its pixels disagree (gradient /
 * tile art — rasterize); 'invisible' = it paints next to nothing (a fully
 * soft-masked layer — drop, it must not survive as a grey rectangle).
 */
function probeVerdict(px: { rgba: Uint8Array }, channel: number): 'flat' | 'pattern' | 'invisible' {
  let covered = 0
  let sampled = 0
  let off = false
  for (let i = 0; i < px.rgba.length; i += 4) {
    sampled++
    // any paint counts: a translucent white plate (alpha 0.15) is a real flat
    // fill, only a fully masked-out layer is invisible
    if (px.rgba[i + 3]! < PATTERN_PROBE_MIN_ALPHA) continue
    covered++
    if (
      Math.abs(px.rgba[i]! - channel) > PATTERN_COLOR_TOL ||
      Math.abs(px.rgba[i + 1]! - channel) > PATTERN_COLOR_TOL ||
      Math.abs(px.rgba[i + 2]! - channel) > PATTERN_COLOR_TOL
    ) {
      off = true
    }
  }
  if (sampled === 0 || covered / sampled < PATTERN_PROBE_MIN_COVER) return 'invisible'
  return off ? 'pattern' : 'flat'
}

/**
 * Pattern-filled paths → transparent bitmaps in the image stream (P35).
 * Returns the images plus the top-level indices readPaths must skip.
 */
function readPatternFills(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  page: number,
  widthPt: number,
  heightPt: number,
  skipBelowIndex: number,
): { images: ExtractedImage[]; consumed: Set<number> } {
  const images: ExtractedImage[] = []
  const consumed = new Set<number>()
  const total = m._FPDFPage_CountObjects(page)
  const candidates: { index: number; box: Rect; channel: number }[] = []
  withAlloc(m, 4 * 4, (u4) => {
    for (let i = skipBelowIndex; i < total; i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (!obj || m._FPDFPageObj_GetType(obj) !== FPDF_PAGEOBJ_PATH) continue
      if (!m._FPDFPath_GetDrawMode(obj, u4, u4 + 4) || (m.HEAPU32[u4 >> 2]! | 0) === 0) continue
      if (!m._FPDFPageObj_GetFillColor(obj, u4, u4 + 4, u4 + 8, u4 + 12)) continue
      const r = m.HEAPU32[u4 >> 2]!
      const g = m.HEAPU32[(u4 >> 2) + 1]!
      const b = m.HEAPU32[(u4 >> 2) + 2]!
      const a = m.HEAPU32[(u4 >> 2) + 3]!
      if (r !== g || g !== b || !PATTERN_FALLBACK_CHANNELS.has(r) || a <= IMAGE_MIN_ALPHA) continue
      if (!m._FPDFPageObj_GetBounds(obj, u4, u4 + 4, u4 + 8, u4 + 12)) continue
      const box: Rect = {
        x0: Math.max(0, m.HEAPF32[u4 >> 2]!),
        y0: Math.max(0, m.HEAPF32[(u4 >> 2) + 1]!),
        x1: Math.min(widthPt, m.HEAPF32[(u4 >> 2) + 2]!),
        y1: Math.min(heightPt, m.HEAPF32[(u4 >> 2) + 3]!),
      }
      const w = box.x1 - box.x0
      const h = box.y1 - box.y0
      if (w < PATTERN_MIN_DIM_PT || h < PATTERN_MIN_DIM_PT || w * h < PATTERN_MIN_AREA_PT2) continue
      candidates.push({ index: i, box, channel: r })
    }
  })
  if (candidates.length === 0) return { images, consumed }
  candidates.sort((p, q) => rectArea(q.box) - rectArea(p.box))
  for (const c of candidates.slice(0, PATTERN_MAX_PROBES)) {
    const w = c.box.x1 - c.box.x0
    const h = c.box.y1 - c.box.y0
    const probe = renderObjectAloneRgba(
      m,
      doc,
      pageIndex,
      c.index,
      c.box,
      PATTERN_PROBE_PX / Math.max(w, h),
    )
    if (!probe) continue
    const verdict = probeVerdict(probe, c.channel)
    if (process.env['PDF2DOCX_DEBUG_PATTERN'] !== undefined) {
      console.error(
        `[pattern] page ${pageIndex + 1} obj ${c.index} box ${JSON.stringify(c.box)} ch ${c.channel} → ${verdict}`,
      )
    }
    if (verdict === 'invisible') {
      consumed.add(c.index)
      continue
    }
    // 0xBFBFBF is only ever the colored-tiling placeholder — a flat probe
    // means a uniform tile, still not grey
    if (verdict === 'flat' && c.channel !== 0xbf) continue
    const scale = Math.min(PATTERN_RENDER_SCALE, Math.sqrt(PATTERN_RENDER_MAX_PX / (w * h)))
    const px = renderObjectAloneRgba(m, doc, pageIndex, c.index, c.box, scale)
    if (!px) continue
    consumed.add(c.index)
    images.push({
      box: c.box,
      ...encodeRaster(px.rgba, px.width, px.height),
      pixelWidth: px.width,
      pixelHeight: px.height,
      z: c.index,
      synthetic: true,
    })
  }
  return { images, consumed }
}

/** handles of text objects buried under the background stack (P16 B) */
function buriedTextObjects(m: PdfiumModule, page: number, stackCount: number): Set<number> {
  const handles = new Set<number>()
  for (let i = 0; i < stackCount; i++) {
    const obj = m._FPDFPage_GetObject(page, i)
    if (obj && m._FPDFPageObj_GetType(obj) === FPDF_PAGEOBJ_TEXT) handles.add(obj)
  }
  return handles
}

/** a filled path whose color is opaque and clearly not the white paper tone */
function pathIsColoredFill(m: PdfiumModule, obj: number, scratch16: number): boolean {
  if (!pathIsOpaqueFill(m, obj, scratch16)) return false
  const r = m.HEAPU32[scratch16 >> 2]!
  const g = m.HEAPU32[(scratch16 >> 2) + 1]!
  const b = m.HEAPU32[(scratch16 >> 2) + 2]!
  return r < BG_FILL_WHITE_MIN || g < BG_FILL_WHITE_MIN || b < BG_FILL_WHITE_MIN
}

/** a path lays visible ink when it fills or strokes with alpha > 0 */
function pathPaintsInk(m: PdfiumModule, obj: number, scratch16: number): boolean {
  if (!m._FPDFPath_GetDrawMode(obj, scratch16, scratch16 + 4)) return false
  const filled = (m.HEAPU32[scratch16 >> 2]! | 0) !== 0
  const stroked = (m.HEAPU32[(scratch16 >> 2) + 1]! | 0) !== 0
  if (
    filled &&
    m._FPDFPageObj_GetFillColor(obj, scratch16, scratch16 + 4, scratch16 + 8, scratch16 + 12) &&
    m.HEAPU32[(scratch16 >> 2) + 3]! > 0
  ) {
    return true
  }
  if (
    stroked &&
    m._FPDFPageObj_GetStrokeColor(obj, scratch16, scratch16 + 4, scratch16 + 8, scratch16 + 12) &&
    m.HEAPU32[(scratch16 >> 2) + 3]! > 0
  ) {
    return true
  }
  return false
}

/** opaque filled path of ANY reported color — leaves the fill color in scratch16 */
function pathIsOpaqueFill(m: PdfiumModule, obj: number, scratch16: number): boolean {
  if (!m._FPDFPath_GetDrawMode(obj, scratch16, scratch16 + 4)) return false
  if ((m.HEAPU32[scratch16 >> 2]! | 0) === 0) return false // not filled
  if (!m._FPDFPageObj_GetFillColor(obj, scratch16, scratch16 + 4, scratch16 + 8, scratch16 + 12)) {
    return false
  }
  return m.HEAPU32[(scratch16 >> 2) + 3]! >= BG_FILL_MIN_ALPHA
}

/** every sampled channel at/above this = white page, background not worth carrying */
const BG_RENDER_WHITE_MIN = 0xf2

/** samples every 4th pixel — a near-white render is the default paper, not a background */
function rgbaIsNearWhite(rgba: Uint8Array): boolean {
  for (let i = 0; i < rgba.length; i += 16) {
    if (
      rgba[i]! < BG_RENDER_WHITE_MIN ||
      rgba[i + 1]! < BG_RENDER_WHITE_MIN ||
      rgba[i + 2]! < BG_RENDER_WHITE_MIN
    ) {
      return false
    }
  }
  return true
}

/**
 * Render only the page's background stack: a SECOND instance of the page is
 * loaded (each FPDF_LoadPage parses its own object list), every object above
 * the stack is removed from that instance, and the remainder renders onto a
 * white-backed bitmap. The shared page dictionary is never regenerated, so
 * the main page instance is unaffected. Near-white results return null.
 */
function renderPageBackground(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  stackCount: number,
): PageRender | null {
  const page = m._FPDF_LoadPage(doc, pageIndex)
  if (!page) return null
  try {
    const total = m._FPDFPage_CountObjects(page)
    for (let i = total - 1; i >= stackCount; i--) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (obj && m._FPDFPage_RemoveObject(page, obj)) m._FPDFPageObj_Destroy(obj)
    }
    const width = Math.max(1, Math.round(m._FPDF_GetPageWidthF(page) * BG_RENDER_SCALE))
    const height = Math.max(1, Math.round(m._FPDF_GetPageHeightF(page) * BG_RENDER_SCALE))
    const bitmap = m._FPDFBitmap_Create(width, height, 0)
    if (!bitmap) return null
    try {
      m._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)
      m._FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, 0)
      const px = bitmapToRgba(m, bitmap)
      if (!px || rgbaIsNearWhite(px.rgba)) return null
      return {
        ...encodeRaster(px.rgba, px.width, px.height),
        pixelWidth: px.width,
        pixelHeight: px.height,
      }
    } finally {
      m._FPDFBitmap_Destroy(bitmap)
    }
  } finally {
    m._FPDF_ClosePage(page)
  }
}

/** Render the whole page to an opaque white-backed PNG (fallback fidelity path). */
export function renderPagePng(m: PdfiumModule, page: number, scale: number): PageRender | null {
  const width = Math.max(1, Math.round(m._FPDF_GetPageWidthF(page) * scale))
  const height = Math.max(1, Math.round(m._FPDF_GetPageHeightF(page) * scale))
  const bitmap = m._FPDFBitmap_Create(width, height, 0)
  if (!bitmap) return null
  try {
    m._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)
    // FPDF_ANNOT (1): a mark-up drawn in the app is saved as an annotation with
    // an appearance stream, not as page content. Without the flag the bitmap is
    // blank wherever the page holds only drawings, and a rasterized page loses
    // them; the bytes on disk already carry them, so the render must too.
    m._FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, 1 /* FPDF_ANNOT */)
    const px = bitmapToRgba(m, bitmap)
    if (!px) return null
    const data = encodeRgbaPng(px.rgba, px.width, px.height)
    // recognition reads the PNG; the document embeds the JPEG when it is smaller
    const embed = jpegIfSmaller(px.rgba, px.width, px.height, data)
    return {
      data,
      mime: 'image/png',
      pixelWidth: px.width,
      pixelHeight: px.height,
      ...(embed ? { embed: { data: embed, mime: 'image/jpeg' as const } } : {}),
    }
  } finally {
    m._FPDFBitmap_Destroy(bitmap)
  }
}

/**
 * Render one page region to an opaque PNG (P4 vector-illustration path). The
 * page renders scaled with a negative offset so only the region lands on the
 * bitmap — PDFium clips everything outside it.
 */
export function renderPageRegionPng(
  m: PdfiumModule,
  page: number,
  region: Rect,
  scale: number,
): PageRender | null {
  const pageWidthPt = m._FPDF_GetPageWidthF(page)
  const pageHeightPt = m._FPDF_GetPageHeightF(page)
  const width = Math.max(1, Math.round((region.x1 - region.x0) * scale))
  const height = Math.max(1, Math.round((region.y1 - region.y0) * scale))
  const bitmap = m._FPDFBitmap_Create(width, height, 0)
  if (!bitmap) return null
  try {
    m._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)
    // device origin is the page's TOP-left corner (y down)
    m._FPDF_RenderPageBitmap(
      bitmap,
      page,
      Math.round(-region.x0 * scale),
      Math.round(-(pageHeightPt - region.y1) * scale),
      Math.round(pageWidthPt * scale),
      Math.round(pageHeightPt * scale),
      0,
      0,
    )
    const px = bitmapToRgba(m, bitmap)
    if (!px) return null
    return {
      ...encodeRaster(px.rgba, px.width, px.height),
      pixelWidth: px.width,
      pixelHeight: px.height,
    }
  } finally {
    m._FPDFBitmap_Destroy(bitmap)
  }
}

// ── decor shadings (P19, canvas pages only) ──
// Non-page-covering gradient SHADING objects (slide title bars, accent
// strips) have no path/image representation anywhere in the pipeline and
// were dropped outright. They rasterize here on a TRANSPARENT bitmap so the
// canvas path can pin them at their measured position; the flow path never
// reads the field, so its output is byte-identical.

/** a shading covering at/above this share of the page is background, not decor */
const DECOR_SHADING_MAX_COVER = 0.85
/** ignore sub-2pt slivers (hairline gradient artifacts) */
const DECOR_SHADING_MIN_DIM_PT = 2
const DECOR_RENDER_SCALE = 2

/** rasterize the page's decor shadings (transparent bg), one image per object */
function readShadingDecor(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  widthPt: number,
  heightPt: number,
  stackSkip: number,
  vectorRegions: readonly Rect[],
  rotation: number,
  dx: number,
  dy: number,
): ExtractedImage[] {
  const page = m._FPDF_LoadPage(doc, pageIndex)
  if (!page) return []
  try {
    const total = m._FPDFPage_CountObjects(page)
    const keep = new Map<number, Rect>()
    const toDisplay =
      rotation === 1 || rotation === 2 || rotation === 3
        ? rotateToDisplay(rotation, widthPt, heightPt)
        : null
    withAlloc(m, 4 * 4, (f4) => {
      for (let i = stackSkip; i < total; i++) {
        const obj = m._FPDFPage_GetObject(page, i)
        if (!obj || m._FPDFPageObj_GetType(obj) !== FPDF_PAGEOBJ_SHADING) continue
        if (!m._FPDFPageObj_GetBounds(obj, f4, f4 + 4, f4 + 8, f4 + 12)) continue
        const rawBox: Rect = {
          x0: m.HEAPF32[f4 >> 2]!,
          y0: m.HEAPF32[(f4 >> 2) + 1]!,
          x1: m.HEAPF32[(f4 >> 2) + 2]!,
          y1: m.HEAPF32[(f4 >> 2) + 3]!,
        }
        shiftRect(rawBox, dx, dy)
        toDisplay?.rect(rawBox)
        const box: Rect = {
          x0: Math.max(0, rawBox.x0),
          y0: Math.max(0, rawBox.y0),
          x1: Math.min(widthPt, rawBox.x1),
          y1: Math.min(heightPt, rawBox.y1),
        }
        const w = box.x1 - box.x0
        const h = box.y1 - box.y0
        if (w < DECOR_SHADING_MIN_DIM_PT || h < DECOR_SHADING_MIN_DIM_PT) continue
        if (w * h >= DECOR_SHADING_MAX_COVER * widthPt * heightPt) continue
        const cx = (box.x0 + box.x1) / 2
        const cy = (box.y0 + box.y1) / 2
        // a vector-region bitmap already shows it
        if (vectorRegions.some((v) => cx >= v.x0 && cx <= v.x1 && cy >= v.y0 && cy <= v.y1)) {
          continue
        }
        keep.set(i, box)
      }
    })
    if (keep.size === 0) return []
    // strip everything else from this SECOND page instance and render the
    // shadings alone over a fully transparent bitmap
    for (let i = total - 1; i >= 0; i--) {
      if (keep.has(i)) continue
      const obj = m._FPDFPage_GetObject(page, i)
      if (obj && m._FPDFPage_RemoveObject(page, obj)) m._FPDFPageObj_Destroy(obj)
    }
    const bw = Math.max(1, Math.round(widthPt * DECOR_RENDER_SCALE))
    const bh = Math.max(1, Math.round(heightPt * DECOR_RENDER_SCALE))
    const bitmap = m._FPDFBitmap_Create(bw, bh, 1)
    if (!bitmap) return []
    try {
      m._FPDFBitmap_FillRect(bitmap, 0, 0, bw, bh, 0x00000000)
      m._FPDF_RenderPageBitmap(bitmap, page, 0, 0, bw, bh, 0, 0)
      const px = bitmapToRgba(m, bitmap)
      if (!px) return []
      const out: ExtractedImage[] = []
      for (const [z, box] of keep) {
        // crop the object's bounds out of the page render (device y is down)
        const cx0 = Math.max(0, Math.floor(box.x0 * DECOR_RENDER_SCALE))
        const cy0 = Math.max(0, Math.floor((heightPt - box.y1) * DECOR_RENDER_SCALE))
        const cw = Math.min(
          px.width - cx0,
          Math.max(1, Math.ceil((box.x1 - box.x0) * DECOR_RENDER_SCALE)),
        )
        const ch = Math.min(
          px.height - cy0,
          Math.max(1, Math.ceil((box.y1 - box.y0) * DECOR_RENDER_SCALE)),
        )
        if (cw <= 0 || ch <= 0) continue
        const rgba = new Uint8Array(cw * ch * 4)
        for (let y = 0; y < ch; y++) {
          const src = ((cy0 + y) * px.width + cx0) * 4
          rgba.set(px.rgba.subarray(src, src + cw * 4), y * cw * 4)
        }
        out.push({
          box,
          ...encodeRaster(rgba, cw, ch),
          pixelWidth: cw,
          pixelHeight: ch,
          z,
        })
      }
      return out
    } finally {
      m._FPDFBitmap_Destroy(bitmap)
    }
  } finally {
    m._FPDF_ClosePage(page)
  }
}

/** Load a page by index and render it whole (P4 low-confidence downgrade path). */
export function renderPageByIndexPng(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  scale: number,
): PageRender | null {
  const page = m._FPDF_LoadPage(doc, pageIndex)
  if (!page) return null
  try {
    return renderPagePng(m, page, scale)
  } finally {
    m._FPDF_ClosePage(page)
  }
}

type FormProfile = 'empty' | 'text' | 'paint' | 'mixed'

/** what a form XObject draws: only text (strippable whole), only paint, or a mix */
function formTextProfile(m: PdfiumModule, form: number, depth = 0): FormProfile {
  if (
    depth > 3 ||
    typeof m._FPDFFormObj_CountObjects !== 'function' ||
    typeof m._FPDFFormObj_GetObject !== 'function'
  ) {
    return 'mixed'
  }
  let text = false
  let paint = false
  const children = m._FPDFFormObj_CountObjects(form)
  for (let i = 0; i < children; i++) {
    const child = m._FPDFFormObj_GetObject(form, i)
    if (!child) continue
    const type = m._FPDFPageObj_GetType(child)
    if (type === FPDF_PAGEOBJ_TEXT) text = true
    else if (type === FPDF_PAGEOBJ_FORM) {
      const sub = formTextProfile(m, child, depth + 1)
      if (sub === 'mixed') return 'mixed'
      if (sub === 'text') text = true
      else if (sub === 'paint') paint = true
    } else if (type === FPDF_PAGEOBJ_PATH) {
      // clip-only paths draw nothing (text clipped to its box is still text-only)
      if (withAlloc(m, 16, (scratch) => pathPaintsInk(m, child, scratch))) paint = true
    } else paint = true
    if (text && paint) return 'mixed'
  }
  if (text) return 'text'
  return paint ? 'paint' : 'empty'
}

/**
 * Render a second instance of the page with every text object removed: the
 * absolute-layout graphics-lost remedy paints this under the editable text
 * boxes instead of collapsing the page to one bitmap. Text-only form XObjects
 * go with the text; a form mixing text with paint cannot be split through the
 * public API — such pages return null and the caller keeps the whole-page
 * bitmap rather than doubling the text.
 */
export function renderPageWithoutTextPng(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  scale: number,
): PageRender | null {
  const page = m._FPDF_LoadPage(doc, pageIndex)
  if (!page) return null
  try {
    const total = m._FPDFPage_CountObjects(page)
    for (let i = total - 1; i >= 0; i--) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (!obj) continue
      const type = m._FPDFPageObj_GetType(obj)
      let strip = type === FPDF_PAGEOBJ_TEXT
      if (type === FPDF_PAGEOBJ_FORM) {
        const profile = formTextProfile(m, obj)
        if (profile === 'mixed') return null
        strip = profile === 'text'
      }
      if (strip && m._FPDFPage_RemoveObject(page, obj)) m._FPDFPageObj_Destroy(obj)
    }
    return renderPagePng(m, page, scale)
  } finally {
    m._FPDF_ClosePage(page)
  }
}

function probeStructTree(m: PdfiumModule, page: number): boolean {
  const tree = m._FPDF_StructTree_GetForPage(page)
  if (!tree) return false
  const hasChildren = m._FPDF_StructTree_CountChildren(tree) > 0
  m._FPDF_StructTree_Close(tree)
  return hasChildren
}

/** Quality verdicts that force the bitmap fallback (computed on raw chars). */
function assessQuality(
  chars: PdfChar[],
  images: ExtractedImage[],
  pageRect: Rect,
  rotation: number,
): { degraded: boolean; reason?: string; scanned: boolean; badUnicodeRatio: number } {
  const textChars = chars.filter((c) => !c.isGenerated && !isWhitespaceCode(c.code))
  const badUnicodeRatio =
    textChars.length >= BAD_UNICODE_MIN_CHARS
      ? textChars.filter((c) => isBadUnicode(c.code)).length / textChars.length
      : 0

  if (textChars.length <= SCANNED_MAX_CHARS) {
    const pageArea = rectArea(pageRect)
    const covered = images.some(
      (img) => pageArea > 0 && intersectArea(img.box, pageRect) / pageArea > SCANNED_IMAGE_COVER,
    )
    if (covered) return { degraded: false, scanned: true, badUnicodeRatio }
  }

  // /Rotate pages are geometry-normalized into display space at extraction
  // (P27) — no hard degrade; producers that pre-rotate content anyway are
  // caught by the angled-char check below exactly like unrotated pages.
  void rotation

  if (textChars.length >= BAD_UNICODE_MIN_CHARS) {
    if (badUnicodeRatio > BAD_UNICODE_RATIO || looksLikeMojibake(textChars.map((c) => c.code))) {
      return { degraded: true, reason: 'bad-tounicode', scanned: false, badUnicodeRatio }
    }
    const angled = textChars.filter((c) => Math.abs(c.angle) > ANGLED_CHAR_RAD).length
    if (angled / textChars.length > ANGLED_RATIO) {
      return { degraded: true, reason: 'vertical-text', scanned: false, badUnicodeRatio }
    }
  }
  return { degraded: false, scanned: false, badUnicodeRatio }
}

/** Info-dictionary metadata for the P19 slide prior (Producer/Creator). */
export interface DocMetadata {
  producer?: string
  creator?: string
}

/** one Info-dictionary text field, decoded from PDFium's UTF-16LE buffer */
export function readMetaText(m: PdfiumModule, doc: number, tag: string): string | undefined {
  return withAlloc(m, tag.length + 1, (tagPtr) => {
    for (let i = 0; i < tag.length; i++) m.HEAPU8[tagPtr + i] = tag.charCodeAt(i)
    m.HEAPU8[tagPtr + tag.length] = 0
    const needed = m._FPDF_GetMetaText(doc, tagPtr, 0, 0)
    if (needed <= 2) return undefined
    return withAlloc(m, needed, (buf) => {
      m._FPDF_GetMetaText(doc, tagPtr, buf, needed)
      const text = new TextDecoder('utf-16le')
        .decode(m.HEAPU8.subarray(buf, buf + needed - 2))
        .trim()
      return text.length > 0 ? text : undefined
    })
  })
}

export function readDocMetadata(m: PdfiumModule, doc: number): DocMetadata {
  return {
    producer: readMetaText(m, doc, 'Producer'),
    creator: readMetaText(m, doc, 'Creator'),
  }
}

/**
 * CropBox lower-left origin (P21): PDFium reports page width/height in crop
 * space and renders the crop area, but char/object coordinates stay in
 * absolute user space — on a page cropped away from (0,0) every coordinate
 * must shift by the crop origin or the whole rebuild is offset by it.
 */
function pageOriginOffset(m: PdfiumModule, page: number): { dx: number; dy: number } {
  return withAlloc(m, 16, (ptr) => {
    // some producers write flipped boxes (top < bottom / left > right); PDFium
    // reports |height| but keeps object coordinates in the authored space, so
    // the origin is the MINIMUM corner, not the nominal left/bottom (P27)
    const read = (fn: (p: number, l: number, b: number, r: number, t: number) => number) =>
      fn(page, ptr, ptr + 4, ptr + 8, ptr + 12)
        ? {
            l: Math.min(m.HEAPF32[ptr >> 2]!, m.HEAPF32[(ptr >> 2) + 2]!),
            b: Math.min(m.HEAPF32[(ptr >> 2) + 1]!, m.HEAPF32[(ptr >> 2) + 3]!),
          }
        : null
    const box = read(m._FPDFPage_GetCropBox.bind(m)) ?? read(m._FPDFPage_GetMediaBox.bind(m))
    return box ? { dx: -box.l, dy: -box.b } : { dx: 0, dy: 0 }
  })
}

const shiftRect = (r: Rect, dx: number, dy: number): void => {
  r.x0 += dx
  r.x1 += dx
  r.y0 += dy
  r.y1 += dy
}

/**
 * Display-space normalization for /Rotate pages (P27): PDFium reports the
 * rotated display dims and renders display space, but every text / object
 * coordinate stays in the unrotated user space. Rotating the geometry here
 * lets rotated pages (landscape tables in portrait media boxes) flow through
 * the regular pipeline instead of hard-degrading to a full-page bitmap.
 * Note: embedded image PIXELS keep their authored orientation — only their
 * placement box is normalized.
 */
// ── AcroForm widget checkboxes (P29) ──
// Interactive checkbox/radio fields are ANNOTATIONS, not page content: the
// object walk never sees them and every form lost its boxes. Synthesize the
// same '☐' glyph chars the drawn-checkbox pass mints (checked state included)
// so they ride line grouping, cell routing, and the form-table detector.

/** widget squares outside this range are decoration or full-field outlines */
const WIDGET_BOX_MIN_PT = 4
/** per-page link annotation cap and URI byte cap (hostile files) */
const MAX_LINK_ANNOTS = 2000
const MAX_LINK_URI_BYTES = 8192
const WIDGET_BOX_MAX_PT = 24
/** snap a glyph beside its label when the gap is under this (pt) */
const WIDGET_SNAP_MAX_GAP_PT = 24

const WIDGET_TEXT_PAD_PT = 2
const WIDGET_TEXT_MIN_PT = 5
const WIDGET_TEXT_MAX_PT = 14
const WIDGET_TEXT_LEADING = 1.15

/** UTF-16LE annotation string/name value ('' when absent or API missing) */
interface LinkAnnot {
  rect: Rect
  href: string
}

function readUriPath(m: PdfiumModule, doc: number, action: number): string {
  const len = m._FPDFAction_GetURIPath!(doc, action, 0, 0)
  if (len <= 1 || len > MAX_LINK_URI_BYTES) return ''
  return withAlloc(m, len, (buf) => {
    m._FPDFAction_GetURIPath!(doc, action, buf, len)
    return new TextDecoder().decode(m.HEAPU8.subarray(buf, buf + len - 1)).trim()
  })
}

/** link annotations in raw page space: URI actions and in-document GoTo destinations */
function readLinkAnnots(m: PdfiumModule, doc: number, page: number): LinkAnnot[] {
  if (
    typeof m._FPDFLink_Enumerate !== 'function' ||
    typeof m._FPDFLink_GetAnnotRect !== 'function' ||
    typeof m._FPDFLink_GetAction !== 'function' ||
    typeof m._FPDFLink_GetDest !== 'function' ||
    typeof m._FPDFAction_GetType !== 'function' ||
    typeof m._FPDFAction_GetDest !== 'function' ||
    typeof m._FPDFAction_GetURIPath !== 'function' ||
    typeof m._FPDFDest_GetDestPageIndex !== 'function'
  ) {
    return []
  }
  const out: LinkAnnot[] = []
  withAlloc(m, 8 + 4 * 4, (scratch) => {
    const posPtr = scratch
    const linkPtr = scratch + 4
    const rectPtr = scratch + 8
    m.HEAPU32[posPtr >> 2] = 0
    while (out.length < MAX_LINK_ANNOTS && m._FPDFLink_Enumerate!(page, posPtr, linkPtr)) {
      const link = m.HEAPU32[linkPtr >> 2]!
      if (!link || !m._FPDFLink_GetAnnotRect!(link, rectPtr)) continue
      const v = m.HEAPF32.subarray(rectPtr >> 2, (rectPtr >> 2) + 4)
      const rect: Rect = {
        x0: Math.min(v[0]!, v[2]!),
        x1: Math.max(v[0]!, v[2]!),
        y0: Math.min(v[1]!, v[3]!),
        y1: Math.max(v[1]!, v[3]!),
      }
      if (!(rect.x1 > rect.x0 && rect.y1 > rect.y0)) continue
      let href = ''
      const action = m._FPDFLink_GetAction!(link)
      let dest = 0
      if (action) {
        const type = m._FPDFAction_GetType!(action)
        if (type === PDFACTION_URI) href = readUriPath(m, doc, action)
        else if (type === PDFACTION_GOTO) dest = m._FPDFAction_GetDest!(doc, action)
      } else {
        dest = m._FPDFLink_GetDest!(doc, link)
      }
      if (!href && dest) {
        const pageIndex = m._FPDFDest_GetDestPageIndex!(doc, dest)
        if (pageIndex >= 0) href = `#${pageAnchorName(pageIndex)}`
      }
      if (href && (href.startsWith('#') || isSafeLinkUri(href))) out.push({ rect, href })
    }
  })
  return out
}

/** Word rejects control chars and unknown schemes in a relationship target */
function isSafeLinkUri(uri: string): boolean {
  for (const ch of uri) {
    const code = ch.codePointAt(0)!
    if (code < 0x20 || code === 0x7f || /\s/.test(ch)) return false
  }
  return /^(https?|ftp|mailto|tel):/i.test(uri)
}

/** stamp each real char whose center lies inside a link annotation with its target */
function tagLinkChars(chars: PdfChar[], links: readonly LinkAnnot[]): void {
  if (links.length === 0) return
  for (const c of chars) {
    if (c.isGenerated) continue
    const cx = (c.box.x0 + c.box.x1) / 2
    const cy = (c.box.y0 + c.box.y1) / 2
    for (const link of links) {
      const r = link.rect
      if (cx >= r.x0 && cx <= r.x1 && cy >= r.y0 && cy <= r.y1) {
        c.href = link.href
        break
      }
    }
  }
}

function annotStringValue(m: PdfiumModule, annot: number, key: string): string {
  if (typeof m._FPDFAnnot_GetStringValue !== 'function') return ''
  return withAlloc(m, key.length + 1, (kb) => {
    for (let i = 0; i < key.length; i++) m.HEAPU8[kb + i] = key.charCodeAt(i)
    m.HEAPU8[kb + key.length] = 0
    const len = m._FPDFAnnot_GetStringValue!(annot, kb, 0, 0)
    if (len <= 2) return ''
    return withAlloc(m, len, (buf) => {
      m._FPDFAnnot_GetStringValue!(annot, kb, buf, len)
      return new TextDecoder('utf-16le').decode(m.HEAPU8.subarray(buf, buf + len - 2))
    })
  })
}

function widgetTextWeight(code: number): number {
  if (isEastAsianScript(scriptOf(code))) return 1
  const ch = String.fromCodePoint(code)
  if (ch === ' ') return 0.4
  if (/[0-9A-Z]/.test(ch)) return 0.6
  if (/[.,:;!'"|()[\]{}]/.test(ch)) return 0.3
  return 0.5
}

/** glyph ascent / descent as a share of the font size (Helvetica-ish) */
const WIDGET_TEXT_ASCENT = 0.72
const WIDGET_TEXT_DESCENT = 0.21

/**
 * Break one logical row into visual rows that fit `maxW` (weights are em
 * fractions, so widths are `weight * fontSize`). Breaks after the last space
 * that fits, else between glyphs — never mid-glyph.
 */
function wrapWidgetRow(glyphs: string[], fontSize: number, maxW: number): string[][] {
  const rows: string[][] = []
  let start = 0
  while (start < glyphs.length) {
    let w = 0
    let end = start
    let lastSpace = -1
    while (end < glyphs.length) {
      const gw = widgetTextWeight(glyphs[end]!.codePointAt(0) ?? 0) * fontSize
      if (w + gw > maxW && end > start) break
      if (glyphs[end] === ' ') lastSpace = end
      w += gw
      end++
    }
    if (end < glyphs.length && lastSpace > start) end = lastSpace + 1
    rows.push(glyphs.slice(start, end))
    start = end
  }
  return rows
}

interface TextFieldOptions {
  /** /Ff multiline bit: rows start at the top and long rows wrap */
  multiline?: boolean
  /** /DA font size (pt); 0 / absent = auto (fit the box height) */
  fontSize?: number
}

/**
 * Lay out a text field's /V inside its widget box. Coordinates are PDF user
 * space (y up, like every other PdfChar here): the first row hangs from the
 * top of the box (multiline) or sits vertically centered (single-line, the
 * way viewers draw it), and each following row steps DOWN by one leading.
 * Advances come from the font size — a short value in a wide field keeps
 * its natural glyph widths; a value wider than the field is shrunk to fit
 * (auto-size viewers do the same), never stretched.
 */
function textFieldChars(box: Rect, value: string, opts: TextFieldOptions = {}): PdfChar[] {
  const out: PdfChar[] = []
  const innerH = box.y1 - box.y0 - 2 * WIDGET_TEXT_PAD_PT
  const innerW = box.x1 - box.x0 - 2 * WIDGET_TEXT_PAD_PT
  if (innerH <= 0 || innerW <= 0) return out
  const rawRows = value.split(/\r\n|[\r\n]/).map((r) => [...r])
  const multiline = opts.multiline === true || rawRows.length > 1
  let fontSize =
    opts.fontSize && opts.fontSize > 0
      ? Math.min(opts.fontSize, Math.max(innerH, WIDGET_TEXT_MIN_PT))
      : Math.min(Math.max(innerH, WIDGET_TEXT_MIN_PT), WIDGET_TEXT_MAX_PT)
  const rowWidth = (glyphs: string[], fs: number): number =>
    glyphs.reduce((a, g) => a + widgetTextWeight(g.codePointAt(0) ?? 0) * fs, 0)
  let rows: string[][]
  if (multiline) {
    rows = rawRows.flatMap((r) => (r.length === 0 ? [r] : wrapWidgetRow(r, fontSize, innerW)))
  } else {
    rows = rawRows
    const natural = rowWidth(rows[0] ?? [], fontSize)
    if (natural > innerW) fontSize = Math.max(WIDGET_TEXT_MIN_PT, (fontSize * innerW) / natural)
  }
  const lineH = fontSize * WIDGET_TEXT_LEADING
  // y of the first row's top edge; rows step down from here
  const firstTop = multiline
    ? box.y1 - WIDGET_TEXT_PAD_PT
    : (box.y0 + box.y1) / 2 + (fontSize * (WIDGET_TEXT_ASCENT + WIDGET_TEXT_DESCENT)) / 2
  for (let r = 0; r < rows.length; r++) {
    const glyphs = rows[r]!
    if (glyphs.length === 0) continue
    const baseline = firstTop - r * lineH - fontSize * WIDGET_TEXT_ASCENT
    if (baseline < box.y0) break // the rest would hang below the box
    let x = box.x0 + WIDGET_TEXT_PAD_PT
    const limit = box.x1 - WIDGET_TEXT_PAD_PT
    for (const g of glyphs) {
      const code = g.codePointAt(0) ?? 0
      const w = widgetTextWeight(code) * fontSize
      if (x + w > limit + 0.01) break // clip, never squeeze
      out.push({
        code,
        text: g.trim() === '' ? ' ' : g,
        box: {
          x0: x,
          x1: x + w,
          y0: baseline - fontSize * WIDGET_TEXT_DESCENT,
          y1: baseline + fontSize * WIDGET_TEXT_ASCENT,
        },
        looseBox: {
          x0: x,
          x1: x + w,
          y0: baseline - fontSize * 0.25,
          y1: baseline + fontSize * 0.95,
        },
        originX: x,
        originY: baseline,
        angle: 0,
        fontSize,
        fontWeight: 400,
        fontFamily: 'Helvetica',
        italic: false,
        color: '000000',
        isGenerated: true,
        isHyphen: false,
        script: scriptOf(code),
      })
      x += w
    }
  }
  return out
}

/**
 * Text field /V through the form-fill layer: pdfium resolves it along the
 * /Parent chain (the standard layout keeps /V, /FT, /Ff, /DA on a parent
 * field whose /Kids are the widgets), same as IsChecked does for checkboxes.
 * Falls back to the widget dict's own /V when the field API is missing.
 */
function formFieldValue(m: PdfiumModule, form: number, annot: number): string {
  if (typeof m._FPDFAnnot_GetFormFieldValue === 'function') {
    const len = m._FPDFAnnot_GetFormFieldValue(form, annot, 0, 0)
    if (len > 2) {
      const v = withAlloc(m, len, (buf) => {
        m._FPDFAnnot_GetFormFieldValue!(form, annot, buf, len)
        return new TextDecoder('utf-16le').decode(m.HEAPU8.subarray(buf, buf + len - 2))
      })
      if (v !== '') return v
    }
  }
  return annotStringValue(m, annot, 'V')
}

function formFieldFontSize(m: PdfiumModule, form: number, annot: number): number {
  if (typeof m._FPDFAnnot_GetFontSize !== 'function') return 0
  return withAlloc(m, 4, (f) => {
    m.HEAPF32[f >> 2] = 0
    if (!m._FPDFAnnot_GetFontSize!(form, annot, f)) return 0
    const v = m.HEAPF32[f >> 2]!
    return Number.isFinite(v) && v > 0 ? v : 0
  })
}

interface WidgetChars {
  glyphs: PdfChar[]
  text: PdfChar[]
}

function readWidgetChars(m: PdfiumModule, doc: number, page: number): WidgetChars {
  if (
    typeof m._FPDFPage_GetAnnotCount !== 'function' ||
    typeof m._FPDFPage_GetAnnot !== 'function' ||
    typeof m._FPDFPage_CloseAnnot !== 'function' ||
    typeof m._FPDFAnnot_GetSubtype !== 'function' ||
    typeof m._FPDFAnnot_GetRect !== 'function' ||
    typeof m._FPDFAnnot_GetFormFieldType !== 'function' ||
    typeof m._FPDFAnnot_IsChecked !== 'function' ||
    typeof m._PDFiumExt_OpenFormFillInfo !== 'function' ||
    typeof m._PDFiumExt_InitFormFillEnvironment !== 'function' ||
    typeof m._PDFiumExt_ExitFormFillEnvironment !== 'function' ||
    typeof m._PDFiumExt_CloseFormFillInfo !== 'function'
  ) {
    return { glyphs: [], text: [] }
  }
  const total = m._FPDFPage_GetAnnotCount(page)
  if (total <= 0) return { glyphs: [], text: [] }
  const glyphs: PdfChar[] = []
  const text: PdfChar[] = []
  const formInfo = m._PDFiumExt_OpenFormFillInfo()
  if (!formInfo) return { glyphs: [], text: [] }
  let form = 0
  try {
    form = m._PDFiumExt_InitFormFillEnvironment(doc, formInfo)
    if (!form) return { glyphs: [], text: [] }
    // widget-level queries (font size from /DA) need the page bound to the
    // form environment; without it FPDFAnnot_GetFontSize reports failure
    if (typeof m._FORM_OnAfterLoadPage === 'function') m._FORM_OnAfterLoadPage(page, form)
    withAlloc(m, 4 * 4, (f4) => {
      for (let i = 0; i < total; i++) {
        const annot = m._FPDFPage_GetAnnot!(page, i)
        if (!annot) continue
        try {
          if (m._FPDFAnnot_GetSubtype!(annot) !== FPDF_ANNOT_WIDGET) continue
          const fieldType = m._FPDFAnnot_GetFormFieldType!(form, annot)
          const radio = fieldType === FPDF_FORMFIELD_RADIOBUTTON
          const isText = fieldType === FPDF_FORMFIELD_TEXT
          if (fieldType !== FPDF_FORMFIELD_CHECKBOX && !radio && !isText) continue
          if (!m._FPDFAnnot_GetRect!(annot, f4)) continue
          const v = m.HEAPF32.subarray(f4 >> 2, (f4 >> 2) + 4) // left top right bottom
          const box: Rect = {
            x0: Math.min(v[0]!, v[2]!),
            x1: Math.max(v[0]!, v[2]!),
            y0: Math.min(v[1]!, v[3]!),
            y1: Math.max(v[1]!, v[3]!),
          }
          if (isText) {
            // /Ff resolves along the /Parent chain like /V does
            const flags =
              typeof m._FPDFAnnot_GetFormFieldFlags === 'function'
                ? m._FPDFAnnot_GetFormFieldFlags(form, annot)
                : 0
            // a password field's value must never surface as plaintext
            if (flags & FPDF_FORMFLAG_TEXT_PASSWORD) continue
            text.push(
              ...textFieldChars(box, formFieldValue(m, form, annot), {
                multiline: (flags & FPDF_FORMFLAG_TEXT_MULTILINE) !== 0,
                fontSize: formFieldFontSize(m, form, annot),
              }),
            )
            continue
          }
          const side = Math.max(box.x1 - box.x0, box.y1 - box.y0)
          if (side < WIDGET_BOX_MIN_PT || side > WIDGET_BOX_MAX_PT) continue
          // IsChecked misses widgets whose value lives on the parent field
          // dict only — the appearance state name is the standard fallback
          // ('Off' = unchecked, any on-state name = checked)
          const appearanceState = annotStringValue(m, annot, 'AS')
          const checked =
            m._FPDFAnnot_IsChecked!(form, annot) === 1 ||
            (appearanceState !== '' && appearanceState !== 'Off')
          const code = radio ? (checked ? 0x25c9 : 0x25cb) : checked ? 0x2612 : 0x2610
          glyphs.push({
            code,
            text: String.fromCodePoint(code),
            box,
            looseBox: { ...box },
            originX: box.x0,
            originY: box.y0,
            angle: 0,
            fontSize: Math.min(Math.max(side, 6), 14),
            fontWeight: 400,
            fontFamily: 'Segoe UI Symbol',
            italic: false,
            color: '000000',
            isGenerated: true, // synthesized — not in the content stream
            isHyphen: false,
            script: scriptOf(code),
          })
        } finally {
          m._FPDFPage_CloseAnnot!(annot)
        }
      }
    })
  } finally {
    if (form && typeof m._FORM_OnBeforeClosePage === 'function') {
      m._FORM_OnBeforeClosePage(page, form)
    }
    if (form) m._PDFiumExt_ExitFormFillEnvironment(form)
    m._PDFiumExt_CloseFormFillInfo(formInfo)
  }
  return { glyphs, text }
}

function rotateToDisplay(
  rotation: number,
  widthPt: number,
  heightPt: number,
): {
  point: (x: number, y: number) => [number, number]
  rect: (r: Rect) => void
  angleDelta: number
} {
  const userW = rotation % 2 === 1 ? heightPt : widthPt
  const userH = rotation % 2 === 1 ? widthPt : heightPt
  const point: (x: number, y: number) => [number, number] =
    rotation === 1
      ? (x, y) => [y, userW - x]
      : rotation === 2
        ? (x, y) => [userW - x, userH - y]
        : (x, y) => [userH - y, x]
  const rect = (r: Rect): void => {
    const [ax, ay] = point(r.x0, r.y0)
    const [bx, by] = point(r.x1, r.y1)
    r.x0 = Math.min(ax, bx)
    r.x1 = Math.max(ax, bx)
    r.y0 = Math.min(ay, by)
    r.y1 = Math.max(ay, by)
  }
  // FPDFText angles are clockwise-positive relative to display: upright text
  // on a /Rotate 90 page reads back as -π/2, so the delta ADDS the rotation
  return { point, rect, angleDelta: rotation * (Math.PI / 2) }
}

/** wrap an angle into (-π, π] */
const normalizeAngle = (a: number): number => a - 2 * Math.PI * Math.round(a / (2 * Math.PI))

/** Extract one page: chars + images + geometry + quality flags (+ fallback render). */
export function extractPage(
  m: PdfiumModule,
  doc: number,
  pageIndex: number,
  options: ExtractOptions = {},
): ExtractedPage {
  const page = m._FPDF_LoadPage(doc, pageIndex)
  if (!page) throw new Error(`could not load page ${pageIndex + 1}`)
  try {
    const widthPt = m._FPDF_GetPageWidthF(page)
    const heightPt = m._FPDF_GetPageHeightF(page)
    const rotation = m._FPDFPage_GetRotation(page)
    const pageRect: Rect = { x0: 0, y0: 0, x1: widthPt, y1: heightPt }

    const { dx, dy } = pageOriginOffset(m, page)
    const shifted = dx !== 0 || dy !== 0

    const textPage = m._FPDFText_LoadPage(page)
    let chars: PdfChar[] = []
    try {
      if (textPage) {
        chars = readChars(m, textPage)
        // link rects are raw page space like the char boxes: tag before any shift/rotation
        tagLinkChars(chars, readLinkAnnots(m, doc, page))
        // crop-origin shift BEFORE the ink check: it renders in crop space
        if (shifted) {
          for (const c of chars) {
            shiftRect(c.box, dx, dy)
            shiftRect(c.looseBox, dx, dy)
            c.originX += dx
            c.originY += dy
          }
        }
        // /Rotate pages: normalize chars into display space BEFORE the ink
        // check — it samples the rendered (display-space) bitmap (P27)
        if (rotation === 1 || rotation === 2 || rotation === 3) {
          const t = rotateToDisplay(rotation, widthPt, heightPt)
          for (const c of chars) {
            t.rect(c.box)
            t.rect(c.looseBox)
            const [ox, oy] = t.point(c.originX, c.originY)
            c.originX = ox
            c.originY = oy
            c.angle = normalizeAngle(c.angle + t.angleDelta)
          }
        }
        // over a page-covering image (scan) the region renders find ink
        // everywhere — a guaranteed no-op that decodes the whole tile stack
        // into PDFium's page cache and exhausts the wasm heap (P29 B)
        if (pageCoveringImageStats(m, page, widthPt, heightPt).count === 0) {
          markInklessChars(m, page, chars)
        }
      }
    } finally {
      if (textPage) m._FPDFText_ClosePage(textPage)
    }

    // interactive checkbox/radio widgets → synthesized glyph chars (P29),
    // text field values → laid-out runs, through the same crop-shift /
    // rotation normalization as real chars
    const widgetChars = readWidgetChars(m, doc, page)
    const allWidgetChars = [...widgetChars.text, ...widgetChars.glyphs]
    if (allWidgetChars.length > 0) {
      for (const c of allWidgetChars) {
        if (shifted) {
          shiftRect(c.box, dx, dy)
          shiftRect(c.looseBox, dx, dy)
          c.originX += dx
          c.originY += dy
        }
        if (rotation === 1 || rotation === 2 || rotation === 3) {
          const t = rotateToDisplay(rotation, widthPt, heightPt)
          t.rect(c.box)
          t.rect(c.looseBox)
          const [ox, oy] = t.point(c.originX, c.originY)
          c.originX = ox
          c.originY = oy
        }
      }
      chars.push(...widgetChars.text)
      for (const c of widgetChars.glyphs) {
        // ride the neighboring label's line: a widget box is taller than the
        // text beside it, and an unaligned baseline mints a lone line that
        // adds flow height per field (a 261-field form grew 24 → 36 pages).
        // Snap the glyph ADJACENT to its closest same-row label too — the
        // widget rect often sits across a drawn input-box boundary, and a
        // center-routed glyph then lands in the wrong (empty) grid cell.
        const cy = (c.box.y0 + c.box.y1) / 2
        const mates = chars.filter(
          (r) => !r.isGenerated && r.box.y0 <= cy && r.box.y1 >= cy && !isWhitespaceCode(r.code),
        )
        if (mates.length === 0) {
          chars.push(c)
          continue
        }
        // closest same-row label; a label INSIDE a padded widget rect
        // (overlap) counts as gap 0, center distance breaks ties — skipping
        // overlaps attached the glyph to a different field on the row
        const widgetCx = (c.box.x0 + c.box.x1) / 2
        let best = mates[0]!
        let bestGap = Infinity
        let bestKey = Infinity
        for (const r of mates) {
          const overlaps = r.box.x0 < c.box.x1 && r.box.x1 > c.box.x0
          const gap = overlaps
            ? 0
            : r.box.x0 >= c.box.x1
              ? r.box.x0 - c.box.x1
              : c.box.x0 - r.box.x1
          const key = gap + Math.abs((r.box.x0 + r.box.x1) / 2 - widgetCx) * 0.001
          if (key < bestKey) {
            bestKey = key
            bestGap = gap
            best = r
          }
        }
        c.originY = best.originY
        c.fontSize = best.fontSize
        c.fontFamily = best.fontFamily
        const side = c.fontSize
        let x0 = c.box.x0
        if (bestGap < WIDGET_SNAP_MAX_GAP_PT) {
          const bestCx = (best.box.x0 + best.box.x1) / 2
          x0 = bestCx >= widgetCx ? best.box.x0 - side - 2 : best.box.x1 + 2
        }
        c.box = { x0, x1: x0 + side, y0: c.originY, y1: c.originY + side }
        c.looseBox = { ...c.box }
        c.originX = x0
        // line grouping clusters consecutive STREAM-order chars — an appended
        // glyph would gather with its siblings into a lone "☐ ☐ ☐" line, so
        // splice it right beside its label instead
        const at = chars.indexOf(best)
        chars.splice(c.box.x0 <= best.box.x0 ? at : at + 1, 0, c)
      }
    }

    // P27: searchable scans (invisible OCR layer over a page-covering image)
    // recover their OCR text instead of silently dropping it
    const ocrTextRecovered = recoverOcrOverlay(m, page, chars, widthPt, heightPt)
    // P29 B: a graphics-dominant searchable scan (flyer/poster built from a
    // stack of page-covering tiles, often clipped patches over a base scan)
    // is its IMAGE — text-only output would ship a near-blank page, and no
    // single tile carries the composite. The page exports as its full-page
    // render, like a plain scan.
    const ocrImageDominant =
      ocrTextRecovered &&
      pageCoveringImageStats(m, page, widthPt, heightPt).count >= OCR_GRAPHICS_MIN_TILES
    const countVisibleBody = (list: PdfChar[]): number => {
      let n = 0
      for (const c of list) {
        if (!c.isGenerated && !c.invisible && !isWhitespaceCode(c.code)) n++
      }
      return n
    }
    const rawVisibleBody = countVisibleBody(chars)

    // P9 B: a page-covering background stack with raster members (gradient
    // shadings / wallpaper images) becomes one behindDoc bitmap. Text-less
    // pages stay out — the scanned/degraded fallback serves them better, and
    // excluding a scan's own image here would break scanned detection.
    const contentBox = pageContentBox(m, page, widthPt, heightPt)
    const bgStack = detectBackgroundStack(m, doc, page, widthPt, heightPt, contentBox)
    const hasRealText =
      chars.filter((c) => !c.isGenerated && !isWhitespaceCode(c.code)).length > SCANNED_MAX_CHARS
    // P29 B: a graphics-dominant scan's tile stack must NOT bake — the bake
    // decodes every tile (heap death); the tiles embed raw via readImages
    let bgActive = hasRealText && bgStack.rasterIndices.length > 0 && !ocrImageDominant
    // suspect-only stacks (white-reporting fills that may be pattern washes):
    // probe the bake up front — a near-white result means a plain white page,
    // and activating the stack would drop its below-count vectors for nothing
    let probedBg: PageRender | null | undefined
    if (bgActive && bgStack.suspectOnly) {
      probedBg = renderPageBackground(m, doc, pageIndex, bgStack.count)
      if (probedBg === null) bgActive = false
    }

    // text buried under the background stack (template junk hidden by the
    // wallpaper/wash) is baked into the bgRender bitmap, occluded exactly as
    // authored — it must leave the char stream or it resurfaces (P16 B)
    if (bgActive && bgStack.count > 0) {
      const buried = buriedTextObjects(m, page, bgStack.count)
      for (const h of bgStack.formTextHandles) buried.add(h)
      if (buried.size > 0) {
        const textPage2 = m._FPDFText_LoadPage(page)
        try {
          if (textPage2) {
            chars = chars.filter(
              (c) =>
                c.pdfCharIndex === undefined ||
                !buried.has(m._FPDFText_GetTextObject(textPage2, c.pdfCharIndex)),
            )
          }
        } finally {
          if (textPage2) m._FPDFText_ClosePage(textPage2)
        }
      }
    }

    // searchable scans drop their page-covering tiles anyway — skip the
    // decodes up front: 90+ full-page tiles otherwise exhaust the wasm heap
    // (PDFium caches every decode) and later images vanish silently
    const pageAreaRaw = widthPt * heightPt
    const coversPage = (box: Rect): boolean =>
      pageAreaRaw > 0 &&
      intersectArea(box, { x0: 0, y0: 0, x1: widthPt, y1: heightPt }) / pageAreaRaw >=
        OCR_SCAN_IMAGE_COVER
    const ocrSkip = ocrTextRecovered ? coversPage : undefined
    let images = readImages(
      m,
      doc,
      page,
      bgActive ? bgStack.count : 0,
      ocrSkip,
      rotation,
      pageIndex,
    )
    const patternFills = readPatternFills(
      m,
      doc,
      pageIndex,
      page,
      widthPt,
      heightPt,
      bgActive ? bgStack.count : 0,
    )
    if (patternFills.images.length > 0) {
      images = [...images, ...patternFills.images].sort((p, q) => (p.z ?? 0) - (q.z ?? 0))
    }
    // the consumed pattern paths stay in `paths` through vector-region
    // detection (a gradient blob is part of the illustration it sits in) and
    // leave the stream afterwards — the region bitmap or the pattern image
    // carries them
    let paths = readPaths(m, page, bgActive ? bgStack.count : 0)
    if (shifted) {
      if (contentBox) shiftRect(contentBox, dx, dy)
      for (const img of images) shiftRect(img.box, dx, dy)
      for (const p of paths) {
        if (p.clipBox) shiftRect(p.clipBox, dx, dy)
        for (const sub of p.subpaths) {
          for (const pt of sub.points) {
            pt.x += dx
            pt.y += dy
          }
        }
      }
    }
    // /Rotate pages: image boxes and path points into display space too (P27)
    if (rotation === 1 || rotation === 2 || rotation === 3) {
      const t = rotateToDisplay(rotation, widthPt, heightPt)
      for (const img of images) t.rect(img.box)
      if (contentBox) t.rect(contentBox)
      for (const p of paths) {
        if (p.clipBox) t.rect(p.clipBox)
        for (const sub of p.subpaths) {
          for (const pt of sub.points) {
            const [px, py] = t.point(pt.x, pt.y)
            pt.x = px
            pt.y = py
          }
        }
      }
    }
    // a recovered searchable scan keeps its OCR text ONLY: leaving the scan
    // bitmap in would paint the same words twice (pixels + recovered text).
    // Graphics-dominant scans keep the tiles instead (text re-hides below).
    if (ocrTextRecovered && !ocrImageDominant) {
      const pageArea = rectArea(pageRect)
      images = images.filter(
        (img) =>
          pageArea <= 0 || intersectArea(img.box, pageRect) / pageArea < OCR_SCAN_IMAGE_COVER,
      )
    }
    // content ENTIRELY outside the page box is invisible in every renderer —
    // PowerPoint exports keep neighboring-slide leftovers parked off-canvas
    // (whole card lists at x < 0, P14) and un-clipped they duplicate text and
    // wreck the column solve. Partially-visible content stays whole.
    const intersectsPage = (r: Rect): boolean =>
      r.x1 > -PAGE_CLIP_TOL_PT &&
      r.x0 < widthPt + PAGE_CLIP_TOL_PT &&
      r.y1 > -PAGE_CLIP_TOL_PT &&
      r.y0 < heightPt + PAGE_CLIP_TOL_PT
    chars = chars.filter((c) => intersectsPage(c.box))
    images = images.filter((img) => intersectsPage(img.box))
    paths = paths.filter((p) =>
      p.subpaths.some((sub) => {
        if (sub.points.length === 0) return false
        return intersectsPage(bboxOfPoints(sub.points))
      }),
    )
    // spurious 180° char angles: some producers draw through a flipped font
    // matrix — boxes and reading order come out correct, but PDFium reports
    // every char at ~180°, tripping the vertical-text gate on a plainly
    // horizontal page. When the ~180° angle DOMINATES, it is that artifact
    // (a real upside-down page cannot read correctly), so remove the bias.
    if (options.cellData) {
      const textChars = chars.filter((c) => !c.isGenerated && !isWhitespaceCode(c.code))
      const upsideDown = textChars.filter(
        (c) => Math.abs(Math.abs(normalizeAngle(c.angle)) - Math.PI) < ANGLED_CHAR_RAD,
      ).length
      if (textChars.length >= BAD_UNICODE_MIN_CHARS && upsideDown / textChars.length > 0.5) {
        for (const c of chars) c.angle = normalizeAngle(c.angle - Math.PI)
      }
    }

    // quality verdicts judge the page as authored (before vector-art rewriting)
    // rasterized pattern fills are vector art, never a scan's page image
    const quality = assessQuality(
      chars,
      images.filter((img) => !img.synthetic),
      pageRect,
      rotation,
    )
    if (ocrImageDominant) quality.scanned = true
    let rotatedDropped = 0
    let quarterTurned = false
    if (options.cellData && quality.degraded && quality.reason === 'vertical-text') {
      quality.degraded = false
      quality.reason = undefined
      // quarter-turn recovery: a landscape sheet drawn rotated into a portrait
      // page reports ONE dominant ±90° angle (a CAD page mixes angles) — turn
      // the geometry upright so the data survives as cells instead of dropping
      // every char
      const textChars = chars.filter((c) => !c.isGenerated && !isWhitespaceCode(c.code))
      const at = (target: number): number =>
        textChars.filter((c) => Math.abs(normalizeAngle(c.angle - target)) <= ANGLED_CHAR_RAD)
          .length
      const cw = at(Math.PI / 2)
      const ccw = at(-Math.PI / 2)
      if (
        textChars.length >= BAD_UNICODE_MIN_CHARS &&
        Math.max(cw, ccw) / textChars.length > QUARTER_TURN_RATIO
      ) {
        // +π/2 chars need angleDelta -π/2 (synthetic /Rotate 270) and vice versa
        const t = rotateToDisplay(cw >= ccw ? 3 : 1, heightPt, widthPt)
        for (const c of chars) {
          t.rect(c.box)
          t.rect(c.looseBox)
          const [ox, oy] = t.point(c.originX, c.originY)
          c.originX = ox
          c.originY = oy
          c.angle = normalizeAngle(c.angle + t.angleDelta)
        }
        for (const img of images) t.rect(img.box)
        if (contentBox) t.rect(contentBox)
        for (const p of paths) {
          if (p.clipBox) t.rect(p.clipBox)
          for (const sub of p.subpaths) {
            for (const pt of sub.points) {
              const [px, py] = t.point(pt.x, pt.y)
              pt.x = px
              pt.y = py
            }
          }
        }
        quarterTurned = true
      }
      const before = chars.length
      chars = chars.filter((c) => c.isGenerated || Math.abs(c.angle) <= ANGLED_CHAR_RAD)
      rotatedDropped = before - chars.length
    }
    const needsRender = quality.scanned || quality.degraded
    const render = needsRender
      ? (renderPagePng(m, page, options.renderScale ?? 2) ?? undefined)
      : undefined
    // control-code chars on an otherwise-healthy page (one mojibake heading
    // on a valid CJK page) leave the stream AFTER the quality verdict — they
    // render as tofu in Word and shift every following span
    if (!needsRender) chars = chars.filter((c) => c.isGenerated || !isControlCode(c.code))

    // cell-data mode never emits bitmaps, so producing bgRender would only
    // mute the content-lost guard below (a fully rotated page with a
    // background stack would ship with all body text removed)
    const bgRender =
      bgActive && !needsRender && !options.cellData
        ? (probedBg ?? renderPageBackground(m, doc, pageIndex, bgStack.count) ?? undefined)
        : undefined

    // P4: vector-illustration regions rasterize via PDFium; chars (axis
    // labels…), paths and images they cover leave the normal streams — the
    // bitmap already shows them
    let outChars = chars
    let outPaths = paths
    let outImages = images
    const vectorRegions: Rect[] = []
    if (!needsRender && (options.rasterizeVectorRegions ?? true)) {
      const centerIn = (r: Rect, region: Rect): boolean => {
        const cx = (r.x0 + r.x1) / 2
        const cy = (r.y0 + r.y1) / 2
        return cx >= region.x0 && cx <= region.x1 && cy >= region.y0 && cy <= region.y1
      }
      const regionImages: ExtractedImage[] = []
      for (const region of detectVectorRegions(paths, chars, pageRect)) {
        const art = renderPageRegionPng(m, page, region, options.renderScale ?? 2)
        if (!art) continue // rendering failed → leave the region's content in place
        vectorRegions.push(region)
        regionImages.push({
          box: region,
          data: art.data,
          mime: art.mime,
          pixelWidth: art.pixelWidth,
          pixelHeight: art.pixelHeight,
        })
      }
      if (vectorRegions.length > 0) {
        const covered = (r: Rect): boolean => vectorRegions.some((v) => centerIn(r, v))
        outChars = chars.filter((c) => !covered(c.box))
        outPaths = paths.filter(
          (p) =>
            !p.subpaths.every((sub) => {
              if (sub.points.length === 0) return true
              return covered(bboxOfPoints(sub.points))
            }),
        )
        outImages = [
          ...images.filter((img) => !vectorRegions.some((v) => overlapRatio(img.box, v) >= 0.8)),
          ...regionImages,
        ]
      }
    }

    if (patternFills.consumed.size > 0) {
      outPaths = outPaths.filter(
        (p) => p.fromForm || p.z === undefined || !patternFills.consumed.has(p.z),
      )
    }

    // P27 guard input: extraction kept NONE of the page's visible body text
    // and nothing visible (bake/region render) carries it either — the
    // pipeline degrades such a page instead of shipping it silently empty
    const textLost =
      !needsRender &&
      rawVisibleBody >= TEXT_LOST_MIN_CHARS &&
      countVisibleBody(outChars) === 0 &&
      vectorRegions.length === 0 &&
      bgRender === undefined

    const decorImages = needsRender
      ? []
      : readShadingDecor(
          m,
          doc,
          pageIndex,
          widthPt,
          heightPt,
          bgActive ? bgStack.count : 0,
          vectorRegions,
          rotation,
          dx,
          dy,
        )

    return {
      index: pageIndex,
      widthPt: quarterTurned ? heightPt : widthPt,
      heightPt: quarterTurned ? widthPt : heightPt,
      rotation,
      chars: outChars,
      images: outImages,
      paths: outPaths,
      degraded: quality.degraded,
      degradedReason: quality.reason,
      scanned: quality.scanned,
      hasStructTree: probeStructTree(m, page),
      render,
      vectorRegions,
      badUnicodeRatio: quality.badUnicodeRatio,
      ...(ocrTextRecovered ? { ocrTextRecovered } : {}),
      ...(ocrImageDominant ? { ocrImageKept: true } : {}),
      ...(textLost ? { textLost } : {}),
      ...(rotatedDropped > 0 ? { rotatedDropped } : {}),
      ...(options.cellData ? { cellData: true } : {}),
      ...(bgRender !== undefined ? { bgRender } : {}),
      ...(contentBox !== null ? { contentBox } : {}),
      ...(decorImages.length > 0 ? { decorImages } : {}),
    }
  } finally {
    m._FPDF_ClosePage(page)
  }
}
