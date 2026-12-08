/**
 * Local single-page generation: a structured JSON slide spec (written by an
 * LLM through the app's own AI transport) is built directly into a one-slide
 * PPTX with pptx-engine primitives — no HTML intermediate, no conversion step.
 *
 * The spec's element model mirrors what an editable deck needs (and what
 * Genspark's gen_pptx capture emits): absolutely positioned shapes, images
 * (center-cropped to their frame) and text runs on a fixed px canvas.
 *
 * Host facilities (network fetch, image decoding, font metrics) are injected so
 * this module stays testable in plain Node and usable from the genoffice CLI.
 */
import {
  addChart,
  addElement,
  addPicture,
  appendRawElements,
  buildTableGridXml,
  createBlankPptx,
  editPictureSrcRect,
  ensureRunLinkRels,
  isPresetShapeType,
  openPptx,
  promoteSlideBackground,
  savePptx,
  setElementEffects,
  setElementFill,
  setElementTextBodyProps,
  setSlideNotes,
  setSlideSize,
  setSlideTransition,
  setPictureOpacity,
  setShapeCustomGeometry,
  strokePatchToModel,
  type CustGeomPathCmd,
  type NewChartKind,
  type NewTableCellSpec,
  type Paragraph,
  type TextElement,
  type TextRun,
} from '@genoffice/pptx-engine'
import { buildRenderSlide, EMU_PER_PX_96, type FontMetricsProvider } from '@genoffice/pptx-render'
import { coverCropFractions } from './cover-crop'
import { MAX_TEXT_PT } from './deck-style'
import { extractJsonObject } from './lenient-json'

export const extractPageSpecJson = extractJsonObject
import { pathBounds, svgPathToCmds } from './svg-path'

export const SPEC_CANVAS_W = 1280
export const SPEC_CANVAS_H = 720

export interface SlideSizeEmu {
  cx: number
  cy: number
}

const MIN_SLIDE_EMU = 914400
const MAX_SLIDE_EMU = 51206400

/** A size a .pptx can store (1 to 56 inches a side), or undefined. */
export function validSlideSize(v: unknown): SlideSizeEmu | undefined {
  const { cx, cy } = (v && typeof v === 'object' ? v : {}) as { cx?: unknown; cy?: unknown }
  const side = (n: unknown): n is number =>
    typeof n === 'number' && Number.isInteger(n) && n >= MIN_SLIDE_EMU && n <= MAX_SLIDE_EMU
  return side(cx) && side(cy) ? { cx, cy } : undefined
}

/** The spec canvas of a slide size: its extent in px at 96 dpi, so 1 px stays 0.75 pt on every size. */
export function canvasForSlideSize(size: SlideSizeEmu): { w: number; h: number } {
  return { w: Math.round(size.cx / EMU_PER_PX_96), h: Math.round(size.cy / EMU_PER_PX_96) }
}

// beyond what one response can hold: a page is built as written, the cap only stops runaway output
const MAX_ELEMENTS = 1000
const MAX_IMAGES = 8
const MAX_TEXT_LEN = 4000
const MAX_TABLES = 4
const MAX_TABLE_ROWS = 40
const MAX_TABLE_COLS = 20
const MAX_CHARTS = 4
const MAX_CHART_CATEGORIES = 60
const MAX_CHART_SERIES = 12

const MAX_NOTES_LEN = 8000

const CHART_KINDS = new Set<SpecChartKind>([
  'bar',
  'barStacked',
  'barPercentStacked',
  'line',
  'area',
  'areaStacked',
  'areaPercentStacked',
  'bubble',
  'pie',
  'doughnut',
  'scatter',
  'radar',
  'comboBarLine',
])
const HORIZONTAL_KINDS = new Set<SpecChartKind>(['bar', 'barStacked', 'barPercentStacked'])
/** The 2006 transitions: every reader plays them as written. */
const TRANSITIONS = ['fade', 'push', 'wipe', 'split', 'cover'] as const
export type SpecTransition = (typeof TRANSITIONS)[number]
const LEGEND_POS = { top: 't', bottom: 'b', left: 'l', right: 'r', none: 'none' } as const
const LABEL_POS = { insideEnd: 'inEnd', center: 'ctr', right: 'r' } as const

const LINE_KINDS = new Set(['line', 'lineArrow', 'lineArrowDouble'])
const MAX_PATH_LEN = 20000
/** Custom-geometry units per path unit: the part stores integers, an icon's 24-unit box needs the decimals. */
const PATH_SCALE = 1000

export interface SpecRun {
  text: string
  sizePt?: number
  bold?: boolean
  italic?: boolean
  color?: string
  font?: string
  /** letter spacing in pt (may be negative) */
  spacingPt?: number
  underline?: boolean
  strike?: boolean
  baseline?: 'super' | 'sub'
  highlight?: string
  /** http(s) URL the run links to */
  link?: string
  /** The run is the slide's number, kept right when slides move; `text` is the value shown until then */
  field?: 'slideNumber'
}

export interface SpecParagraph {
  runs: SpecRun[]
  align?: 'left' | 'center' | 'right' | 'justify'
  lineSpacingPct?: number
  spaceBeforePt?: number
  spaceAfterPt?: number
  /** true = a bullet; 'number' = 1. 2. 3. */
  bullet?: boolean | 'number'
  /** indent level 0 to 8 */
  level?: number
}

interface SpecBase {
  x: number
  y: number
  w: number
  h: number
}

/** Drop shadow in canvas px, as in CSS box-shadow; `inset` draws it inside the shape. */
export interface SpecShadow {
  color: string
  x: number
  y: number
  blur: number
  inset?: boolean
}

export interface SpecShape extends SpecBase {
  type: 'shape'
  shape: string
  fill?: string
  /** Gradient fill; wins over `fill`. Linear angle in degrees clockwise: 0 runs left to right, 90 top to bottom; `radial` spreads from the center. */
  gradient?: { angle: number; radial?: boolean; stops: { pos: number; color: string }[] }
  stroke?: { color: string; widthPt: number; dash?: 'dash' | 'dot' }
  shadow?: SpecShadow
  /** Soft halo around the shape; radius in canvas px */
  glow?: { color: string; radius: number }
  /** `shape: "path"`: outline commands in path units, stretched from `box` onto the element box */
  path?: { cmds: CustGeomPathCmd[]; box: { x: number; y: number; w: number; h: number } }
  /** degrees clockwise around the box center */
  rot?: number
  paragraphs?: SpecParagraph[]
  valign?: 'top' | 'middle' | 'bottom'
  /** mirror the shape horizontally (an arrow points the other way) */
  flipH?: boolean
  /** mirror vertically; a `line` box draws bottom-left to top-right */
  flipV?: boolean
  /** roundRect corner radius in canvas px; absent keeps PowerPoint's default rounding */
  radius?: number
}

export interface SpecText extends SpecBase {
  type: 'text'
  paragraphs: SpecParagraph[]
  valign?: 'top' | 'middle' | 'bottom'
  /** East Asian vertical writing: lines run top to bottom, columns right to left */
  vertical?: boolean
  rot?: number
}

export interface SpecImage extends SpecBase {
  type: 'image'
  url: string
  /** Crop to an ellipse, or to rounded corners of `radius` canvas px */
  mask?: 'ellipse'
  radius?: number
  /** 0 to 1 */
  opacity?: number
  /** Which part of the picture the cover crop keeps: 0 to 1 across and down, the center when absent */
  focus?: { x: number; y: number }
  shadow?: SpecShadow
  rot?: number
}

export interface SpecTableCell {
  paragraphs: SpecParagraph[]
  fill?: string
  valign?: 'top' | 'middle' | 'bottom'
  colSpan?: number
  rowSpan?: number
}

export interface SpecTable extends SpecBase {
  type: 'table'
  /** Row-major; a cell covered by a neighbour's colSpan/rowSpan is not listed (as in HTML). */
  rows: SpecTableCell[][]
  /** Relative column widths / row heights; scaled to fill w and h. */
  colWidths?: number[]
  rowHeights?: number[]
  border?: { color: string; widthPt: number; sides?: 'all' | 'horizontal' }
  /** Cell padding in canvas px: left/right and top/bottom; absent keeps PowerPoint's default margins */
  padding?: { x: number; y: number }
}

export type SpecChartKind = Extract<
  NewChartKind,
  | 'bar'
  | 'barStacked'
  | 'barPercentStacked'
  | 'line'
  | 'area'
  | 'areaStacked'
  | 'areaPercentStacked'
  | 'pie'
  | 'doughnut'
  | 'scatter'
  | 'bubble'
  | 'radar'
  | 'comboBarLine'
>

export interface SpecChart extends SpecBase {
  type: 'chart'
  chart: SpecChartKind
  categories: string[]
  series: { name: string; values: number[] }[]
  title?: string
  colors?: string[]
  /** Color of the chart's own text; absent takes the color most of the page's text is set in */
  color?: string
  legend?: keyof typeof LEGEND_POS
  dataLabels?: boolean
  /** the bar kinds only: horizontal bars */
  horizontal?: boolean
  holeSizePct?: number
  /** Where the data labels sit: inside the end of a bar, centred on the mark, right of a line's point */
  labelPosition?: keyof typeof LABEL_POS
  /** Format code of the value axis's ticks and the data labels */
  numberFormat?: string
  /** Size of the chart's own text */
  sizePt?: number
  gridlines?: boolean
  /** false leaves the axis out: its scale still applies */
  valueAxis?: false
  categoryAxis?: false
  /** The bar kinds: the gap between categories and the overlap of a category's bars, in % of a bar's width */
  gapPct?: number
  overlapPct?: number
  /** The line kinds */
  lineWidthPt?: number
  markerSizePt?: number
}

export type SpecElement = SpecShape | SpecText | SpecImage | SpecTable | SpecChart

export interface PageSpec {
  background?: string
  elements: SpecElement[]
  /** Speaker notes, paragraphs separated by newlines */
  notes?: string
  /** How the show moves onto this slide */
  transition?: SpecTransition
}

const EMU_PER_PT = 12700
const LIST_INDENT_EMU = 228600

function asRecord(v: unknown): Record<string, unknown> {
  return v && typeof v === 'object' ? (v as Record<string, unknown>) : {}
}

/** #RGB / #RRGGBB / #RRGGBBAA → normalized #RRGGBB(AA), else undefined */
function normColor(v: unknown): string | undefined {
  if (typeof v !== 'string') return undefined
  let hex = v.trim().replace(/^#/, '').toUpperCase()
  if (/^[0-9A-F]{3}$/.test(hex)) hex = [...hex].map((c) => c + c).join('')
  return /^[0-9A-F]{6}([0-9A-F]{2})?$/.test(hex) ? `#${hex}` : undefined
}

function num(v: unknown): number | undefined {
  const n = typeof v === 'string' ? Number(v) : v
  return typeof n === 'number' && Number.isFinite(n) ? n : undefined
}

/**
 * Extracts and validates the spec from raw LLM output. Tolerant of fences and
 * junk around the JSON; invalid elements are dropped with a warning rather
 * than failing the page. Returns an error only when nothing usable remains,
 * phrased so it can be fed back to the model for a corrected attempt.
 */
export interface ParseSpecOptions {
  /** Accept local file paths and data: URLs as image sources (the CLI); default http(s) only. */
  localImages?: boolean
}

/** Set on the elements a layout container was expanded into (layout-containers.ts). */
export const ELEMENT_NAME_KEY = '_from'
/** How deep row/column containers nest before one is left unexpanded (layout-containers.ts). */
export const CONTAINER_MAX_DEPTH = 8
/** Set on a page by a pass that ran before the parser and has warnings of its own to report. */
export const PAGE_WARNINGS_KEY = '_warnings'

function elementName(rawEl: unknown, index: number): string {
  const from = asRecord(rawEl)[ELEMENT_NAME_KEY]
  return typeof from === 'string' && /^\d{1,3}(\.\d{1,3}){0,8}$/.test(from) ? from : String(index)
}

export interface ParsedPageSpec {
  ok: true
  spec: PageSpec
  warnings: string[]
  /** For each kept element, the number the warnings call it by: its index in the author's array, or `3.1` for child 1 of the container at 3 */
  names: string[]
}

export function parsePageSpec(
  raw: string,
  canvasW = SPEC_CANVAS_W,
  canvasH = SPEC_CANVAS_H,
  opts: ParseSpecOptions = {},
): ParsedPageSpec | { ok: false; error: string } {
  const found = extractPageSpecJson(raw)
  return found.ok ? parsePageSpecObject(found.value, canvasW, canvasH, opts) : found
}

/** Same validation as parsePageSpec for an already-parsed JSON value (one page of a deck spec). */
export function parsePageSpecObject(
  parsed: unknown,
  canvasW = SPEC_CANVAS_W,
  canvasH = SPEC_CANVAS_H,
  opts: ParseSpecOptions = {},
): ParsedPageSpec | { ok: false; error: string } {
  const root = asRecord(parsed)
  const rawEls = Array.isArray(root.elements) ? root.elements : []
  if (rawEls.length === 0) return { ok: false, error: 'the "elements" array is missing or empty' }

  // what an earlier pass over the page (style names) could not resolve
  const warnings: string[] = Array.isArray(root[PAGE_WARNINGS_KEY])
    ? (root[PAGE_WARNINGS_KEY] as unknown[]).filter((w): w is string => typeof w === 'string')
    : []
  const elements: SpecElement[] = []
  const keptNames: string[] = []
  const keep = (el: SpecElement, name: string): void => {
    elements.push(el)
    keptNames.push(name)
  }
  let images = 0
  let tables = 0
  let charts = 0

  const parseParagraphs = (v: unknown): SpecParagraph[] => {
    if (!Array.isArray(v)) return []
    const out: SpecParagraph[] = []
    for (const p of v) {
      const pr = asRecord(p)
      const runsRaw = Array.isArray(pr.runs) ? pr.runs : []
      const runs: SpecRun[] = []
      for (const r of runsRaw) {
        const rr = asRecord(r)
        const field = rr.field === 'slideNumber'
        const typed = typeof rr.text === 'string' ? rr.text.slice(0, MAX_TEXT_LEN) : ''
        const t = field && !typed.trim() ? '1' : typed
        const sizePt = num(rr.sizePt)
        if (sizePt && sizePt > MAX_TEXT_PT) {
          const said = `text of ${sizePt}pt is set at ${MAX_TEXT_PT}pt, the largest a page takes`
          if (!warnings.includes(said)) warnings.push(said)
        }
        const spacingPt = num(rr.spacingPt)
        runs.push({
          text: t,
          ...(sizePt ? { sizePt: Math.min(Math.max(sizePt, 6), MAX_TEXT_PT) } : {}),
          ...(rr.bold === true ? { bold: true } : {}),
          ...(rr.italic === true ? { italic: true } : {}),
          ...(normColor(rr.color) ? { color: normColor(rr.color) } : {}),
          ...(typeof rr.font === 'string' && rr.font.trim()
            ? { font: rr.font.trim().slice(0, 80) }
            : {}),
          ...(spacingPt ? { spacingPt: Math.min(Math.max(spacingPt, -10), 40) } : {}),
          ...(rr.underline === true ? { underline: true } : {}),
          ...(rr.strike === true ? { strike: true } : {}),
          ...(rr.baseline === 'super' || rr.baseline === 'sub' ? { baseline: rr.baseline } : {}),
          ...(normColor(rr.highlight) ? { highlight: normColor(rr.highlight)!.slice(0, 7) } : {}),
          ...(typeof rr.link === 'string' && /^https?:\/\/\S+$/i.test(rr.link.trim())
            ? { link: rr.link.trim().slice(0, 2000) }
            : {}),
          ...(field ? { field: 'slideNumber' as const } : {}),
        })
      }
      if (runs.length === 0) runs.push({ text: '' })
      const align = pr.align
      const lineSpacingPct = num(pr.lineSpacingPct)
      const spaceBeforePt = num(pr.spaceBeforePt)
      const spaceAfterPt = num(pr.spaceAfterPt)
      const level = num(pr.level)
      out.push({
        runs,
        ...(align === 'left' || align === 'center' || align === 'right' || align === 'justify'
          ? { align }
          : {}),
        ...(lineSpacingPct ? { lineSpacingPct: Math.min(Math.max(lineSpacingPct, 60), 300) } : {}),
        ...(spaceBeforePt !== undefined
          ? { spaceBeforePt: Math.min(Math.max(spaceBeforePt, 0), 96) }
          : {}),
        ...(spaceAfterPt !== undefined
          ? { spaceAfterPt: Math.min(Math.max(spaceAfterPt, 0), 96) }
          : {}),
        ...(pr.bullet === true || pr.bullet === 'number' ? { bullet: pr.bullet } : {}),
        ...(level && level >= 1 ? { level: Math.min(Math.floor(level), 8) } : {}),
      })
    }
    return out
  }

  for (const [at, rawEl] of rawEls.entries()) {
    const i = elementName(rawEl, at)
    if (elements.length >= MAX_ELEMENTS) {
      warnings.push(`element cap ${MAX_ELEMENTS} reached; the rest were dropped`)
      break
    }
    const el = asRecord(rawEl)
    const x = num(el.x)
    const y = num(el.y)
    const w = num(el.w)
    const h = num(el.h)
    if (x === undefined || y === undefined || w === undefined || h === undefined) {
      warnings.push(`element ${i}: missing/non-numeric x/y/w/h, dropped`)
      continue
    }
    // A horizontal or vertical rule is a line whose box has no height or no width.
    const isRule =
      el.type === 'shape' && typeof el.shape === 'string' && LINE_KINDS.has(el.shape.trim())
    if (isRule && w === 0 && h === 0) {
      warnings.push(`element ${i}: line without a length, dropped`)
      continue
    }
    const flatW = isRule && w === 0
    const flatH = isRule && h === 0
    // Clamp into the canvas; drop elements whose origin already lies outside
    if (
      x >= canvasW ||
      y >= canvasH ||
      (flatW ? x < 0 : x + w <= 0) ||
      (flatH ? y < 0 : y + h <= 0)
    ) {
      warnings.push(`element ${i}: outside the ${canvasW}x${canvasH} canvas, dropped`)
      continue
    }
    const cx = Math.max(0, Math.min(x, canvasW - 1))
    const cy = Math.max(0, Math.min(y, canvasH - 1))
    const cw = Math.max(0, Math.min(w - (cx - x), canvasW - cx))
    const ch = Math.max(0, Math.min(h - (cy - y), canvasH - cy))
    if ((cw < 1 && !flatW) || (ch < 1 && !flatH)) {
      warnings.push(`element ${i}: outside the ${canvasW}x${canvasH} canvas, dropped`)
      continue
    }
    const rotRaw = num(el.rot)
    const rot = rotRaw ? ((rotRaw % 360) + 360) % 360 : 0
    // A picture or a textless shape may run past the canvas (a circle half off a corner);
    // anything that carries content is pulled back inside.
    const bleeds =
      el.type === 'image' ||
      (el.type === 'shape' &&
        !parseParagraphs(el.paragraphs).some((p) => p.runs.some((r) => r.text.trim())))
    const base = bleeds
      ? {
          x: Math.max(x, -2 * canvasW),
          y: Math.max(y, -2 * canvasH),
          w: Math.min(w, 4 * canvasW),
          h: Math.min(h, 4 * canvasH),
        }
      : { x: cx, y: cy, w: cw, h: ch }
    const turned = rot ? { rot } : {}
    const type = el.type

    if (type === 'image') {
      const url =
        typeof el.url === 'string'
          ? el.url.trim().replace(/^https?:\/\//i, (scheme) => scheme.toLowerCase())
          : ''
      if (!/^https?:\/\//.test(url) && !(opts.localImages && url)) {
        warnings.push(`element ${i}: image url must be http(s), dropped`)
        continue
      }
      if (images >= MAX_IMAGES) {
        warnings.push(`element ${i}: image cap ${MAX_IMAGES} reached, dropped`)
        continue
      }
      images += 1
      const imgRadius = num(el.radius)
      const opacity = num(el.opacity)
      const imgShadow = parseShadow(el.shadow)
      const focusRaw = Array.isArray(el.focus) ? el.focus.map((v) => num(v)) : []
      const unit = (v: number) => Math.min(Math.max(v, 0), 1)
      const focus =
        focusRaw.length === 2 && focusRaw[0] !== undefined && focusRaw[1] !== undefined
          ? { x: unit(focusRaw[0]), y: unit(focusRaw[1]) }
          : undefined
      keep(
        {
          type: 'image',
          url,
          ...base,
          ...(el.mask === 'ellipse'
            ? { mask: 'ellipse' as const }
            : imgRadius && imgRadius > 0
              ? { radius: Math.min(imgRadius, Math.min(base.w, base.h) / 2) }
              : {}),
          ...(opacity !== undefined && opacity < 1 ? { opacity: Math.max(opacity, 0) } : {}),
          ...(focus && (focus.x !== 0.5 || focus.y !== 0.5) ? { focus } : {}),
          ...(imgShadow ? { shadow: imgShadow } : {}),
          ...turned,
        },
        i,
      )
      continue
    }

    if (type === 'text') {
      const paragraphs = parseParagraphs(el.paragraphs)
      if (paragraphs.length === 0 || paragraphs.every((p) => !p.runs.some((r) => r.text.trim()))) {
        warnings.push(`element ${i}: text element without any text, dropped`)
        continue
      }
      const valign = el.valign
      keep(
        {
          type: 'text',
          ...base,
          paragraphs,
          ...(valign === 'top' || valign === 'middle' || valign === 'bottom' ? { valign } : {}),
          ...(el.vertical === true ? { vertical: true } : {}),
          ...turned,
        },
        i,
      )
      continue
    }

    if (type === 'shape') {
      let shape = typeof el.shape === 'string' ? el.shape.trim() : 'rect'
      let path: SpecShape['path']
      if (shape === 'path') {
        path = parsePath(el.path, el.viewBox)
        if (!path) {
          warnings.push(`element ${i}: shape "path" without usable path data, dropped`)
          continue
        }
      } else if (!LINE_KINDS.has(shape) && !isPresetShapeType(shape)) {
        warnings.push(`element ${i}: unknown shape "${shape}", using rect`)
        shape = 'rect'
      }
      const fill = normColor(el.fill)
      const strokeRec = asRecord(el.stroke)
      const strokeColor = normColor(strokeRec.color)
      const strokeWidth = num(strokeRec.widthPt)
      const dash: 'dash' | 'dot' | undefined =
        strokeRec.dash === 'dash' || strokeRec.dash === 'dot' ? strokeRec.dash : undefined
      const stroke = strokeColor
        ? {
            color: strokeColor,
            widthPt: Math.min(Math.max(strokeWidth ?? 1, 0.25), 24),
            ...(dash ? { dash } : {}),
          }
        : undefined
      const gradient = parseGradient(el.gradient)
      const shadow = parseShadow(el.shadow)
      const isLine = LINE_KINDS.has(shape)
      const glowRec = asRecord(el.glow)
      const glowColor = normColor(glowRec.color)
      const glowRadius = num(glowRec.radius)
      if (!fill && !gradient && !stroke && !isLine) {
        const labelled = parseParagraphs(el.paragraphs).some((p) =>
          p.runs.some((r) => r.text.trim()),
        )
        warnings.push(
          `element ${i}: shape without fill or stroke, dropped${labelled ? ' with its text' : ''}`,
        )
        continue
      }
      const radiusRaw = num(el.radius)
      const radius =
        radiusRaw !== undefined && radiusRaw >= 0 && (shape === 'rect' || shape === 'roundRect')
          ? Math.min(radiusRaw, Math.min(base.w, base.h) / 2)
          : undefined
      if (radius) shape = 'roundRect'
      const paragraphs = parseParagraphs(el.paragraphs)
      const valign = el.valign
      keep(
        {
          type: 'shape',
          shape,
          ...base,
          ...(fill ? { fill } : {}),
          ...(gradient && !isLine ? { gradient } : {}),
          ...(stroke ? { stroke } : {}),
          ...(shadow && !isLine ? { shadow } : {}),
          ...(glowColor && glowRadius && glowRadius > 0 && !isLine
            ? { glow: { color: glowColor, radius: Math.min(glowRadius, 100) } }
            : {}),
          ...(path ? { path } : {}),
          ...turned,
          ...(paragraphs.some((p) => p.runs.some((r) => r.text.trim())) ? { paragraphs } : {}),
          ...(valign === 'top' || valign === 'middle' || valign === 'bottom' ? { valign } : {}),
          ...(el.flipH === true ? { flipH: true } : {}),
          ...(el.flipV === true ? { flipV: true } : {}),
          ...(radius !== undefined && shape === 'roundRect' ? { radius } : {}),
        },
        i,
      )
      continue
    }

    if (type === 'table') {
      if (tables >= MAX_TABLES) {
        warnings.push(`element ${i}: table cap ${MAX_TABLES} reached, dropped`)
        continue
      }
      const defaults = {
        sizePt: num(el.sizePt),
        color: normColor(el.color),
        font:
          typeof el.font === 'string' && el.font.trim() ? el.font.trim().slice(0, 80) : undefined,
      }
      const rowsRaw = (Array.isArray(el.rows) ? el.rows : []).slice(0, MAX_TABLE_ROWS)
      const rows = rowsRaw.map((row) =>
        (Array.isArray(row) ? row : [])
          .slice(0, MAX_TABLE_COLS)
          .map((cell) => parseTableCell(cell, defaults, parseParagraphs)),
      )
      if (
        !rows.some((row) =>
          row.some((c) => c.paragraphs.some((p) => p.runs.some((r) => r.text.trim()))),
        )
      ) {
        warnings.push(`element ${i}: table without any cell text, dropped`)
        continue
      }
      if (Array.isArray(el.rows) && el.rows.length > MAX_TABLE_ROWS) {
        warnings.push(
          `element ${i}: table row cap ${MAX_TABLE_ROWS} reached; the rest were dropped`,
        )
      }
      const borderRec = asRecord(el.border)
      const borderColor = normColor(borderRec.color)
      const sizes = (v: unknown): number[] | undefined => {
        if (!Array.isArray(v)) return undefined
        const out = v.map((n) => num(n))
        return out.every((n) => n !== undefined && n > 0) ? (out as number[]) : undefined
      }
      const colWidths = sizes(el.colWidths)
      const rowHeights = sizes(el.rowHeights)
      const padRaw = Array.isArray(el.padding) ? el.padding : [el.padding, el.padding]
      const padX = num(padRaw[0])
      const padY = num(padRaw[1])
      const pad = (v: number) => Math.min(Math.max(v, 0), 60)
      tables += 1
      keep(
        {
          type: 'table',
          ...base,
          rows,
          ...(colWidths ? { colWidths } : {}),
          ...(rowHeights ? { rowHeights } : {}),
          ...(padX !== undefined && padY !== undefined
            ? { padding: { x: pad(padX), y: pad(padY) } }
            : {}),
          ...(borderColor
            ? {
                border: {
                  color: borderColor,
                  widthPt: Math.min(Math.max(num(borderRec.widthPt) ?? 1, 0.25), 12),
                  ...(borderRec.sides === 'horizontal' ? { sides: 'horizontal' as const } : {}),
                },
              }
            : {}),
        },
        i,
      )
      continue
    }

    if (type === 'chart') {
      if (charts >= MAX_CHARTS) {
        warnings.push(`element ${i}: chart cap ${MAX_CHARTS} reached, dropped`)
        continue
      }
      const kind = el.chart as SpecChartKind
      if (!CHART_KINDS.has(kind)) {
        warnings.push(`element ${i}: unknown chart "${String(el.chart)}", dropped`)
        continue
      }
      const categories = (Array.isArray(el.categories) ? el.categories : [])
        .slice(0, MAX_CHART_CATEGORIES)
        .map((c) => String(c ?? '').slice(0, 200))
      const series: SpecChart['series'] = []
      for (const [si, sRaw] of (Array.isArray(el.series) ? el.series : []).entries()) {
        if (series.length >= MAX_CHART_SERIES) break
        const sr = asRecord(sRaw)
        const values = (Array.isArray(sr.values) ? sr.values : []).map((v) => num(v))
        // A hole in the data stays a hole: a made-up 0 would be drawn as a real figure.
        if (values.length === 0 || values.some((v) => v === undefined)) {
          warnings.push(
            `element ${i}: chart series ${si} has missing or non-numeric values, dropped`,
          )
          continue
        }
        if (values.length !== categories.length) {
          warnings.push(
            `element ${i}: chart series ${si} has ${values.length} values for ${categories.length} categories`,
          )
        }
        series.push({
          name: typeof sr.name === 'string' ? sr.name.slice(0, 200) : `Series ${si + 1}`,
          values: (values as number[]).slice(0, categories.length),
        })
      }
      if (categories.length === 0 || series.length === 0) {
        warnings.push(
          `element ${i}: chart needs categories and at least one numeric series, dropped`,
        )
        continue
      }
      const colors = (Array.isArray(el.colors) ? el.colors : [])
        .map((c) => normColor(c)?.slice(0, 7))
        .filter((c): c is string => !!c)
      if (kind === 'bubble' && series.length % 2) {
        warnings.push(
          `element ${i}: a bubble chart takes series in pairs (values, then sizes); ${series.length < 2 ? 'dropped' : 'the last series was dropped'}`,
        )
        series.pop()
        if (series.length === 0) continue
      }
      const hole = num(el.holeSizePct)
      const within = (v: unknown, min: number, max: number): number | undefined => {
        const n = num(v)
        return n === undefined ? undefined : Math.min(Math.max(n, min), max)
      }
      const chartSize = within(el.sizePt, 6, 48)
      const gap = within(el.gapPct, 0, 500)
      const overlap = within(el.overlapPct, -100, 100)
      const lineWidth = within(el.lineWidthPt, 0.25, 12)
      const markerSize = within(el.markerSizePt, 2, 72)
      const numberFormat =
        typeof el.numberFormat === 'string' ? el.numberFormat.trim().slice(0, 60) : ''
      const isBar = HORIZONTAL_KINDS.has(kind) || kind === 'comboBarLine'
      const isLine = kind === 'line' || kind === 'comboBarLine'
      charts += 1
      keep(
        {
          type: 'chart',
          ...base,
          chart: kind,
          categories,
          series,
          ...(typeof el.title === 'string' && el.title.trim()
            ? { title: el.title.trim().slice(0, 200) }
            : {}),
          ...(colors.length ? { colors } : {}),
          ...(normColor(el.color) ? { color: normColor(el.color)!.slice(0, 7) } : {}),
          ...(typeof el.legend === 'string' && el.legend in LEGEND_POS
            ? { legend: el.legend as keyof typeof LEGEND_POS }
            : {}),
          ...(el.dataLabels === true ? { dataLabels: true } : {}),
          ...(el.horizontal === true && HORIZONTAL_KINDS.has(kind) ? { horizontal: true } : {}),
          ...(hole !== undefined && kind === 'doughnut'
            ? { holeSizePct: Math.min(Math.max(hole, 10), 90) }
            : {}),
          ...(typeof el.labelPosition === 'string' && el.labelPosition in LABEL_POS
            ? { labelPosition: el.labelPosition as keyof typeof LABEL_POS }
            : {}),
          ...(numberFormat ? { numberFormat } : {}),
          ...(chartSize !== undefined ? { sizePt: chartSize } : {}),
          ...(el.gridlines === true ? { gridlines: true } : {}),
          ...(el.valueAxis === false ? { valueAxis: false as const } : {}),
          ...(el.categoryAxis === false ? { categoryAxis: false as const } : {}),
          ...(gap !== undefined && isBar ? { gapPct: gap } : {}),
          ...(overlap !== undefined && isBar ? { overlapPct: overlap } : {}),
          ...(lineWidth !== undefined && isLine ? { lineWidthPt: lineWidth } : {}),
          ...(markerSize !== undefined && isLine ? { markerSizePt: markerSize } : {}),
        },
        i,
      )
      continue
    }

    if (type === 'row' || type === 'column') {
      warnings.push(
        Array.isArray(el.children)
          ? `element ${i}: containers nest at most ${CONTAINER_MAX_DEPTH} deep, dropped`
          : `element ${i}: ${type} without children, dropped`,
      )
      continue
    }
    warnings.push(`element ${i}: unknown type "${String(type)}", dropped`)
  }

  if (elements.length === 0) {
    return {
      ok: false,
      error: `no valid elements (${warnings.join('; ') || 'all dropped'})`,
    }
  }
  warnings.push(...duplicateTextWarnings(elements, keptNames))
  const notes = typeof root.notes === 'string' ? root.notes.trim().slice(0, MAX_NOTES_LEN) : ''
  const transition = TRANSITIONS.find((t) => t === root.transition)
  if (root.transition != null && root.transition !== 'none' && !transition) {
    warnings.push(
      `unknown transition "${String(root.transition)}", left out (one of ${TRANSITIONS.join(', ')})`,
    )
  }
  return {
    ok: true,
    spec: {
      ...(normColor(root.background) ? { background: normColor(root.background) } : {}),
      elements,
      ...(notes ? { notes } : {}),
      ...(transition ? { transition } : {}),
    },
    warnings,
    names: keptNames,
  }
}

/** At least two stops with valid colors; positions are percentages along the gradient line. */
function parseGradient(raw: unknown): SpecShape['gradient'] | undefined {
  const rec = asRecord(raw)
  const stops = (Array.isArray(rec.stops) ? rec.stops : [])
    .map((s) => ({ pos: num(asRecord(s).pos), color: normColor(asRecord(s).color) }))
    .filter((s): s is { pos: number; color: string } => s.pos !== undefined && !!s.color)
    .map((s) => ({ pos: Math.min(Math.max(s.pos, 0), 100), color: s.color }))
    .slice(0, 8)
  if (stops.length < 2) return undefined
  return {
    angle: (((num(rec.angle) ?? 0) % 360) + 360) % 360,
    ...(rec.radial === true ? { radial: true } : {}),
    stops,
  }
}

/** SVG path data plus its viewBox (`[w, h]` or `[minX, minY, w, h]`); without one the path's own bounds are the box. */
function parsePath(d: unknown, viewBox: unknown): SpecShape['path'] | undefined {
  if (typeof d !== 'string' || d.length > MAX_PATH_LEN) return undefined
  const cmds = svgPathToCmds(d)
  if (!cmds) return undefined
  const vb = Array.isArray(viewBox) ? viewBox.map((v) => num(v)) : []
  const box =
    vb.length === 4 && vb.every((v) => v !== undefined)
      ? { x: vb[0]!, y: vb[1]!, w: vb[2]!, h: vb[3]! }
      : vb.length === 2 && vb.every((v) => v !== undefined)
        ? { x: 0, y: 0, w: vb[0]!, h: vb[1]! }
        : pathBounds(cmds)
  return box.w > 0 && box.h > 0 ? { cmds, box } : undefined
}

function parseShadow(raw: unknown): SpecShadow | undefined {
  const rec = asRecord(raw)
  const color = normColor(rec.color)
  if (!color) return undefined
  const px = (v: unknown, min: number, max: number) => Math.min(Math.max(num(v) ?? 0, min), max)
  return {
    color,
    x: px(rec.x, -100, 100),
    y: px(rec.y, -100, 100),
    blur: px(rec.blur, 0, 200),
    ...(rec.inset === true ? { inset: true } : {}),
  }
}

/** A cell is a string, `{text, ...run style, align}`, or `{paragraphs}`; table-level text defaults fill unset run fields. */
function parseTableCell(
  raw: unknown,
  defaults: { sizePt?: number; color?: string; font?: string },
  parseParagraphs: (v: unknown) => SpecParagraph[],
): SpecTableCell {
  const rec =
    typeof raw === 'string' || typeof raw === 'number' ? { text: String(raw) } : asRecord(raw)
  const authored = Array.isArray(rec.paragraphs)
    ? rec.paragraphs
    : [{ align: rec.align, runs: [{ ...rec, text: typeof rec.text === 'string' ? rec.text : '' }] }]
  const paragraphs = parseParagraphs(authored).map((p) => ({
    ...p,
    runs: p.runs.map((r) => ({
      ...r,
      ...(r.sizePt === undefined && defaults.sizePt
        ? { sizePt: Math.min(Math.max(defaults.sizePt, 6), MAX_TEXT_PT) }
        : {}),
      ...(r.color === undefined && defaults.color ? { color: defaults.color } : {}),
      ...(r.font === undefined && defaults.font ? { font: defaults.font } : {}),
    })),
  }))
  const span = (v: unknown): number | undefined => {
    const n = num(v)
    return n !== undefined && n >= 2 ? Math.min(Math.floor(n), MAX_TABLE_ROWS) : undefined
  }
  const fill = normColor(rec.fill)
  const valign = rec.valign
  const colSpan = span(rec.colSpan)
  const rowSpan = span(rec.rowSpan)
  return {
    paragraphs,
    ...(fill ? { fill } : {}),
    ...(valign === 'top' || valign === 'middle' || valign === 'bottom' ? { valign } : {}),
    ...(colSpan ? { colSpan } : {}),
    ...(rowSpan ? { rowSpan } : {}),
  }
}

/**
 * Lays the authored cells onto the full grid the table part needs: every row
 * lists one entry per column, and a slot under a span is a merged-covered cell.
 */
function tableGrid(table: SpecTable): NewTableCellSpec[][] {
  const taken: boolean[][] = table.rows.map(() => [])
  const placed: { r: number; c: number; cell: SpecTableCell; cs: number; rs: number }[] = []
  let cols = 0
  table.rows.forEach((row, r) => {
    let c = 0
    for (const cell of row) {
      while (taken[r]![c]) c++
      if (c >= MAX_TABLE_COLS) break
      const cs = Math.min(cell.colSpan ?? 1, MAX_TABLE_COLS - c)
      const rs = Math.min(cell.rowSpan ?? 1, table.rows.length - r)
      for (let dr = 0; dr < rs; dr++) for (let dc = 0; dc < cs; dc++) taken[r + dr]![c + dc] = true
      placed.push({ r, c, cell, cs, rs })
      c += cs
      cols = Math.max(cols, c)
    }
  })
  const grid: NewTableCellSpec[][] = table.rows.map(() =>
    Array.from({ length: cols }, () => ({}) as NewTableCellSpec),
  )
  for (const { r, c, cell, cs, rs } of placed) {
    for (let dr = 0; dr < rs; dr++) {
      for (let dc = 0; dc < cs; dc++) {
        if (dr === 0 && dc === 0) continue
        grid[r + dr]![c + dc] =
          dc > 0 ? { hMerge: true, ...(dr > 0 ? { vMerge: true } : {}) } : { vMerge: true }
      }
    }
    grid[r]![c] = {
      paragraphs: toEngineParagraphs(cell.paragraphs),
      ...(cs > 1 ? { gridSpan: cs } : {}),
      ...(rs > 1 ? { rowSpan: rs } : {}),
      ...(cell.fill ? { fillColor: cell.fill } : {}),
      anchor: cell.valign === 'top' ? 't' : cell.valign === 'bottom' ? 'b' : 'ctr',
    }
  }
  return grid
}

/** A pie's colors belong to its slices; the series color would paint every slice the same. */
function chartColors(
  el: SpecChart,
): { colorScheme: string[] } | { pointColors: string[][] } | Record<string, never> {
  const colors = el.colors
  if (!colors) return {}
  // One series of bars with several colors: a color per bar, the way to pick one bar out.
  const perPoint =
    el.chart === 'pie' ||
    el.chart === 'doughnut' ||
    (el.chart === 'bar' && el.series.length === 1 && colors.length > 1)
  if (!perPoint) return { colorScheme: colors }
  return { pointColors: [el.categories.map((_c, i) => colors[i % colors.length]!)] }
}

/** The color most of the page's text is set in (by characters), for text that has none of its own. */
function dominantTextColor(spec: PageSpec): string | undefined {
  const weight = new Map<string, number>()
  for (const el of spec.elements) {
    if (el.type !== 'text' && el.type !== 'shape') continue
    for (const p of el.paragraphs ?? []) {
      for (const r of p.runs) {
        if (r.color) weight.set(r.color, (weight.get(r.color) ?? 0) + r.text.length)
      }
    }
  }
  let best: string | undefined
  for (const [color, n] of weight) if (best === undefined || n > weight.get(best)!) best = color
  return best?.slice(0, 7)
}

/** `total` EMU split by the authored proportions, or evenly when they do not match the grid. */
function splitEmu(total: number, count: number, weights: number[] | undefined): number[] {
  const w = weights?.length === count ? weights : Array.from({ length: count }, () => 1)
  const sum = w.reduce((a, b) => a + b, 0)
  return w.map((v) => Math.max(1, Math.round((total * v) / sum)))
}

/** Text of a spec element for the duplicate check, or null when it has none. */
function rawElementText(el: unknown): string | null {
  const rec = asRecord(el)
  if (rec.type !== 'text' && rec.type !== 'shape') return null
  if (!Array.isArray(rec.paragraphs)) return null
  const text = rec.paragraphs
    .flatMap((p) => (Array.isArray(asRecord(p).runs) ? (asRecord(p).runs as unknown[]) : []))
    .map((r) => (typeof asRecord(r).text === 'string' ? (asRecord(r).text as string) : ''))
    .join('')
  return text.trim() ? text : null
}

/** Lower-cased text without spaces or punctuation, so "A · B" and "A（B）" compare equal. */
function normalizeText(text: string): string {
  return text.toLowerCase().replace(/[\s\p{P}\p{S}]+/gu, '')
}

/** The numbers and signs of a text: "Step 1" / "Step 2" and "\u226421 days" / ">21 days" are a series, not one text said twice. */
function numbersAndSigns(text: string): string {
  return (text.match(/\d|[<>\u2264\u2265\u00b1+=]|(?<!\p{L})[-\u2212]/gu) ?? []).join('')
}

const DUP_MIN_CHARS = 12
const DUP_MIN_PREFIX = 10
const DUP_PREFIX_SHARE = 0.6

/**
 * Two text boxes on one page that say (nearly) the same thing are almost
 * always an authoring slip — a subtitle restating the chart caption, a
 * heading pasted twice. Compared on normalized text: identical, or sharing a
 * long common prefix that covers most of the shorter one. Advice only.
 *
 * The pairwise pass is quadratic in the elements handed in, so feed it the
 * retained set only. `rawIdx[k]` is the element number to name for position k,
 * letting a caller that already dropped elements still cite the numbering the
 * model itself wrote.
 */
export function nearDuplicateTextWarnings(rawEls: unknown[]): string[] {
  return duplicateTextWarnings(
    rawEls,
    rawEls.map((_el, i) => i),
  )
}

function duplicateTextWarnings(
  els: readonly unknown[],
  rawIdx: readonly (number | string)[],
): string[] {
  const texts: { i: number | string; text: string; norm: string; marks: string }[] = []
  for (let k = 0; k < els.length; k++) {
    const text = rawElementText(els[k])
    if (text === null) continue
    const norm = normalizeText(text)
    if (norm.length >= DUP_MIN_CHARS)
      texts.push({ i: rawIdx[k]!, text, norm, marks: numbersAndSigns(text) })
  }
  const out: string[] = []
  for (let a = 0; a < texts.length; a++) {
    for (let b = a + 1; b < texts.length; b++) {
      const x = texts[a]!
      const y = texts[b]!
      const shorter = Math.min(x.norm.length, y.norm.length)
      let prefix = 0
      while (prefix < shorter && x.norm[prefix] === y.norm[prefix]) prefix++
      const same = x.norm === y.norm
      const lettersOf = (t: string) => t.replace(/\d/g, '')
      if (x.marks && y.marks && x.marks !== y.marks && lettersOf(x.norm) === lettersOf(y.norm))
        continue
      if (!same && (prefix < DUP_MIN_PREFIX || prefix < shorter * DUP_PREFIX_SHARE)) continue
      const quote = (t: string) => (t.length > 40 ? `${t.slice(0, 40)}…` : t)
      out.push(
        `elements ${x.i} and ${y.i}: ${same ? 'identical' : 'near-duplicate'} text ("${quote(x.text)}" / "${quote(y.text)}"); merge them or make one say something else`,
      )
    }
  }
  return out
}

export interface BuildPageDeps {
  /** Downloads an image; null on failure (page continues without it) */
  fetchImage: (url: string) => Promise<{ bytes: Uint8Array; ext: string } | null>
  /** Decodes natural pixel size for cover-cropping; null skips the crop */
  imageDims?: (bytes: Uint8Array) => { width: number; height: number } | null
  /** Font metrics for the post-build text measurement; absent skips the box-height fix */
  fontMetrics?: FontMetricsProvider
}

/**
 * The LLM sizes text boxes from a rough chars-per-line heuristic, which routinely
 * undersizes big CJK titles; the box has no autofit, so the canvas draws the overflow
 * past the selection frame (and PowerPoint past the shape). Re-measure every text box
 * with the real layout engine — on the reopened (parsed) model, the exact input the
 * landed page will render from — and grow too-short boxes to their content height.
 * Grow-only, plain text boxes only (shape label boxes are design intent); middle/bottom
 * anchored boxes shift up so the rendered glyphs stay exactly where they were.
 * Returns the re-saved bytes, or null when every box already fits.
 */
async function growTextBoxesToContent(
  bytes: Uint8Array,
  metrics: FontMetricsProvider,
): Promise<Uint8Array | null> {
  const opened = await openPptx(bytes)
  const slide = opened.deck.slides[0]
  if (!slide) return null
  const baseWidthPx = opened.deck.size.cx / EMU_PER_PX_96 // native px → vp.scale = 1
  const rendered = buildRenderSlide(slide, opened.deck.size, { fitWidthPx: baseWidthPx, metrics })
  let changed = false
  for (const node of rendered.nodes) {
    if (node.type !== 'text' || !node.text) continue
    const el = slide.elements.find((e) => e.id === node.sourceId)
    if (el?.type !== 'text') continue
    const t = node.text
    const needH = Math.max(t.contentHeight, t.inkBottom ?? 0) + t.insets.t + t.insets.b
    const growPx = needH - node.box.h
    if (growPx < 0.5) continue
    const tel = el as TextElement
    if (tel.text?.vert) continue
    const offset = { ...tel.transform.offset, cy: Math.max(1, Math.round(needH * EMU_PER_PX_96)) }
    if (t.anchor === 'middle') offset.y -= Math.round((growPx / 2) * EMU_PER_PX_96)
    else if (t.anchor === 'bottom') offset.y -= Math.round(growPx * EMU_PER_PX_96)
    tel.transform = { ...tel.transform, offset }
    tel.dirtyTransform = true
    changed = true
  }
  return changed ? savePptx(opened) : null
}

function toEngineParagraphs(paragraphs: SpecParagraph[]): Paragraph[] {
  return paragraphs.map((p) => {
    const runs: TextRun[] = p.runs.map((r) => ({
      text: r.text,
      ...(r.sizePt ? { fontSize: r.sizePt } : {}),
      ...(r.bold ? { bold: true } : {}),
      ...(r.italic ? { italic: true } : {}),
      ...(r.color ? { color: r.color } : {}),
      ...(r.font ? { fontFamily: r.font, latinFont: r.font, eaFont: r.font } : {}),
      ...(r.spacingPt ? { letterSpacing: r.spacingPt } : {}),
      ...(r.underline ? { underline: true } : {}),
      ...(r.strike ? { strike: true } : {}),
      ...(r.baseline ? { baseline: r.baseline === 'super' ? 30 : -25 } : {}),
      ...(r.highlight ? { highlight: r.highlight } : {}),
      ...(r.link ? { hyperlink: r.link } : {}),
      ...(r.field ? { field: 'slidenum' } : {}),
    }))
    return {
      runs,
      ...(p.align ? { align: p.align } : {}),
      ...(p.lineSpacingPct ? { lineHeight: p.lineSpacingPct } : {}),
      ...(p.spaceBeforePt !== undefined ? { spaceBefore: p.spaceBeforePt } : {}),
      ...(p.spaceAfterPt !== undefined ? { spaceAfter: p.spaceAfterPt } : {}),
      ...(p.level ? { level: p.level } : {}),
      ...(p.bullet
        ? {
            bullet:
              p.bullet === 'number'
                ? { type: 'number' as const }
                : { type: 'char' as const, char: '•' },
            marL: LIST_INDENT_EMU * ((p.level ?? 0) + 1),
            indent: -LIST_INDENT_EMU,
          }
        : p.level
          ? { marL: LIST_INDENT_EMU * p.level }
          : {}),
    }
  })
}

/**
 * Builds a one-slide PPTX from the spec. Elements are added in array order
 * (spec order = z-order); a background color becomes a full-bleed rect that
 * the landing pipeline's promoteSlideBackground lifts to the slide background.
 */
export async function buildPagePptx(
  spec: PageSpec,
  deps: BuildPageDeps,
  canvasW = SPEC_CANVAS_W,
  slideSize?: SlideSizeEmu,
): Promise<{ bytes: Uint8Array; imageFailures: string[]; imageWarnings: string[] }> {
  const opened = await openPptx(await createBlankPptx())
  if (slideSize) setSlideSize(opened, slideSize.cx, slideSize.cy)
  // Inserting a table or chart reparses the slide, so the reference is refreshed after each.
  let slide = opened.deck.slides[0]!
  const scale = opened.deck.size.cx / canvasW
  const toEmu = (px: number) => Math.round(px * scale)
  const anchorOf = (
    v: 'top' | 'middle' | 'bottom' | undefined,
    dflt: 't' | 'ctr',
  ): 't' | 'ctr' | 'b' => (v === 'top' ? 't' : v === 'middle' ? 'ctr' : v === 'bottom' ? 'b' : dflt)
  // Zero insets: the spec's boxes are exact; PowerPoint's default 0.1in/0.05in
  // insets would shift every text off its planned spot.
  const zeroInsets = { l: 0, t: 0, r: 0, b: 0 }
  const turn = (
    el: { transform: TextElement['transform']; dirtyTransform?: boolean },
    rot?: number,
  ) => {
    if (!rot) return
    el.transform = { ...el.transform, rot: Math.round(rot * 60000) }
    el.dirtyTransform = true
  }
  const shadowPatch = (sh: SpecShadow) => ({
    color: sh.color,
    blurRad: toEmu(sh.blur),
    dist: toEmu(Math.hypot(sh.x, sh.y)),
    dirDeg: ((Math.atan2(sh.y, sh.x) * 180) / Math.PI + 360) % 360,
    ...(sh.inset ? { inner: true } : {}),
  })
  // A link needs its relationship before the run XML is written.
  const linked = (paragraphs: SpecParagraph[]): Paragraph[] => {
    const out = toEngineParagraphs(paragraphs)
    ensureRunLinkRels(opened, 0, out)
    return out
  }

  const pageTextColor = spec.elements.some((el) => el.type === 'chart')
    ? dominantTextColor(spec)
    : undefined
  const imageFailures: string[] = []
  const imageWarnings: string[] = []
  const fetched = new Map<string, { bytes: Uint8Array; ext: string } | null>()
  await Promise.all(
    [
      ...new Set(spec.elements.filter((e) => e.type === 'image').map((e) => (e as SpecImage).url)),
    ].map(async (url) => {
      try {
        fetched.set(url, await deps.fetchImage(url))
      } catch {
        fetched.set(url, null)
      }
    }),
  )

  if (spec.background) {
    addElement(slide, {
      kind: 'rect',
      offset: { x: 0, y: 0, cx: opened.deck.size.cx, cy: opened.deck.size.cy },
      fillColor: spec.background,
    })
  }

  for (const el of spec.elements) {
    const offset = {
      x: toEmu(el.x),
      y: toEmu(el.y),
      cx: Math.max(1, toEmu(el.w)),
      cy: Math.max(1, toEmu(el.h)),
    }
    if (el.type === 'image') {
      const img = fetched.get(el.url)
      if (!img) {
        imageFailures.push(el.url)
        continue
      }
      const pic = addPicture(opened, slide, {
        bytes: img.bytes,
        ext: img.ext,
        offset,
        ...(el.mask === 'ellipse'
          ? { geometry: { prst: 'ellipse' } }
          : el.radius
            ? {
                geometry: {
                  prst: 'roundRect',
                  adjustments: { adj: Math.round((el.radius / Math.min(el.w, el.h)) * 100000) },
                },
              }
            : {}),
      })
      if (!pic) {
        imageFailures.push(el.url)
        continue
      }
      const dims = deps.imageDims?.(img.bytes) ?? null
      if (dims) {
        const crop = coverCropFractions(dims.width, dims.height, el.w, el.h, el.focus)
        if (crop) {
          editPictureSrcRect(slide, pic.id, crop)
          const warning = heavyCropWarning(el, dims, crop)
          if (warning) imageWarnings.push(warning)
        }
      }
      if (el.opacity !== undefined) setPictureOpacity(slide, pic.id, el.opacity)
      if (el.shadow) setElementEffects(slide, pic.id, { shadow: shadowPatch(el.shadow) })
      turn(pic, el.rot)
      continue
    }
    if (el.type === 'table') {
      const cells = tableGrid(el)
      const margins = el.padding && {
        l: toEmu(el.padding.x),
        r: toEmu(el.padding.x),
        t: toEmu(el.padding.y),
        b: toEmu(el.padding.y),
      }
      for (const row of cells) {
        for (const cell of row) {
          if (!cell.paragraphs) continue
          ensureRunLinkRels(opened, 0, cell.paragraphs)
          if (margins) cell.marginsEmu = margins
        }
      }
      const cols = cells[0]?.length ?? 0
      if (!cols) continue
      const xml = buildTableGridXml(slide, {
        offset,
        colWidthsEmu: splitEmu(offset.cx, cols, el.colWidths),
        rowHeightsEmu: splitEmu(offset.cy, cells.length, el.rowHeights),
        cells,
        ...(el.border
          ? {
              border: {
                color: el.border.color,
                widthEmu: Math.round(el.border.widthPt * EMU_PER_PT),
                ...(el.border.sides === 'horizontal' ? { scope: 'horizontal' as const } : {}),
              },
            }
          : { noLines: true }),
      })
      slide = appendRawElements(opened, 0, [xml])?.slide ?? slide
      continue
    }
    if (el.type === 'chart') {
      const added = addChart(opened, 0, {
        kind: el.chart,
        categories: el.categories,
        series: el.series,
        offset,
        ...(el.title ? { title: el.title } : {}),
        ...chartColors(el),
        ...((el.color ?? pageTextColor) ? { textColor: el.color ?? pageTextColor } : {}),
        ...(el.legend ? { legendPos: LEGEND_POS[el.legend] } : {}),
        ...(el.dataLabels ? { dataLabels: true } : {}),
        ...(el.dataLabels && el.labelPosition
          ? { dataLabelSpec: { on: 'all' as const, value: true, pos: LABEL_POS[el.labelPosition] } }
          : {}),
        ...(el.horizontal ? { barDir: 'bar' as const } : {}),
        ...(el.holeSizePct ? { holeSizePct: el.holeSizePct } : {}),
        ...(el.numberFormat ? { numberFormat: el.numberFormat } : {}),
        ...(el.sizePt ? { textSizePt: el.sizePt } : {}),
        ...(el.gridlines ? { gridlines: true } : {}),
        ...(el.valueAxis === false ? { valAxisHidden: true } : {}),
        ...(el.categoryAxis === false ? { catAxisHidden: true } : {}),
        ...(el.gapPct !== undefined ? { gapWidthPct: el.gapPct } : {}),
        ...(el.overlapPct ? { overlapPct: el.overlapPct } : {}),
        ...(el.lineWidthPt ? { lineWidthPt: el.lineWidthPt } : {}),
        ...(el.markerSizePt ? { markerSizePt: el.markerSizePt } : {}),
      })
      slide = added?.slide ?? slide
      continue
    }
    if (el.type === 'text') {
      const box = addElement(slide, {
        kind: 'textbox',
        offset,
        paragraphs: linked(el.paragraphs),
        bodyPr: { wrap: 'square', anchor: anchorOf(el.valign, 't'), insetsEmu: zeroInsets },
      })
      if (el.vertical) setElementTextBodyProps(slide, box.id, { vert: 'eaVert' })
      turn(box, el.rot)
      continue
    }
    const added = addElement(slide, {
      kind: el.path ? 'rect' : el.shape,
      offset,
      ...(el.fill ? { fillColor: el.fill } : {}),
      ...(el.stroke
        ? {
            stroke: {
              color: el.stroke.color,
              widthEmu: Math.round(el.stroke.widthPt * EMU_PER_PT),
            },
          }
        : {}),
      ...(el.flipH ? { flipH: true } : {}),
      ...(el.flipV ? { flipV: true } : {}),
      ...(el.radius !== undefined
        ? { adjustments: { adj: Math.round((el.radius / Math.min(el.w, el.h)) * 100000) } }
        : {}),
      ...(el.paragraphs ? { paragraphs: linked(el.paragraphs) } : {}),
      ...(el.paragraphs
        ? { bodyPr: { wrap: 'square', anchor: anchorOf(el.valign, 'ctr'), insetsEmu: zeroInsets } }
        : {}),
    })
    if (el.path) {
      const { cmds, box } = el.path
      setShapeCustomGeometry(slide, added.id, {
        w: box.w * PATH_SCALE,
        h: box.h * PATH_SCALE,
        cmds: cmds.map((c) => ({
          op: c.op,
          pts: c.pts.map((v, k) => (v - (k % 2 ? box.y : box.x)) * PATH_SCALE),
        })),
      })
    }
    // Round ends and joins are what an icon's stroked outline is drawn with.
    if (el.stroke && (el.stroke.dash || el.path)) {
      added.stroke = strokePatchToModel({
        color: el.stroke.color,
        widthEmu: Math.round(el.stroke.widthPt * EMU_PER_PT),
        ...(el.stroke.dash ? { dash: el.stroke.dash === 'dot' ? 'sysDot' : 'dash' } : {}),
        ...(el.path ? { cap: 'rnd' as const, join: 'round' as const } : {}),
      })
      added.dirtyStroke = true
    }
    if (!el.fill && !el.gradient && !LINE_KINDS.has(el.shape)) {
      setElementFill(opened, slide, added.id, 'none')
    } else if (el.gradient) {
      setElementFill(opened, slide, added.id, {
        ...(el.gradient.radial
          ? { radial: true }
          : { angle: Math.round(el.gradient.angle * 60000) }),
        stops: el.gradient.stops.map((s) => ({ pos: s.pos / 100, color: s.color })),
      })
    }
    if (el.shadow || el.glow) {
      setElementEffects(slide, added.id, {
        ...(el.shadow ? { shadow: shadowPatch(el.shadow) } : {}),
        ...(el.glow ? { glow: { color: el.glow.color, radius: toEmu(el.glow.radius) } } : {}),
      })
    }
    turn(added, el.rot)
  }

  promoteSlideBackground(slide, opened.deck.size)
  if (spec.transition) setSlideTransition(slide, spec.transition)
  if (spec.notes) setSlideNotes(opened, 0, spec.notes)
  let bytes = await savePptx(opened)
  if (deps.fontMetrics) bytes = (await growTextBoxesToContent(bytes, deps.fontMetrics)) ?? bytes
  return { bytes, imageFailures, imageWarnings }
}

/** Below this share of the source left visible, the center crop is reported (a square photo in a 16:9 banner keeps 56% and passes). */
export const HEAVY_CROP_KEEP = 0.5

/**
 * A box whose aspect is far from the picture's throws most of the picture
 * away: a 1200×1500 product shot in a 314×96 strip shows a quarter of it, cut
 * through the middle. The build still lands it (cover-crop never distorts),
 * but the author should hear about it.
 */
function heavyCropWarning(
  el: SpecImage,
  dims: { width: number; height: number },
  crop: { l: number; t: number; r: number; b: number },
): string | null {
  const kept = (1 - crop.l - crop.r) * (1 - crop.t - crop.b)
  if (kept >= HEAVY_CROP_KEEP) return null
  const sides = [
    crop.t > 0 && 'top',
    crop.b > 0 && 'bottom',
    crop.l > 0 && 'left',
    crop.r > 0 && 'right',
  ].filter(Boolean)
  return `image ${el.url}: the ${Math.round(el.w)}×${Math.round(el.h)} box shows only ${Math.round(kept * 100)}% of the ${dims.width}×${dims.height} picture (${el.focus ? 'cover crop' : 'center crop'}, ${sides.join(' and ')} cut off); size the box nearer the picture's aspect ratio or crop the file first`
}
