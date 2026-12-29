/**
 * Element insertion — synthesizes a raw <p:sp> fragment and hangs it on
 * slide.elements.
 *
 * Naturally compatible with patch-based saving: a new element's
 * anchor.originalXml is the generated XML, which patchSlideXml includes when
 * splicing elements together; deletion is removal from the array.
 * Both change the spTree structure, driving a full-slide rebuild via
 * slide.structureDirty.
 */
import { cNvPrIdsInXml, pruneTimingForSpids } from './animation'
import type { EmuRect, Paragraph, PictureElement, Slide, SlideElement, TextElement } from './types'
import {
  clampPosEmu,
  generateParagraphXml,
  generateXfrmXml,
  hex6,
  wrapMathAnchor,
} from './generate'
import { creationIdXml, escapeXmlAttr, hasDefaultFor, maxRelationshipIdNumber } from './xml-utils'
import { relsPathFor } from './zip'
import type { OpenedPptx } from './index'
import { cleanupDeletedElementResources } from './resource-cleanup'

/**
 * 'textbox' is a special value (plain text box without prstGeom); anything else is
 * an OOXML preset geometry name (rect/roundRect/ellipse/triangle/star5/rightArrow/
 * chevron…). Presets whose polygon approximation the render layer hasn't
 * implemented fall back to a rectangle; always correct in PowerPoint.
 */
export type NewShapeKind = 'textbox' | (string & {})

/**
 * Text-body geometry overrides for generated boxes (pdf2pptx P25): imported
 * absolutely-positioned text must not inherit PowerPoint's default insets
 * (0.1in/0.05in) or wrap defaults, or every box drifts off its measured spot.
 */
export interface NewElementBodyPr {
  /** wrap="none" lets a measured line overflow instead of re-wrapping */
  wrap?: 'square' | 'none'
  /** vertical anchor (default top) */
  anchor?: 't' | 'ctr' | 'b'
  /** lIns/tIns/rIns/bIns (EMU); absent keeps PowerPoint defaults */
  insetsEmu?: { l: number; t: number; r: number; b: number }
  /** <a:normAutofit/> (shrink text on overflow) or <a:spAutoFit/> (grow the shape) */
  autoFit?: 'shrink' | 'resize'
}

export interface NewElementOptions {
  kind: NewShapeKind
  offset: EmuRect
  paragraphs?: Paragraph[]
  /** Solid shape fill (#RRGGBB, or #RRGGBBAA for translucency); textbox has no fill by default */
  fillColor?: string
  /** Shape stroke (solid color, width in EMU) */
  stroke?: { color: string; widthEmu: number }
  /** body geometry overrides; absent = `wrap="square" rtlCol="0"` as before */
  bodyPr?: NewElementBodyPr
  /** State `<a:noFill/>` (PowerPoint's text box for an equation does); ignored with fillColor */
  noFill?: boolean
  /** prstGeom adjustment values (<a:avLst><a:gd name fmla="val N"/>), e.g. {adj: 25000} for roundRect radius */
  adjustments?: Record<string, number>
  /** Mirror horizontally (a:xfrm flipH="1") — a rightArrow points left */
  flipH?: boolean
  /** Mirror vertically (a:xfrm flipV="1") — a line runs bottom-left to top-right */
  flipV?: boolean
}

/**
 * #RRGGBB or #RRGGBBAA → <a:srgbClr>, translucency as an <a:alpha> child
 * (pdf2pptx scrims: an opaque slab where the source painted a wash reads as a
 * black bar). Alpha is the LAST byte pair, 00 = transparent, FF = opaque.
 */
function srgbClrXml(color: string): string {
  const hex = color.replace(/^#/, '').toUpperCase()
  const rgb = hex6(color)
  if (hex.length >= 8) {
    const alpha = Math.round((parseInt(hex.slice(6, 8), 16) / 255) * 100000)
    if (alpha < 100000) return `<a:srgbClr val="${rgb}"><a:alpha val="${alpha}"/></a:srgbClr>`
  }
  return `<a:srgbClr val="${rgb}"/>`
}

/**
 * Effective autofit: a text box defaults to spAutoFit like PowerPoint's own ("resize shape to
 * fit text"), otherwise typing past the frame overflows a box that never grows; preset shapes
 * keep PowerPoint's "do not autofit" default.
 */
function effectiveAutoFit(
  bodyPr: NewElementBodyPr | undefined,
  isTextbox: boolean,
): NewElementBodyPr['autoFit'] {
  return bodyPr?.autoFit ?? (isTextbox ? 'resize' : undefined)
}

/** <a:bodyPr> for generated sp fragments (defaults match the historical output). */
function buildBodyPrXml(bodyPr: NewElementBodyPr | undefined, isTextbox: boolean): string {
  const ins = bodyPr?.insetsEmu
  const attrs =
    `<a:bodyPr wrap="${bodyPr?.wrap ?? 'square'}" rtlCol="0"` +
    (ins
      ? ` lIns="${Math.round(ins.l)}" tIns="${Math.round(ins.t)}" rIns="${Math.round(ins.r)}" bIns="${Math.round(ins.b)}"`
      : '') +
    (bodyPr?.anchor ? ` anchor="${bodyPr.anchor}"` : '')
  const autoFit = effectiveAutoFit(bodyPr, isTextbox)
  if (!autoFit) return attrs + '/>'
  return attrs + `>${autoFit === 'shrink' ? '<a:normAutofit/>' : '<a:spAutoFit/>'}</a:bodyPr>`
}

function buildAvLstXml(adjustments: Record<string, number> | undefined): string {
  if (!adjustments) return '<a:avLst/>'
  return `<a:avLst>${Object.entries(adjustments)
    .map(([n, v]) => `<a:gd name="${escapeXmlAttr(n)}" fmla="val ${Math.round(v)}"/>`)
    .join('')}</a:avLst>`
}

let insertCounter = 1

// ── Line / connector insertion ─────────────────────────────

/** Insertable line/connector kinds: p:cxnSp fragments with optional arrow ends */
const LINE_KINDS: Record<string, { prst: string; head?: boolean; tail?: boolean }> = {
  line: { prst: 'line' },
  lineArrow: { prst: 'straightConnector1', tail: true },
  lineArrowDouble: { prst: 'straightConnector1', head: true, tail: true },
  lineBent: { prst: 'bentConnector3' },
  lineCurved: { prst: 'curvedConnector3' },
}

export function isLineKind(kind: string): boolean {
  return Object.prototype.hasOwnProperty.call(LINE_KINDS, kind)
}

const DEFAULT_LINE_STROKE = { color: '#000000', widthEmu: 12700 }

/** ST_LineWidth tops out at 20116800 EMU; a non-finite width would emit
 *  w="Infinity", which PowerPoint cannot open — fall back and clamp. */
function lineWidthEmu(widthEmu: number): number {
  if (!Number.isFinite(widthEmu)) return DEFAULT_LINE_STROKE.widthEmu
  return Math.min(Math.max(Math.round(widthEmu), 0), 20116800)
}

/** a:xfrm flip attributes for generated fragments; empty when neither flag is set */

function buildCxnSpXml(
  slide: Slide,
  opts: NewElementOptions,
  def: { prst: string; head?: boolean; tail?: boolean },
): string {
  const id = nextCNvPrId(slide)
  const name = `${
    def.prst.startsWith('bentConnector')
      ? 'Elbow Connector'
      : def.prst.startsWith('curvedConnector')
        ? 'Curved Connector'
        : 'Straight Connector'
  } ${id}`
  const o = opts.offset
  const stroke = opts.stroke ?? DEFAULT_LINE_STROKE
  const color = hex6(stroke.color)
  const head = def.head ? '<a:headEnd type="triangle" w="med" len="med"/>' : ''
  const tail = def.tail ? '<a:tailEnd type="triangle" w="med" len="med"/>' : ''
  return (
    `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${escapeXmlAttr(name)}">${creationIdXml()}</p:cNvPr>` +
    '<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>' +
    `<p:spPr>${generateXfrmXml({ offset: o, rot: 0, flipH: opts.flipH === true, flipV: opts.flipV === true })}` +
    `<a:prstGeom prst="${def.prst}">${buildAvLstXml(opts.adjustments)}</a:prstGeom>` +
    `<a:ln w="${lineWidthEmu(stroke.widthEmu)}" cap="flat">` +
    `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>${head}${tail}</a:ln>` +
    '</p:spPr></p:cxnSp>'
  )
}

/** Max cNvPr id used in the slide (including new elements); new elements take max+1 */
export function nextCNvPrId(slide: Slide): number {
  let max = 1
  const scan = (xml: string) => {
    // quote-agnostic: a writer that single-quotes its attributes still owns those ids
    for (const m of xml.matchAll(/<p:cNvPr\s[^>]*\bid=["'](\d+)["']/g)) {
      max = Math.max(max, Number(m[1]))
    }
  }
  scan(slide.originalXml)
  for (const el of slide.elements) scan(el.anchor.originalXml)
  return max + 1
}

export function buildSpXml(slide: Slide, opts: NewElementOptions): string {
  const id = nextCNvPrId(slide)
  const isTextbox = opts.kind === 'textbox'
  const name = isTextbox ? `TextBox ${id}` : `Shape ${id}`
  const o = opts.offset
  const xfrm = generateXfrmXml({
    offset: o,
    rot: 0,
    flipH: opts.flipH === true,
    flipV: opts.flipV === true,
  })
  // txBox="1" + prstGeom rect is PowerPoint's own text-box shape; the parser keys on txBox
  const geom = isTextbox
    ? '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    : `<a:prstGeom prst="${escapeXmlAttr(opts.kind)}">${buildAvLstXml(opts.adjustments)}</a:prstGeom>`
  const fill = opts.fillColor
    ? `<a:solidFill>${srgbClrXml(opts.fillColor)}</a:solidFill>`
    : opts.noFill
      ? '<a:noFill/>'
      : ''
  const ln = opts.stroke
    ? `<a:ln w="${lineWidthEmu(opts.stroke.widthEmu)}"><a:solidFill>${srgbClrXml(opts.stroke.color)}</a:solidFill></a:ln>`
    : ''
  const paras = (opts.paragraphs?.length ? opts.paragraphs : [{ runs: [{ text: '' }] }])
    .map((p) => generateParagraphXml(p))
    .join('')
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escapeXmlAttr(name)}">${creationIdXml()}</p:cNvPr>` +
    `<p:cNvSpPr${isTextbox ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${xfrm}${geom}${fill}${ln}</p:spPr>` +
    `<p:txBody>${buildBodyPrXml(opts.bodyPr, isTextbox)}<a:lstStyle/>${paras}</p:txBody></p:sp>`
  )
}

/** Synthesize a new element and hang it on the slide; returns the model element (immediately usable by the render layer). */
export function addElement(slide: Slide, opts: NewElementOptions): TextElement {
  const lineDef = LINE_KINDS[opts.kind]
  if (lineDef) {
    const stroke = opts.stroke ?? DEFAULT_LINE_STROKE
    const el: TextElement = {
      id: `spnew_${(insertCounter++).toString(36)}_${Date.now().toString(36)}`,
      type: 'shape',
      anchor: {
        spIndex: slide.elements.length,
        originalXml: buildCxnSpXml(slide, opts, lineDef),
        range: [0, 0],
      },
      transform: {
        offset: { ...opts.offset },
        rot: 0,
        flipH: opts.flipH === true,
        flipV: opts.flipV === true,
      },
      presetGeometry: lineDef.prst,
      ...(opts.adjustments ? { adjust: { ...opts.adjustments } } : {}),
      fill: { type: 'none' },
      stroke: {
        fill: { type: 'solid', color: stroke.color },
        width: Math.round(stroke.widthEmu),
        ...(lineDef.head ? { headEnd: { type: 'triangle' as const } } : {}),
        ...(lineDef.tail ? { tailEnd: { type: 'triangle' as const } } : {}),
      },
    }
    slide.elements.push(el)
    slide.structureDirty = true
    return el
  }
  const xml = wrapMathAnchor(buildSpXml(slide, opts))
  const autoFit = effectiveAutoFit(opts.bodyPr, opts.kind === 'textbox')
  const el: TextElement = {
    id: `spnew_${(insertCounter++).toString(36)}_${Date.now().toString(36)}`,
    type: opts.kind === 'textbox' ? 'text' : 'shape',
    anchor: { spIndex: slide.elements.length, originalXml: xml, range: [0, 0] },
    ...(xml.startsWith('<mc:') ? { mathChoice: true } : {}),
    transform: {
      offset: { ...opts.offset },
      rot: 0,
      flipH: opts.flipH === true,
      flipV: opts.flipV === true,
    },
    ...(opts.kind !== 'textbox' ? { presetGeometry: opts.kind } : {}),
    ...(opts.kind !== 'textbox' && opts.adjustments ? { adjust: { ...opts.adjustments } } : {}),
    ...(opts.fillColor
      ? { fill: { type: 'solid' as const, color: opts.fillColor } }
      : opts.noFill
        ? { fill: { type: 'none' as const } }
        : {}),
    ...(opts.stroke
      ? {
          stroke: {
            fill: { type: 'solid' as const, color: opts.stroke.color },
            width: Math.round(opts.stroke.widthEmu),
          },
        }
      : {}),
    text: {
      paragraphs: opts.paragraphs?.length ? opts.paragraphs : [{ runs: [{ text: '' }] }],
      ...(autoFit ? { autofit: autoFit } : {}),
      ...(opts.bodyPr?.wrap === 'none' ? { wrap: false } : {}),
      // the model reads like the written bodyPr, so the live render matches a reopened file
      ...(opts.bodyPr?.anchor === 'ctr' ? { anchor: 'middle' as const } : {}),
      ...(opts.bodyPr?.anchor === 'b' ? { anchor: 'bottom' as const } : {}),
    },
  }
  slide.elements.push(el)
  slide.structureDirty = true
  return el
}

// ── Table insertion (graphicFrame + a:tbl) ─────────────────────────────

/** Per-cell structural attributes for buildTableXml (merges + vertical anchor). */
export interface NewTableCellProps {
  gridSpan?: number
  rowSpan?: number
  hMerge?: boolean
  vMerge?: boolean
  anchor?: 't' | 'ctr' | 'b'
}

export interface NewTableOptions {
  rows: number
  cols: number
  offset: EmuRect
  /** explicit column widths / row heights (EMU); a length-matched list overrides the equal split */
  colWidthsEmu?: number[]
  rowHeightsEmu?: number[]
  /** row-major per-cell attributes; absent entries = plain cell */
  cellProps?: Array<Array<NewTableCellProps | undefined>>
}

/** PowerPoint's default style for new tables (Medium Style 2 - Accent 1, built-in fallback in the render layer) */
const DEFAULT_TABLE_STYLE_ID = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}'

/** Largest row/column count an inserted table may have (PowerPoint's Insert Table limit). */
export const MAX_INSERT_TABLE_DIM = 75

/** Finite integer clamp with a safe fallback (NaN/Infinity land on `fallback`). */
function clampInt(v: number, min: number, max: number, fallback = min): number {
  if (!Number.isFinite(v)) return fallback
  return Math.min(Math.max(min, Math.floor(v)), max)
}

/**
 * Build the table graphicFrame fragment (equal-width columns / equal-height rows,
 * default built-in style, empty cells). Insertion goes through appendRawElements
 * (materialize+reparse), reusing the existing table parsing/rendering pipeline.
 */
export function buildTableXml(slide: Slide, opts: NewTableOptions): string {
  const id = nextCNvPrId(slide)
  // Hostile op JSON can carry NaN/Infinity rows/cols (Math.max passes them
  // through, Array.from({length: Infinity}) throws) and Infinity spans
  // (w="Infinity" is Word-unopenable): clamp everything up front.
  const rows = clampInt(opts.rows, 1, MAX_INSERT_TABLE_DIM)
  const cols = clampInt(opts.cols, 1, MAX_INSERT_TABLE_DIM)
  // the frame ext is written through the ST_Coordinate clamp, so size the grid
  // from the same bounds (Math.max alone leaves NaN/1e+30 in w= and h=)
  const gridEmu = (v: number) => Math.max(1, Math.round(clampPosEmu(v)))
  const colW = gridEmu(Math.floor(clampPosEmu(opts.offset.cx) / cols))
  const rowH = gridEmu(Math.floor(clampPosEmu(opts.offset.cy) / rows))
  const colWs =
    opts.colWidthsEmu?.length === cols
      ? opts.colWidthsEmu.map(gridEmu)
      : Array.from({ length: cols }, () => colW)
  const rowHs =
    opts.rowHeightsEmu?.length === rows
      ? opts.rowHeightsEmu.map(gridEmu)
      : Array.from({ length: rows }, () => rowH)
  const grid = colWs.map((w) => `<a:gridCol w="${w}"/>`).join('')
  const cellXml = (r: number, c: number): string => {
    const p = opts.cellProps?.[r]?.[c]
    const attrs: string[] = []
    const gridSpan = p?.gridSpan !== undefined ? clampInt(p.gridSpan, 1, cols - c) : 1
    const rowSpan = p?.rowSpan !== undefined ? clampInt(p.rowSpan, 1, rows - r) : 1
    if (gridSpan > 1) attrs.push(`gridSpan="${gridSpan}"`)
    if (rowSpan > 1) attrs.push(`rowSpan="${rowSpan}"`)
    if (p?.hMerge) attrs.push('hMerge="1"')
    if (p?.vMerge) attrs.push('vMerge="1"')
    const tcPr = p?.anchor && p.anchor !== 't' ? `<a:tcPr anchor="${p.anchor}"/>` : '<a:tcPr/>'
    return `<a:tc${attrs.length ? ` ${attrs.join(' ')}` : ''}><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>${tcPr}</a:tc>`
  }
  const trs = rowHs
    .map(
      (h, r) =>
        `<a:tr h="${h}">${Array.from({ length: cols }, (_, c) => cellXml(r, c)).join('')}</a:tr>`,
    )
    .join('')
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}">${creationIdXml()}</p:cNvPr>` +
    '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
    `${generateXfrmXml({ offset: opts.offset, rot: 0, flipH: false, flipV: false }, 'p:xfrm')}` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
    `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${DEFAULT_TABLE_STYLE_ID}</a:tableStyleId></a:tblPr>` +
    `<a:tblGrid>${grid}</a:tblGrid>${trs}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  )
}

// ── Grid table insertion (pdf2pptx P25): explicit widths/heights/merges ──

/** One grid cell of buildTableGridXml. Covered cells (hMerge/vMerge) must still be listed. */
export interface NewTableCellSpec {
  paragraphs?: Paragraph[]
  /** columns this cell spans (a:tc gridSpan), default 1 */
  gridSpan?: number
  /** rows this cell spans (a:tc rowSpan), default 1 */
  rowSpan?: number
  /** covered by a gridSpan cell to the left */
  hMerge?: boolean
  /** covered by a rowSpan cell above */
  vMerge?: boolean
  /** solid cell shading (#RRGGBB) */
  fillColor?: string
  /** vertical content alignment (a:tcPr anchor), default top */
  anchor?: 't' | 'ctr' | 'b'
  /** cell margins (EMU); absent keeps PowerPoint defaults */
  marginsEmu?: { l: number; t: number; r: number; b: number }
}

export interface NewTableGridOptions {
  offset: EmuRect
  colWidthsEmu: number[]
  rowHeightsEmu: number[]
  /** row-major; every row lists one entry per GRID column (merged-covered cells flagged) */
  cells: NewTableCellSpec[][]
  /**
   * uniform cell borders; scope 'all' rules every edge, 'insideV' only the
   * verticals between columns (rule-separated zones), 'horizontal' only the
   * top and bottom of every row; absent = borderless
   */
  border?: { color: string; widthEmu: number; scope?: 'all' | 'insideV' | 'horizontal' }
  /** without a border, write every edge as no line: an edge left unsaid is drawn with a default rule */
  noLines?: boolean
}

function tableCellXml(
  cell: NewTableCellSpec,
  colIdx: number,
  border: NewTableGridOptions['border'],
  maxGridSpan: number,
  maxRowSpan: number,
  continuesBelow: boolean,
  noLines = false,
): string {
  const attrs: string[] = []
  // cap a span at the cells remaining right of / below it, as buildTableXml
  // does: Math.floor alone emits gridSpan="Infinity" for a hostile payload
  const gridSpan = cell.gridSpan !== undefined ? clampInt(cell.gridSpan, 1, maxGridSpan) : 1
  const rowSpan = cell.rowSpan !== undefined ? clampInt(cell.rowSpan, 1, maxRowSpan) : 1
  if (gridSpan > 1) attrs.push(`gridSpan="${gridSpan}"`)
  if (rowSpan > 1) attrs.push(`rowSpan="${rowSpan}"`)
  if (cell.hMerge) attrs.push('hMerge="1"')
  if (cell.vMerge) attrs.push('vMerge="1"')
  const tcAttrs = attrs.length ? ` ${attrs.join(' ')}` : ''

  const tcPrAttrs: string[] = []
  const m = cell.marginsEmu
  if (m) {
    tcPrAttrs.push(
      `marL="${Math.round(m.l)}"`,
      `marR="${Math.round(m.r)}"`,
      `marT="${Math.round(m.t)}"`,
      `marB="${Math.round(m.b)}"`,
    )
  }
  if (cell.anchor && cell.anchor !== 't') tcPrAttrs.push(`anchor="${cell.anchor}"`)

  // CT_TableCellProperties child order: lnL lnR lnT lnB … fill
  let lines = ''
  if (border) {
    const color = hex6(border.color)
    const w = Math.max(1, lineWidthEmu(border.widthEmu))
    const ln = (tag: string) =>
      `<a:${tag} w="${w}" cap="flat"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:${tag}>`
    if ((border.scope ?? 'all') === 'all') {
      lines = ln('lnL') + ln('lnR') + ln('lnT') + ln('lnB')
    } else if (border.scope === 'horizontal') {
      // A row-merged cell is drawn from its first cell, which keeps both rules; a covered
      // cell carries only the bottom rule, and only when the merge ends at its row.
      lines = (cell.vMerge ? '' : ln('lnT')) + (cell.vMerge && continuesBelow ? '' : ln('lnB'))
    } else if (colIdx > 0 && !cell.hMerge) {
      // insideV: only the left edge of non-first columns carries the rule
      lines = ln('lnL')
    }
  } else if (noLines) {
    lines = ['lnL', 'lnR', 'lnT', 'lnB']
      .map((tag) => `<a:${tag} w="0"><a:noFill/></a:${tag}>`)
      .join('')
  }
  const fill = cell.fillColor
    ? `<a:solidFill><a:srgbClr val="${hex6(cell.fillColor)}"/></a:solidFill>`
    : ''
  const inner = lines + fill
  const tcPr = `<a:tcPr${tcPrAttrs.length ? ` ${tcPrAttrs.join(' ')}` : ''}${inner ? `>${inner}</a:tcPr>` : '/>'}`

  const paras = (
    cell.paragraphs?.length ? cell.paragraphs : [{ runs: [{ text: '' }] } as Paragraph]
  )
    .map((p) => generateParagraphXml(p))
    .join('')
  return `<a:tc${tcAttrs}><a:txBody><a:bodyPr/><a:lstStyle/>${paras}</a:txBody>${tcPr}</a:tc>`
}

/**
 * Build a table graphicFrame with explicit column widths, row heights, merged
 * cells, per-cell shading/anchor/margins and uniform borders — what a measured
 * PDF table needs (buildTableXml only makes uniform empty grids). No
 * tableStyleId on purpose: styling is fully explicit, so the deck's theme
 * cannot repaint the imported table. Insert via appendRawElements.
 */
export function buildTableGridXml(slide: Slide, opts: NewTableGridOptions): string {
  const id = nextCNvPrId(slide)
  const cols = opts.colWidthsEmu.length
  const grid = opts.colWidthsEmu
    .map((w) => `<a:gridCol w="${Math.max(1, Math.round(clampPosEmu(w)))}"/>`)
    .join('')
  const trs = opts.cells
    .map((row, r) => {
      const h = Math.max(1, Math.round(clampPosEmu(opts.rowHeightsEmu[r] ?? 1)))
      // one <a:tc> per grid column (covered columns keep their own hMerge tc)
      const tcs = row
        .map((cell, colIdx) =>
          tableCellXml(
            cell,
            colIdx,
            opts.border,
            cols - colIdx,
            opts.cells.length - r,
            opts.cells[r + 1]?.[colIdx]?.vMerge === true,
            opts.noLines === true,
          ),
        )
        .join('')
      return `<a:tr h="${h}">${tcs}</a:tr>`
    })
    .join('')
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}">${creationIdXml()}</p:cNvPr>` +
    '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
    `${generateXfrmXml({ offset: opts.offset, rot: 0, flipH: false, flipV: false }, 'p:xfrm')}` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
    `<a:tbl><a:tblPr/><a:tblGrid>${grid}</a:tblGrid>${trs}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  )
}

// ── Picture insertion (media part surgery) ─────────────────────────────

const IMAGE_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
}

export function isSupportedImageExt(ext: string): boolean {
  return Object.hasOwn(IMAGE_MIME, ext.toLowerCase())
}

const IMAGE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'

export interface NewPictureOptions {
  /** Image bytes */
  bytes: Uint8Array
  /** Lowercase extension (png/jpg/…) */
  ext: string
  offset: EmuRect
  /** cNvPr name (default Picture N; hand-drawn ink is marked with the aislides-ink prefix) */
  name?: string
  /** cNvPr descr: editor-specific payload (e.g. ink vector points), recoverable on reopen */
  descr?: string
  /** Preset geometry the picture is cropped to (default rect), with its adjust values */
  geometry?: { prst: string; adjustments?: Record<string, number> }
}

/**
 * Insert a picture: media bytes into the package + [Content_Types] Default +
 * slide rels registration + synthesized <p:pic> fragment hung on slide.elements.
 * The dataUrl is generated on demand by the caller (media resolver).
 */
/**
 * Land an image into the package: media part + Content_Types Default + slide rels.
 * Returns the new relationship id and media path (shared by picture insertion /
 * shape picture fill).
 */
function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.byteLength !== b.byteLength) return false
  for (let i = 0; i < a.byteLength; i++) if (a[i] !== b[i]) return false
  return true
}

export function addImageMediaAndRel(
  opened: OpenedPptx,
  slide: Slide,
  bytes: Uint8Array,
  extRaw: string,
): { rid: string; mediaPath: string } | null {
  const { archive } = opened
  const ext = extRaw.toLowerCase()
  if (!isSupportedImageExt(ext)) return null
  const mime = IMAGE_MIME[ext]!

  // 1) media part: identical bytes already in the package (a logo on every
  // slide, a converter re-embedding one scan twice) share the part; otherwise
  // number = current max + 1
  let maxNum = 0
  let mediaPath: string | undefined
  for (const [path, existing] of archive.entries) {
    const m = /^ppt\/media\/image(\d+)\./.exec(path)
    if (!m) continue
    maxNum = Math.max(maxNum, Number(m[1]))
    if (mediaPath === undefined && path.endsWith(`.${ext}`) && sameBytes(existing, bytes)) {
      mediaPath = path
    }
  }
  if (mediaPath === undefined) {
    mediaPath = `ppt/media/image${maxNum + 1}.${ext}`
    archive.entries.set(mediaPath, bytes)
  }

  // 2) [Content_Types] Default (added the first time this extension appears)
  const ctPath = '[Content_Types].xml'
  const ct = archive.readText(ctPath)
  if (ct && !hasDefaultFor(ct, ext)) {
    const dflt = `<Default Extension="${ext}" ContentType="${mime}"/>`
    archive.entries.set(
      ctPath,
      Buffer.from(
        ct.replace('</Types>', () => `${dflt}</Types>`),
        'utf8',
      ),
    )
  }

  // 3) slide rels: new rId (the rels file may not exist)
  const relsPath = relsPathFor(slide.path)
  const rels =
    archive.readText(relsPath) ??
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  const maxRid = maxRelationshipIdNumber(rels)
  const rid = `rId${maxRid + 1}`
  const relXml = `<Relationship Id="${rid}" Type="${IMAGE_REL_TYPE}" Target="../media/${mediaPath.slice('ppt/media/'.length)}"/>`
  archive.entries.set(
    relsPath,
    Buffer.from(
      rels.replace('</Relationships>', () => `${relXml}</Relationships>`),
      'utf8',
    ),
  )
  return { rid, mediaPath }
}

export const HDPHOTO_REL_TYPE = 'http://schemas.microsoft.com/office/2007/relationships/hdphoto'

/** A new relationship from the slide to a media part already in the package */
export function addSlideMediaRel(
  opened: OpenedPptx,
  slide: Slide,
  mediaPath: string,
  type: string = IMAGE_REL_TYPE,
): string {
  const { archive } = opened
  const relsPath = relsPathFor(slide.path)
  const rels =
    archive.readText(relsPath) ??
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  const rid = `rId${maxRelationshipIdNumber(rels) + 1}`
  const relXml = `<Relationship Id="${rid}" Type="${type}" Target="../media/${mediaPath.slice('ppt/media/'.length)}"/>`
  archive.entries.set(
    relsPath,
    Buffer.from(
      rels.replace('</Relationships>', () => `${relXml}</Relationships>`),
      'utf8',
    ),
  )
  return rid
}

export function addPicture(
  opened: OpenedPptx,
  slide: Slide,
  opts: NewPictureOptions,
): PictureElement | null {
  const added = addImageMediaAndRel(opened, slide, opts.bytes, opts.ext)
  if (!added) return null
  const { rid, mediaPath } = added

  // 4) <p:pic> fragment
  const id = nextCNvPrId(slide)
  const name = opts.name ?? `Picture ${id}`
  const descrAttr = opts.descr ? ` descr="${escapeXmlAttr(opts.descr)}"` : ''
  const xml =
    `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${escapeXmlAttr(name)}"${descrAttr}>${creationIdXml()}</p:cNvPr>` +
    '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
    `<p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr>${generateXfrmXml({ offset: opts.offset, rot: 0, flipH: false, flipV: false })}` +
    `<a:prstGeom prst="${escapeXmlAttr(opts.geometry?.prst ?? 'rect')}">${buildAvLstXml(opts.geometry?.adjustments)}</a:prstGeom></p:spPr></p:pic>`

  const el: PictureElement = {
    id: `picnew_${(insertCounter++).toString(36)}_${Date.now().toString(36)}`,
    type: 'picture',
    anchor: { spIndex: slide.elements.length, originalXml: xml, range: [0, 0] },
    transform: { offset: { ...opts.offset }, rot: 0, flipH: false, flipV: false },
    name,
    ...(opts.descr ? { descr: opts.descr } : {}),
    mediaRef: mediaPath,
    ...(opts.geometry && opts.geometry.prst !== 'rect'
      ? {
          presetGeometry: opts.geometry.prst,
          ...(opts.geometry.adjustments ? { adjust: { ...opts.geometry.adjustments } } : {}),
        }
      : {}),
  }
  slide.elements.push(el)
  slide.structureDirty = true
  return el
}

/**
 * Delete by element id and collect relationships/resources no longer used by any
 * retained package part. The OpenedPptx context is required because media may be
 * shared by other objects or slides.
 */
export function deleteElement(opened: OpenedPptx, slide: Slide, elementId: string): boolean {
  const idx = slide.elements.findIndex((e) => e.id === elementId)
  if (idx < 0) return false
  const removedXml = slide.elements[idx]!.anchor.originalXml
  slide.elements.splice(idx, 1)
  slide.structureDirty = true
  cleanupDeletedElementResources(opened, slide, removedXml)
  // Animations targeting the removed shape (or its group children) would
  // otherwise keep dangling <p:spTgt spid> refs
  pruneTimingForSpids(slide, cNvPrIdsInXml(removedXml))
  return true
}

// ── Grouping (p:grpSp) ──────────────────────────────────────────────────────

/**
 * Compute the bounding box of a set of elements (slide coordinates, EMU).
 * Ignores rotation: uses the axis-aligned bounding box of each element's offset
 * rect.
 */
export function calcBoundingBox(elements: SlideElement[]): EmuRect {
  let minX = Infinity,
    minY = Infinity,
    maxX = -Infinity,
    maxY = -Infinity
  for (const el of elements) {
    const o = el.transform.offset
    minX = Math.min(minX, o.x)
    minY = Math.min(minY, o.y)
    maxX = Math.max(maxX, o.x + o.cx)
    maxY = Math.max(maxY, o.y + o.cy)
  }
  return { x: minX, y: minY, cx: maxX - minX, cy: maxY - minY }
}

/**
 * Build the <p:grpSp> XML fragment.
 *
 * OOXML conventions (ECMA 376 §19.3.1.22):
 *  - grpSpPr/xfrm describes the group's position and size on the slide (<a:off>/<a:ext>)
 *  - grpSpPr/xfrm/chOff + chExt define the child coordinate system's origin and size
 *  - This implementation sets chOff == bbox.xy and chExt == bbox.cxcy, i.e. the child
 *    coordinate system is 1:1 with the slide's → child elements can reuse their
 *    original slide coordinates inside the group with no transform
 *  - childrenXml: concatenation of each child's raw XML fragment (passthrough
 *    children keep their original bytes)
 */
export function buildGrpSpXml(slide: Slide, bbox: EmuRect, childrenXml: string): string {
  const id = nextCNvPrId(slide)
  const name = `Group ${id}`
  const { x, y, cx, cy } = bbox
  const grpXfrm =
    `<a:xfrm>` +
    `<a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/>` +
    `<a:chOff x="${x}" y="${y}"/><a:chExt cx="${cx}" cy="${cy}"/>` +
    `</a:xfrm>`
  return (
    `<p:grpSp>` +
    `<p:nvGrpSpPr><p:cNvPr id="${id}" name="${escapeXmlAttr(name)}">${creationIdXml()}</p:cNvPr>` +
    `<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr>${grpXfrm}</p:grpSpPr>` +
    childrenXml +
    `</p:grpSp>`
  )
}
