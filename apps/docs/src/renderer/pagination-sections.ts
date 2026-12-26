// Section geometry: page box, margins, columns, doc-grid pitch and the
// per-block column / width / vertical-alignment specs derived from sections.
import { CHAR_GRIDS, charPitchPt, gridRightIndentPt, LINE_GRIDS } from './char-grid'
import type { SectionInfo, SectionSettings, TextFlowDirection } from '@genoffice/docx-engine'

import { mirrorShiftPx } from './page-margins'
import { hfHasVariant, hfVariantReservedPx, type HfVariant } from './pagination-hf'
import { columnTableShape, measureTableGrid } from './pagination-column-table'
import { columnLineSplits } from './pagination-slices'
import type {
  BlockBox,
  ColumnBlockPlacement,
  PageSlice,
  SectionGeom,
  SectionHfHeights,
  ColumnCutShape,
  ColumnTurnShape,
  ColumnSplitShape,
} from './pagination-types'

const twipsToPx = (twips: number) => (twips / 1440) * 96

/** Physical section page box shared by editor and pagination preview. */
export function sectionPageBox(set: SectionSettings): {
  width: number
  height: number
  contentWidth: number
  headerDist: number
  footerDist: number
} {
  return {
    width: twipsToPx(set.pageWidth),
    height: twipsToPx(set.pageHeight),
    contentWidth: twipsToPx(set.pageWidth - set.marginLeft - set.marginRight),
    headerDist: twipsToPx(set.headerDist ?? 720),
    footerDist: twipsToPx(set.footerDist ?? 720),
  }
}

/** Shared canvas paper: the widest section's page (px); narrower pages are centered on it. */
export function paperWidthPx(sections: SectionInfo[], fallback?: SectionSettings): number {
  const widths = sections.map((s) => twipsToPx(s.settings.pageWidth))
  if (fallback) widths.push(twipsToPx(fallback.pageWidth))
  return widths.length > 0 ? Math.max(...widths) : 0
}

/** Left edge of a section's page on the shared paper (px); Word centers pages of differing widths. */
export function pageLeftPx(set: SectionSettings, paperW: number): number {
  return Math.max(0, (paperW - twipsToPx(set.pageWidth)) / 2)
}

/** Body top = max(marginTop, headerDist + header height); a fixed (negative pgMar) margin ignores the header */
export function effectiveTopPx(set: SectionSettings, headerPx: number): number {
  if (set.marginTopFixed) return twipsToPx(set.marginTop)
  const dist = twipsToPx(set.headerDist ?? 720)
  return Math.max(twipsToPx(set.marginTop), headerPx > 0 ? dist + headerPx : 0)
}

/**
 * Canvas content-area top (px). The shared canvas paper takes the first
 * section's margins, so every flow measurement (canvas gaps, preview slices,
 * TOC page numbers) must be relative to its effective top margin, not the body
 * sectPr's; measuring against the last section shifted every virtual coordinate
 * by the difference and the preview cut each page that many px early.
 */
export function canvasContentTopPx(
  sections: SectionInfo[],
  section: SectionSettings,
  headerPx: number,
): number {
  return effectiveTopPx(sections[0]?.settings ?? section, headerPx)
}

/** Body bottom margin = max(marginBottom, footerDist + footer height) */
export function effectiveBottomPx(set: SectionSettings, footerPx: number): number {
  if (set.marginBottomFixed) return twipsToPx(set.marginBottom)
  const dist = twipsToPx(set.footerDist ?? 720)
  return Math.max(twipsToPx(set.marginBottom), footerPx > 0 ? dist + footerPx : 0)
}

/** Where the body of a page ends, from the paper's bottom edge: its bottom margin,
 *  or the top of a floating footer picture that stands above it */
export function bodyBottomPx(
  set: SectionSettings,
  hf: { footerPx: number; footerRisePx?: number },
): number {
  return Math.max(effectiveBottomPx(set, hf.footerPx), hf.footerRisePx ?? 0)
}

/** Single-section slicing geometry of the first-page / even-page variants: the
 *  page renders the variant's strips (pageHfOf), so its capacity must follow
 *  their push-down. An even capacity equal to the default one is omitted. */
export function singleVariantGeomOf(
  set: SectionSettings,
  hf: SectionHfHeights,
): Pick<
  SectionGeom,
  | 'firstContentHeight'
  | 'evenContentHeight'
  | 'marginBottomPx'
  | 'firstMarginBottomPx'
  | 'evenMarginBottomPx'
> {
  const bottom = (variant: HfVariant) => bodyBottomPx(set, hfVariantReservedPx(hf, variant))
  const capacity = (variant: HfVariant) =>
    twipsToPx(set.pageHeight) -
    effectiveTopPx(set, hfVariantReservedPx(hf, variant).headerPx) -
    bottom(variant)
  const base = capacity('default')
  const even = hfHasVariant(hf, 'even') ? capacity('even') : undefined
  return {
    marginBottomPx: bottom('default'),
    ...(hfHasVariant(hf, 'first')
      ? { firstContentHeight: capacity('first'), firstMarginBottomPx: bottom('first') }
      : {}),
    ...(even !== undefined && Math.abs(even - base) > 0.01
      ? { evenContentHeight: even, evenMarginBottomPx: bottom('even') }
      : {}),
  }
}

/** Typed line-grid pitch (pt) of one section (w:docGrid lines/linesAndChars/snapToChars), else null */
export function sectionGridPitchPt(s: SectionInfo): number | null {
  const g = s.settings.docGrid
  if (!g || !LINE_GRIDS.includes(g.type) || !g.linePitch) return null
  return g.linePitch / 20
}

/**
 * Uniform typed line grid (w:docGrid type lines/linesAndChars): the pitch in
 * points when EVERY section declares the same typed pitch, else null. Mixed
 * docs deliver per-section pitches through sectionGridPitchSpecs instead.
 * The value feeds .doc-page { --doc-grid-pitch } which line-height round(up)
 * expressions consume.
 */
export function docGridPitchPt(sections: SectionInfo[]): number | null {
  if (sections.length === 0) return null
  let pitch: number | null = null
  for (const s of sections) {
    const p = sectionGridPitchPt(s)
    if (p === null) return null
    if (pitch === null) pitch = p
    else if (pitch !== p) return null
  }
  return pitch
}

/**
 * Character-grid letter-spacing delta (pt) of one section. Word probes
 * (2026-09-02 and 2026-10-22, MS Mincho/Times New Roman/Arial, 10.5/12pt):
 * with w:docGrid type="linesAndChars" and w:charSpace=N, every character in
 * the section advances by its natural width + N/4096 pt, positive or negative.
 * Under settings.xml <w:balanceSingleByteDoubleByteWidth/> single-byte
 * characters (Latin, digits, spaces, halfwidth kana, any font or size) get
 * half of it (N/8192) while full-width ones keep N/4096
 * (singleByteCharSpacePt). Types lines/default ignore charSpace; snapToChars
 * snaps to cells instead (sectionCharCellPt). Table cells and
 * snapToGrid=0 paragraphs are spaced too; headers and footers are not.
 */
export function sectionCharSpacePt(s: SectionInfo): number {
  const g = s.settings.docGrid
  if (!g || g.type !== 'linesAndChars' || !g.charSpace) return 0
  return g.charSpace / 4096
}

/**
 * Character-cell pitch (pt) of a snapToChars section, else 0. Word probe
 * 2026-10-22 (MS Mincho 10.5pt, Arial 12pt, charSpace -820, cells of 11.8pt):
 * a full-width character takes whole cells and sits centred in them; Latin
 * text keeps its natural advances. `basePt` is the default paragraph style's
 * size (gridBaseSizePt).
 */
export function sectionCharCellPt(s: SectionInfo, basePt: number): number {
  const g = s.settings.docGrid
  if (g?.type !== 'snapToChars') return 0
  return Math.max(1, charPitchPt(basePt, g.charSpace))
}

/** the cell pitch every section snaps to, else null (per block through sectionCharCellSpecs) */
export function docCharCellPt(sections: SectionInfo[], basePt: number): number | null {
  if (sections.length === 0) return null
  const v = sectionCharCellPt(sections[0], basePt)
  for (const s of sections) if (sectionCharCellPt(s, basePt) !== v) return null
  return v !== 0 ? v : null
}

/** per-block cell pitch for documents whose sections disagree on it */
export function sectionCharCellSpecs(
  blocks: BlockBox[],
  sections: SectionInfo[],
  basePt: number,
): ColumnBlockPlacement[] {
  const cells = sections.map((s) => sectionCharCellPt(s, basePt))
  if (!cells.some((c) => c !== 0) || cells.every((c) => c === cells[0])) return []
  const specs: ColumnBlockPlacement[] = []
  for (const b of blocks) {
    if (!b.el) continue
    const c = cells[Math.max(0, Math.min(b.section ?? 0, cells.length - 1))] ?? 0
    if (c !== 0) specs.push({ el: b.el, dx: 0, dy: 0, charCellPt: c })
  }
  return specs
}

/**
 * Right indent (pt) the section's character grid adds to paragraphs with
 * w:adjustRightInd on, else 0. Only `legacy` documents (compatibilityMode
 * below 15) adjust; unequal columns were not probed and stay as they are.
 */
export function sectionRightIndentPt(s: SectionInfo, basePt: number, legacy: boolean): number {
  const g = s.settings.docGrid
  if (!legacy || !g || !CHAR_GRIDS.includes(g.type)) return 0
  const col = sectionColGeom(s)
  if (!col.equalWidth) return 0
  return gridRightIndentPt((col.colWidthPx * 72) / 96, charPitchPt(basePt, g.charSpace))
}

/** the adjustment every section shares, else null (per block through sectionRightIndentSpecs) */
export function docRightIndentPt(
  sections: SectionInfo[],
  basePt: number,
  legacy: boolean,
): number | null {
  if (sections.length === 0) return null
  const v = sectionRightIndentPt(sections[0], basePt, legacy)
  for (const s of sections) if (sectionRightIndentPt(s, basePt, legacy) !== v) return null
  return v !== 0 ? v : null
}

/** per-block adjustment for documents whose sections disagree on it */
export function sectionRightIndentSpecs(
  blocks: BlockBox[],
  sections: SectionInfo[],
  basePt: number,
  legacy: boolean,
): ColumnBlockPlacement[] {
  const adjusts = sections.map((s) => sectionRightIndentPt(s, basePt, legacy))
  if (!adjusts.some((a) => a !== 0) || adjusts.every((a) => a === adjusts[0])) return []
  const specs: ColumnBlockPlacement[] = []
  for (const b of blocks) {
    if (!b.el) continue
    const a = adjusts[Math.max(0, Math.min(b.section ?? 0, adjusts.length - 1))] ?? 0
    if (a !== 0) specs.push({ el: b.el, dx: 0, dy: 0, rightIndentPt: a })
  }
  return specs
}

/** letter-spacing of single-byte characters for a full-width delta of `pt` */
export function singleByteCharSpacePt(pt: number, balanced: boolean): number {
  return balanced ? pt / 2 : pt
}

/**
 * Uniform character-grid delta (pt) when every section declares the same
 * nonzero value, else null. Feeds .doc-page { --doc-char-space }; mixed docs
 * deliver per-section values through sectionCharSpaceSpecs instead.
 */
export function docCharSpacePt(sections: SectionInfo[]): number | null {
  if (sections.length === 0) return null
  const v = sectionCharSpacePt(sections[0])
  for (const s of sections) if (sectionCharSpacePt(s) !== v) return null
  return v !== 0 ? v : null
}

/** Nothing Word produces is narrower than this; smaller "columns" are the
 *  degenerate state of corrupt cols metadata, not a layout (genoffice#1952). */
const MIN_USABLE_COL_PX = 36

/** Narrowest wrap width a block takes from its landing column. PDF-converter
 *  output keeps formula numbers in a gutter-sized column; a paragraph the
 *  engine lands there (its measured top fell into that slot) would wrap one
 *  glyph per line and grow tall enough to stay there, so it wraps at the
 *  region's widest column instead (genoffice#1970). */
const MIN_BLOCK_WRAP_PX = 72

/** Column count of a section (w:cols w:num; covers equal and explicit-width columns).
 *  A count that would divide the content width below `MIN_USABLE_COL_PX` per
 *  column (or past Word's 45-column ceiling) is corrupt metadata: rendering it
 *  collapses every column to one-or-two characters beside a blank page (the
 *  catastrophic shape reported in genoffice#1952) — one-column flow is the fallback. */
export function sectionColumns(s: SectionInfo): number {
  const num = Math.max(1, s.settings.columns ?? 1)
  if (num === 1) return 1
  const set = s.settings
  const contentW = twipsToPx(set.pageWidth - set.marginLeft - set.marginRight)
  const gapPx = twipsToPx(set.colSpace ?? 720)
  const even = (contentW - gapPx * (num - 1)) / num
  if (num > 45 || even < MIN_USABLE_COL_PX) return 1
  return num
}

/** Section column geometry (px). Equal-width columns divide evenly per w:cols
 *  w:space (default 720 twips); w:equalWidth="0" reads the explicit w:col
 *  width/space list (falling back to even division when the list is absent). */
export function sectionColGeom(s: SectionInfo): {
  cols: number
  /** first column's width — the uniform width when equalWidth */
  colWidthPx: number
  gapPx: number
  equalWidth: boolean
  /** per-column widths (length cols) */
  widths: number[]
  /** gap after column k (length cols-1) */
  gaps: number[]
} {
  const set = s.settings
  const contentW = twipsToPx(set.pageWidth - set.marginLeft - set.marginRight)
  const cols = sectionColumns(s)
  const gapPx = twipsToPx(set.colSpace ?? 720)
  const even = cols > 1 ? (contentW - gapPx * (cols - 1)) / cols : contentW
  let equalWidth = true
  let widths = Array.from({ length: cols }, () => even)
  let gaps = Array.from({ length: Math.max(cols - 1, 0) }, () => gapPx)
  const fileCols = (attr: 'w' | 'space'): number[] => {
    const colsXml = /<w:cols\b[^>]*>([\s\S]*?)<\/w:cols>/.exec(s.sectPrXml ?? '')?.[1] ?? ''
    return Array.from(colsXml.matchAll(/<w:col\b([^>]*w:w="[\d.]+"[^>]*)>/g), (m) =>
      Math.round(parseFloat(new RegExp(`w:${attr}="([\\d.]+)"`).exec(m[1])?.[1] ?? '0')),
    )
  }
  const own = set.colWidths
  const ownSpaces = set.colSpaces
  const sameAsFile = (): boolean =>
    fileCols('w').length === cols &&
    fileCols('w').every((w, i) => w === own![i]) &&
    (ownSpaces === undefined ||
      fileCols('space')
        .slice(0, -1)
        .every((sp, i) => sp === ownSpaces[i]))
  if (cols > 1 && set.colEqualWidth === true) {
    // equal columns asked for in this session: the file's width list no longer applies
  } else if (
    cols > 1 &&
    set.colEqualWidth === false &&
    own?.length === cols &&
    own.every((w) => twipsToPx(w) >= MIN_USABLE_COL_PX) &&
    !sameAsFile()
  ) {
    // widths set in this session, not yet in the file's sectPr
    equalWidth = false
    widths = own.map(twipsToPx)
    gaps = gaps.map((gap, i) => (ownSpaces?.[i] !== undefined ? twipsToPx(ownSpaces[i]) : gap))
  } else if (cols > 1 && /<w:cols[^>]*w:equalWidth="0"/.test(s.sectPrXml ?? '')) {
    const colsXml = /<w:cols\b[^>]*>([\s\S]*?)<\/w:cols>/.exec(s.sectPrXml ?? '')?.[1] ?? ''
    const list = Array.from(colsXml.matchAll(/<w:col\b([^>]*)\/?>/g), (m) => ({
      w: twipsToPx(parseFloat(/w:w="([\d.]+)"/.exec(m[1])?.[1] ?? '0')),
      space: twipsToPx(parseFloat(/w:space="([\d.]+)"/.exec(m[1])?.[1] ?? '0')),
    }))
    // a list entry below the usable floor (CNKI/PDF-converter output sometimes
    // carries one) must not drag the real columns down with it
    if (list.length === cols && list.every((c) => c.w >= MIN_USABLE_COL_PX)) {
      equalWidth = false
      widths = list.map((c) => c.w)
      gaps = list.slice(0, -1).map((c) => c.space)
    }
  }
  return { cols, gapPx, colWidthPx: widths[0] ?? contentW, equalWidth, widths, gaps }
}

/** RTL section (sectPr w:bidi): columns fill right-to-left (visual order only; engine indices stay logical) */
export function sectionBidi(s: SectionInfo): boolean {
  const xml = s.sectPrXml ?? ''
  if (/<w:bidi\b[^>]*w:val="(?:0|false|off)"/i.test(xml)) return false
  return /<w:bidi(?:\s*\/>|\s*>[\s\S]*?<\/w:bidi\s*>|\s+w:val="(?:1|true|on)"[^>]*\/?>)/i.test(xml)
}

/**
 * How the canvas paints a document's columns:
 *  - 'mixed': some section has more than one column - per-block column-layout
 *    decorations paint the engine's regions, page by page
 *  - 'none': no multi-column sections.
 * Equal columns shared by every section are painted the same way as any other
 * column layout. They used to be one CSS multicol box over the whole document;
 * the browser knows no pages there, so it balanced the whole text into long
 * columns, each page gap sat inside one of them and bled over its neighbour,
 * and lines ran on past the page bottom.
 */
export function canvasColumnMode(sections: SectionInfo[]): 'none' | 'mixed' {
  return sections.some((s) => sectionColumns(s) > 1) ? 'mixed' : 'none'
}

/**
 * The columns Read Mode shows a document in: one equal-width column layout
 * shared by every section flows through the reading page as a whole (one CSS
 * multicol box: there are no pages to turn at in Read Mode). Null when the
 * document reads as one flow: no columns, columns of different widths,
 * sections that disagree, columns that turn inside a page (a continuous or
 * next-column section start) or fill right to left.
 */
export function readModeColumnFlow(
  sections: SectionInfo[],
): { cols: number; colWidthPx: number; gapPx: number } | null {
  if (sections.length === 0 || sections.some(sectionBidi)) return null
  if (
    sections.some((s, i) => i > 0 && (s.startType === 'nextColumn' || s.startType === 'continuous'))
  )
    return null
  const g0 = sectionColGeom(sections[0])
  if (g0.cols <= 1 || !g0.equalWidth) return null
  const shared = sections.every((s) => {
    const g = sectionColGeom(s)
    return (
      g.cols === g0.cols &&
      g.equalWidth &&
      Math.abs(g.colWidthPx - g0.colWidthPx) < 0.5 &&
      Math.abs(g.gapPx - g0.gapPx) < 0.5
    )
  })
  return shared ? { cols: g0.cols, colWidthPx: g0.colWidthPx, gapPx: g0.gapPx } : null
}

/**
 * Mixed-column canvas placements: for every block on a regioned page, the
 * column width plus a per-column constant translate mapping its stacked
 * single-flow position into the column slot. dy = region top − the column
 * start's offset from the page start (negative for later columns/regions:
 * they pull up over the vacated stacked space). Blocks are placed by their
 * top. A paragraph cut at a line boundary between columns of different widths
 * (w:equalWidth="0") takes the wider width plus a split shape that rewraps
 * the head or the tail at the narrower one (columnLineSplits); any other
 * block whose lines run on into narrower columns takes the narrowest of them
 * (a narrow-wrapped head beats a tail clipped by its column).
 * A paragraph whose lines run on into the next equal-width columns of the same
 * region takes a cut shape instead (columnCutShape): the painter shows it as
 * one multicol box, head lines at the column bottom, tail lines at the next
 * column tops. `anchorOf` resolves where each tail starts in the DOM (call it
 * in the unsplit measuring state); without it the shape carries no anchors.
 * A table whose rows run on into further columns takes a table shape
 * (columnTableShape); `tableGapPx` is the height of the in-table page gap that
 * opens a page, when there is one. Floated/eless blocks are skipped.
 */
export function columnLayoutSpecs(
  blocks: BlockBox[],
  slices: PageSlice[],
  sections: SectionInfo[],
  anchorOf?: (el: HTMLElement, offsetPx: number) => { node: Node; charOffset: number } | null,
  tableGapPx?: (page: number) => number | undefined,
): ColumnBlockPlacement[] {
  const specs: ColumnBlockPlacement[] = []
  if (blocks.length === 0) return specs
  const splitOf = new Map<number, ColumnSplitShape & { widthPx: number }>()
  const colWidthsOf = (si: number) => {
    const sec = sections[Math.max(0, Math.min(si, sections.length - 1))]
    if (!sec) return undefined
    const geom = sectionColGeom(sec)
    return geom.cols > 1 ? geom.widths : undefined
  }
  for (const sp of columnLineSplits(blocks, slices, colWidthsOf)) {
    const b = blocks[sp.bi]
    if (!b.el) continue
    const cs = getComputedStyle(b.el)
    const padTop = (parseFloat(cs.paddingTop) || 0) + (parseFloat(cs.borderTopWidth) || 0)
    const headNarrow = sp.headWidthPx < sp.tailWidthPx
    // no table (the probe failed): the current text bottom bounds the float and
    // the edge sits a hair past the midpoint cut, inside the cut line's box
    const tailBottom = sp.tailBottom ?? b.height - (b.spaceAfterPx ?? 0) - (b.footnoteExtraPx ?? 0)
    const edge = sp.shapeY ?? (headNarrow ? sp.cutY - 1 : sp.cutY + 1)
    const rtl = cs.direction === 'rtl'
    splitOf.set(sp.bi, {
      widthPx: Math.max(sp.headWidthPx, sp.tailWidthPx),
      floatPx: Math.abs(sp.headWidthPx - sp.tailWidthPx),
      heightPx: Math.max((headNarrow ? edge : tailBottom) - padTop, 0),
      insetPx: headNarrow ? 0 : Math.max(edge - padTop, 0),
      ...(rtl ? { rtl } : {}),
    })
  }
  type Col = {
    start: number
    end: number
    section: number
    widthPx: number | undefined
    widestPx: number
    dx: number
    dy: number
    natural: boolean
    /** owning page and region (column runs a cut may cross) */
    page: number
    region: number
    /** columns filling right to left: no cut or turn shape */
    rtl?: boolean
    /** place in the region, region top, repeated header rows above the column's text */
    index: number
    topPx: number
    headerPx: number
  }
  const cols: Col[] = []
  slices.forEach((slice, page) => {
    if (!slice.regions) {
      cols.push({
        start: slice.start,
        end: slice.end,
        section: -1,
        widthPx: undefined,
        widestPx: 0,
        dx: 0,
        dy: 0,
        natural: true,
        page,
        region: -1,
        index: 0,
        topPx: 0,
        headerPx: 0,
      })
      return
    }
    slice.regions.forEach((region, ri) => {
      const sec = sections[Math.max(0, Math.min(region.section, sections.length - 1))]
      if (!sec) return
      const geom = sectionColGeom(sec)
      const rtl = geom.cols > 1 && sectionBidi(sec)
      // left edge of each column (LTR): cumulative widths + gaps
      const xs: number[] = []
      let x = 0
      for (let c = 0; c < geom.cols; c++) {
        xs.push(x)
        x += geom.widths[c] + (geom.gaps[c] ?? 0)
      }
      const totalW = x
      const widestPx = Math.max(...geom.widths)
      for (let c = 0; c < region.columns.length; c++) {
        const col = region.columns[c]
        const w = geom.widths[Math.min(c, geom.widths.length - 1)]
        const dx = geom.cols > 1 ? (rtl ? totalW - (xs[c] ?? 0) - w : (xs[c] ?? 0)) : 0
        // header rows a table repeats above the column's text; the ones above the
        // page's first column are in the flow, below the page gap
        const headerPx = col.repeatHeader?.height ?? 0
        const dy =
          region.top + headerPx - (slice.repeatHeader?.height ?? 0) - (col.start - slice.start)
        const widthPx = geom.cols > 1 ? w : undefined
        cols.push({
          start: col.start,
          end: col.end,
          section: region.section,
          widthPx,
          widestPx,
          dx,
          dy,
          // untouched single-column region at its natural place: no decorations
          natural: widthPx === undefined && Math.abs(dx) < 0.01 && Math.abs(dy) < 0.01,
          page,
          region: ri,
          ...(rtl ? { rtl } : {}),
          index: c,
          topPx: region.top,
          headerPx,
        })
      }
    })
  })
  const pages = slices.map((s, p) => {
    const headerPx = s.repeatHeader?.height ?? 0
    const usedPx = s.end - s.start + headerPx
    return {
      start: s.start,
      usedPx,
      physPx: s.regions ? (s.physHeight ?? usedPx) : usedPx,
      headerPx,
      gapPx: tableGapPx?.(p),
    }
  })
  let bi = 0
  cols.forEach((col, k) => {
    const at = `${col.region}.${col.index}`
    while (bi < blocks.length && blocks[bi].top < col.end - 0.5) {
      const b = blocks[bi]
      const split = splitOf.get(bi)
      bi++
      if (col.natural || !b.el || b.floated) continue
      if (b.top < col.start - 0.5) continue
      let widthPx = col.widthPx
      if (split && widthPx !== undefined) {
        const { widthPx: w, ...shape } = split
        // the tail belongs in the next column: on the same page as a cut, on
        // the next page as a turn. Without either the tail stays under the
        // head and runs off its column
        const cut = col.rtl ? undefined : columnCutShape(b, cols, k, anchorOf, w)
        const turn =
          cut || col.rtl
            ? undefined
            : columnTurnShape(
                b,
                cols,
                k,
                nextFlowBlock(blocks, bi, slices[col.page + 1]),
                anchorOf,
                w,
              )
        specs.push({
          el: b.el,
          widthPx: blockColumnWidth(b.el, w),
          // a cut whose head is the narrower part starts left of its column
          // (the float fills the difference); a turned paragraph's box sits
          // in the tail's column
          dx: turn
            ? cols[k + 1].dx
            : col.dx - (cut?.narrow?.side === 'head' ? cut.narrow.widthPx : 0),
          dy: col.dy,
          at,
          split: shape,
          ...(cut ? { cut } : {}),
          ...(turn ? { turn } : {}),
        })
        continue
      }
      const el = b.el
      const table =
        el.tagName === 'TABLE' && b.tableRows
          ? columnTableShape(b, cols, k, pages, () => measureTableGrid(el, blockScale(el)))
          : null
      if (table) {
        specs.push({
          el,
          ...(widthPx !== undefined ? { widthPx: blockColumnWidth(el, widthPx) } : {}),
          dx: table.dx + tableLeftPx(el, col.widthPx ?? 0),
          dy: table.dy,
          at,
          table: table.shape,
        })
        continue
      }
      if (widthPx !== undefined && isGutter(b.el, widthPx, col.widestPx)) widthPx = col.widestPx
      else if (widthPx !== undefined) {
        const bottom = b.top + b.height - (b.footnoteExtraPx ?? 0) - (b.spaceAfterPx ?? 0)
        for (let j = k + 1; j < cols.length && cols[j].start < bottom - 0.5; j++) {
          const next = cols[j]
          if (next.section !== col.section || next.widthPx === undefined) break
          widthPx = Math.min(widthPx, next.widthPx)
        }
      }
      const cut =
        widthPx !== undefined && widthPx === col.widthPx
          ? columnCutShape(b, cols, k, anchorOf)
          : undefined
      const turn =
        !cut && widthPx !== undefined && widthPx === col.widthPx
          ? columnTurnShape(b, cols, k, nextFlowBlock(blocks, bi, slices[col.page + 1]), anchorOf)
          : undefined
      specs.push({
        el: b.el,
        ...(widthPx !== undefined ? { widthPx: blockColumnWidth(b.el, widthPx) } : {}),
        // a turned paragraph's box sits in the tail's column, lifted with the head's
        dx: turn ? cols[k + 1].dx : col.dx,
        dy: col.dy,
        at,
        ...(cut ? { cut } : {}),
        ...(turn ? { turn } : {}),
      })
    }
  })
  return specs
}

export interface WidthPassState {
  sig: string
  runs: number
  /** widths applied by the last two passes, by block */
  last: Map<HTMLElement, number>
  prev: Map<HTMLElement, number>
  /** blocks caught ping-ponging between columns: pinned to the narrower width */
  forced: Map<HTMLElement, number>
  /** what decided each block's line breaks in the last pass, and in the one before it */
  wraps: Map<HTMLElement, string>
  prevWraps: Map<HTMLElement, string>
  /** the split shapes the last pass applied, by block */
  splits: Map<HTMLElement, ColumnSplitShape>
  /** paragraphs caught flipping between two split shapes: held at the one
   *  that narrows more of their lines, for as long as the engine asks for
   *  one of the two */
  forcedSplit: Map<HTMLElement, { shape: ColumnSplitShape; between: string[] }>
  /** the furthest place down the block list a pass has moved its first width
   *  to (-1: none yet): the blocks above it have settled */
  frontier: number
  /** the last pass moved that place further down: it settled more of the
   *  document, and its re-pass is not one of the bounded runs */
  advanced: boolean
  /** that place has moved down at least once: the document is settling */
  moved: boolean
  /** passes in a row whose first moved width sat at that same place */
  stalls: number
  /** the first block the last pass moved (null: none) */
  lead: HTMLElement | null
}

/** passes a settling document may spend on the block it has reached */
const MAX_FRONTIER_STALLS = 3

export const newWidthPassState = (): WidthPassState => ({
  sig: '',
  runs: 0,
  last: new Map(),
  prev: new Map(),
  forced: new Map(),
  wraps: new Map(),
  prevWraps: new Map(),
  splits: new Map(),
  forcedSplit: new Map(),
  frontier: -1,
  advanced: false,
  moved: false,
  stalls: 0,
  lead: null,
})

/** a document edit: the pins and the cycle history belong to the old flow */
export function resetWidthPassHistory(state: WidthPassState): void {
  state.runs = 0
  state.last = new Map()
  state.prev = new Map()
  state.forced.clear()
  state.wraps = new Map()
  state.prevWraps = new Map()
  state.splits = new Map()
  state.forcedSplit.clear()
  state.frontier = -1
  state.advanced = false
  state.moved = false
  state.stalls = 0
  state.lead = null
}

/**
 * Follow-up pass gate for wrap widths that depend on where a block lands
 * (w:equalWidth="0" columns): a block's width is that of the column its
 * measured height puts it in, so a pass whose widths differ from the previous
 * pass's changed the line breaks and asks for one more measurement. A block
 * straddling the column boundary may have no fixed point (wide in the first
 * column it is short enough to start in the second, narrow there it is tall
 * enough to start in the first — Word rewraps it mid-paragraph, which one DOM
 * width cannot); once such a block is back at its width of the pass before
 * last, it is pinned to its narrower width, which wraps complete inside
 * either column instead of being clipped by the narrow one. Only the first
 * block a pass moves can be caught this way, and only when it was the first
 * one the pass before moved too: the blocks below it change widths because
 * it moved them, and a pass apart they look the same as a block flipping
 * (the split shapes below are caught by the same rule). A paragraph cut between
 * two columns can flip the same way between two split shapes (cut after n
 * lines its tail leaves a widow and the cut moves up a line; cut there, the
 * tail is long enough again): it is held at the shape that narrows more of
 * its lines, the one whose every line fits the column it lands in. Pins apply
 * to `specs` in place and hold until the caller resets the history (a
 * document edit).
 * Bounded to maxRuns consecutive re-passes, not counting the passes that
 * settle the document further down: a block measured at its landing column's
 * width moves the blocks after it, so the widths settle a column or two per
 * pass, and the first width a pass moves sits further down the block list
 * each time (state.frontier; state.advanced tells the caller; holding a
 * flipping paragraph counts the same). A long
 * document takes as many passes as it has seams to settle, and stopping
 * short leaves the rest of it wrapped for columns it is not in.
 */
export function widthPassGate(
  state: WidthPassState,
  specs: ColumnBlockPlacement[],
  maxRuns = 6,
): boolean {
  const pin = () => {
    for (const s of specs) {
      const f = state.forced.get(s.el)
      if (f !== undefined && !s.split && s.widthPx !== undefined && s.widthPx > f) s.widthPx = f
      const held = state.forcedSplit.get(s.el)
      if (!held || !s.split) continue
      // held between the two shapes it flipped between only: once the flow
      // above has moved the paragraph and it is cut somewhere else, it is free
      if (held.between.includes(splitKey(s.split))) s.split = { ...held.shape }
      else state.forcedSplit.delete(s.el)
    }
  }
  const splitKey = (sp: ColumnSplitShape) =>
    `${Math.round(sp.floatPx)}|${Math.round(sp.heightPx)}/${Math.round(sp.insetPx)}${sp.rtl ? 'r' : ''}`
  const wrapOf = (s: ColumnBlockPlacement) =>
    `${Math.round(s.widthPx ?? -1)}${s.split ? `|${Math.round(s.split.heightPx)}/${Math.round(s.split.insetPx)}` : ''}`
  const snapshot = () => new Map(specs.map((s) => [s.el, Math.round(s.widthPx ?? -1)]))
  const sigOf = (m: Map<HTMLElement, number>) => [...m.values()].join(',')
  // a split's float geometry changes line breaks like a width does
  const splitSig = () =>
    specs.some((s) => s.split)
      ? `|${specs.map((s) => (s.split ? `${Math.round(s.split.heightPx)}/${Math.round(s.split.insetPx)}` : '')).join(',')}`
      : ''
  pin()
  // the first block whose wrap (its width, or the float shape of its split)
  // this pass moved: the blocks above it have settled, the ones below it move
  // because it does
  const firstMoved = () => specs.findIndex((s) => state.wraps.get(s.el) !== wrapOf(s))
  // that block, when it was the first one the last pass moved as well: only
  // then is a wrap back at the pass before last its own doing. A block the
  // blocks above moved a pass ago looks the same from here
  const leadIdx = state.wraps.size > 0 ? firstMoved() : -1
  const flipper = leadIdx >= 0 && specs[leadIdx].el === state.lead ? specs[leadIdx] : undefined
  // a split shape back at what the pass before last applied, after the last
  // pass changed it: the paragraph has no shape that reproduces itself
  let newlyHeld = false
  for (const s of specs) {
    if (s !== flipper) continue
    if (!s.split || state.forcedSplit.has(s.el)) continue
    const last = state.splits.get(s.el)
    const now = wrapOf(s)
    if (!last || !sameSplitColumns(last, s.split)) continue
    if (now === state.wraps.get(s.el) || now !== state.prevWraps.get(s.el)) continue
    const shape = narrowerSplit(last, s.split)
    state.forcedSplit.set(s.el, { shape, between: [splitKey(last), splitKey(s.split)] })
    s.split = { ...shape }
    newlyHeld = true
  }
  let cur = snapshot()
  let sig = sigOf(cur)
  state.advanced = false
  if (`${sig}${splitSig()}` === state.sig) {
    state.runs = 0
    state.frontier = -1
    state.moved = false
    state.stalls = 0
    state.lead = null
    return false
  }
  // that block back at its width of the pass before last, whole both times:
  // it is the one ping-ponging. The blocks below it are not pinned with it:
  // they follow wherever it ends up
  const lead = newlyHeld ? undefined : flipper
  if (lead && !lead.split) {
    const now = cur.get(lead.el)
    const before = state.last.get(lead.el)
    const whole = (wrap: string | undefined) => wrap !== undefined && !wrap.includes('|')
    if (
      now !== undefined &&
      before !== undefined &&
      before > 0 &&
      now > 0 &&
      before !== now &&
      state.prev.get(lead.el) === now &&
      whole(state.wraps.get(lead.el)) &&
      whole(state.prevWraps.get(lead.el))
    ) {
      state.forced.set(lead.el, Math.min(now, before))
      pin()
      cur = snapshot()
      sig = sigOf(cur)
    }
  }
  // where the settling has reached; the first comparison only marks where it starts
  const wraps = new Map(specs.map((s) => [s.el, wrapOf(s)]))
  const first = firstMoved()
  if (state.wraps.size > 0 && first > state.frontier) {
    state.advanced = state.frontier >= 0
    if (state.advanced) state.moved = true
    state.frontier = first
    state.stalls = 0
  } else if (state.moved && first === state.frontier && state.stalls < MAX_FRONTIER_STALLS) {
    // the block the settling has reached may need a pass or two of its own
    // (whole in one column, then cut, then cut a line further)
    state.stalls++
    state.advanced = true
  }
  // a paragraph just held is a loop taken out: its re-pass is not one of the
  // runs either (each paragraph is held once)
  if (newlyHeld) state.advanced = true
  state.lead = first >= 0 ? specs[first].el : null
  state.prevWraps = state.wraps
  state.wraps = wraps
  state.splits = new Map(specs.flatMap((s) => (s.split ? [[s.el, s.split] as const] : [])))
  state.prev = state.last
  state.last = cur
  state.sig = `${sig}${splitSig()}`
  if (state.advanced) return true
  if (state.runs >= maxRuns) return false
  state.runs++
  return true
}

/** two split shapes of one paragraph between the same pair of columns */
function sameSplitColumns(a: ColumnSplitShape, b: ColumnSplitShape): boolean {
  return (
    Math.abs(a.floatPx - b.floatPx) < 0.5 &&
    !!a.rtl === !!b.rtl &&
    a.insetPx > 0.5 === b.insetPx > 0.5
  )
}

/** of two split shapes, the one that narrows more lines: a narrow tail that
 *  starts higher, or a narrow head that reaches lower. A line narrowed for a
 *  column it does not land in still fits there; a wide one in the narrow
 *  column would run over its neighbour */
function narrowerSplit(a: ColumnSplitShape, b: ColumnSplitShape): ColumnSplitShape {
  if (a.insetPx > 0.5) return a.insetPx <= b.insetPx ? a : b
  return a.heightPx >= b.heightPx ? a : b
}

/** what decides a block's line breaks among the widths a pass applies, by block */
export function wrapKeys(
  widthSpecs: ColumnBlockPlacement[],
  charSpecs: ColumnBlockPlacement[],
): Map<HTMLElement, string> {
  const keys = new Map<HTMLElement, string>()
  const add = (el: HTMLElement, key: string) => keys.set(el, `${keys.get(el) ?? ''};${key}`)
  for (const s of widthSpecs)
    add(
      s.el,
      s.sectionPageStart
        ? 'clear'
        : `${Math.round(s.widthPx ?? -1)}:${Math.round(s.contentWPx ?? -1)}${s.split ? `|${Math.round(s.split.heightPx)}/${Math.round(s.split.insetPx)}` : ''}`,
    )
  for (const s of charSpecs)
    add(
      s.el,
      `c${s.charSpacePt ?? ''}/${s.charSpaceSbPt ?? ''}/${s.charCellPt ?? ''}/${s.rightIndentPt ?? ''}`,
    )
  return keys
}

/** the blocks that wrap at other widths than the pass before gave them, or lost theirs */
export function changedWrapBlocks(
  before: ReadonlyMap<HTMLElement, string>,
  now: ReadonlyMap<HTMLElement, string>,
): HTMLElement[] {
  const changed: HTMLElement[] = []
  for (const [el, key] of now) if (before.get(el) !== key) changed.push(el)
  for (const el of before.keys()) if (!now.has(el) && el.isConnected) changed.push(el)
  return changed
}

/** screen px per CSS px where the block sits (the canvas zoom) */
function blockScale(el: HTMLElement): number {
  const root = el.parentElement ?? el
  return root.offsetWidth > 0 ? root.getBoundingClientRect().width / root.offsetWidth || 1 : 1
}

/** how far a table starts from the left edge of a column `colW` wide: its own
 *  indent, or its place when it is centered in the column */
function tableLeftPx(el: HTMLElement, colW: number): number {
  const root = el.parentElement
  if (!root) return 0
  const scale = blockScale(el)
  const box = el.getBoundingClientRect()
  if (el.style.marginLeft.includes('--doc-content-w')) return (colW - box.width / scale) / 2
  // the translate the last pass gave it is no part of its place
  const { transform } = getComputedStyle(el)
  const shift = transform && transform !== 'none' ? new DOMMatrixReadOnly(transform).m41 : 0
  const inset = parseFloat(getComputedStyle(root).paddingLeft) || 0
  return (box.left - root.getBoundingClientRect().left) / scale - shift - inset
}

const isTableBlock = (el: HTMLElement) =>
  el.tagName === 'TABLE' || el.getAttribute('data-doc-protected') === 'table'

/** column width minus the block's own horizontal margins (w:ind) and, for
 *  content-box blocks, padding/borders: the CSS width is the box, so a block
 *  sized to the full column overflows its window by its indent and the
 *  preview clips the last glyphs of every line */
/** Columns a cut may run through: same page, same region, a real column width
 *  (a turn: the next page's first column of the same section). */
interface CutCol {
  start: number
  end: number
  section: number
  widthPx: number | undefined
  dx: number
  dy: number
  page: number
  region: number
}

/**
 * Cut shape of a paragraph whose lines run past its column's end into the next
 * columns of the same region (the engine cut it at those column starts), or
 * undefined: the block ends in its column, its tail turns a page (no paint
 * realization: the multicol fragments cannot jump back to the left column of
 * the next page), or it is not a plain left-to-right paragraph (a shaded or
 * bordered box would paint across the whole multicol width).
 */
function columnCutShape(
  b: BlockBox,
  cols: CutCol[],
  k: number,
  anchorOf?: (el: HTMLElement, offsetPx: number) => { node: Node; charOffset: number } | null,
  /** the block wraps between two columns of different widths (it is measured
   *  at this, the wider one): one cut, into the next column */
  splitWidthPx?: number,
): ColumnCutShape | undefined {
  const el = b.el
  const col = cols[k]
  if (!el || col.widthPx === undefined) return undefined
  const bottom = b.top + b.height - (b.footnoteExtraPx ?? 0) - (b.spaceAfterPx ?? 0)
  if (bottom <= col.end + 0.5) return undefined
  const cuts: number[] = []
  let last = k
  for (let j = k + 1; j < cols.length && cols[j].start < bottom - 0.5; j++) {
    const next = cols[j]
    if (next.page !== col.page || next.region !== col.region || next.widthPx === undefined)
      return undefined
    if (splitWidthPx === undefined ? next.widthPx !== col.widthPx : j > k + 1) return undefined
    cuts.push(next.start)
    last = j
  }
  // the tail runs past the region's last column (page turn): not realizable
  if (cuts.length === 0 || bottom > cols[last].end + 0.5) return undefined
  // the fragments are as wide as the wider column: a narrower head sits at
  // their right end, so the box starts that much left of the head's column
  const tailWidthPx = cols[k + 1].widthPx ?? col.widthPx
  const narrowPx = splitWidthPx === undefined ? 0 : Math.abs(tailWidthPx - col.widthPx)
  const headNarrow = narrowPx > 0.5 && col.widthPx < tailWidthPx
  const pitch = cols[k + 1].dx - col.dx + (headNarrow ? narrowPx : 0)
  if (splitWidthPx === undefined)
    for (let j = k + 1; j <= last; j++)
      if (Math.abs(cols[j].dx - cols[j - 1].dx - pitch) > 0.5) return undefined
  const box = plainParagraphBox(b, splitWidthPx ?? col.widthPx)
  if (!box) return undefined
  const { padTop, lineWidthPx, heightPx } = box
  const elTop = b.top + (b.spaceBeforePx ?? 0)
  if (pitch <= lineWidthPx) return undefined
  // each fragment starts at the box's content top; the line after a cut
  // belongs at its column's start (same page: page-gap offsets cancel out)
  const contentTop = elTop + padTop + col.dy
  const offsetsPx = cuts.map((y) => y - elTop)
  const liftsPx = cuts.map((y, i) => y + cols[k + 1 + i].dy - contentTop)
  const anchors = anchorOf ? offsetsPx.map((off) => anchorOf(el, off)) : undefined
  const headPx = offsetsPx[0] - padTop
  if (narrowPx > 0.5 && (headPx <= 1 || heightPx - headPx <= 1)) return undefined
  return {
    count: cuts.length + 1,
    lineWidthPx,
    gapPx: pitch - lineWidthPx,
    heightPx,
    offsetsPx,
    liftsPx,
    ...(anchors ? { anchors } : {}),
    ...(narrowPx > 0.5
      ? {
          narrow: {
            side: headNarrow ? ('head' as const) : ('tail' as const),
            widthPx: narrowPx,
            heightPx: headNarrow ? headPx : heightPx - headPx,
          },
        }
      : {}),
  }
}

/**
 * Computed style of a block the mixed-column painter can show cut at a seam
 * or page turn (a plain left-to-right paragraph), or undefined: a heading or
 * list item, a node view's own DOM (contenteditable=false), a shaded or
 * bordered box (it would paint across the widened multicol/turn box) or an
 * RTL paragraph. The engine reads the same answer (markSeamCutBlocks), so a
 * block the painter cannot cut is never cut by the engine either.
 */
function seamCutStyle(el: HTMLElement): CSSStyleDeclaration | undefined {
  if (el.tagName !== 'P' || el.getAttribute('contenteditable') === 'false') return undefined
  const cs = getComputedStyle(el)
  const px = (v: string) => parseFloat(v) || 0
  const painted =
    (cs.backgroundColor !== '' && !/^(transparent|rgba\(0, 0, 0, 0\))$/.test(cs.backgroundColor)) ||
    (cs.backgroundImage !== '' && cs.backgroundImage !== 'none') ||
    px(cs.borderTopWidth) +
      px(cs.borderBottomWidth) +
      px(cs.borderLeftWidth) +
      px(cs.borderRightWidth) >
      0
  return cs.direction === 'rtl' || painted ? undefined : cs
}

/**
 * Flags the blocks the mixed-column painter has no cut shape for
 * (BlockBox.noSeamCut, by seamCutStyle): the engine moves those whole at a seamCuts section's
 * column seams and page turns instead of reserving a tail the painter would
 * leave in the head column. Synthetic blocks (no element) keep the cut.
 */
export function markSeamCutBlocks(blocks: BlockBox[]): void {
  for (const b of blocks) {
    if (!b.el || b.floated) continue
    if (seamCutStyle(b.el)) delete b.noSeamCut
    else b.noSeamCut = true
  }
}

/**
 * Box facts of a plain left-to-right paragraph a cut or turn shape can paint,
 * or undefined (see seamCutStyle).
 */
function plainParagraphBox(
  b: BlockBox,
  colWidthPx: number,
): { cs: CSSStyleDeclaration; padTop: number; lineWidthPx: number; heightPx: number } | undefined {
  const el = b.el
  const cs = el && seamCutStyle(el)
  if (!el || !cs) return undefined
  const px = (v: string) => parseFloat(v) || 0
  const padTop = px(cs.paddingTop) + px(cs.borderTopWidth)
  const padV = padTop + px(cs.paddingBottom) + px(cs.borderBottomWidth)
  const padH =
    px(cs.paddingLeft) + px(cs.paddingRight) + px(cs.borderLeftWidth) + px(cs.borderRightWidth)
  const borderBox = cs.boxSizing === 'border-box'
  const lineWidthPx = blockColumnWidth(el, colWidthPx) - (borderBox ? padH : 0)
  const heightPx =
    (b.domHeight ??
      b.height - (b.spaceBeforePx ?? 0) - (b.spaceAfterPx ?? 0) - (b.footnoteExtraPx ?? 0)) - padV
  if (lineWidthPx <= 0 || heightPx <= 0) return undefined
  return { cs, padTop, lineWidthPx, heightPx }
}

/** the first in-flow block after blocks[from - 1], when it starts on `page`
 *  (null: none follows; undefined: it starts on a later page, past a page gap) */
function nextFlowBlock(
  blocks: BlockBox[],
  from: number,
  page: PageSlice | undefined,
): BlockBox | null | undefined {
  for (let i = from; i < blocks.length; i++) {
    const nb = blocks[i]
    if (!nb.el || nb.floated) continue
    return page && nb.top < page.end - 0.5 ? nb : undefined
  }
  return null
}

/**
 * Turn shape of a paragraph whose head ends its page's last column and whose
 * tail opens the first column of the next page (the engine cut it at that
 * page turn), or undefined: the paragraph does not turn there, its tail runs
 * past that column or into another section's geometry, the next block starts
 * past another page turn (its page gap's margin would collapse with the
 * returned lift), or it is not a plain left-to-right paragraph.
 * `next` is the block after it (null: none).
 */
function columnTurnShape(
  b: BlockBox,
  cols: CutCol[],
  k: number,
  next: BlockBox | null | undefined,
  anchorOf?: (el: HTMLElement, offsetPx: number) => { node: Node; charOffset: number } | null,
  /** the block wraps between two columns of different widths (it is measured
   *  at this, the wider one) */
  splitWidthPx?: number,
): ColumnTurnShape | undefined {
  const el = b.el
  const col = cols[k]
  const tail = cols[k + 1]
  if (!el || !tail || col.widthPx === undefined || next === undefined) return undefined
  const bottom = b.top + b.height - (b.footnoteExtraPx ?? 0) - (b.spaceAfterPx ?? 0)
  if (bottom <= col.end + 0.5 || bottom > tail.end + 0.5) return undefined
  // the next page's first column, of the same section (same column geometry),
  // at the page's own top
  if (
    tail.page !== col.page + 1 ||
    tail.region !== 0 ||
    tail.section !== col.section ||
    tail.widthPx === undefined ||
    (splitWidthPx === undefined && tail.widthPx !== col.widthPx) ||
    Math.abs(tail.dy) > 0.5
  )
    return undefined
  const shiftPx = col.dx - tail.dx
  const liftPx = -col.dy
  const box = plainParagraphBox(b, splitWidthPx ?? col.widthPx)
  // the tail's lines keep their own column's width inside the wider box
  const tailLinePx = box ? box.lineWidthPx - Math.max(col.widthPx - tail.widthPx, 0) : 0
  if (!box || shiftPx <= tailLinePx || liftPx <= 0.5) return undefined
  const { cs, padTop, heightPx } = box
  const offsetPx = tail.start - (b.top + (b.spaceBeforePx ?? 0))
  const headPx = offsetPx - padTop
  const tailPx = heightPx - headPx
  if (headPx <= 1 || tailPx <= 1) return undefined
  // collapsing margins: the measured gap to the next block was the larger of
  // the two; a negative margin-bottom adds to the next block's margin-top
  const mb = parseFloat(cs.marginBottom) || 0
  const mt = next?.el ? parseFloat(getComputedStyle(next.el).marginTop) || 0 : 0
  if (mb < 0 || mt < 0) return undefined
  const anchor = anchorOf ? anchorOf(el, offsetPx) : undefined
  // different widths: the element reaches from the tail column's left to the
  // head column's right, and the tail float leaves the tail its own width
  const delta = splitWidthPx === undefined ? 0 : col.widthPx - tail.widthPx
  if (shiftPx + delta < -0.5) return undefined
  return {
    shiftPx,
    headPx,
    tailPx,
    liftPx,
    marginBottomPx: (next ? Math.max(mb - mt, 0) : mb) - liftPx,
    offsetPx,
    ...(anchor !== undefined ? { anchor } : {}),
    ...(Math.abs(delta) > 0.5
      ? { spanPx: shiftPx + Math.min(delta, 0), tailFloatPx: Math.max(shiftPx + delta, 0) }
      : {}),
  }
}

function blockColumnWidth(el: HTMLElement, colW: number): number {
  return Math.max(0, colW - blockInlineExtraPx(el))
}

/** landing column too narrow to hold the block's text while the region has a real column */
function isGutter(el: HTMLElement, colW: number, widestPx: number): boolean {
  return blockColumnWidth(el, colW) < MIN_BLOCK_WRAP_PX && widestPx > colW
}

/** horizontal margins/padding/borders the block loses from its column width (0 for tables and fixed-width blocks) */
export function blockInlineExtraPx(el: HTMLElement): number {
  if (isTableBlock(el) || el.style.width) return 0
  const cs = getComputedStyle(el)
  let extra = (parseFloat(cs.marginLeft) || 0) + (parseFloat(cs.marginRight) || 0)
  if (cs.boxSizing !== 'border-box') {
    extra +=
      (parseFloat(cs.paddingLeft) || 0) +
      (parseFloat(cs.paddingRight) || 0) +
      (parseFloat(cs.borderLeftWidth) || 0) +
      (parseFloat(cs.borderRightWidth) || 0)
  }
  return extra
}

/**
 * Per-block wrap widths and horizontal placement for documents whose sections
 * disagree on content width or side margins, e.g. a landscape section in a
 * portrait document, or a full-bleed cover section (w:pgMar left="0") ahead of
 * body sections with real margins. The canvas lays the whole flow on one page
 * width and pads it by the FIRST section's margins (--page-pad), so a section
 * that disagrees needs both its own wrap width and an x offset back onto its
 * own left margin — otherwise every later page keeps the cover's margin-less
 * text column. Every block gets an explicit width (not just the differing
 * sections'): preview clones render into per-section wrap widths, so any
 * container-relative block would reflow there. Tables keep their inline min()
 * width and get the section geometry via --doc-content-w / --doc-margin-* instead.
 * Pages narrower than the shared paper (the widest section) are centered on it
 * like Word: their blocks carry that page offset as pageDx.
 */
export function sectionWidthSpecs(
  blocks: BlockBox[],
  sections: SectionInfo[],
  geoms: SectionGeom[],
  paperW = paperWidthPx(sections),
): ColumnBlockPlacement[] {
  const canvasW = geoms[0]?.contentWidth
  // the canvas pads by sections[0] (App.tsx's canvasSection): placement offsets
  // are relative to that inset, and the first section sits on it unshifted
  const canvasInsetLeftPx = sections[0]?.settings ? twipsToPx(sections[0].settings.marginLeft) : 0
  const differsAt = (i: number): boolean => {
    const g = geoms[i]
    const set = sections[i]?.settings
    if (!g || !set) return false
    const widthDiffers =
      g.contentWidth !== undefined && Math.abs(g.contentWidth - (canvasW ?? 0)) > 0.5
    const insetDiffers = Math.abs(twipsToPx(set.marginLeft) - canvasInsetLeftPx) > 0.5
    return widthDiffers || insetDiffers || pageLeftPx(set, paperW) > 0.5
  }
  if (canvasW === undefined || !geoms.some((_, i) => differsAt(i))) return []
  const specs: ColumnBlockPlacement[] = []
  for (const b of blocks) {
    if (!b.el || b.floated) continue
    const si = Math.max(0, Math.min(b.section ?? 0, geoms.length - 1))
    const w = geoms[si]?.contentWidth
    if (w === undefined) continue
    const set = sections[si]?.settings
    const spec: ColumnBlockPlacement = {
      el: b.el,
      // shift the block from the canvas' (first section's) text column onto its
      // own section's left margin; dx composes with column/vAlign translates
      dx: (set ? twipsToPx(set.marginLeft) : 0) - canvasInsetLeftPx,
      dy: 0,
      pageDx: set ? pageLeftPx(set, paperW) : 0,
      contentWPx: w,
      marginLeftPx: set ? twipsToPx(set.marginLeft) : 0,
      marginRightPx: set ? twipsToPx(set.marginRight) : 0,
    }
    // blocks with an own inline width (tables, textboxes) size themselves;
    // paragraphs get the section width minus their indent margins
    if (!isTableBlock(b.el) && !b.el.style.width) {
      const cs = getComputedStyle(b.el)
      spec.widthPx = w - (parseFloat(cs.marginLeft) || 0) - (parseFloat(cs.marginRight) || 0)
    }
    specs.push(spec)
  }
  return specs
}

/**
 * Per-block top margin for documents whose sections disagree on w:pgMar top:
 * page-relative anchor offsets subtract their own section's top margin
 * (--doc-margin-top) to land in content coordinates, and the single .doc-page
 * injection only knows the canvas section's. Uniform docs get no specs.
 */
export function sectionTopMarginSpecs(
  blocks: BlockBox[],
  sections: SectionInfo[],
): ColumnBlockPlacement[] {
  const tops = sections.map((s) => (s.settings ? twipsToPx(s.settings.marginTop) : undefined))
  const known = tops.filter((t): t is number => t !== undefined)
  if (known.length === 0 || known.every((t) => Math.abs(t - known[0]) < 0.5)) return []
  const specs: ColumnBlockPlacement[] = []
  for (const b of blocks) {
    if (!b.el) continue
    const si = Math.max(0, Math.min(b.section ?? 0, tops.length - 1))
    const t = tops[si]
    if (t !== undefined) specs.push({ el: b.el, dx: 0, dy: 0, marginTopPx: t })
  }
  return specs
}

/**
 * Blocks that open a new page by instruction: the first block of every section
 * that starts one (nextPage/evenPage/oddPage) and the block after an explicit
 * page break (a trailing w:br page or the block's own pageBreakBefore / leading
 * w:br). A w:tblpPr table floated at the bottom of the closing page is a CSS
 * float whose box reaches past the break in the DOM: a table opening the next
 * section was pushed below it and the band charged to the new page; a heading
 * after a break-only paragraph sat inside the band and the page turn, clamped
 * below the float, left it on the closing page above the table (prod holdout
 * 040). Word never carries a float across a page, so the opener clears it (the
 * cleared position is the page boundary).
 */
export function sectionPageStartSpecs(
  blocks: BlockBox[],
  sections: SectionInfo[],
): ColumnBlockPlacement[] {
  const openers = new Set<HTMLElement>()
  for (let i = 1; i < sections.length; i++) {
    const s = sections[i]
    if (s.startType === 'continuous' || s.startType === 'nextColumn') continue
    const first = blocks.find((b) => b.docxIndex === s.firstBlockIndex && b.el)
    if (first?.el) openers.add(first.el)
  }
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i]
    if (!b.el || b.floated) continue
    const prev = i > 0 ? blocks[i - 1] : undefined
    if (b.breakBefore || prev?.breakAfter) openers.add(b.el)
  }
  return [...openers].map((el) => ({ el, dx: 0, dy: 0, sectionPageStart: true }))
}

/** edge-triggered: the pass whose wrap widths or section-start clears differ
 *  from the last pass's follows up once with them in the DOM */
export function wrapWidthSig(specs: ColumnBlockPlacement[]): string {
  return specs
    .map((s) =>
      s.sectionPageStart
        ? `clear:${s.el.dataset.idx ?? '?'}`
        : `${Math.round(s.widthPx ?? -1)}:${Math.round(s.contentWPx ?? -1)}`,
    )
    .join(',')
}

/**
 * Per-block docGrid pitch for documents whose sections disagree on the typed
 * line grid (mixed pitches, or typed + untyped): each block carries its own
 * section's pitch through the layout decoration channel. Uniform docs get no
 * specs (the single .doc-page injection stays). Blocks of untyped sections opt
 * out like snapToGrid=0 (via the channel's own doc-grid-nosnap class, keeping
 * auto line multiples alive); blocks carrying their own doc-nosnap keep their
 * inline opt-out untouched (the classes are distinct, so the skip is stable
 * across remeasure passes).
 */
export function sectionGridPitchSpecs(
  blocks: BlockBox[],
  sections: SectionInfo[],
): ColumnBlockPlacement[] {
  const pitches = sections.map(sectionGridPitchPt)
  const typed = pitches.filter((p): p is number => p != null)
  if (
    typed.length === 0 ||
    (typed.length === pitches.length && typed.every((p) => p === typed[0]))
  ) {
    return []
  }
  const specs: ColumnBlockPlacement[] = []
  for (const b of blocks) {
    if (!b.el || b.el.classList.contains('doc-nosnap')) continue
    const si = Math.max(0, Math.min(b.section ?? 0, pitches.length - 1))
    specs.push({ el: b.el, dx: 0, dy: 0, gridPitchPt: pitches[si] ?? 0 })
  }
  return specs
}

/**
 * Per-block character-grid letter-spacing for documents whose sections
 * disagree on the docGrid charSpace delta (e.g. prod-sas 043: section 1 typed
 * lines only, section 2 linesAndChars charSpace=-820). Uniform docs get no
 * specs (the single .doc-page --doc-char-space injection stays). Blocks of
 * sections without an effective charSpace simply carry no spec: with no
 * uniform injection present there is nothing to override.
 */
export function sectionCharSpaceSpecs(
  blocks: BlockBox[],
  sections: SectionInfo[],
  balanced = false,
): ColumnBlockPlacement[] {
  const deltas = sections.map(sectionCharSpacePt)
  if (!deltas.some((d) => d !== 0) || deltas.every((d) => d === deltas[0])) return []
  const specs: ColumnBlockPlacement[] = []
  for (const b of blocks) {
    if (!b.el) continue
    const si = Math.max(0, Math.min(b.section ?? 0, deltas.length - 1))
    const d = deltas[si] ?? 0
    if (d !== 0)
      specs.push({
        el: b.el,
        dx: 0,
        dy: 0,
        charSpacePt: d,
        ...(balanced ? { charSpaceSbPt: singleByteCharSpacePt(d, true) } : {}),
      })
  }
  return specs
}

/**
 * sectPr w:vAlign (center/bottom) page shifts: blocks of a vertically aligned
 * page translate down into the page's free space — purely visual, through the
 * same decoration channel as column placement (the page band already spans the
 * full page height, so shifted blocks stay inside their page). 'both'
 * (justified) keeps top alignment, as does a page where a block crosses either
 * boundary (shifting one half of a split block would tear it) and multi-column
 * pages.
 */
export function vAlignShiftSpecs(
  blocks: BlockBox[],
  slices: PageSlice[],
  sections: SectionInfo[],
  geoms: SectionGeom[],
): ColumnBlockPlacement[] {
  const specs: ColumnBlockPlacement[] = []
  if (!sections.some((s) => s.settings.vAlign === 'center' || s.settings.vAlign === 'bottom'))
    return specs
  for (const slice of slices) {
    const va = sections[slice.section]?.settings.vAlign
    if (va !== 'center' && va !== 'bottom') continue
    // vertical-text pages: contentHeight is the sideways fill, not free vertical space
    if (slice.regions || geoms[slice.section]?.vertical) continue
    const colH = geoms[slice.section]?.contentHeight ?? 0
    const free = colH - (slice.end - slice.start)
    if (free < 1) continue
    const dy = va === 'center' ? free / 2 : free
    const page: ColumnBlockPlacement[] = []
    let whole = true
    for (const b of blocks) {
      if (b.top + b.height <= slice.start + 0.5) continue
      if (b.top >= slice.end - 0.5) break
      if (b.top < slice.start - 0.5 || b.top + b.height > slice.end + 2) {
        whole = false
        break
      }
      if (!b.el || b.floated) continue
      page.push({ el: b.el, dx: 0, dy })
    }
    if (whole) specs.push(...page)
  }
  return specs
}

/**
 * w:mirrorMargins: the canvas pads every page by the first section's odd-page
 * margins, so the blocks of even-numbered pages (displayed numbers, `nums`)
 * translate by outside − inside onto the swapped text column. Same visual
 * channel and block granularity as the column layout: a block is placed by
 * the page holding its top, page-relative anchors undo the shift.
 */
export function mirrorMarginSpecs(
  blocks: BlockBox[],
  slices: PageSlice[],
  sections: SectionInfo[],
  fallback: SectionSettings | undefined,
  nums: number[],
): ColumnBlockPlacement[] {
  const specs: ColumnBlockPlacement[] = []
  let bi = 0
  slices.forEach((slice, i) => {
    const set = sections[Math.min(slice.section, sections.length - 1)]?.settings ?? fallback
    const dx = set ? mirrorShiftPx(set, nums[i] ?? i + 1, true) : 0
    while (bi < blocks.length && blocks[bi].top < slice.end - 0.5) {
      const b = blocks[bi++]
      if (Math.abs(dx) < 0.01 || !b.el || b.floated || b.top < slice.start - 0.5) continue
      specs.push({ el: b.el, dx, dy: 0 })
    }
  })
  return specs
}

function sideIndentsPx(el: HTMLElement): { left: number; right: number } {
  const cs = getComputedStyle(el)
  const px = (v: string) => parseFloat(v) || 0
  return {
    left: px(cs.marginLeft) + px(cs.paddingLeft),
    right: px(cs.marginRight) + px(cs.paddingRight),
  }
}

/**
 * w:mirrorIndents: the left and right indents are inside and outside, so a
 * paragraph on an even-numbered page trades them. Both keep their size, which
 * leaves the line width alone: the block translates by right − left. Placed by
 * the page holding its top, like mirrorMarginSpecs.
 */
export function mirrorIndentSpecs(
  blocks: BlockBox[],
  slices: PageSlice[],
  nums: number[],
  indentsOf: (el: HTMLElement) => { left: number; right: number } = sideIndentsPx,
): ColumnBlockPlacement[] {
  const specs: ColumnBlockPlacement[] = []
  let bi = 0
  slices.forEach((slice, i) => {
    const even = (nums[i] ?? i + 1) % 2 === 0
    while (bi < blocks.length && blocks[bi].top < slice.end - 0.5) {
      const b = blocks[bi++]
      if (!even || !b.el || b.floated || b.top < slice.start - 0.5) continue
      if (!b.el.classList.contains('doc-mirror-ind')) continue
      const { left, right } = indentsOf(b.el)
      if (Math.abs(right - left) >= 0.01)
        specs.push({ el: b.el, dx: right - left, dy: 0, mirrorDx: right - left })
    }
  })
  return specs
}

/** sectPr w:textDirection modes the renderer lays out sideways (lrTbV and unknown values stay horizontal) */
export function sectionVertical(set: SectionSettings | undefined): TextFlowDirection | undefined {
  const d = set?.textDirection
  return d === 'tbRl' || d === 'tbRlV' || d === 'btLr' ? d : undefined
}

/**
 * Where a block of a vertical-text page paints: `off` is its flow offset from
 * the page start (negative for a paragraph continued from the previous page),
 * `extentPx` its block-axis size. tbRl/tbRlV fill from the right edge, btLr from
 * the left; the translate lifts the block's flow position back to the page top.
 */
export function verticalBlockShift(
  mode: TextFlowDirection,
  fillWidthPx: number,
  off: number,
  extentPx: number,
): { dx: number; dy: number } {
  return { dx: mode === 'btLr' ? off : fillWidthPx - off - extentPx, dy: 0 - off }
}

/** a table's own box on a horizontal line: its width and where its left edge sits from the content edge */
export interface TableBoxPx {
  widthPx: number
  leftPx: number
}

function domTableBox(el: HTMLElement): TableBoxPx {
  const leftPx = parseFloat(getComputedStyle(el).marginLeft) || 0
  // a read-only table sits inside its block: the table's own box is the one to place
  const inner = el.tagName === 'TABLE' ? null : el.querySelector<HTMLElement>('table')
  if (!inner) return { widthPx: el.offsetWidth, leftPx }
  const within = inner.offsetLeft - (inner.offsetParent === el ? 0 : el.offsetLeft)
  return { widthPx: inner.offsetWidth, leftPx: leftPx + within }
}

/**
 * Per-block placement for pages of vertical-text sections. Blocks are measured
 * horizontally at the line length (contentWidth) and paginated against the
 * sideways fill extent (contentHeight); on display each becomes a writing-mode
 * box as tall as the line length, translated to its sideways slot. The box's
 * flow footprint is trimmed back to the measured one via margin-bottom so the
 * page gap math stays that of a horizontal page (the last block also absorbs
 * the flow beyond the physical body height).
 *
 * A table is not turned (Word draws it upright): it hangs from the line start
 * with its far edge at the flow position and takes no room in the flow, and the
 * blocks that start beside it begin their lines past it.
 */
export function verticalTextSpecs(
  blocks: BlockBox[],
  slices: PageSlice[],
  sections: SectionInfo[],
  geoms: SectionGeom[],
  tableBox: (el: HTMLElement) => TableBoxPx = domTableBox,
): ColumnBlockPlacement[] {
  const specs: ColumnBlockPlacement[] = []
  if (!sections.some((s) => sectionVertical(s.settings))) return specs
  let bi = 0
  for (const slice of slices) {
    const si = Math.max(0, Math.min(slice.section, sections.length - 1))
    const mode = sectionVertical(sections[si]?.settings)
    const g = geoms[Math.min(si, geoms.length - 1)]
    const lineLen = g?.contentWidth
    if (!mode || !g || slice.regions || lineLen === undefined) {
      while (bi < blocks.length && blocks[bi].top < slice.end - 0.5) bi++
      continue
    }
    const page: BlockBox[] = []
    while (bi < blocks.length && blocks[bi].top < slice.end - 0.5) {
      const b = blocks[bi++]
      if (b.el && !b.floated && b.top >= slice.start - 0.5) page.push(b)
    }
    const used = slice.end - slice.start
    // the tables still beside the flow position: where each ends and how far lines start past it
    let beside: { endOff: number; insetPx: number }[] = []
    page.forEach((b, i) => {
      const off = b.top - slice.start
      const next = page[i + 1]
      beside = beside.filter((t) => off < t.endOff - 0.5)
      const insetPx = beside.reduce((m, t) => Math.max(m, t.insetPx), 0)
      const firstOnPage = i === 0
      if (isTableBlock(b.el!)) {
        const box = tableBox(b.el!)
        const shift = verticalBlockShift(mode, g.contentHeight, off, box.widthPx)
        specs.push({
          el: b.el!,
          dx: shift.dx - box.leftPx,
          dy: shift.dy + insetPx,
          vertical: {
            mode,
            marginBottomPx: (next ? next.top - b.top : 0) - b.height,
            firstOnPage,
            table: { heightPx: b.height },
          },
        })
        beside.push({ endOff: off + box.widthPx, insetPx: insetPx + b.height })
        return
      }
      const marginBottomPx = next
        ? next.top - b.top - lineLen
        : Math.min(used, lineLen) - off - lineLen
      specs.push({
        el: b.el!,
        // extras captured during measurement: with the writing-mode decoration
        // applied, the physical margins no longer hold the indents
        widthPx: Math.max(0, lineLen - (b.inlineExtraPx ?? blockInlineExtraPx(b.el!))),
        ...verticalBlockShift(mode, g.contentHeight, off, b.height),
        vertical: { mode, marginBottomPx, firstOnPage, ...(insetPx > 0 ? { insetPx } : {}) },
      })
    })
  }
  return specs
}

/** SectionInfo[] → pagination geometry
 *  - continuous with unchanged page geometry: no forced break (content flows on the same page)
 *  - continuous with changed page geometry (width/height change, e.g. landscape → portrait): forced break
 *  - nextPage/evenPage/oddPage: forced break
 *  - with hfHeights, oversized headers/footers squeeze body capacity
 */
export function sectionGeoms(
  sections: SectionInfo[],
  hfHeights?: SectionHfHeights[],
  evenOddHf = false,
): SectionGeom[] {
  return sections.map((s, i) => {
    const cols = sectionColumns(s)
    let forceBreak = false
    let colBreakStart = false
    const numberingParity =
      evenOddHf && i > 0 && s.startType === 'nextPage' && s.pageNumberStart !== undefined
        ? s.pageNumberStart % 2 === 0
          ? 'evenPage'
          : 'oddPage'
        : undefined
    if (i > 0) {
      // nextColumn with the same multi-column count advances one column (Word,
      // tdf#135343 c14/c15); a changed count or a single-column layout acts like a
      // page break (tdf#135343 c12v3, n#750255)
      colBreakStart =
        s.startType === 'nextColumn' && cols > 1 && sectionColumns(sections[i - 1]) === cols
      const asContinuous = s.startType === 'continuous' || colBreakStart
      if (!asContinuous) {
        forceBreak = true
      } else {
        // continuous section: force a page break if the page size differs from the previous section (e.g. landscape → portrait)
        const prev = sections[i - 1].settings
        const cur = s.settings
        if (prev.pageWidth !== cur.pageWidth || prev.pageHeight !== cur.pageHeight) {
          forceBreak = true
        }
      }
    }
    const set = s.settings
    const hf = hfHeights?.[i]
    const vertical = sectionVertical(set)
    const hfOf = (variant: HfVariant) =>
      hf ? hfVariantReservedPx(hf, variant) : { headerPx: 0, footerPx: 0 }
    const bodyHOf = (variant: HfVariant) => {
      const reserved = hfOf(variant)
      return (
        twipsToPx(set.pageHeight) -
        effectiveTopPx(set, reserved.headerPx) -
        bodyBottomPx(set, reserved)
      )
    }
    const firstBodyH = hf && hfHasVariant(hf, 'first') ? bodyHOf('first') : undefined
    const firstContentHeight = vertical ? undefined : firstBodyH
    const bodyH = bodyHOf('default')
    const evenBodyH = hf && hfHasVariant(hf, 'even') ? bodyHOf('even') : undefined
    const bodyW = twipsToPx(set.pageWidth - set.marginLeft - set.marginRight)
    return {
      // vertical text fills the page sideways: lines are bodyH long and stack across bodyW
      contentHeight: vertical ? bodyW : bodyH,
      ...(firstContentHeight !== undefined ? { firstContentHeight } : {}),
      ...(!vertical && evenBodyH !== undefined && Math.abs(evenBodyH - bodyH) > 0.01
        ? { evenContentHeight: evenBodyH }
        : {}),
      ...(vertical && firstBodyH !== undefined ? { firstBodyHeight: firstBodyH } : {}),
      ...(vertical && evenBodyH !== undefined ? { evenBodyHeight: evenBodyH } : {}),
      ...(s.pageNumberStart !== undefined ? { pageNumberStart: s.pageNumberStart } : {}),
      contentWidth: vertical ? bodyH : bodyW,
      ...(vertical ? { vertical } : {}),
      topPx: effectiveTopPx(set, hfOf('default').headerPx),
      pageHeightPx: twipsToPx(set.pageHeight),
      marginBottomPx: bodyBottomPx(set, hfOf('default')),
      ...(hf && hfHasVariant(hf, 'first')
        ? { firstMarginBottomPx: bodyBottomPx(set, hfOf('first')) }
        : {}),
      ...(hf && hfHasVariant(hf, 'even')
        ? { evenMarginBottomPx: bodyBottomPx(set, hfOf('even')) }
        : {}),
      forceBreak,
      startType: s.startType,
      ...(numberingParity ? { numberingParity } : {}),
      // colWidths only for explicit-width columns: the narrower-column gate is
      // meaningless when every column is the same width
      ...(cols > 1
        ? {
            cols,
            ...(sectionColGeom(s).equalWidth ? {} : { colWidths: sectionColGeom(s).widths }),
          }
        : {}),
      ...(colBreakStart && !forceBreak ? { colBreakStart: true } : {}),
    }
  })
}

/**
 * Live section list: when a non-final section's break paragraph (the block at
 * lastBlockIndex) has been deleted from the canvas, that section merges into the
 * next (content before a section break takes the following section's
 * page setup). This is derived and doesn't mutate the authoritative sections state,
 * so undoing the deletion restores naturally; readSections rebuilds after saving.
 */
export function liveSections(
  sections: SectionInfo[],
  blocks: BlockBox[],
  /** boundaries in the DOM but not in the block list (zero-height section-break chips) */
  extraPresent?: Set<number>,
  /** break paragraphs whose mark is a tracked deletion: Word's markup view drops the break */
  trackedDeleted?: Set<number>,
): SectionInfo[] {
  if (sections.length <= 1) return sections
  const present = new Set<number>(extraPresent)
  for (const b of blocks) if (b.docxIndex !== undefined) present.add(b.docxIndex)
  if (trackedDeleted) for (const i of trackedDeleted) present.delete(i)
  const out: SectionInfo[] = []
  let carryFirst: number | null = null
  let changed = false
  sections.forEach((s, i) => {
    const first = carryFirst ?? s.firstBlockIndex
    carryFirst = null
    if (i < sections.length - 1 && !present.has(s.lastBlockIndex)) {
      changed = true
      carryFirst = first
      return
    }
    out.push(first === s.firstBlockIndex ? s : { ...s, firstBlockIndex: first })
  })
  return changed ? out : sections
}

/**
 * Same section list by content: entries are identical objects, or (the merged
 * ones liveSections re-creates) objects whose own fields are all identical.
 * Lets a per-transaction memo keep its identity while a document streams in.
 */
export function sameSectionInfos(a: readonly SectionInfo[], b: readonly SectionInfo[]): boolean {
  if (a === b) return true
  if (a.length !== b.length) return false
  for (let i = 0; i < a.length; i++) {
    const x = a[i]!
    const y = b[i]!
    if (x === y) continue
    const keys = Object.keys(x) as Array<keyof SectionInfo>
    if (keys.length !== Object.keys(y).length) return false
    for (const k of keys) if (x[k] !== y[k]) return false
  }
  return true
}

/** Tag each block's owning section by the sections' block ranges (lastBlockIndex); new blocks without docxIndex inherit from the previous block */
export function assignSections(blocks: BlockBox[], sections: SectionInfo[]): void {
  const ends = sections.map((s) => s.lastBlockIndex)
  let prev = 0
  let floor = 0
  for (const block of blocks) {
    let s = prev
    // an unsaved break closed its section, for what was typed after it and for the
    // half of a split paragraph after it, which has the docxIndex of the half before
    for (let n = block.unsavedSectBreaksBefore ?? 0; n > 0 && sections[s]?.pendingBreak; n--)
      floor = s = Math.min(s + 1, sections.length - 1)
    if (block.docxIndex !== undefined) {
      const i = ends.findIndex((end) => block.docxIndex! <= end)
      s = Math.max(i >= 0 ? i : ends.length - 1, floor)
    }
    block.section = s
    prev = s
  }
  foldSectionStartSpaceBefore(blocks, sectionGeoms(sections))
  foldColumnBreakSpaceBefore(blocks)
}

const marginBeforeOf = (block: BlockBox): number =>
  block.marginBeforePx ?? (block.el ? parseFloat(getComputedStyle(block.el).marginTop) || 0 : 0)

/**
 * Word lays every column of a section from the section's top, and the
 * paragraph a column break moved there keeps its space before like the one
 * that opens the section. A block's margin sits in the space after the block
 * before it, so the opener would start the columns below its own: both kinds
 * take their margin into their box, and the columns start above it. What the
 * opener cannot take in (nothing stands before it) stays above the columns,
 * and a moved paragraph keeps only its margin beyond that.
 */
export function foldColumnBreakSpaceBefore(blocks: BlockBox[]): void {
  const fold = (k: number, most: number): void => {
    const block = blocks[k]
    const prev = blocks[k - 1]
    if (!prev || !block.el || block.leadFoldPx) return
    const keep = Math.min(most, prev.spaceAfterPx ?? 0)
    if (keep <= 0.5) return
    prev.spaceAfterPx = (prev.spaceAfterPx ?? 0) - keep
    prev.height -= keep
    block.top -= keep
    block.height += keep
    block.spaceBeforePx = (block.spaceBeforePx ?? 0) + keep
    block.leadFoldPx = keep
  }
  let from = 0
  for (let i = 1; i <= blocks.length; i++) {
    if (i < blocks.length && (blocks[i].section ?? 0) === (blocks[from].section ?? 0)) continue
    const moved: number[] = []
    for (let k = from + 1; k < i; k++) if (blocks[k].colBreakBefore && blocks[k].el) moved.push(k)
    if (moved.length > 0) {
      const opener = blocks[from]
      fold(from, marginBeforeOf(opener))
      const outside = Math.max(0, marginBeforeOf(opener) - (opener.leadFoldPx ?? 0))
      for (const k of moved) fold(k, marginBeforeOf(blocks[k]) - outside)
    }
    from = i
  }
}

/**
 * Word keeps a paragraph's space-before when it opens a forced section start
 * (unlike a paragraph that merely flowed to a page top, where the margin is
 * folded into the previous block's space-after and dropped with it). Planned
 * blocks keep only the excess over the previous paragraph's space after
 * (sectionLeadSpacePx); the DOM margin is trimmed to it below the gap (leadMtPx).
 */
export function foldSectionStartSpaceBefore(blocks: BlockBox[], geoms: SectionGeom[]): void {
  for (let i = 1; i < blocks.length; i++) {
    const block = blocks[i]
    const prev = blocks[i - 1]
    const sec = block.section ?? 0
    if (!block.el || sec === (prev.section ?? sec) || !geoms[sec]?.forceBreak) continue
    if (block.leadMtPx !== undefined) continue
    const after = prev.spaceAfterPx ?? 0
    const margin = block.marginBeforePx ?? (parseFloat(getComputedStyle(block.el).marginTop) || 0)
    const cap = block.sectionLeadSpacePx
    const sb = Math.min(margin, after, cap ?? Infinity)
    if (cap !== undefined && sb < margin - 0.5) block.leadMtPx = Math.max(0, sb)
    if (sb <= 0.5) continue
    prev.spaceAfterPx = after - sb
    prev.height -= sb
    block.top -= sb
    block.height += sb
    block.spaceBeforePx = (block.spaceBeforePx ?? 0) + sb
    block.leadFoldPx = (block.leadFoldPx ?? 0) + sb
  }
}
