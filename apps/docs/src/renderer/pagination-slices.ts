// The slicing engine: greedy page breaking of measured blocks into page slices
// (F2 model with table-row and line-level placement), plus page lookups.
import { alignedOffset } from './editor/anchor-geometry'
import { noteSeparatorPx } from './line-metrics'
import type {
  BlockBox,
  PageSlice,
  RowCellBox,
  RowCellCut,
  RowSplitRule,
  SectionGeom,
  SliceOutputs,
  TableRowBox,
  ColumnLineSplit,
  LineBox,
  NoteCarry,
} from './pagination-types'

/**
 * Page owning a page-pinned float: the page its anchor lands on (anchorTop and
 * slices share gapless virtual coordinates); out-of-range anchors clamp.
 */
export function pinnedFloatPage(slices: PageSlice[], anchorTop: number): number {
  const idx = slices.findIndex((s) => anchorTop >= s.start && anchorTop < s.end)
  if (idx >= 0) return idx
  return anchorTop < (slices[0]?.start ?? 0) ? 0 : Math.max(0, slices.length - 1)
}

/**
 * Vertical shift keeping an anchor-shifted box inside its page's window
 * [winStart, winEnd] (Word keeps a box on its anchor's page): a box above the
 * window top comes down onto it, one past the window bottom moves up, never
 * above the top.
 */
export function anchorBoxLift(
  top: number,
  bottom: number,
  winStart: number,
  winEnd: number,
): number {
  if (top < winStart) return winStart - top
  if (bottom > winEnd) return Math.max(winEnd - bottom, winStart - top)
  return 0
}

/** one CSS pixel of preview window given or taken at a table seam: shaved when
 *  the next page opens with a table (its 2px margin-top keeps the shaved row in
 *  margin space), added when a page break cuts a table so the collapsed border
 *  straddling the cut shows whole on both pages, and moved from the next page
 *  to the previous one when a page ends on a table's bottom edge */
export const TABLE_SEAM_PX = 1

/** tolerance (px) for a page cut sitting on a table row boundary: row tops are
 *  running sums of the same measured heights the slicer cut at, so a real seam
 *  agrees up to float noise, while a wider band aliases hairline rows */
export const ROW_SEAM_TOL_PX = 0.5

export interface SeamDecision {
  row: number
  offset: number
}

/** nearest boundary of `rowTops` the cut sits on (offset = cut minus boundary), null inside a row */
export function seamDecision(rowTops: readonly number[], cutY: number): SeamDecision | null {
  let best: SeamDecision | null = null
  for (let i = 0; i < rowTops.length; i++) {
    const offset = cutY - rowTops[i]
    if (Math.abs(offset) <= ROW_SEAM_TOL_PX && (!best || Math.abs(offset) < Math.abs(best.offset)))
      best = { row: i, offset }
  }
  return best
}

/** top of every measured row (index 0 = the table top) */
export function tableRowTops(table: {
  top: number
  tableRows?: ReadonlyArray<{ height: number }>
}): number[] {
  const tops: number[] = []
  let y = table.top
  for (const row of table.tableRows ?? []) {
    tops.push(y)
    y += row.height
  }
  return tops
}

/** preview window adjustments at table seams (px): `lift` opens this page's
 *  window above its start (negative: below it), `extend` grows its bottom */
export function seamWindow(
  slice: PageSlice,
  next: PageSlice | undefined,
): { lift: number; extend: number } {
  const lift = slice.cutTable
    ? TABLE_SEAM_PX
    : slice.tailTable && !slice.liftTop
      ? -TABLE_SEAM_PX
      : 0
  const extend = next?.leadTable
    ? -TABLE_SEAM_PX
    : next?.cutTable || next?.tailTable
      ? TABLE_SEAM_PX
      : 0
  return { lift, extend }
}

/** open each page's clip window above its start by the part of a lifted block
 *  (negative text-relative w:tblpY table) that hangs above the page's first block */
export function applyLiftTops(slices: PageSlice[], blocks: BlockBox[]): void {
  const lifted = blocks.filter((b) => b.liftPx)
  const hung = blocks.filter((b) => pageRelHang(b) < 0)
  if (lifted.length === 0 && hung.length === 0) return
  for (const s of slices) {
    const lift = Math.max(
      0,
      ...lifted
        .filter((b) => b.top < s.start && b.top + b.liftPx! >= s.start)
        .map((b) => s.start - b.top),
      ...hung
        .filter((b) => b.top >= s.start - 0.5 && b.top < s.end && b.top + pageRelHang(b) < s.start)
        .map((b) => s.start - (b.top + pageRelHang(b))),
    )
    if (lift > 0) s.liftTop = lift
  }
}

/** applied page/margin-anchored shift of a floated table when it lifts the
 *  table above its flow position (0 otherwise): the part above the page start
 *  hangs into the top margin like a lifted table */
export function pageRelHang(b: BlockBox): number {
  if (b.pageRelVyPx === undefined) return 0
  const dy = b.floatShiftPx ?? 0
  return dy < 0 ? dy : 0
}

/** leading of the last line placed before `end` that runs past `bottom`
 *  (bounded by that block's lead); undefined when nothing spills */
function leadSpillAt(blocks: BlockBox[], end: number, bottom: number): number | undefined {
  if (end <= bottom + 0.5) return undefined
  let lo = 0
  let hi = blocks.length - 1
  let k = -1
  while (lo <= hi) {
    const mid = (lo + hi) >> 1
    if (blocks[mid].top < end - 0.5) {
      k = mid
      lo = mid + 1
    } else hi = mid - 1
  }
  for (; k >= 0; k--) {
    const b = blocks[k]
    if (b.floated || b.floatTable) continue
    const textBottom = b.top + b.height - (b.spaceAfterPx ?? 0)
    const spill = Math.min(b.lineLeadPx ?? 0, textBottom - bottom)
    return spill > 0.5 ? spill : undefined
  }
  return undefined
}

/** how far each page's (or column's) last line box runs past its content bottom
 *  because its paragraph was kept by its single-spacing extent */
export function applyLeadSpills(
  slices: PageSlice[],
  blocks: BlockBox[],
  geoms: SectionGeom[],
): void {
  const firsts = sectionFirstPages(slices)
  slices.forEach((s, i) => {
    delete s.leadSpill
    const g = geoms[Math.max(0, Math.min(s.section, geoms.length - 1))]
    // vertical-text pages fill sideways: their spill is not a window height
    if (g?.vertical) return
    if (s.regions) {
      for (const r of s.regions)
        for (const c of r.columns) {
          delete c.leadSpill
          const spill = leadSpillAt(
            blocks,
            c.end,
            c.start + r.height - (c.repeatHeader?.height ?? 0),
          )
          if (spill !== undefined) c.leadSpill = spill
        }
      return
    }
    const cap = (firsts[i] ? g?.firstContentHeight : undefined) ?? g?.contentHeight
    if (!cap) return
    const spill = leadSpillAt(blocks, s.end, s.start + cap - (s.repeatHeader?.height ?? 0))
    if (spill !== undefined) s.leadSpill = spill
  })
}

/**
 * Flag single-flow pages that open with a native table (leadTable), inside one
 * (cutTable) or right on one's bottom edge (tailTable). A window edge exactly on
 * a table's top edge lets Chromium pixel-snap the collapsed top border onto the
 * page before it, where Word draws nothing; a window edge on a row seam leaves
 * each page half of that border, while Word draws the cut row's bottom border
 * on the outgoing page and the next row's top border on the incoming one (probe
 * 2026-09-05). A window edge on the table's bottom edge (the next block has no
 * top margin) puts the outer half of the collapsed bottom border, which lies
 * outside the table box, on the incoming page as a hairline; Word paints the
 * whole border with the table.
 */
export function markTableSeamSlices(slices: PageSlice[], blocks: BlockBox[]): void {
  let bi = 0
  for (let i = 1; i < slices.length; i++) {
    const s = slices[i]
    if (s.regions) continue
    while (bi < blocks.length && blocks[bi].top < s.start - ROW_SEAM_TOL_PX) bi++
    const lead = blocks[bi]
    if (lead?.el?.tagName === 'TABLE' && seamDecision([lead.top], s.start)) {
      s.leadTable = true
      continue
    }
    const prev = blocks[bi - 1]
    if (prev?.el?.tagName !== 'TABLE') continue
    // the inter-block gap and the page-bottom footnote reservation are folded into the height
    const boxBottom =
      prev.top + prev.height - (prev.spaceAfterPx ?? 0) - (prev.footnoteExtraPx ?? 0)
    if (boxBottom > s.start + ROW_SEAM_TOL_PX) {
      // a cut through a row's cell text has no border on the seam: the window
      // lift would show the previous page's last-line descenders at the top
      if (cutOnRowSeam(prev, s.start)) s.cutTable = true
      continue
    }
    if (seamDecision([boxBottom], s.start)) s.tailTable = true
  }
}

/** the page break lands on a row boundary of the table (rows without
 *  measured geometry count as seams, the legacy behaviour) */
function cutOnRowSeam(table: BlockBox, y: number): boolean {
  if (!table.tableRows?.length) return true
  return seamDecision(tableRowTops(table), y) !== null
}

/** minimum room a bandKeep block needs on the page (its anchor line, px):
 *  with less, the anchor itself moves to the next page like any line */
const BAND_KEEP_MIN_H = 14
/** narrowest side gap text still wraps into beside a picture (px) */
const WRAP_SLIVER_PX = 36
// a shape-outside float still narrows a line that starts within a pixel of its bottom
const SIDE_HANG_CLEAR_PX = 1

export function computePageSlices(
  blocks: BlockBox[],
  contentHeight: number,
  totalHeight: number,
): PageSlice[] {
  return computeSectionedSlices(blocks, [{ contentHeight, forceBreak: false }], totalHeight)
}

/**
 * Line-level cut point for a page-crossing block: the last line boundary before the
 * page limit that satisfies widow/orphan constraints. Constraints: when the block
 * starts on this page, keep ≥ splitMinLines lines at the head; keep ≥ splitMinLines
 * lines in the tail after the cut. Returns null when there are no line boundaries or
 * the constraints fail (caller pushes the whole block / falls back to pixel cut).
 */
function lineCut(block: BlockBox, pageStart: number, limit: number): number | null {
  const offs = block.lineOffsets
  if (!offs || offs.length === 0) return null
  const minLines = block.splitMinLines ?? 1
  const headMinIdx = block.top >= pageStart ? minLines - 1 : 0
  const tailMaxIdx = offs.length - minLines
  let cut: number | null = null
  for (let k = headMinIdx; k <= tailMaxIdx; k++) {
    const y = block.top + offs[k]
    if (y > limit) break
    if (y > pageStart) cut = y
  }
  return cut
}

export function computeSectionedSlices(
  blocks: BlockBox[],
  geoms: SectionGeom[],
  totalHeight: number,
): PageSlice[] {
  const total = Math.max(totalHeight, 0)
  // see computeSectionedSlicesF2: block-less sections (lone sectPr chips)
  // still claim their own pages ahead of true page starts
  const sectionHasBlocks = new Set<number>()
  for (const b of blocks) sectionHasBlocks.add(b.section ?? 0)
  const firstSection = blocks[0]?.section ?? 0
  if (geoms.length === 0 || geoms.every((g) => g.contentHeight <= 0)) {
    return [{ start: 0, end: total, section: firstSection }]
  }
  const geomOf = (s: number) => geoms[Math.max(0, Math.min(s, geoms.length - 1))]
  const emptySectionClaimsPage = (s: number) => {
    // only true page starts keep a blank page for an empty preceding section;
    // a promoted nextColumn (single-column, n#750255) or a continuous size
    // change absorbs it (Word skips the blank first page there)
    const st = geomOf(s).startType
    return (
      (st === undefined || st === 'nextPage' || st === 'evenPage' || st === 'oddPage') &&
      !sectionHasBlocks.has(s - 1)
    )
  }
  const initSection = firstSection > 0 && emptySectionClaimsPage(1) ? 0 : firstSection

  const starts: Array<{ y: number; section: number }> = [{ y: 0, section: initSection }]
  let pageStart = 0
  let curSection = initSection
  let contentH = Math.max(geomOf(curSection).contentHeight, 1)
  let pendingBreak = false
  const newPage = (y: number, section: number) => {
    pageStart = y
    starts.push({ y, section })
    contentH = Math.max(geomOf(section).contentHeight, 1)
  }
  for (const block of blocks) {
    const bSection = block.section ?? curSection
    if (bSection !== curSection) {
      let claimed = false
      for (let s = curSection + 1; s <= bSection; s++) {
        const gs = geomOf(s)
        if (gs.forceBreak && (block.top > pageStart || emptySectionClaimsPage(s))) {
          newPage(block.top, s)
          claimed = true
        }
      }
      curSection = bSection
      // a page is laid out with the geometry of the section it begins in (Word):
      // a continuous section starting mid-page keeps the page's capacity, one
      // starting on a page that overflow opened takes the page over
      if (!claimed && block.top <= pageStart + 0.01) {
        starts[starts.length - 1].section = bSection
        contentH = Math.max(geomOf(bSection).contentHeight, 1)
      }
    }
    if ((pendingBreak || block.breakBefore) && block.top > pageStart) {
      newPage(block.top, curSection)
    }
    pendingBreak = false
    const bottom = block.top + block.height
    // page-crossing block: with line boundaries, cut in place (with widow/orphan
    // constraints); if not cuttable, push the whole block (or the cuttable block's
    // start) to the next page; blocks with no line boundaries taller than a page fall back to hard pixel cuts
    while (bottom > pageStart + contentH) {
      const cut = lineCut(block, pageStart, pageStart + contentH)
      if (cut !== null) {
        newPage(cut, curSection)
      } else if (block.top > pageStart && (block.height <= contentH || block.lineOffsets?.length)) {
        newPage(block.top, curSection)
      } else {
        newPage(pageStart + contentH, curSection)
      }
    }
    if (block.breakAfter) pendingBreak = true
  }
  if (pendingBreak) newPage(Math.max(total, pageStart), curSection)

  const end = Math.max(total, pageStart)
  return starts.map((s, i) => ({
    start: s.y,
    end: i + 1 < starts.length ? starts[i + 1].y : end,
    section: s.section,
  }))
}

/**
 * F2: line-level page splitting + Word pagination constraint solving (incl. column flow).
 *
 * Coordinates:
 *   - block.top: absolute Y in the content flow (px)
 *   - pageStart: starting Y of the current page in the content flow
 *   - usedInCol: height already placed in the current column (single-column doc = height used on the page)
 *   - fits(h): usedInCol + h <= colH + 0.01
 *
 * Columns (SectionGeom.cols>1): three levels, page → region → column. Each column
 * is a "mini page" (column height = content height − region top); overflow moves to
 * the next column, the last column turns the page; forced page breaks turn the page directly.
 * A continuous section changing column count opens a new region on the same page
 * (section capacity = columns × remaining height).
 *
 * Constraint priority: pageBreakBefore > keepNext chain > keepLines > widowControl
 */
/**
 * Start slicing at a page of a previous run instead of at the document top:
 * `blocks` are then the blocks from that page on, and the slicer opens its
 * first page exactly as the previous run did (position, section, titlePg
 * capacity, continuous-break state).
 */
export interface SliceResume {
  /** page start (absolute flow Y) */
  y: number
  section: number
  /** the page is its section's first page (firstContentHeight applies) */
  firstOfSection: boolean
  /** the section began mid-page earlier (continuous break) */
  continued: boolean
  /** displayed number of the resumed page (even-page capacity) */
  pageNo?: number
  noteCarry?: NoteCarry
}

let rowSplitOverflows = 0

/** capacity of one page of a section: the titlePg first page, then the
 *  even-page variant, in hfVariantOf's order */
/** body bottom to paper edge (px) of the page variant; 0 when the geometry has none */
export function pageBottomSlackPx(g: SectionGeom, firstOfSection: boolean, pageNo: number): number {
  if (firstOfSection && g.firstMarginBottomPx !== undefined) return g.firstMarginBottomPx
  if (g.evenMarginBottomPx !== undefined && pageNo % 2 === 0) return g.evenMarginBottomPx
  return g.marginBottomPx ?? 0
}

export function pageCapacityPx(g: SectionGeom, firstOfSection: boolean, pageNo: number): number {
  if (firstOfSection && g.firstContentHeight !== undefined) return g.firstContentHeight
  if (g.evenContentHeight !== undefined && pageNo % 2 === 0) return g.evenContentHeight
  return g.contentHeight
}

/** displayed number of the page after one numbered `prevNo` in `prevSection`
 *  (-1 = none), as pageNumbers() derives it from the section geometry */
export function pageNoAfterOf(
  geomOf: (s: number) => SectionGeom,
  prevNo: number,
  prevSection: number,
  section: number,
): number {
  if (prevSection === section) return prevNo + 1
  const g = geomOf(section)
  if (g.pageNumberStart !== undefined) return g.pageNumberStart
  let n = prevNo + 1
  if (prevSection !== -1) {
    if (g.startType === 'evenPage' && n % 2 === 1) n += 1
    if (g.startType === 'oddPage' && n % 2 === 0) n += 1
  }
  return n
}

export function computeSectionedSlicesF2(
  blocks: BlockBox[],
  geoms: SectionGeom[],
  totalHeight: number,
  out?: SliceOutputs,
  resume?: SliceResume,
): PageSlice[] {
  if (out?.rowFills) out.rowFills.length = 0
  if (out?.rowSplits) out.rowSplits.length = 0
  if (out?.floatVShifts) out.floatVShifts.length = 0
  if (out?.floatPullUps) out.floatPullUps.length = 0
  if (out?.floatCarries) out.floatCarries.length = 0
  if (out?.floatFlows) out.floatFlows.length = 0
  if (out?.floatSplits) out.floatSplits.length = 0
  if (out?.oversizeClips) out.oversizeClips.length = 0
  if (out?.colWrapRequests) out.colWrapRequests.length = 0
  rowSplitOverflows = 0
  const total = Math.max(totalHeight, 0)
  // sections whose every block collapsed to a zero-height chip (lone sectPr
  // paragraphs) never appear in the measured blocks; they still claim their
  // own (blank) pages ahead of true page starts
  const sectionHasBlocks = new Set<number>()
  for (const b of blocks) sectionHasBlocks.add(b.section ?? 0)
  const firstSection = blocks[0]?.section ?? 0
  if (geoms.length === 0 || geoms.every((g) => g.contentHeight <= 0)) {
    return [{ start: resume?.y ?? 0, end: total, section: firstSection }]
  }
  const geomOf = (s: number) => geoms[Math.max(0, Math.min(s, geoms.length - 1))]
  const colsOf = (s: number) => Math.max(1, geomOf(s).cols ?? 1)
  const emptySectionClaimsPage = (s: number) => {
    // only true page starts keep a blank page for an empty preceding section;
    // a promoted nextColumn (single-column, n#750255) or a continuous size
    // change absorbs it (Word skips the blank first page there)
    const st = geomOf(s).startType
    return (
      (st === undefined || st === 'nextPage' || st === 'evenPage' || st === 'oddPage') &&
      !sectionHasBlocks.has(s - 1)
    )
  }
  const initSection = resume
    ? resume.section
    : firstSection > 0 && emptySectionClaimsPage(1)
      ? 0
      : firstSection

  type ColEntry = { y: number; repeatHeader?: { top: number; height: number } }
  type Region = { top: number; height: number; section: number; cols: number; entries: ColEntry[] }
  const pages: Array<{
    section: number
    regions: Region[]
    continued?: true
    noteCarry?: NoteCarry
  }> = []
  // flow Y where a section began below the top of a page it does not own: its
  // later pages are not its "first page" (Word ties titlePg to the page a
  // section starts on, and that page keeps the host section's header/footer)
  const midPageStart = new Map<number, number>()

  let pageStart = 0 // starting Y of the current page (absolute)
  let curSection = initSection
  let contentH = Math.max(geomOf(curSection).contentHeight, 1)
  // displayed page numbers as pageNumbers() derives them: the even-page
  // header/footer variant gives even pages their own capacity
  let curPageNo = 0
  let prevPageNo = 0
  const pageNoAfter = (prevNo: number, prevSection: number, section: number) =>
    pageNoAfterOf(geomOf, prevNo, prevSection, section)
  let regionTop = 0 // current region top (relative to page content-area top)
  let colCount = 1 // column count of the current region
  let colH = contentH // column height of the current region
  let colIdx = 0 // current column index
  let usedInCol = 0 // height used in the current column
  let pendingBreak = false
  let pendingForce = false
  let pendingExtraBreaks = 0
  let pendingColBreak = false
  // planned keep-split: the head stays, the tail opens the next column and
  // still cuts line by line if that column turns out shorter than planned
  const placeSplit = (b: BlockBox, headH: number) => {
    place(headH)
    newColumn(b.top + headH, curSection)
    const lead = b.lineLeadPx ?? 0
    const ls = b.lineBoxes ?? []
    let acc = b.spaceBeforePx ?? 0
    let i = 0
    for (; i < ls.length && acc + ls[i].height <= headH + 0.01; i++) acc += ls[i].height
    let extra = false
    for (; i < ls.length; i++) {
      if (!fits(ls[i].height - bottomLead(lead)) && !colEmpty()) {
        newColumn(b.top + acc, curSection)
        extra = true
      }
      place(ls[i].height)
      acc += ls[i].height
    }
    place(b.height - acc)
    queueBreakAfter(b)
    if (b.colBreakAfter) pendingColBreak = true
    // the tail took more columns than planned: the rest of the chain replans
    if (extra) {
      for (const k of [...chainColStarts]) if (k > curBi) chainColStarts.delete(k)
      for (const k of [...chainSplits.keys()]) if (k > curBi) chainSplits.delete(k)
      reheadChain(curBi + 1)
    }
  }
  // make block h (or the first paragraph after a table / oversized picture, which
  // never reach the chain-head branch) head the keepNext run it sits in
  const reheadChain = (h: number) => {
    let j = h
    while (j < blocks.length - 1 && blocks[j].keepNext) j++
    while (h < j && (blocks[h].tableRows?.length || blocks[h].oversizeLineH !== undefined)) h++
    if (h < j) chainStart.fill(h, h, j + 1)
  }
  const queueBreakAfter = (b: BlockBox) => {
    if (!b.breakAfter) return
    pendingBreak = true
    if (b.breakForce) pendingForce = true
    pendingExtraBreaks = b.extraBreaksAfter ?? 0
  }
  // Word draws one footnote separator per page, not per referencing paragraph:
  // the first footnote-bearing block on a page shrinks the page's usable height
  // by the separator; carried to the next page when that block turns the page
  let pageNoteSepPx = 0
  // the separator above is charged for the current block, none of whose noted lines is on
  // the page yet: the lines ahead of its first one may still use that room
  let noteSepSpare = false
  // the rest of a note divided at the bottom of the page: the next page opens with it
  let pendingNoteCarry = resume?.noteCarry
  // flow-coord bottom of the current page's floated blocks: floats consume no
  // column height, but a section/page break right after one must not cut into
  // its band — the closing page keeps the float visible and the next page
  // starts below it (a landscape form built as one page-filling positioned
  // table otherwise collapses to a sliver, prod100r2/109)
  let pageFloatBottom = 0
  // clamp to pageStart too: startPage resets the float bottom, so a second
  // forced start in the same iteration (crossed empty sections, double breaks)
  // must not reopen above the already-clamped previous start (inverted slice)
  const breakY = (y: number) => Math.max(y, pageFloatBottom, pageStart)
  // bandKeep overflow bottom, consumed by the next startPage (see there)
  let pendingBandBottom = 0
  // a side-wrapped drawing's overflow: the turning block is carried past it (floatCarries)
  let pendingBandCarry = false
  // a block turning at its own top beside a side drawing that fits the page opens the next page past it
  let sideHangBottom = 0
  let curFirstOfSection = true
  const bottomSlack = () => pageBottomSlackPx(geomOf(curSection), curFirstOfSection, curPageNo)
  let curBlockNotes = false

  // Safety net: a document legitimately needs at most a few column turns per
  // block (forced breaks, line/row splits) — far beyond that means a placement
  // loop stopped converging. Degrade by treating everything as fitting (the
  // rest piles onto the current page, with a warning) instead of looping forever.
  const maxColumnTurns = Math.max(65536, blocks.length * 8)
  let columnTurns = 0
  let runaway = false

  // first block index of the current region (balancing walks this range for line boundaries)
  let regionStartBi = 0
  // what the page's footnote area takes from the current column beyond the notes
  // charged in it (SliceOutputs.noteReserve), and from every column of the page for
  // the notes it opens with (SliceOutputs.notePage)
  let colNoteReserve = 0
  let pageNoteShift = 0
  // an explicit column break inside the region disqualifies it from balancing
  // ("any effective page breaks stop the balancing act"); natural overflow turns
  // are re-distributed by the balance pass
  let regionBroke = false
  // main-loop block index, visible to the region closures for regionStartBi bookkeeping
  let curBi = 0
  let pageFirstBi = 0 // first block of the current page

  const pushColumn = (y: number, headerH = 0, headerTop = 0) => {
    if (++columnTurns > maxColumnTurns && !runaway) {
      runaway = true
      console.warn(
        `[pagination] column-turn limit ${maxColumnTurns} exceeded at y=${y}; placing remaining content without page breaks`,
      )
    }
    const page = pages[pages.length - 1]
    page.regions[page.regions.length - 1].entries.push({
      y,
      ...(headerH > 0 ? { repeatHeader: { top: headerTop, height: headerH } } : {}),
    })
    usedInCol = headerH
    colNoteReserve =
      (page.regions.length === 1 && out?.noteReserve?.get(noteReserveKey(pageStart, colIdx))) || 0
  }
  // open a new region at the current page's regionTop (column count/height per section)
  const openRegion = (y: number, section: number, headerH = 0, headerTop = 0) => {
    colCount = colsOf(section)
    colH = Math.max(contentH - regionTop, 1)
    colIdx = 0
    regionStartBi = curBi
    regionBroke = false
    pages[pages.length - 1].regions.push({
      top: regionTop,
      height: colH,
      section,
      cols: colCount,
      entries: [],
    })
    pushColumn(y, headerH, headerTop)
  }
  const startPage = (y: number, section: number, headerH = 0, headerTop = 0) => {
    const lead = blocks[curBi]
    if (
      pendingBandBottom <= 0 &&
      lead &&
      // a natural break drops the padded space before: the page opens below it
      y >= lead.top - 0.5 &&
      y <= lead.top + (lead.padBeforePx ?? 0) + 0.5 &&
      sideHangBottom > y - (lead.carryAppliedPx ?? 0) + 0.5
    ) {
      pendingBandBottom = sideHangBottom + SIDE_HANG_CLEAR_PX
      pendingBandCarry = true
    }
    sideHangBottom = 0
    // a bandKeep block overflowed the closing page: the next page starts below
    // the true box bottom, or the preview window would cut the box and re-pin it
    if (pendingBandBottom > 0) {
      const b = blocks[curBi]
      if (pendingBandCarry && b && y >= b.top - 0.5) {
        // from the block's own top so every pass re-emits the same spacer; rounded
        // up so the block lands at or past the page start
        const natural = b.top - (b.carryAppliedPx ?? 0)
        if (pendingBandBottom > natural + 0.5) {
          const carryPx = Math.ceil((pendingBandBottom - natural) * 10) / 10 + 0.1
          out?.floatCarries?.push({ blockTop: natural, carryPx })
        }
      }
      y = Math.max(y, pendingBandBottom)
      pendingBandBottom = 0
      pendingBandCarry = false
    }
    pageStart = y
    regionTop = 0
    pagePlaced = false
    pageFirstBi = curBi
    const opened = out?.notePage?.(blocks[curBi], y, section, pages.length === 0)
    pageNoteShift = opened?.shiftPx ?? 0
    // the section's first page renders the titlePg header/footer variant, so it
    // gets its own capacity (same "first page" rule as sectionFirstPages)
    const continued = (midPageStart.get(section) ?? Infinity) < y - 0.5
    if (!continued) midPageStart.delete(section)
    const firstOfSection =
      !continued &&
      (pages.length === 0
        ? (resume?.firstOfSection ?? true)
        : pages[pages.length - 1].section !== section)
    const g = geomOf(section)
    const lastPage = pages[pages.length - 1]
    prevPageNo = curPageNo
    curPageNo =
      !lastPage && resume?.pageNo !== undefined
        ? resume.pageNo
        : pageNoAfter(curPageNo, lastPage?.section ?? -1, section)
    contentH = Math.max(pageCapacityPx(g, firstOfSection, curPageNo), 1)
    curFirstOfSection = firstOfSection
    const noteCarry = pendingNoteCarry
    pendingNoteCarry = undefined
    if (noteCarry) pageNoteShift += noteCarry.restPx
    pages.push({
      section,
      regions: [],
      ...(continued ? { continued: true } : {}),
      ...(noteCarry ? { noteCarry } : {}),
    })
    openRegion(y, section, headerH, headerTop)
    const opensWithNotes = !!opened?.withNotes || !!noteCarry
    pageNoteSepPx = curBlockNotes || opensWithNotes ? noteSeparatorPx('footnote') : 0
    noteSepSpare = curBlockNotes && !opensWithNotes
    pageFloatBottom = 0
  }
  // advance on overflow: change column if not the last, turn the page on the last (headerH/headerTop: table header repeated at column top after a table break)
  const newColumn = (y: number, section: number, headerH = 0, headerTop = 0) => {
    if (colIdx + 1 < colCount) {
      colIdx += 1
      pushColumn(y, headerH, headerTop)
    } else {
      startPage(y, section, headerH, headerTop)
    }
  }

  /**
   * Word column balancing: a multi-column region closed mid-page by a continuous
   * column-count change redistributes its single-column content across the columns.
   * Every paragraph mark is content (trailing ones included); a column fills up
   * to its share of the height and stops at the last boundary within it (half a
   * line of tolerance for the rounding Word's line quota allows), and widow/orphan
   * atomicity keeps short paragraphs whole (trailing columns may stay empty).
   * Explicit column breaks disable it ("any effective page breaks stop the
   * balancing act"), as do tables (row structure, v1). Mutates the current
   * region's entries/height; returns the balanced region height, or null when
   * not applicable.
   */
  const tryBalanceRegion = (endBi: number, endY: number): number | null => {
    const page = pages[pages.length - 1]
    const region = page.regions[page.regions.length - 1]
    if (region.cols <= 1 || regionBroke || runaway) return null
    const startY = region.entries[0]?.y
    if (startY === undefined || region.entries[0].repeatHeader) return null
    const colWs = geomOf(region.section).colWidths
    if (colWs && colWs.length === region.cols) return balanceUnequal(region, endBi, endY, colWs)
    // boundary units: block tops always cuttable; in-block line starts cuttable
    // per widow/orphan atomicity. Each unit carries the height of its piece
    type Unit = { y: number; h: number; cut: boolean; line?: number }
    const units: Unit[] = []
    // trailing whitespace before the closing block (space-after / inter-section
    // spacing) must not inflate the last column's extent
    let contentEnd = startY
    for (let i = regionStartBi; i < endBi; i++) {
      const b = blocks[i]
      if (b.tableRows) return null
      if (b.floated) continue
      if (b.top + b.height < startY + 0.01 || b.top > endY - 0.01) continue
      const bottom = Math.min(b.top + b.height, endY)
      contentEnd = Math.max(contentEnd, bottom)
      const minKeep = b.widowControl !== false ? 2 : 1
      const lbs = b.lineBoxes && b.lineBoxes.length > 0 ? b.lineBoxes : null
      const n = lbs ? lbs.length : 1
      for (let k = 0; k < n; k++) {
        // a block split across the page boundary contributes only its lines within
        // the region (clip to startY); its clipped head is not a cut point
        const rawY = lbs ? b.top + lbs[k].offsetInBlock : b.top
        if (rawY > endY - 0.01) break
        const next = lbs && k + 1 < n ? Math.min(b.top + lbs[k + 1].offsetInBlock, bottom) : bottom
        if (next < startY + 0.01) continue
        const y = Math.max(rawY, startY)
        units.push({
          y,
          h: Math.max(next - y, 0),
          ...(lbs ? { line: lbs[k].height } : {}),
          cut: rawY >= startY - 0.01 && (k === 0 || (k >= minKeep && n - k >= minKeep)),
        })
      }
    }
    const countedH = units.reduce((s, u) => s + u.h, 0)
    if (countedH <= 0.01 || contentEnd - startY <= 0.01) return null
    const target = countedH / region.cols
    const lineHs = units.filter((u) => u.line).map((u) => u.line!)
    const lineH = lineHs.length
      ? lineHs.sort((x, y) => x - y)[lineHs.length >> 1]
      : Math.min(...units.filter((u) => u.h > 0).map((u) => u.h))
    const slack = lineH / 2 + 0.01
    const cuts: number[] = []
    let prevCut = startY
    // each column closes at the last boundary within its share; only when the
    // first boundary already overshoots (an unsplittable opener) does it take
    // that. Content that fits the share stays, leaving the remaining columns empty
    for (let c = 0, i = 0; c < region.cols - 1; c++) {
      let acc = 0
      let chosen = -1
      let over = false
      for (let j = i; j < units.length; j++) {
        const u = units[j]
        if (u.cut && u.y > prevCut + 0.01) {
          if (acc > target + slack) {
            over = true
            if (chosen < 0) chosen = j
            break
          }
          chosen = j
        }
        acc += u.h
      }
      if (!over && acc <= target + slack) break
      if (chosen < 0) break
      cuts.push(units[chosen].y)
      prevCut = units[chosen].y
      i = chosen
    }
    while (cuts.length < region.cols - 1) cuts.push(endY) // trailing empty columns
    region.entries = [region.entries[0], ...cuts.map((y) => ({ y }))]
    // column extents measured to the content end (trailing whitespace excluded)
    const cutEdges = [startY, ...cuts, endY].map((y) => Math.min(y, contentEnd))
    let maxExtent = 0
    for (let k = 1; k < cutEdges.length; k++)
      maxExtent = Math.max(maxExtent, cutEdges[k] - cutEdges[k - 1])
    region.height = maxExtent
    return maxExtent
  }

  /**
   * Unequal column widths: the same text is taller in a narrower column, so a
   * block's extent in a column is its measured height scaled by measured width /
   * column width, and a paragraph is cut at a line boundary only where a
   * ColWrapTable (offscreen probe: head at this column's width, tail rewrapped
   * at the next one's) makes both parts exact. Two columns take the cut that
   * minimizes the taller column, ties filling the left column first (Word's
   * line quota); more columns cut nearest the width-normalized quota. A
   * paragraph straddling the quota without a table is requested through
   * out.colWrapRequests and the pass cuts on block tops meanwhile.
   */
  const balanceUnequal = (
    region: Region,
    endBi: number,
    endY: number,
    colWs: number[],
  ): number | null => {
    const startY = region.entries[0].y
    type Piece = { y: number; h: number; w?: number; cut: boolean; b: BlockBox }
    const pieces: Piece[] = []
    let contentEnd = startY
    for (let i = regionStartBi; i < endBi; i++) {
      const b = blocks[i]
      if (b.tableRows) return null
      if (b.floated) continue
      if (b.top + b.height < startY + 0.01 || b.top > endY - 0.01) continue
      const y = Math.max(b.top, startY)
      const bottom = Math.min(b.top + b.height, endY)
      contentEnd = Math.max(contentEnd, bottom)
      pieces.push({
        y,
        h: Math.max(bottom - y, 0),
        ...(b.fixedWidthPx === undefined && b.widthPx ? { w: b.widthPx } : {}),
        cut: b.top >= startY - 0.01,
        b,
      })
    }
    if (contentEnd - startY <= 0.01) return null
    const sumW = colWs.reduce((a, w) => a + w, 0)
    const avgW = sumW / colWs.length
    const totalInk = pieces.reduce((a, p) => a + p.h * (p.w ?? avgW), 0)
    if (totalInk <= 0.01) return null
    const targetH = totalInk / sumW
    const extentIn = (p: Piece, c: number) => (p.w ? (p.h * p.w) / colWs[c] : p.h)
    const trailOf = (b: BlockBox) => (b.spaceAfterPx ?? 0) + (b.footnoteExtraPx ?? 0)
    // undefined: not cuttable inside; null: cuttable, table not measured yet
    const tableOf = (p: Piece, c: number) => {
      // a block the painter cannot cut (noSeamCut) moves whole here too
      if (!p.w || !p.b.el || p.b.keepLines || p.b.noSeamCut || p.h <= 0.01) return undefined
      if (Math.abs(colWs[c] - colWs[c + 1]) < 0.5) return undefined
      return (
        p.b.colWraps?.find(
          (t) =>
            Math.abs(t.headWidthPx - colWs[c]) < 0.5 &&
            Math.abs(t.tailWidthPx - colWs[c + 1]) < 0.5,
        ) ?? null
      )
    }
    type Cand = { y: number; left: number; right: number; next: number; carry: number }
    const cuts: number[] = []
    let acc = 0
    let prevCut = startY
    let from = 0
    for (let c = 0; c < colWs.length - 1; c++) {
      const last = c === colWs.length - 2
      // a probed paragraph moved whole into the next column is exact there too
      const nextExt = (p: Piece) => {
        const t = tableOf(p, c)
        return t ? t.tailH[0] + trailOf(p.b) : extentIn(p, c + 1)
      }
      const rest: number[] = new Array(pieces.length + 1).fill(0)
      for (let j = pieces.length - 1; j >= from; j--) rest[j] = rest[j + 1] + nextExt(pieces[j])
      // the ideal cut sits near the quota but narrow columns waste more than the
      // proportional estimate: probe the straddler and its neighbours
      const want = new Set<number>()
      let q = acc
      for (let j = from; j < pieces.length; j++) {
        const ext = extentIn(pieces[j], c)
        if (q < targetH + 0.01 && q + ext > targetH - 0.01) {
          for (const m of [j - 1, j, j + 1]) if (m >= from && m < pieces.length) want.add(m)
        }
        q += ext
      }
      let best: Cand | null = null
      const better = (x: Cand, y: Cand) =>
        last
          ? Math.max(x.left, x.right) < Math.max(y.left, y.right) - 0.01 ||
            (Math.abs(Math.max(x.left, x.right) - Math.max(y.left, y.right)) <= 0.01 &&
              x.left > y.left + 0.01)
          : Math.abs(x.left - targetH) < Math.abs(y.left - targetH) - 0.01 ||
            (Math.abs(Math.abs(x.left - targetH) - Math.abs(y.left - targetH)) <= 0.01 &&
              x.left > y.left + 0.01)
      const consider = (x: Cand) => {
        if (x.left <= 0.01) return
        if (!best || better(x, best)) best = x
      }
      let a = acc
      for (let j = from; j < pieces.length; j++) {
        const p = pieces[j]
        const ext = extentIn(p, c)
        if (p.cut && p.y > prevCut + 0.01)
          consider({ y: p.y, left: a, right: rest[j], next: j, carry: 0 })
        const table = tableOf(p, c)
        if (table === null) {
          if (want.has(j))
            out?.colWrapRequests?.push({
              blockTop: p.b.top,
              headWidthPx: colWs[c],
              tailWidthPx: colWs[c + 1],
            })
        } else if (table) {
          const minKeep = p.b.widowControl !== false ? 2 : 1
          for (let k = minKeep; k <= table.n - minKeep; k++) {
            const y = p.b.top + table.headH[k]
            if (y <= p.y + 0.01 || y >= endY - 0.01) continue
            const tail = Math.min(table.tailH[k] + trailOf(p.b), p.h)
            consider({
              y,
              left: a + (y - p.y),
              right: tail + rest[j + 1],
              next: j + 1,
              carry: tail,
            })
          }
        }
        a += ext
      }
      consider({ y: endY, left: a, right: 0, next: pieces.length, carry: 0 })
      const pick: Cand = best ?? { y: endY, left: a, right: 0, next: pieces.length, carry: 0 }
      cuts.push(pick.y)
      prevCut = pick.y
      acc = pick.carry
      from = pick.next
    }
    region.entries = [region.entries[0], ...cuts.map((y) => ({ y }))]
    const cutEdges = [startY, ...cuts, endY].map((y) => Math.min(y, contentEnd))
    let maxExtent = 0
    for (let k = 1; k < cutEdges.length; k++)
      maxExtent = Math.max(maxExtent, cutEdges[k] - cutEdges[k - 1])
    region.height = maxExtent
    return maxExtent
  }

  // usable column capacity: the page's footnote separator strip is not placeable
  const capColH = () => colH - pageNoteSepPx - colNoteReserve - pageNoteShift
  // capacity of a fresh page for the CURRENT block: the separator only follows
  // blocks that carry footnotes (empty-page / one-page-height checks). A block
  // of a section other than the page's owner would open that section's first
  // page (startPage: firstContentHeight when titlePg shortens it) unless the
  // section already began above it on this page (startPage: continued)
  const freshColH = () => {
    const g = geomOf(curSection)
    const continued = (midPageStart.get(curSection) ?? Infinity) < blocks[curBi].top - 0.5
    const last = pages[pages.length - 1]
    // a whole push lands in the next column, else on the next page (not a titlePg first page)
    const fresh =
      last?.section === curSection
        ? colIdx + 1 < colCount
          ? colH
          : Math.max(pageCapacityPx(g, false, pageNoAfter(curPageNo, curSection, curSection)), 1)
        : Math.max(
            pageCapacityPx(g, !continued, pageNoAfter(curPageNo, last?.section ?? -1, curSection)),
            1,
          )
    return (
      fresh -
      (curBlockNotes || pendingNoteCarry ? noteSeparatorPx('footnote') : 0) -
      (pendingNoteCarry?.restPx ?? 0)
    )
  }
  // column seams the canvas cannot paint a line cut at push the paragraph
  // whole (see _placeParaBlock). A seamCuts section cuts line by line at a seam
  // inside the page (the mixed-column painter shows the paragraph as one
  // multicol box), a seamTurns one also at the page turn from its last column
  // to the next page's first (the painter's turn shape); a block the painter
  // has no cut shape for (noSeamCut) moves whole at both. Columns of different
  // widths outside a seamCuts section keep their line cuts as before
  // the mixed-column painter moves a table's rows whole from column to column:
  // there a row that fits a column is never split between two
  const placedRows = (rows: TableRowBox[], section: number): TableRowBox[] =>
    colCount > 1 && geomOf(section).seamCuts
      ? rows.map((r) => (r.cantSplit || r.forcedCuts?.length ? r : { ...r, cantSplit: true }))
      : rows
  const noCutColH = (block: BlockBox): (() => number) | undefined => {
    const g = geomOf(curSection)
    const painted = g.seamCuts && !block.noSeamCut && (colIdx + 1 < colCount || g.seamTurns)
    return colCount > 1 && (g.colWidths === undefined || g.seamCuts) && !painted
      ? () => Math.min(capColH(), freshColH())
      : undefined
  }
  // height of a paragraph wrapped whole at the current column's width, when it
  // is measured taller than that: columns of different widths only, and only
  // for a paragraph that carries a wrap table headed by this column's width
  // (one the pass before cut between this column and the next)
  const wholeAtColumnWidth = (b: BlockBox): number | undefined => {
    const ws = geomOf(curSection).colWidths
    if (!ws || colCount <= 1 || !b.colWraps?.length) return undefined
    const w = ws[Math.min(colIdx, ws.length - 1)]
    const table = b.colWraps.find((t) => Math.abs(t.headWidthPx - w) < 0.5)
    if (!table) return undefined
    const whole = table.headH[table.n] + (b.spaceAfterPx ?? 0) + (b.footnoteExtraPx ?? 0)
    return whole < b.height - 0.5 ? whole : undefined
  }
  // whether height h fits in the current column (runaway degrade: everything fits)
  const fits = (h: number): boolean => runaway || usedInCol + h <= capColH() + 0.01
  // whether the current column is empty (just changed columns or at column top)
  const colEmpty = () => usedInCol <= 0.01
  // a fresh top: the column is empty AND nothing sits above it on this page. A
  // continuous section moves its column top below the text above it, so its
  // start is empty but not fresh: a block that does not fit there turns the page
  // instead of running off it (Word: continuous sections that run off a page go
  // onto the next; only a block with nothing above it on the page overflows)
  const freshTop = () => usedInCol <= 0.01 && regionTop <= 0.01
  // whether the current page is entirely blank (guards forced breaks against empty pages)
  // a zero-height break carrier (floating anchor paragraph) still owns its page
  let pagePlaced = false
  const pageBlank = () => colIdx === 0 && regionTop <= 0.01 && usedInCol <= 0.01 && !pagePlaced
  // whether everything placed on the current page so far is empty paragraphs
  // (nothing a float lifted over them could overprint)
  const pageInkless = () =>
    colIdx === 0 &&
    regionTop <= 0.01 &&
    pageFirstBi < curBi &&
    blocks.slice(pageFirstBi, curBi).every((b) => b.emptyPara)
  // a forced section break turns the page when anything sits above it, including
  // a carrier whose collapsed top the section's first block shares
  const pageOccupied = () => blocks[curBi].top > pageStart || pagePlaced
  // place height h (unconditional accumulation)
  let anyContent = false
  const place = (h: number) => {
    usedInCol += h
    anyContent = true
    pagePlaced = true
  }

  // a page's last line runs its auto-multiple leading into the bottom margin, not into notes
  const bottomLead = (lead: number) => (pageNoteSepPx > 0 ? 0 : lead)
  // text columns share one footnote area below them: there the page keeps the plain charge
  const noteStrip: NoteStrip = {
    slackPx: (lead) =>
      !noteSepSpare ? bottomLead(lead) : colCount === 1 ? lead + pageNoteSepPx : lead,
    take: () => {
      noteSepSpare = false
    },
    release: () => {
      if (noteSepSpare && colCount === 1) pageNoteSepPx = 0
      noteSepSpare = false
    },
    roomPx: () => (colCount === 1 && !out?.notePage ? capColH() - usedInCol : -Infinity),
    freshPx: freshColH,
    carry: (rest) => {
      place(Math.max(capColH() - usedInCol, 0))
      pendingNoteCarry = rest
    },
  }

  if (resume?.continued) midPageStart.set(resume.section, -Infinity)
  startPage(resume?.y ?? 0, initSection)

  // precompute keepNext chains (runs of consecutive keepNext blocks; the last block closes the chain)
  // chainStart[i] = chain start index (-1 when not in a chain)
  const chainStart = new Int32Array(blocks.length).fill(-1)
  // blocks of an over-page keepNext chain that its head planned at a column top
  const chainColStarts = new Set<number>()
  // chain blocks planned to keep by splitting: height of the head kept on the current column
  const chainSplits = new Map<number, number>()
  for (let i = 0; i < blocks.length; i++) {
    if (blocks[i].keepNext) {
      let j = i
      while (j < blocks.length - 1 && blocks[j].keepNext) j++
      for (let k = i; k <= j; k++) chainStart[k] = i
      i = j
    }
  }

  // ── Main loop ───────────────────────────────────────────────────────────────
  for (let bi = 0; bi < blocks.length; bi++) {
    const block = blocks[bi]
    curBi = bi
    curBlockNotes = (block.footnoteExtraPx ?? 0) > 0
    noteSepSpare = curBlockNotes && !pageNoteSepPx
    if (curBlockNotes) pageNoteSepPx = noteSeparatorPx('footnote')
    const hung = blocks[bi - 1]
    if (hung?.sideFloatBottom !== undefined) {
      // the hung block's height swallows an applied spacer: measure from the natural top
      const carried = block.carryAppliedPx ?? 0
      const hang = hung.sideFloatBottom - (block.top - carried)
      if (hang > 0 && fits(hang + SIDE_HANG_CLEAR_PX - carried))
        sideHangBottom = Math.max(sideHangBottom, hung.sideFloatBottom)
    }
    // off the drawing the carried block may fit again; dropping the carry would put it back
    // beside it — unless it fits there too: beside the drawing it grows by the hang at most.
    // The hang stays armed: a later turn at the block's top re-emits the carry like the spacer-less pass
    if (
      block.carryAppliedPx &&
      sideHangBottom > block.top - block.carryAppliedPx + 0.5 &&
      (block.section ?? curSection) === curSection &&
      !colEmpty() &&
      !(pendingBreak || block.breakBefore || pendingExtraBreaks || block.extraBreaksBefore) &&
      !(pendingColBreak || block.colBreakBefore)
    ) {
      const natural = block.top - block.carryAppliedPx
      const besideH =
        block.height + (sideHangBottom - natural) + (block.lineBoxes?.[0]?.height ?? 0)
      if (!fits(besideH - block.carryAppliedPx)) {
        const pad = block.padBeforePx ?? 0
        startPage(block.top + pad, curSection)
        usedInCol -= pad
      }
    }

    // section change
    const bSection = block.section ?? curSection
    if (bSection !== curSection) {
      // sections crossed without any measured block (a lone sectPr paragraph
      // renders as a zero-height chip) still claim their own page in Word:
      // break once per crossed next-page boundary
      let claimed = false
      for (let s = curSection + 1; s < bSection; s++) {
        const gs = geomOf(s)
        if (gs.forceBreak && (pageOccupied() || emptySectionClaimsPage(s))) {
          startPage(breakY(block.top), s)
          claimed = true
        }
      }
      const g = geomOf(bSection)
      const newCols = colsOf(bSection)
      curSection = bSection
      // a page is laid out with the geometry of the section it begins in (Word,
      // prod-sas 043/087): a section change mid-page keeps the page's capacity
      // (contentH only moves in startPage); a section starting on a blank page
      // that overflow opened (not one an empty section claimed, nor one already
      // holding the previous section's float) takes it over
      if (g.forceBreak && (pageOccupied() || emptySectionClaimsPage(bSection))) {
        startPage(breakY(block.top), bSection)
      } else if (pageBlank() && !claimed && pageFloatBottom <= 0) {
        const page = pages[pages.length - 1]
        page.section = bSection
        delete page.continued
        page.regions.pop()
        curPageNo = pageNoAfter(prevPageNo, pages[pages.length - 2]?.section ?? -1, bSection)
        contentH = Math.max(pageCapacityPx(g, true, curPageNo), 1)
        openRegion(block.top, bSection)
      } else if (newCols !== colCount || (colCount > 1 && !g.colBreakStart && !g.forceBreak)) {
        // continuous section closing a multi-column region (a column-count change,
        // or the same columns again — the "balance columns" idiom): balance the
        // closed region (Word), then open a new region in the remaining page
        // height; if the page is used up, turn the page. An unbalanced region ends at its
        // tallest column's content, NOT the full column height: a short
        // letterhead row split by an explicit column break must not eat the
        // page (prod100r3/45 lost its whole first page to a 2-line region) —
        // natural overflow still yields a full first-column segment.
        const balancedH = tryBalanceRegion(bi, block.top)
        const region = pages[pages.length - 1].regions.at(-1)
        const entries = region?.entries ?? []
        // a column ends at its last block's content: the trailing whitespace a
        // block carries is the next block's space-before, which belongs where
        // that block lands — dropped at a column top, kept above the closing
        // block (closeGap) so the next section's first paragraph keeps its
        // space-before even when the last column is not the tallest
        const edges = [...entries.map((e) => e.y), block.top]
        const extents = edges.slice(1).map((end, k) => {
          const start = edges[k]
          let bottom = start
          for (let i = regionStartBi; i < bi; i++) {
            const b = blocks[i]
            if (b.floated) continue
            if (b.top >= end - 0.01 || b.top + b.height <= start + 0.01) continue
            bottom = Math.max(bottom, Math.min(b.top + b.height - (b.spaceAfterPx ?? 0), end))
          }
          return bottom - start
        })
        const segMax = entries.length ? Math.max(...extents) : usedInCol
        let prev: BlockBox | undefined
        for (let i = bi - 1; i >= regionStartBi && !prev; i--)
          if (!blocks[i].floated) prev = blocks[i]
        const closeGap =
          prev && prev.top + prev.height >= block.top - 0.01
            ? Math.max(0, Math.min(prev.spaceAfterPx ?? 0, block.top - prev.top))
            : 0
        if (balancedH !== null && region) region.height = segMax
        const regionBottom =
          regionTop + (balancedH !== null ? segMax : Math.min(Math.max(segMax, 0), colH)) + closeGap
        if (regionBottom >= contentH - 1) {
          startPage(block.top, bSection)
        } else {
          if (!g.forceBreak) midPageStart.set(bSection, block.top)
          regionTop = regionBottom
          openRegion(block.top, bSection)
        }
      } else {
        // single column kept, or nextColumn into a same-count section: the flow
        // continues in the current region, advancing one column at the boundary (no-op at a column top)
        if (!g.forceBreak) midPageStart.set(bSection, block.top)
        if (g.colBreakStart && !colEmpty()) {
          regionBroke = true
          newColumn(block.top, bSection)
        }
      }
    }

    // pageBreakBefore (highest priority: force a new page before this block; mid-column breaks also turn the page directly)
    // a pending w:br plus this block's own leading w:br are two distinct break
    // characters: both turn the page, leaving a deliberate blank sheet between
    const doubleBreak = pendingBreak && block.breakBeforeBr && !pageBlank()
    if (doubleBreak) startPage(breakY(block.top), curSection)
    // a leading w:br on the document's first content still breaks (Word keeps the
    // blank first page); breaks landing on a later blank page stay suppressed
    if (
      (pendingBreak || block.breakBefore) &&
      (doubleBreak ||
        pendingForce ||
        !pageBlank() ||
        (block.breakBeforeBr && !anyContent && pages.length === 1 && !resume))
    ) {
      startPage(breakY(block.top), curSection)
    }
    // further break characters in either run always turn the page (Word keeps
    // one blank sheet per extra break, e.g. two Ctrl+Enter in a row)
    const extraBreaks = pendingExtraBreaks + (block.extraBreaksBefore ?? 0)
    for (let k = 0; k < extraBreaks; k++) startPage(breakY(block.top), curSection)
    pendingBreak = false
    pendingForce = false
    pendingExtraBreaks = 0
    // column break: change column (turn the page on the last column); no-op at column top
    if ((pendingColBreak || block.colBreakBefore) && !colEmpty()) {
      regionBroke = true
      newColumn(block.top, curSection)
    }
    pendingColBreak = false

    // overflow advancement for this block: a non-reflowable block (table/textbox)
    // never advances into a column narrower than itself — Word turns the page
    // instead (explicit column breaks above are honored regardless)
    const advance =
      block.fixedWidthPx === undefined
        ? newColumn
        : (y: number, section: number, headerH = 0, headerTop = 0) => {
            const ws = geomOf(section).colWidths
            if (
              colIdx + 1 < colCount &&
              ws &&
              (ws[colIdx + 1] ?? Infinity) < block.fixedWidthPx! - 0.5
            ) {
              startPage(y, section, headerH, headerTop)
            } else {
              newColumn(y, section, headerH, headerTop)
            }
          }
    // a natural break opens the column below the block's padded space-before
    // (Word drops it there), so the pad costs the fresh column no capacity
    const advancePastPad = (): void => {
      const pad = block.padBeforePx ?? 0
      advance(block.top + pad, curSection)
      usedInCol -= pad
    }

    // CSS-floated block (wrapped image / w:tblpPr table): following block boxes
    // stack ignoring it (only their line boxes shorten), so it consumes no column
    // height — counting it would double-book the overlap and break pages early
    // A floating table that does not fit splits at row boundaries (Word); only
    // a row taller than a page defeats that: report the table for in-flow
    // rendering, where the row itself page-breaks (a zero-height float would
    // clip everything past the first page).
    let flowing = false
    if (block.floatTable && out?.floatFlows) {
      const rows = block.tableRows
      flowing =
        block.height > contentH + 0.01 &&
        !!rows?.length &&
        rows.some((r) => !r.vMergeContinue && r.height > contentH + 0.01)
      if (flowing) out.floatFlows.push({ blockTop: block.top })
    }

    // page/margin-anchored w:tblpY: shift the float to its target Y on the
    // page it lands on. Never up past content already placed (flow position
    // is the floor, like the X clamp keeping floats on the page) — except at
    // a page top, where the table may hang into the top margin like Word's
    // page-anchored cover blocks; empty paragraphs above it hold nothing it
    // could overprint, so they count as a page top too (Word pins the table
    // at its page Y with the blank lines under it). A table about to flow
    // gets no shift: the flowed pass could not strip it and would not re-run.
    const pageRelShift = (): number => {
      const topPx = geomOf(curSection).topPx ?? 0
      const pageRel = block.pageRelVAnchor === 'page'
      const spanH = pageRel ? (geomOf(curSection).pageHeightPx ?? topPx + contentH) : contentH
      const spec = block.pageRelVSpec
      const alignY = spec ? alignedOffset(spec, spanH, block.height) : block.pageRelVyPx!
      const target = pageRel ? alignY - topPx : alignY
      // single-column pages: the float's measured top is where CSS puts it
      // (below an earlier float it stacked under); the virtual flow position
      // stands in where columns make the DOM column-agnostic
      const flowY = colCount === 1 ? block.top - pageStart : regionTop + usedInCol
      const dy = target - flowY
      if (dy >= 0) return dy
      return pageBlank() || pageInkless() ? Math.max(dy, pageRel ? -topPx - flowY : -flowY) : 0
    }

    if (block.floated) {
      // whole-row cuts only: an in-row cut would leave the continuation where
      // it is in the DOM, and the wrapping text follows the real box
      const splitRows =
        block.floatTable && !flowing && block.tableRows?.length
          ? block.tableRows.map(
              ({ height, cantSplit, isHeader, vMergeContinue, minHPx, notesPx }) => ({
                height,
                cantSplit,
                isHeader,
                vMergeContinue,
                minHPx,
                notesPx,
              }),
            )
          : undefined
      // the table opens on the next page when not even its first row (with the
      // leading header rows) fits the remainder
      const leadH =
        splitRows && !block.floatPushWhole ? floatLeadHeight(splitRows, contentH) : block.height
      // a float lifted into the previous anchor's band needs only the part below the flow position
      const leadNeed =
        block.lifted && colCount === 1
          ? Math.max(0, block.top - pageStart + leadH - usedInCol)
          : leadH
      const pageRelShifts = block.pageRelVyPx !== undefined && !flowing
      // a lifted float turns the page at its flow position, not at its lifted
      // visual top; a page-anchored float that lifts over blank lines fits
      // from its lifted top (Word keeps the picture on their page)
      const lift = pageRelShifts ? Math.min(pageRelShift(), 0) : 0
      // legacy layout never turns the page for a side-wrapped picture's own height
      // (it overflows the bottom margin); only an anchor line pushed below a
      // column-wide picture past the body turns it (probe 2026-11-03)
      const sidePicture = !!block.floatPicture && !pageRelShifts
      const anchorDy = block.anchorDyPx ?? 0
      const legacyPicture = sidePicture && !block.modernFloatTurn
      const blocksColumn =
        (block.widthPx ?? block.fixedWidthPx ?? 0) >=
        (geomOf(curSection).contentWidth ?? Infinity) - WRAP_SLIVER_PX
      const next = blocks[bi + 1]
      const anchorLineH = next?.emptyPara && !next.floated ? next.height : 0
      const legacyTurn = blocksColumn && !fits(anchorDy + block.height + anchorLineH)
      if ((legacyPicture ? legacyTurn : !fits(leadNeed + lift)) && !colEmpty()) {
        advance(
          block.lifted && colCount === 1 ? pageStart + regionTop + usedInCol : block.top,
          curSection,
        )
      }
      let floatDy = 0
      if (pageRelShifts) {
        floatDy = pageRelShift()
        out?.floatVShifts?.push({ blockTop: block.top, dyPx: floatDy })
      } else if (sidePicture) {
        // pulled up to the body bottom (Word 2013+) or the paper edge (legacy), never above the column top
        const slack = block.modernFloatTurn ? 0 : bottomSlack()
        const over = usedInCol + anchorDy + block.height - capColH()
        const pullUp = Math.max(0, Math.min(over - slack, usedInCol + anchorDy))
        if (pullUp > 0.5) {
          floatDy = -pullUp
          out?.floatPullUps?.push({ blockTop: block.top, dyPx: floatDy })
        }
        if (over - pullUp > 0.01) {
          pendingBandBottom = Math.max(
            pendingBandBottom,
            block.top + anchorDy + floatDy + block.height,
          )
          pendingBandCarry = true
        }
      }
      pageFloatBottom = Math.max(pageFloatBottom, block.top + anchorDy + floatDy + block.height)
      if (splitRows && !fits(floatDy + block.height)) {
        // Word: the portions before the last page fill their pages alone (the
        // anchor paragraph moves with the last portion), so they charge the
        // column like in-flow rows; the last portion is the float proper and
        // charges nothing — the wrapping text beside it carries the extent
        const used0 = usedInCol
        place(floatDy)
        const cutYs: number[] = []
        _placeTable(
          { ...block, top: block.top + floatDy },
          splitRows,
          freshColH(),
          fits,
          place,
          () => Math.max(capColH() - usedInCol, 0),
          colEmpty,
          (y, section, headerH = 0) => {
            advance(y, section, headerH, block.top)
            cutYs.push(y)
          },
          curSection,
        )
        if (cutYs.length > 0) place(-usedInCol)
        else place(used0 - usedInCol)
        // the page turns reset the float bottom: the last portion still reaches
        // the table's bottom on the closing page
        pageFloatBottom = Math.max(pageFloatBottom, block.top + floatDy + block.height)
        // a turn at the table's own top is the whole-table push above, not a split
        const cuts = cutYs.filter((y) => y > block.top + floatDy + 0.5)
        if (cuts.length > 0) {
          out?.floatSplits?.push({
            blockTop: block.top,
            dyPx: floatDy,
            cutYs: cuts,
            carryPx: cuts[cuts.length - 1] - block.top,
          })
        }
      } else {
        place(0)
      }
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    // in-flow wrapTopAndBottom band with a page/margin Y (wp:posOffset or
    // wp:align): the same target as a float, applied as the band's top margin,
    // so the shift is flow height (probe 2026-10-29: the band at the margin
    // top, the paragraphs above the anchor flow below it)
    if (block.pageRelVyPx !== undefined && !block.floated) {
      const dy = pageRelShift()
      out?.floatVShifts?.push({ blockTop: block.top, dyPx: dy })
      usedInCol += dy - (block.pageRelVApplied ?? 0)
    }

    // column-spanning wrap band (anchored box): Word keeps the box on its
    // anchor's page and lets it overflow the bottom margin. Fill the rest of
    // the column instead of pushing the whole band — unless not even the
    // anchor line fits, which moves the anchor (and its box) like Word.
    if (block.bandKeep && !fits(block.height)) {
      if (!fits(BAND_KEEP_MIN_H) && !colEmpty()) advance(block.top, curSection)
      const bandBottom = Math.max(block.top + block.height, block.floatBottom ?? 0)
      pageFloatBottom = Math.max(pageFloatBottom, bandBottom)
      if (!fits(block.height)) pendingBandBottom = Math.max(pendingBandBottom, bandBottom)
      place(Math.min(block.height, Math.max(capColH() - usedInCol, 0)))
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    // break-only paragraph: Word places its break line like any other line — it
    // must fully fit below the preceding content (including that content's
    // space-after; nothing is handed back and nothing overflows the bottom
    // margin), else the whole line moves down and opens a deliberate blank page
    // (Word probe 20260901: an exact-12pt break line fits at exactly 12pt
    // remaining and blanks at 11pt; 13pt remaining minus an 8pt trailing
    // space-after still blanks). breakOnlyLineH already excludes the auto
    // line-spacing multiplier, the part Word never charges at the page bottom.
    if (block.breakOnlyLineH !== undefined) {
      if (!fits(block.breakOnlyLineH) && !pageBlank()) startPage(block.top, curSection)
      place(block.height)
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    // a section's closing paragraph that holds nothing but anchored drawings
    // stays on its page when its mark line no longer fits: Word lets the line
    // overflow the bottom margin and opens the next page with the next section
    // (probe 2026-10-13; a plain anchor-only paragraph still moves whole, and
    // one with text or an inline picture opens a page of its own)
    if (block.anchorOnly && colIdx === colCount - 1 && !colEmpty()) {
      const sec = block.section ?? curSection
      const nextSec = blocks[bi + 1]?.section
      const closesSection = nextSec !== undefined && nextSec > sec && geomOf(sec + 1).forceBreak
      const textH = block.height - (block.spaceAfterPx ?? 0) - (block.lineLeadPx ?? 0)
      if (closesSection && !fits(textH)) {
        place(Math.min(block.height, Math.max(capColH() - usedInCol, 0)))
        queueBreakAfter(block)
        continue
      }
    }

    // a lifted table (negative text-relative w:tblpY) starts above the previous
    // block's bottom, so hand the overlap back: the column is charged only the
    // flow the table really advances. At the top of a page whose start lies
    // below the table's visual top, the part above the start hangs into the top
    // margin (free as in Word, no further than the margin); a page opened at the
    // table's own top holds the whole table in its content box
    if (block.liftPx) {
      if (!colEmpty()) place(-block.liftPx)
      else if (
        colIdx === 0 &&
        regionTop <= 0.01 &&
        block.top < pageStart &&
        block.top + block.liftPx >= pageStart
      ) {
        // the same window applyLiftTops opens: the hang is at most the lift
        const hang = pageStart - block.top
        place(-Math.min(hang, geomOf(curSection).topPx ?? hang))
      }
    }

    // a text-anchored floating table flowed inline still turns the page whole
    // when it does not fit the rest of it (Word; it then splits from the fresh
    // page like any table)
    if (block.floatPushWhole && !colEmpty() && !fits(block.height)) startPage(block.top, curSection)

    // side-wrapped drawings of an anchor paragraph: Word 2013+ pulls one passing the
    // body bottom up to end there and turns the page when it is taller than the room
    // left; legacy layout overflows the bottom margin (pull-up at the paper edge).
    // The page window reaches the drawing so a later turn cannot clip it.
    if (block.floatKeepWhole && block.floatBottom !== undefined && block.floatMaxH !== undefined) {
      const boxTop = block.floatBottom - block.top - block.floatMaxH
      const over = () => usedInCol + (block.floatBottom! - block.top) - capColH()
      if (block.modernFloatTurn && over() > 0.01 && !colEmpty() && !fits(block.floatMaxH)) {
        startPage(breakY(block.top), curSection)
      }
      const slack = block.modernFloatTurn ? 0 : bottomSlack()
      const pullUp = Math.max(0, Math.min(over() - slack, usedInCol + boxTop))
      if (pullUp > 0.5) out?.floatPullUps?.push({ blockTop: block.top, dyPx: -pullUp })
      const bottom = block.floatBottom - pullUp
      pageFloatBottom = Math.max(pageFloatBottom, bottom)
      if (over() - pullUp > 0.01) {
        pendingBandBottom = Math.max(pendingBandBottom, bottom)
        pendingBandCarry = true
      }
    }

    if (chainColStarts.has(bi) && !colEmpty()) advancePastPad()
    const plannedHead = chainSplits.get(bi)
    if (plannedHead !== undefined) {
      placeSplit(block, plannedHead)
      continue
    }

    // ── Tables: row-level page breaking ────────────────────────────────────
    if (block.tableRows && block.tableRows.length > 0) {
      const chargedNotes = _placeTable(
        block,
        placedRows(block.tableRows, curSection),
        freshColH(),
        fits,
        place,
        () => Math.max(capColH() - usedInCol, 0),
        colEmpty,
        advance,
        curSection,
        out?.rowFills
          ? (row, targetPx, extraPx, padPx) =>
              out.rowFills!.push({
                blockTop: block.top,
                row,
                targetPx,
                ...(extraPx ? { extraPx } : {}),
                ...(padPx !== undefined ? { padPx } : {}),
              })
          : undefined,
        out?.rowSplits
          ? (row, rules, cuts) => out.rowSplits!.push({ blockTop: block.top, row, rules, cuts })
          : undefined,
      )
      if (block.spaceAfterPx) place(block.spaceAfterPx) // space after the table (may overflow into the bottom margin)
      // in-table footnote refs: the reservation (in the block height) still
      // consumes capacity — the part not already charged to the rows' pages
      const restNotes = (block.footnoteExtraPx ?? 0) - chargedNotes
      if (restNotes > 0) place(restNotes)
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    // single line taller than its column (oversized inline picture): Word
    // starts it at a fresh column top and overflow-clips it at the column
    // bottom instead of flowing on; the renderer bakes the clip from
    // out.oversizeClips, so the measured height converges to the capacity
    if (block.oversizeLineH !== undefined) {
      // a keepNext chain placed just above must keep its anchor: stay and clip
      // into the remainder (the chain head already pushed the pair together)
      const keptWithPrev = bi > 0 && blocks[bi - 1].keepNext === true
      // a column below a continuous break is not a fresh top: move on until one is
      for (
        let turns = 0;
        !keptWithPrev &&
        !freshTop() &&
        !fits(block.height - (block.spaceAfterPx ?? 0)) &&
        turns < 64;
        turns++
      ) {
        advance(block.top, curSection)
      }
      out?.oversizeClips?.push({
        blockTop: block.top,
        clipPx: Math.max(capColH() - usedInCol, 1),
      })
      place(block.height)
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    // ── Paragraph line-level placement ────────────────────────────────────
    const lineBoxes = block.lineBoxes
    const hasLines = lineBoxes && lineBoxes.length > 0
    const widowOn = block.widowControl !== false
    const spaceBeforePx = block.spaceBeforePx ?? 0
    const spaceAfterPx = block.spaceAfterPx ?? 0

    // keepNext chain (a keepNext on the document's last block has no anchor — plain placement)
    // checked before keepLines: Word heading styles carry both, and the chain decides the page push
    // a forced break inside the paragraph overrides keepNext/keepLines (Word
    // turns the page there regardless), so such blocks take plain placement
    const innerBroken = (b: BlockBox) => (b.innerBreaks?.length ?? 0) > 0
    if (block.keepNext && !innerBroken(block) && chainStart[bi] === bi && bi < blocks.length - 1) {
      // chain tail: the last keepNext=true block (excluding the anchor block)
      const chainEnd = (() => {
        let j = bi
        while (j < blocks.length - 1 && blocks[j].keepNext) j++
        // j is now the first non-keepNext block (the anchor)
        // the chain tail is j-1 (the last keepNext block), while j is the anchor (next paragraph)
        // note: the while loop stops at j < length-1, so if the chain tail is at document end, j = length-1
        return j
      })()
      // chainEnd now points at the first non-keepNext block (the anchor), e.g. block[56]
      // the actual keepNext chain is bi..chainEnd-1; the anchor is chainEnd
      const lastKeepNextIdx = chainEnd - 1 // last keepNext block

      // a pageBreakBefore inside the chain truncates it (highest priority); so
      // does a forced section start: a keepNext on the previous section's last
      // paragraph cannot pull the next section back onto its page (Word)
      const forcedSectStart = (k: number) => {
        const sec = blocks[k]?.section ?? 0
        return k > 0 && sec !== (blocks[k - 1].section ?? sec) && !!geomOf(sec).forceBreak
      }
      // a trailing w:br on a chain block ends the chain the same way (Word turns
      // the page there, so the block cannot keep with the next one)
      let effectiveChainEnd = lastKeepNextIdx
      for (let k = bi; k <= lastKeepNextIdx; k++) {
        if (k > bi && (blocks[k].breakBefore || innerBroken(blocks[k]) || forcedSectStart(k))) {
          effectiveChainEnd = k - 1
          break
        }
        if (blocks[k].breakAfter) {
          effectiveChainEnd = k
          break
        }
      }
      // the keepNext blocks after the cut form their own chain
      if (effectiveChainEnd < lastKeepNextIdx)
        chainStart.fill(effectiveChainEnd + 1, effectiveChainEnd + 1, chainEnd + 1)
      // the anchor is the block after the (possibly truncated) chain; one that
      // breaks the page itself is handled independently
      const anchorIdx = effectiveChainEnd + 1
      const anchorBlock = blocks[anchorIdx]
      const anchorHasBreak =
        (anchorBlock?.breakBefore ?? false) ||
        forcedSectStart(anchorIdx) ||
        !!blocks[effectiveChainEnd].breakAfter

      // compute the chain height (keepNext blocks) + the anchor's demand
      let chainH = 0
      for (let k = bi; k <= effectiveChainEnd; k++) chainH += blocks[k].height

      // anchor demand: the chain keeps only with the anchor's first line (first 2
      // with widow control on — Word's orphan minimum); the anchor is not part of
      // the atomic unit and flows normally after the chain. Exceptions: keepLines
      // anchors follow whole; table anchors count their first row (Word keeps the
      // heading with the table head, not the whole table)
      let anchorNeedH = 0
      if (!anchorHasBreak && anchorBlock) {
        const aLines = anchorBlock.lineBoxes
        if (anchorBlock.keepLines)
          anchorNeedH = anchorBlock.height - (anchorBlock.spaceAfterPx ?? 0)
        else if (anchorBlock.tableRows?.length) {
          const head = anchorBlock.tableRows[0]
          anchorNeedH = tableOpenDemand(
            anchorBlock,
            placedRows(anchorBlock.tableRows, curSection),
            freshColH(),
            !!out?.rowSplits,
          )
          // the head row's notes open the page's footnote area: the table will
          // charge that separator strip, so the chain must demand it too
          if (head.notesPx && !pageNoteSepPx) anchorNeedH += noteSeparatorPx('footnote')
        } else if (anchorBlock.oversizeLineH !== undefined) {
          // an oversized anchor clips to whatever remains below the chain, so it
          // demands the rest of a fresh column: the chain pushes and the pair
          // shares the page (Word keeps the heading above the clipped picture).
          // The 0.5 keeps chainH + need inside the raw <= freshColH guard below.
          anchorNeedH = Math.max(freshColH() - chainH - 0.5, 0)
        } else if (aLines?.length) {
          const need = keepDemandLines(anchorBlock.widowControl !== false, aLines.length)
          anchorNeedH = anchorBlock.spaceBeforePx ?? 0
          for (let li = 0; li < need; li++) anchorNeedH += aLines[li].height
        } else {
          // no line data: a single-line anchor never gets any (no break points),
          // so demand its text height; its space-after may overflow the bottom
          anchorNeedH = anchorBlock.height - (anchorBlock.spaceAfterPx ?? 0)
        }
      }

      // Word probes 2026-10-14 / corpus 2026-10-27: keepNext binds only a
      // block's last line to the next block's first lines, whatever the chain's
      // total height. A block that cannot keep pulls the chain blocks sharing
      // its column along to a fresh column; once that run opens the column the
      // keep is dropped there and the chain fills the page. A paragraph the
      // widow rules let split keeps by splitting instead of moving (even when
      // the whole chain would fit a fresh page). A block opening a column heads
      // the rest of the chain itself (same state as a pass resumed at that page).
      const openColumnAt = (k: number) => {
        chainColStarts.add(k)
        reheadChain(k)
      }
      const firstLinesOf = (b: BlockBox): number => {
        if (b.tableRows?.length)
          return tableOpenDemand(
            b,
            placedRows(b.tableRows, curSection),
            freshColH(),
            !!out?.rowSplits,
          )
        const ls = b.lineBoxes
        if (b.keepLines || !ls?.length) return b.height - (b.spaceAfterPx ?? 0)
        const need = keepDemandLines(b.widowControl !== false, ls.length)
        let h = b.spaceBeforePx ?? 0
        for (let li = 0; li < need; li++) h += ls[li].height
        return h
      }
      // line data is sampled only for page-edge blocks; a chain block whose
      // natural position straddles the bottom never lies on a page edge once
      // the chain moves, so ask for its lines and decide on the next pass
      const requestLines = (b: BlockBox) => {
        if (!b.lineBoxes && b.el && !b.tableRows && !b.keepLines && b.oversizeLineH === undefined)
          out?.lineRequests?.add(b)
      }
      const splitHead = (b: BlockBox, room: number): number | undefined => {
        const ls = b.lineBoxes
        const minL = b.widowControl !== false ? 2 : 1
        if (b.keepLines || b.footnoteExtraPx || b.oversizeLineH !== undefined) return undefined
        requestLines(b)
        if (!ls || ls.length < 2 * minL) return undefined
        let h = b.spaceBeforePx ?? 0
        let n = 0
        for (; n < ls.length - minL && h + ls[n].height - keptLead(b) <= room + 0.01; n++)
          h += ls[n].height
        if (n < minL || b.height - h > freshColH()) return undefined
        return h
      }
      // height of a block's head when only its last widow-minimum lines leave
      // with the block after it; undefined when it may not split that way
      const splitTail = (b: BlockBox): number | undefined => {
        const ls = b.lineBoxes
        const minL = b.widowControl !== false ? 2 : 1
        if (b.keepLines || b.footnoteExtraPx || b.oversizeLineH !== undefined) return undefined
        requestLines(b)
        if (!ls || ls.length < 2 * minL) return undefined
        let h = b.spaceBeforePx ?? 0
        for (let n = 0; n < ls.length - minL; n++) h += ls[n].height
        return b.height - h > freshColH() ? undefined : h
      }
      // a column of a region opened mid-page (continuous column change) is no
      // fresh column: Word keeps the chain together there and moves it on until
      // a column at the page top takes it (probe 2026-12-05: a keepNext heading
      // 50px above the footer in a two-column region opens the next page with
      // its paragraph instead of staying alone in the left column)
      const fullCol = () => regionTop <= 0.01
      let avail = capColH() - usedInCol
      // the column `avail` measures ends in a footnote area (bottomLead)
      let availNoted = pageNoteSepPx > 0
      const keptLead = (b: BlockBox | undefined) => (availNoted ? 0 : (b?.lineLeadPx ?? 0))
      const freshAvail = () => {
        availNoted = curBlockNotes
        return freshColH()
      }
      let used = 0
      let colTop = colEmpty() && fullCol()
      let segStart = bi
      chain: for (let k = bi; k <= effectiveChainEnd; k++) {
        const b = blocks[k]
        const next = k < effectiveChainEnd ? blocks[k + 1] : undefined
        const demand = next ? firstLinesOf(next) : anchorNeedH
        const last = demand > 0 ? (next ?? anchorBlock) : b
        for (;;) {
          if (used + b.height + demand - keptLead(last) <= avail + 0.01) {
            used += b.height
            continue chain
          }
          // a line-less next block demands its whole height: its real first
          // lines may fit, so sample it too
          if (next) requestLines(next)
          const head = splitHead(b, avail - used)
          if (head !== undefined) {
            chainSplits.set(k, head)
            avail = freshAvail()
            used = b.height - head
            colTop = true
            segStart = k + 1
            continue chain
          }
          if (colTop) break
          // keepNext binds the previous block's last line to this one: before
          // the run moves, the nearest earlier block the widow rules let split
          // gives up its last lines instead (Word: a 4-line paragraph splits
          // 2 + 2 ahead of a 3-line one that cannot split, corpus 2026-10-28)
          let tailed = false
          for (let j = k - 1; j >= segStart; j--) {
            const head = splitTail(blocks[j])
            if (head === undefined) continue
            chainSplits.set(j, head)
            avail = freshAvail()
            used = blocks[j].height - head
            for (let i = j + 1; i < k; i++) used += blocks[i].height
            colTop = true
            segStart = j + 1
            tailed = true
            break
          }
          if (tailed) continue
          // the run sharing this column moves to a fresh one and tries again
          if (segStart > bi) {
            openColumnAt(segStart)
            break chain
          }
          // the chain head opens the column: its padded space-before is dropped
          const moved = !colEmpty() || !fullCol()
          if (moved) advancePastPad()
          avail = fullCol() ? freshAvail() : capColH()
          used = moved ? -(block.padBeforePx ?? 0) : 0
          for (let j = bi; j < k; j++) used += blocks[j].height
          colTop = fullCol()
        }
        // the run already opens its column: the keep is dropped here
        if (used + b.height - (b.spaceAfterPx ?? 0) - keptLead(b) <= avail + 0.01) {
          used += b.height
          segStart = k + 1
          colTop = false
          continue
        }
        if (used > 0.01) {
          openColumnAt(k)
          break
        }
        avail = freshAvail()
        used = b.height
        colTop = true
        segStart = k
      }
      const headSplit = chainSplits.get(bi)
      if (headSplit !== undefined) {
        placeSplit(block, headSplit)
        continue
      }
      if (!block.keepLines) {
        // place the chain head block
        _placeParaBlock(
          block,
          hasLines ? lineBoxes! : null,
          widowOn,
          spaceBeforePx,
          spaceAfterPx,
          freshColH(),
          fits,
          place,
          colEmpty,
          advance,
          curSection,
          colCount > 1,
          (y, section) => startPage(breakY(y), section),
          noCutColH(block),
          noteStrip,
        )
        noteStrip.release()
        queueBreakAfter(block)
        if (block.colBreakAfter) pendingColBreak = true
        continue
      }
      // keepLines head falls through to the keepLines branch (must not split)
    }

    // keepLines: the whole paragraph must stay on one page (one column in
    // multi-column layout). Like any paragraph, only its text must fit: the
    // trailing space-after may overflow into the bottom margin (Word probe
    // 2026-09-05, sas2 079 p5)
    if (block.keepLines && !innerBroken(block)) {
      const textH = () => block.height - spaceAfterPx - bottomLead(block.lineLeadPx ?? 0)
      for (
        let turns = 0;
        !fits(textH()) && textH() <= freshColH() && !freshTop() && turns < 64;
        turns++
      ) {
        advancePastPad()
      }
      if (!fits(textH())) {
        // paragraph exceeds one page: hard line-level cut (best effort)
        if (hasLines) {
          _hardCutLines(
            block,
            lineBoxes!,
            spaceBeforePx,
            spaceAfterPx,
            fits,
            place,
            colEmpty,
            advance,
            curSection,
          )
        } else {
          // no line data: hard pixel cuts consuming the remainder column by
          // column. (Retesting the full block height after each turn never
          // fits a block taller than one column and used to loop forever.)
          let offset = 0
          while (block.height - offset > capColH() - usedInCol + 0.01 && !runaway) {
            offset += Math.max(capColH() - usedInCol, 1)
            advance(block.top + Math.min(offset, block.height), curSection)
          }
          place(block.height - offset)
        }
      } else {
        place(block.height)
      }
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    // a paragraph the pass before cut between two columns of different widths
    // is still wrapped for both: its tail lines are as narrow as the next
    // column's, so it measures taller than it is at this column's width. Whole
    // at this width it may fit here (its wrap table knows that height), and
    // then it stays whole: cut again by its measured lines it would keep a
    // cut it does not need for good
    const wholeHere = hasLines ? wholeAtColumnWidth(block) : undefined
    if (
      wholeHere !== undefined &&
      !block.innerBreaks?.length &&
      fits(wholeHere - spaceAfterPx - (block.lineLeadPx ?? 0))
    ) {
      place(wholeHere)
      queueBreakAfter(block)
      if (block.colBreakAfter) pendingColBreak = true
      continue
    }

    // ordinary block (incl. mid/tail keepNext chain blocks; chain constraints were handled by the chain head)
    _placeParaBlock(
      block,
      hasLines ? lineBoxes! : null,
      widowOn,
      spaceBeforePx,
      spaceAfterPx,
      freshColH(),
      fits,
      place,
      freshTop,
      advance,
      curSection,
      colCount > 1,
      (y, section) => startPage(breakY(y), section),
      noCutColH(block),
      noteStrip,
    )
    noteStrip.release()
    queueBreakAfter(block)
    if (block.colBreakAfter) pendingColBreak = true
  }

  // a trailing page break keeps its deliberate blank last page (Word: the final
  // paragraph mark lands after the break; LO dropping it is tdf#99090); a trailing
  // column break advances the same way (new page when the last column is used)
  if (pendingBreak) {
    for (let k = 0; k <= pendingExtraBreaks; k++) startPage(Math.max(total, pageStart), curSection)
  } else if (pendingColBreak && !colEmpty()) {
    newColumn(Math.max(total, pageStart), curSection)
  }
  // the document's last note runs on to a page of its own
  if (pendingNoteCarry) startPage(Math.max(total, pageStart), curSection)

  // ── Output: flatten column starts into ranges, aggregate by page (pages with cols>1 regions get regions attached) ──
  const flat: ColEntry[] = []
  for (const p of pages) for (const r of p.regions) for (const e of r.entries) flat.push(e)
  const flowEnd = Math.max(total, pageStart)
  const endOf = new Map<ColEntry, number>()
  flat.forEach((e, i) => endOf.set(e, i + 1 < flat.length ? flat[i + 1].y : flowEnd))
  if (out) {
    out.runaway = runaway
    out.rowSplitOverflows = rowSplitOverflows
  }

  return pages.map((p) => {
    const entries = p.regions.flatMap((r) => r.entries)
    const first = entries[0]
    const multiCol = p.regions.length > 1 || p.regions.some((r) => r.cols > 1)
    const last = p.regions[p.regions.length - 1]
    const lastExtent = Math.min(
      last.height,
      Math.max(...last.entries.map((e) => endOf.get(e)! - e.y + (e.repeatHeader?.height ?? 0)), 0),
    )
    return {
      start: first.y,
      end: endOf.get(entries[entries.length - 1])!,
      section: p.section,
      ...(p.continued ? { continuedSection: true } : {}),
      ...(p.noteCarry ? { noteCarry: p.noteCarry } : {}),
      ...(first.repeatHeader ? { repeatHeader: first.repeatHeader } : {}),
      ...(multiCol
        ? {
            regions: p.regions.map((r) => ({
              top: r.top,
              height: r.height,
              section: r.section,
              columns: r.entries.map((e) => ({
                start: e.y,
                end: endOf.get(e)!,
                ...(e.repeatHeader ? { repeatHeader: e.repeatHeader } : {}),
              })),
            })),
            physHeight: last.top + lastExtent,
          }
        : {}),
    }
  })
}

/**
 * Word-style split of a multi-cell row: each cell breaks at its own line
 * boundary (widow/orphan: a cut leaves >= 2 lines of a paragraph on each side;
 * the widow rule carries lines over, the orphan rule moves the paragraph
 * whole), the fragment fills the page and every cell's
 * continuation lines start flush at the next page's top. `turn(placed, y)`
 * places the finished fragment, opens the next page at row-relative `y` and
 * returns its capacity. Rules (row-relative `from`) tell the preview, per
 * fragment, how to translate/clip each cell's children. 'nofit' when no cell
 * fits a line on this page (the caller may retry on a fresh page); null when
 * the split does not converge (legacy path).
 */
/** the row box below its lowest glyph band (line-box leading, grid strut, cell
 *  margin, border): every fragment carries it below its last line, so a fit
 *  test or a demand for a fragment must charge it on top of the glyph bottom */
const childAfter = (c: RowCellBox, ch: number) => c.childAfter?.[ch] ?? 0
/** space-before a fragment opening at line i keeps: the line's paragraph's own
 *  when it is the paragraph's first line, none mid-paragraph */
const childBefore = (c: RowCellBox, i: number) =>
  i === 0 || c.childOf[i - 1] !== c.childOf[i] ? (c.childBefore?.[c.childOf[i]] ?? 0) : 0

/** bottom of the tallest cell's content (px from the row top), empty paragraphs included */
function rowContentBottom(row: TableRowBox): number {
  return Math.max(
    0,
    ...(row.cells ?? []).map((c) =>
      Math.max(
        c.childBox?.[c.childBox.length - 1]?.[1] ?? 0,
        c.lines[c.lines.length - 1]?.[1] ?? 0,
      ),
    ),
  )
}

/** the row stands taller than the fill a previous pass held it at: content of its own */
const outgrewFill = (row: TableRowBox) =>
  row.splitFill !== undefined && row.height > row.splitFill + 1.5

/**
 * A row's height without the split fill a previous pass stamped on it. The
 * stamped extra is what that pass added, so taking it off the measured height
 * is only right while the content is what that pass saw: a row edited since
 * measures the fill (shorter content) or its own taller content, and the extra
 * taken off either one planned the next split a line or more early. The
 * height comes from the row as it is now: its measured height once it outgrew
 * the fill, else its content plus the pad below it stamped with the fill (an
 * authored minimum holds a row until its content passes it).
 */
export function rowNaturalHeight(row: TableRowBox): number {
  const stamped = row.height - (row.splitExtra ?? 0)
  if (!row.splitExtra || !row.cells) return stamped
  if (outgrewFill(row)) return row.height
  const content = rowContentBottom(row)
  const minH = row.minHPx
  let natural = stamped
  if (row.splitPad !== undefined) natural = Math.max(content + row.splitPad, minH ?? 0)
  // no pad stamped (the minimum held the row): it is at least as tall as its content
  else if (minH !== undefined) natural = Math.max(minH, content)
  natural = Math.min(row.height, natural)
  // unchanged content: keep the stamped value (free of measuring noise)
  return Math.abs(natural - stamped) < 0.75 ? stamped : natural
}

/** the pad to stamp with a fill, when the natural height it comes from is the row's own */
function rowSplitPad(row: TableRowBox, naturalH: number): number | undefined {
  if (row.minHPx !== undefined && naturalH <= row.minHPx + 0.5) return undefined
  if (row.splitExtra && row.splitPad === undefined && !outgrewFill(row)) return undefined
  return naturalH - rowContentBottom(row)
}

function rowBottomPad(row: TableRowBox): number {
  const naturalH = rowNaturalHeight(row)
  const lastBottom = (c: RowCellBox) => (c.lines.length ? c.lines[c.lines.length - 1][1] : 0)
  return Math.max(0, naturalH - Math.max(0, ...(row.cells ?? []).map(lastBottom)))
}

export function planRowSplit(
  row: TableRowBox,
  firstAvail: number,
  contentH: number,
  turn: (placed: number, y: number) => number,
  widow = true,
  forcedCuts: readonly number[] = row.forcedCuts ?? [],
):
  | { lastFragment: number; target: number; rules: RowSplitRule[]; cuts: RowCellCut[] }
  | 'nofit'
  | null {
  const cells = row.cells ?? []
  const next = cells.map(() => 0)
  const dy = cells.map(() => 0)
  const rules: RowSplitRule[] = []
  const cuts: RowCellCut[] = []
  const lastBottom = (c: RowCellBox) => (c.lines.length ? c.lines[c.lines.length - 1][1] : 0)
  // clip-path insets are border-box relative: without measured boxes the ink
  // extents stand in (synthetic rows tile lines edge to edge)
  const childTop = (c: RowCellBox, ch: number) =>
    c.childBox?.[ch]?.[0] ??
    Math.min(...c.lines.filter((_, i) => c.childOf[i] === ch).map((l) => l[0]))
  const childBottom = (c: RowCellBox, ch: number) =>
    c.childBox?.[ch]?.[1] ??
    Math.max(...c.lines.filter((_, i) => c.childOf[i] === ch).map((l) => l[1]))
  // Word breaks between line boxes; the ink bands leave the leading around
  // them, so the boundary before line i is the middle of the gap above it (a
  // paragraph's first line starts at its box top)
  const lineTop = (c: RowCellBox, i: number) =>
    i > 0 && c.childOf[i - 1] === c.childOf[i]
      ? (c.lines[i - 1][1] + c.lines[i][0]) / 2
      : Math.min(c.lines[i][0], childTop(c, c.childOf[i]))
  const naturalH = rowNaturalHeight(row)
  const padB = rowBottomPad(row)
  // empty paragraphs after a cell's last line are lines of their own (Word
  // carries them over), not row margin: a fragment cut before a cell's last
  // line charges only the margin below the content
  const boxBottom = (pick: (c: RowCellBox) => number) =>
    Math.max(0, ...cells.filter((c) => c.lines.length && c.childBox).map(pick))
  const trailingEmpty = Math.max(
    0,
    boxBottom((c) => c.childBox![c.childBox!.length - 1][1]) -
      boxBottom((c) => c.childBox![c.childOf[c.lines.length - 1]]?.[1] ?? 0),
  )
  const padFrag = Math.max(0, padB - trailingEmpty)
  let y = 0
  let avail = firstAvail
  let stalled = false
  for (let frag = 0; frag < 256; frag++) {
    let progressed = false
    let held = false
    // cells whose fit the forced cut pulled back below capacity this fragment
    const forceHit = cells.map(() => false)
    const cutIdx = cells.map((c, k) => {
      const j = next[k]
      let fit = j
      // a fragment carries the row's bottom margin below its last line (Word
      // probe: 4 lines that fit with only the margin over the edge split 2+2)
      // a paragraph ending mid-cell charges its space-after as well (Word
      // probe 2026-10-20: lines that fit with only the after over the edge
      // move the paragraph, or its last two lines, to the next page)
      for (let i = j; i < c.lines.length; i++) {
        const last = i === c.lines.length - 1
        const after = !last && c.childOf[i + 1] !== c.childOf[i] ? childAfter(c, c.childOf[i]) : 0
        const pad = last ? padB : padFrag + after
        if (c.lines[i][1] + dy[k] - y + pad <= avail + 0.5) fit = i + 1
        else break
      }
      const raw = fit
      // widow/orphan control inside cells is Word 2013+ layout only: legacy
      // mode cuts a cell paragraph after any line (probe 2026-09-17: 4+1, 1+1)
      if (widow && fit < c.lines.length && fit > j && c.paraOf[fit - 1] === c.paraOf[fit]) {
        const p = c.paraOf[fit]
        let start = fit
        while (start > 0 && c.paraOf[start - 1] === p) start--
        let end = fit
        while (end < c.lines.length && c.paraOf[end] === p) end++
        if (end - fit < 2) fit = end - 2
        if (start >= j && fit - start < 2) fit = start
      }
      // Word 2013+ (useWord2013TrackBottomHyphenation) ends no page on a
      // hyphenated line, in a cell as in the body (MS-DOCX 2.3.8): the line
      // moves on, and the orphan rule then judges what stays behind. Word's
      // print PDF of a journal manuscript moves a whole abstract row (2 lines of room, the
      // second ending "fol-") to the next page.
      if (fit > j && fit < c.lines.length && c.hyphenEnd?.[fit - 1]) {
        while (fit > j && c.hyphenEnd[fit - 1]) fit--
        if (widow && fit > j && c.paraOf[fit - 1] === c.paraOf[fit]) {
          let start = fit
          while (start > 0 && c.paraOf[start - 1] === c.paraOf[fit]) start--
          if (start >= j && fit - start < 2) fit = start
        }
      }
      // a forced cut (a page-break-before paragraph inside a cell) splits at
      // the first line at or below it, ahead of the widow logic: the
      // instruction demands a page there regardless of what fits. It only ever
      // pulls the cut up — a break below what the page holds is reached by a
      // later fragment, never by overflowing this one. Rows wholly past the
      // cut are left alone — they already start after it.
      if (forcedCuts.length > 0) {
        for (let i = j; i < c.lines.length; i++) {
          if (forcedCuts.some((fc) => lineTop(c, i) >= fc - 0.5)) {
            if (i > j && i <= fit) {
              fit = i
              forceHit[k] = true
            }
            break
          }
        }
      }
      if (fit > j) progressed = true
      // a cell whose first pending line does not fit at all (a cell-tall picture)
      // is as illegal to leave empty as a widow-held one: Word moves the row
      // (v4_anchor_auto probe 2026-11-04); later fragments keep the stall logic
      else if (raw > j || (frag === 0 && j < c.lines.length)) held = true
      return fit
    })
    // a row splits only when every cell fits or breaks legally: a cell whose
    // fitting lines are all held back by the widow rule makes Word move the
    // row whole (probe 2026-09-17: 3-line cell with 2 lines of room), unless
    // the page is already fresh
    if (frag === 0 && held && firstAvail < contentH - 0.5) return 'nofit'
    if (!progressed) {
      if (frag === 0) return 'nofit'
      // a fresh page still holds no whole line: force one line per pending cell.
      // The widow rule may hold fitting lines back for one page, not twice in a row
      if (!held || stalled) {
        held = false
        cells.forEach((c, k) => {
          if (next[k] < c.lines.length) cutIdx[k] = next[k] + 1
        })
      }
    }
    stalled = !progressed && held
    const allDone = cutIdx.every((f, k) => f >= cells[k].lines.length)
    // the whole row box fits (lines and bottom margin): no split at all
    if (allDone && frag === 0)
      return { lastFragment: naturalH, target: naturalH, rules: [], cuts: [] }
    let target = 0
    if (allDone) {
      target = Math.max(0, ...cells.map((c, k) => lastBottom(c) + dy[k])) + padB
      if (row.minHPx !== undefined) target = Math.max(target, y + Math.min(row.minHPx, contentH))
      target = Math.max(target, naturalH)
    }
    // a forced cut ends the fragment before the page is full: the turn happens
    // at the instruction (Word leaves the rest of the page empty), so the next
    // fragment starts at the cut line instead of the capacity position the
    // y += avail bookkeeping below assumes
    let step = avail
    if (forcedCuts.length > 0) {
      const cutY = Math.max(
        -Infinity,
        ...cells.map((c, k) => (forceHit[k] ? lineTop(c, cutIdx[k]) : -Infinity)),
      )
      if (cutY > y) step = Math.min(avail, cutY - y)
    }
    // this fragment's lines sit at its top (top-aligned; a middle/bottom cell
    // landing whole is aligned within the fragment); lines shown on other pages
    // are clipped off the crossing children and later children are hidden
    cells.forEach((c, k) => {
      const start = next[k]
      const end = cutIdx[k]
      const from = y
      if (c.lines.length === 0) return
      // a cell finished on an earlier page: its canvas-aligned content must not show here
      if (start >= c.lines.length) {
        rules.push({ from, cell: k, child: 0, tail: true, hide: true })
        return
      }
      if (start > 0 && c.alignDy > 0.5)
        rules.push({ from, cell: k, child: 0, tail: true, dy: -c.alignDy })
      let d = dy[k] - c.alignDy
      if (start === 0 && end >= c.lines.length) {
        const bottom = allDone ? target - padB : y + step
        d += c.alignFrac * Math.max(0, bottom - (lastBottom(c) + dy[k]))
      }
      const first = c.childOf[start]
      if (Math.abs(d) > 0.05) rules.push({ from, cell: k, child: first, tail: true, dy: d })
      const clipTop =
        start > 0 && c.childOf[start - 1] === first
          ? lineTop(c, start) - childTop(c, first)
          : undefined
      if (end >= c.lines.length) {
        if (clipTop !== undefined) rules.push({ from, cell: k, child: first, clipTop })
        return
      }
      const last = c.childOf[end]
      if (end > 0 && c.childOf[end - 1] === last) {
        const clipBottom = childBottom(c, last) - lineTop(c, end)
        if (last === first && clipTop !== undefined)
          rules.push({ from, cell: k, child: last, clipTop, clipBottom })
        else {
          if (clipTop !== undefined) rules.push({ from, cell: k, child: first, clipTop })
          rules.push({ from, cell: k, child: last, clipBottom })
        }
        rules.push({ from, cell: k, child: last + 1, tail: true, hide: true })
      } else {
        if (clipTop !== undefined) rules.push({ from, cell: k, child: first, clipTop })
        rules.push({ from, cell: k, child: last, tail: true, hide: true })
      }
    })
    if (allDone) return { lastFragment: target - y, target, rules, cuts }
    // a continuation opening at a paragraph keeps that paragraph's
    // space-before below the fragment top (Word probe 2026-10-20)
    cells.forEach((c, k) => {
      const fit = cutIdx[k]
      next[k] = fit
      if (fit >= c.lines.length) return
      const beforePx = childBefore(c, fit)
      const liftPx = y + step - lineTop(c, fit) - dy[k]
      dy[k] = y + step - lineTop(c, fit) + beforePx
      cuts.push({ from: y + step, cell: k, lineY: c.lines[fit][0], liftPx, beforePx })
    })
    y += step
    avail = turn(step, y)
  }
  return null
}

/**
 * Place a table (row-level page breaking).
 */
/** the shortest fragment a row can leave on a page (row-relative px): with cells
 *  (and a cell split path), the lowest cell cut that is legal under the widow rule
 *  (two lines of an opening paragraph, or that paragraph whole when it is shorter
 *  than four lines); else the first cut point; an unsplittable row demands its
 *  full height, a declared-height row at least its page-capped minimum */
function firstLegalCut(
  row: TableRowBox,
  widow: boolean,
  contentH: number,
  cellSplit: boolean,
): number {
  const minH = Math.min(row.minHPx ?? 0, contentH)
  if (row.cantSplit) return row.height
  if (!row.cells?.length || !cellSplit) return Math.max(row.cutYs?.[0] ?? row.height, minH)
  let cut = 0
  for (const c of row.cells) {
    if (c.lines.length === 0) continue
    let n = 0
    while (n < c.lines.length && c.paraOf[n] === c.paraOf[0]) n++
    let keep = !widow ? 1 : n >= 4 ? 2 : n
    // no fragment ends on a hyphenated line (useWord2013TrackBottomHyphenation)
    while (keep < n && c.hyphenEnd?.[keep - 1]) keep++
    const after = keep === n && n < c.lines.length ? childAfter(c, c.childOf[n - 1]) : 0
    cut = Math.max(cut, c.lines[keep - 1][1] + after)
  }
  return Math.max(Math.min(cut + rowBottomPad(row), row.height), minH)
}

/** height a table demands to open on the current page, as _placeTable will
 *  judge it: its first row, or under Word 2013+ layout the whole tblHeader
 *  block plus the first legal fragment of the first body row (the header is
 *  never left alone at a page bottom, so a keepNext chain anchored by the
 *  table must demand the same stack or it stays behind when the table turns);
 *  a keepNext row chain at the table head extends the stack the same way */
function tableOpenDemand(
  block: BlockBox,
  rows: TableRowBox[],
  contentH: number,
  cellSplit: boolean,
): number {
  const first = rows[0]
  const rowH = (r: TableRowBox) => r.height + (r.notesPx ?? 0)
  const firstH = rowH(first)
  const widow = block.modernTableHeaders === true && !block.cellWidowOff
  const openCut = (r: TableRowBox) =>
    firstLegalCut(r, widow, contentH, cellSplit) + (r.notesPx ?? 0)
  // a body row opens with its first legal fragment (a plain first row splits
  // like any row, probe 2026-09-17 cases 6/7/8); a keepNext row drags its row
  // chain plus the chain anchor's first fragment along, exactly as _placeTable
  // turns the page for it (an over-page chain is placed row by row there too)
  const bodyDemand = (i: number): number => {
    const open = openCut(rows[i])
    if (!rows[i].keepNext) return open
    let h = 0
    let k = i
    for (; k < rows.length && rows[k].keepNext; k++) h += rowH(rows[k])
    const anchor = rows[k]
    if (anchor) h += openCut(anchor)
    return h <= contentH + 0.01 ? h : open
  }
  if (!first.isHeader) return bodyDemand(0)
  if (!block.modernTableHeaders) return firstH
  let h = 0
  let i = 0
  for (; i < rows.length && rows[i].isHeader; i++) h += rowH(rows[i])
  if (h > contentH + 0.01) return firstH
  while (i < rows.length && rows[i].vMergeContinue) i++
  if (!rows[i]) return h
  return h + bodyDemand(i)
}

/** height a floating table needs on its first page: the leading header rows
 *  plus the first body row (a header block taller than the page cannot stay
 *  together, so only the first row counts) */
function floatLeadHeight(rows: TableRowBox[], contentH: number): number {
  let h = 0
  let i = 0
  for (; i < rows.length && rows[i].isHeader; i++) h += rows[i].height
  if (h > contentH + 0.01) return rows[0].height
  while (i < rows.length && rows[i].vMergeContinue) i++
  return h + (rows[i]?.height ?? 0)
}

function _placeTable(
  block: BlockBox,
  rows: TableRowBox[],
  contentH: number,
  fits: (h: number) => boolean,
  place: (h: number) => void,
  remain: () => number,
  pageEmpty: () => boolean,
  newPage: (y: number, section: number, headerH?: number, headerTop?: number) => void,
  curSection: number,
  onRowFill?: (row: number, targetPx: number, extraPx?: number, padPx?: number) => void,
  onRowSplit?: (row: number, rules: RowSplitRule[], cuts: RowCellCut[]) => void,
): number {
  // find header rows (the first N consecutive isHeader rows); a header block
  // taller than a full page doesn't repeat (Word probe 2026-08-16: a block at
  // 94% of the page still repeats on every page, so the gate is the full
  // content height, not half of it)
  let headerHeight = 0
  let leadHeaderRows = 0
  for (const r of rows) {
    if (!r.isHeader) break
    headerHeight += r.height
    leadHeaderRows++
  }
  const headerBlockH = headerHeight
  // headerRows drives per-page repetition only; push-whole protection keeps
  // using leadHeaderRows — Word never splits a tblHeader row even when the
  // header block is too tall to repeat
  let headerRows = leadHeaderRows
  if (headerHeight > contentH) {
    headerHeight = 0
    headerRows = 0
  }

  // Word 2013+ layout (compatibilityMode >= 15): a multirow tblHeader block
  // that doesn't fit the remaining space starts the table on a fresh page —
  // even when the block exceeds a full page (probe 2026-08-16, tdf88496 F30/F31;
  // legacy mode instead splits the header block in place)
  if (block.modernTableHeaders && leadHeaderRows > 0 && !pageEmpty() && headerBlockH > remain()) {
    newPage(block.top, curSection)
  }

  let rowCursor = block.top
  let placedHeader = false
  // footnote heights charged with their referencing rows (Word lays a row's
  // notes on the row's page, so a row fits only with its notes)
  let chargedNotes = 0
  // Word 2013+ layout: a tblHeader block is never left alone at a page bottom —
  // when the first body row has to turn the page, the header goes with it
  // (probe 2026-09-17; legacy mode leaves the header and repeats it). The
  // header rows placed on the table's opening page are retracted and the
  // table restarts on the fresh page.
  let firstBodyRow = leadHeaderRows
  while (firstBodyRow < rows.length && rows[firstBodyRow].vMergeContinue) firstBodyRow++
  let headerPlacedPx = 0
  let headerNotes = 0
  let chainUntil = -1
  let retractable =
    block.modernTableHeaders && leadHeaderRows > 0 && headerBlockH <= contentH && !pageEmpty()
  const turnBeforeRow = (ri: number, repeatH: number): boolean => {
    if (retractable && ri === firstBodyRow) {
      retractable = false
      place(-headerPlacedPx)
      chargedNotes -= headerNotes
      headerPlacedPx = 0
      headerNotes = 0
      chainUntil = -1
      placedHeader = false
      rowCursor = block.top
      newPage(block.top, curSection)
      return true
    }
    newPage(rowCursor, curSection, repeatH, block.top)
    return false
  }

  const widow = block.modernTableHeaders === true && !block.cellWidowOff
  for (let ri = 0; ri < rows.length; ri++) {
    const row = rows[ri]

    if (row.vMergeContinue) {
      // A merged group consumes column height row by row like any other row:
      // a page that ends inside the group turns between its rows (Word cuts a
      // vMerge group between real rows, and the gap row rides under the
      // bridged rowspan). Charging nothing and never checking let the computed
      // boundary drift past the real DOM heights, so the gap builder could not
      // match a row top and anchored an in-cell band instead (genoffice#2114).
      // The parity model's zero-height continuations charge nothing and never
      // turn, exactly as before.
      if (!fits(row.height) && !pageEmpty()) {
        retractable = false
        newPage(
          rowCursor,
          curSection,
          placedHeader && ri >= headerRows ? headerHeight : 0,
          block.top,
        )
      }
      place(row.height)
      rowCursor += row.height
      continue
    }

    // table broken onto a new page: repeat headers only if they already appeared on a prior page (reserve header space at page top)
    const repeatH = placedHeader && ri >= headerRows ? headerHeight : 0
    const notes = row.notesPx ?? 0
    chargedNotes += notes
    if (ri < leadHeaderRows) {
      headerPlacedPx += row.height + notes
      headerNotes += notes
    }

    // keepNext rows chain to the next row (probe 2026-09-17: one keepNext
    // paragraph in any cell; the chain needs the anchor row's first segment,
    // or the whole anchor when it cannot split). A chain taller than a page
    // is placed normally, like a paragraph chain that cannot be honored.
    if (row.keepNext && ri > chainUntil) {
      let k = ri
      let need = 0
      for (; k < rows.length && rows[k].keepNext; k++)
        need += rows[k].height + (rows[k].notesPx ?? 0)
      chainUntil = k - 1
      const anchor = rows[k]
      if (anchor)
        need += firstLegalCut(anchor, widow, contentH, !!onRowSplit) + (anchor.notesPx ?? 0)
      if (need <= contentH + 0.01 && !fits(need) && !pageEmpty()) {
        chargedNotes -= notes
        if (turnBeforeRow(ri, repeatH)) {
          ri = -1
          continue
        }
        chargedNotes += notes
      }
    }

    if (!fits(row.height + notes) || (row.forcedCuts?.length ?? 0) > 0) {
      const contentEnd =
        row.contentBottom !== undefined ? Math.min(row.contentBottom, row.height) : row.height
      // in-row page break (Word default): without cantSplit and with safe cut points,
      // place segment by segment at the cut points. If the first segment doesn't fit,
      // turn the page first (equivalent to pushing the whole row)
      // Word probe (2026-08-13): a plain first row has no special rule — it splits
      // like any row. Only tblHeader/cantSplit rows push whole. Over-page header/
      // cantSplit rows Word overflow-clips instead; we split them (DOM clipping is
      // costly) — a deliberate deviation.
      // Declared atLeast height is reserved space, not breakable content: when
      // the declared minimum overflows the page remainder, Word starts the row
      // on a fresh page instead of splitting into the remainder (near-empty
      // TOC pages, prod100r3/50; Word probe 2026-08-23). Rows taller than a
      // full page still split afterwards — from the fresh page.
      let turnedForMinH = false
      if (row.minHPx !== undefined && row.minHPx > remain() + 0.01 && !pageEmpty()) {
        if (turnBeforeRow(ri, repeatH)) {
          ri = -1
          continue
        }
        turnedForMinH = true
      }
      // a can't-split row taller than a page cannot stay whole anywhere: Word
      // moves it to a new page when it starts below text and splits it where
      // that page ends; an exact row has no cut points and stays atomic
      const tallCantSplit = !!row.cantSplit && row.height > contentH + 0.01
      if (tallCantSplit && !pageEmpty() && !turnedForMinH) {
        if (turnBeforeRow(ri, repeatH)) {
          ri = -1
          continue
        }
        turnedForMinH = true
      }
      const splittable = !row.cantSplit || tallCantSplit
      const keepWhole = row.isHeader && ri < leadHeaderRows && row.height <= contentH + 0.01
      if (row.cells && splittable && !keepWhole && onRowSplit) {
        let firstFragment = true
        const turn = (placed: number, y: number) => {
          // the notes ride the first fragment (the references sit in the row head)
          place(placed + (firstFragment ? notes : 0))
          firstFragment = false
          newPage(rowCursor + y, curSection, repeatH, block.top)
          return remain()
        }
        let plan = planRowSplit(row, remain() - notes, contentH, turn, widow)
        if (plan === 'nofit' && !pageEmpty() && !turnedForMinH) {
          if (turnBeforeRow(ri, repeatH)) {
            ri = -1
            continue
          }
          turnedForMinH = true
          plan = planRowSplit(row, remain() - notes, contentH, turn, widow)
        }
        if (plan === null) rowSplitOverflows++
        if (plan && plan !== 'nofit') {
          place(plan.lastFragment + (firstFragment ? notes : 0))
          const naturalH = rowNaturalHeight(row)
          if (plan.target > naturalH + 0.5)
            onRowFill?.(ri, plan.target, plan.target - naturalH, rowSplitPad(row, naturalH))
          if (plan.rules.length > 0)
            onRowSplit(
              ri,
              plan.rules.map((r) => ({ ...r, from: r.from + rowCursor })),
              plan.cuts.map((c) => ({ ...c, from: c.from + rowCursor })),
            )
          rowCursor += row.height
          if (row.isHeader && ri < headerRows) placedHeader = true
          continue
        }
      }
      let cuts = splittable && !keepWhole && row.cutYs ? [...row.cutYs] : []
      let segTurns = 0
      let lastTurnPrev = 0
      // an authored break among the cuts turns the page even when the segment
      // would fit (a single-cell row has no cell boxes, so this is its only path)
      const forced = splittable && !keepWhole ? (row.forcedCuts ?? []) : []
      const placeSegments = (bounds: number[]) => {
        let prev = 0
        for (const cut of bounds) {
          const seg = cut - prev
          if (seg <= 0.5) continue
          // the notes ride the first segment (the references sit in the row head)
          const need = seg + (prev === 0 ? notes : 0)
          const breakHere = prev > 0 && forced.some((fc) => Math.abs(fc - prev) < 0.5)
          if ((breakHere || !fits(need)) && !pageEmpty()) {
            newPage(rowCursor + prev, curSection, repeatH, block.top)
            segTurns++
            lastTurnPrev = prev
          }
          place(need)
          prev = cut
        }
        return prev
      }
      // the first segment not fitting is a whole push of the row's head: under
      // the header rule it takes the header block along
      const firstSegment = (bounds: number[]) => bounds.find((c) => c > 0.5) ?? 0
      const headTurns = (bounds: number[]) =>
        !fits(firstSegment(bounds) + notes) && !pageEmpty() && !turnedForMinH
      // Word probe 2026-08-27 (kr_fill_repro): when a declared-height (atLeast
      // trHeight) row splits across pages, the continuation fragment honors the
      // full declared height again as its own minimum — Word lays the row out
      // afresh on the new page with the same trPr. Stretch the bookkeeping and
      // report the row's target total so the DOM tr can be patched to match.
      // The target derives from the content bands (decoration-independent) and
      // is re-emitted on every measure: a previously patched row keeps its
      // decoration instead of oscillating with an edge-triggered report.
      const continuationFill = () => {
        if (segTurns === 0 || row.minHPx === undefined || !onRowFill) return
        const want = Math.min(row.minHPx, contentH)
        const contentB = Math.min(row.contentBottom ?? row.height, row.height)
        const target = lastTurnPrev + Math.max(contentB - lastTurnPrev, want)
        const extra = target - row.height
        if (extra > 0.5) place(Math.min(extra, remain()))
        // report the content-derived target as-is: it never undercuts the row's
        // own declared-height style (target >= the declared minimum by
        // construction), and a stale taller patch shrinks back after edits
        onRowFill(ri, target)
      }
      // Only rows taller than a page get their declared-height fill clipped to the
      // page remainder (Word truncates over-tall rows within the page). Page-sized
      // rows keep the fill glued to the last segment: a clipped fill would desync
      // bookkeeping from DOM height, leaking shading/empty rows past the page edge.
      if (row.height > contentH + 0.01) {
        if (splittable && contentEnd > contentH) {
          // A fixed-height row can be taller than a page while containing only one
          // text band, so DOM line sampling may provide too few natural cuts. Keep
          // every segment page-sized; natural inter-band cuts remain preferred and
          // a hard content-band cut is only inserted where no legal cut advances.
          const bounded: number[] = []
          let previous = 0
          for (const candidate of [...cuts, contentEnd]) {
            while (candidate - previous > contentH + 0.01) {
              previous += contentH
              bounded.push(previous)
            }
            if (candidate < row.height - 0.5 && candidate > previous + 0.5) {
              bounded.push(candidate)
              previous = candidate
            }
          }
          cuts = bounded
        }
        cuts = cuts.filter((c) => c < contentEnd - 0.01)
        if (cuts.length > 0 || contentEnd < row.height - 0.5) {
          if (headTurns([...cuts, contentEnd]) && turnBeforeRow(ri, repeatH)) {
            ri = -1
            continue
          }
          const prev = placeSegments([...cuts, contentEnd])
          const fill = row.height - prev
          if (fill > 0.5) place(Math.min(fill, remain()))
          continuationFill()
          rowCursor += row.height
          if (row.isHeader && ri < headerRows) placedHeader = true
          continue
        }
      } else if (cuts.length > 0) {
        if (headTurns([...cuts, row.height]) && turnBeforeRow(ri, repeatH)) {
          ri = -1
          continue
        }
        placeSegments([...cuts, row.height])
        continuationFill()
        rowCursor += row.height
        if (row.isHeader && ri < headerRows) placedHeader = true
        continue
      }
      // cantSplit / empty / no cut points: the row is atomic; turn the page
      // first if it doesn't fit. A repeated header keeps the fresh page
      // non-empty, so the minH turn above must not double up here.
      if (!pageEmpty() && !turnedForMinH && turnBeforeRow(ri, repeatH)) {
        ri = -1
        continue
      }
    }
    place(row.height + notes)
    rowCursor += row.height
    if (row.isHeader && ri < headerRows) placedHeader = true
  }
  return chargedNotes
}

/**
 * Per-line footnote reservations: bandH[li] = note heights charged with line li
 * (the page holding a reference line hosts its note, like Word). Bands whose
 * markers were not resolved ride the last line. Null when the block has none.
 */
function noteBandHeights(block: BlockBox, lineBoxes: LineBox[]): Float64Array | null {
  const fnExtra = block.footnoteExtraPx ?? 0
  if (fnExtra <= 0) return null
  const bands =
    block.noteBands && block.noteBands.length > 0
      ? block.noteBands
      : [{ offset: Infinity, height: fnExtra }]
  const bandH = new Float64Array(lineBoxes.length)
  for (const band of bands) {
    let li = lineBoxes.length - 1
    for (let k = 1; k < lineBoxes.length; k++) {
      if (band.offset < lineBoxes[k].offsetInBlock) {
        li = k - 1
        break
      }
    }
    bandH[li] += band.height
  }
  return bandH
}

/** the page's footnote area as the placement of one block's lines sees it */
interface NoteStrip {
  /**
   * px a line without notes may overflow by: `lead` (its auto-multiple leading) into the
   * bottom margin, and the separator charged ahead of the block's first noted line. Above a
   * footnote area Word needs the whole line box (Word probe 2026-12-27: text pushed down by
   * half a point a page, at 1.15, 1.5 and double spacing, loses a line where text with exact
   * line heights does, not a leading later; without notes it does run into the margin)
   */
  slackPx: (lead: number) => number
  /** a noted line is on the page: the separator stays charged */
  take: () => void
  /** the block is placed: a separator none of its lines took is given back */
  release: () => void
  /** px left on the page; -Infinity where notes are not divided between pages */
  roomPx: () => number
  /** px a fresh page has for the block */
  freshPx: () => number
  /** the page is full, and the next one opens with the rest of a note */
  carry: (rest: NoteCarry) => void
}

const NO_NOTE_STRIP: NoteStrip = {
  slackPx: (lead) => lead,
  take: () => {},
  release: () => {},
  roomPx: () => -Infinity,
  freshPx: () => 0,
  carry: () => {},
}

/**
 * A line whose notes run past the page bottom stays when the start of its last note
 * fits, and the rest of that note goes on at the bottom of the next page (Word). Null
 * when the note cannot be divided there: the line moves with its notes.
 */
function divideLineNote(
  block: BlockBox,
  lineBoxes: LineBox[],
  li: number,
  spaceBeforePx: number,
  /** px of notes line li carries */
  notesPx: number,
  /** px left for the line and its notes */
  roomPx: number,
  strip: NoteStrip,
): { placePx: number; carry: NoteCarry } | null {
  const from = lineBoxes[li].offsetInBlock
  const to = lineBoxes[li + 1]?.offsetInBlock ?? Infinity
  const own = block.noteBands?.filter((b) => (li === 0 || b.offset >= from) && b.offset < to)
  const band = own?.[own.length - 1]
  if (!band?.cut) return null
  const { linePx, count, keep } = band.cut
  const roomForNote = roomPx - lineBoxes[li].height - (notesPx - band.height)
  const head = Math.min(Math.floor((roomForNote + 0.01) / linePx), count - keep)
  if (head < keep) return null
  const restPx = band.height - head * linePx
  if (restPx + 2 * lineBoxes[li].height > strip.freshPx()) return null
  return {
    placePx: lineBoxes[li].height + notesPx - restPx,
    carry: {
      ...(band.id !== undefined ? { id: band.id } : {}),
      refY: block.top + spaceBeforePx + band.offset,
      headPx: head * linePx,
      restPx,
    },
  }
}

/**
 * Place a paragraph block (with widowControl).
 * With lineBoxes = null, degrades to F1 block-level placement.
 */
/**
 * Lines of a kept-with paragraph that must share the page with the keepNext block
 * above: its orphan minimum (2 with widow control), but a paragraph the widow
 * rules cannot split at all (3 lines: 1/2 is an orphan, 2/1 a widow) moves
 * whole, so the heading must demand all of it (Word, prod corpus 20261020 031).
 */
export function keepDemandLines(widowOn: boolean, nLines: number): number {
  if (!widowOn) return 1
  return nLines <= 3 ? nLines : 2
}

/**
 * The first line of the next page when the page may not end in a hyphenated
 * line: lines move on until the last one left ends in a whole word; -1 (move
 * the paragraph) when fewer than `minKeep` lines would stay behind.
 */
export function bottomLineWhole(lineBoxes: LineBox[], splitLine: number, minKeep: number): number {
  let split = splitLine
  while (split > 0 && lineBoxes[split - 1].hyphenEnd) split--
  return split >= minKeep ? split : -1
}

function _placeParaBlock(
  block: BlockBox,
  lineBoxes: LineBox[] | null,
  widowOn: boolean,
  spaceBeforePx: number,
  spaceAfterPx: number,
  contentH: number,
  fits: (h: number) => boolean,
  place: (h: number) => void,
  pageEmpty: () => boolean,
  newPage: (y: number, section: number) => void,
  curSection: number,
  multiCol = false,
  forcePage?: (y: number, section: number) => void,
  /** live capacity of the column a whole push would land in, when line cuts must
   *  be avoided (column seams the painter cannot realize a cut at: every seam
   *  of a flow without seamCuts, a page turn without seamTurns, a block the
   *  painter has no cut shape for) */
  noCutColH?: () => number,
  strip: NoteStrip = NO_NOTE_STRIP,
) {
  if (
    block.innerBreaks?.length &&
    forcePage &&
    _placeBrokenPara(
      block,
      lineBoxes,
      widowOn,
      spaceBeforePx,
      spaceAfterPx,
      contentH,
      fits,
      place,
      pageEmpty,
      newPage,
      curSection,
      multiCol,
      forcePage,
      noCutColH,
      strip,
    )
  )
    return
  const totalH = block.height
  const noted = (block.footnoteExtraPx ?? 0) > 0
  const placeWhole = (): void => {
    if (noted) strip.take()
    place(totalH)
  }
  // the page's last line only needs its single-spacing extent (Word)
  const lead = block.lineLeadPx ?? 0
  // a padded space-before (additive spacing) is dropped with the paragraph that
  // opens a page by a natural break (Word probe 2026-10-22): the page window
  // starts below it and it costs no capacity
  const pad = block.padBeforePx ?? 0
  const newPagePastPad = (): void => {
    newPage(block.top + pad, curSection)
    place(-pad)
  }
  const pushWhole = (): void => {
    // the next column can sit below a continuous break too: move on until the
    // paragraph fits or the column top is fresh
    for (let turns = 0; !pageEmpty() && turns < 64; turns++) {
      newPagePastPad()
      if (fits(totalH - spaceAfterPx - (noted ? 0 : strip.slackPx(lead)))) break
    }
    placeWhole()
  }

  // whole paragraph (text + note reservation) fits: place directly. Trailing
  // space doesn't consume capacity (Word breaks by text only; it may overflow
  // into the bottom margin) — the note reservation is in the height, not here
  if (fits(totalH - spaceAfterPx - (noted ? 0 : strip.slackPx(lead)))) {
    placeWhole()
    return
  }

  // whole paragraph doesn't fit
  if (!lineBoxes || lineBoxes.length === 0) {
    // F1 block-level placement: push to the next page if it doesn't fit (when <= one page), otherwise F1-style hard cut
    if (totalH <= contentH) {
      pushWhole()
      return
    } else if (multiCol && !pageEmpty()) {
      // over-column block in a column region: single-column pages place it
      // directly and the NEXT block turns the page, but short columns can see
      // a run of such blocks — placed directly they'd all stack in one column
      // (never advancing) and overprint the footer. Start each from a fresh
      // column so the pile-up is bounded to one block per column.
      newPagePastPad()
    }
    // over one page with no line data: place directly and let the next block
    // trigger the page turn (F1 handles a big block the same way)
    placeWhole()
    return
  }

  // line-level placement
  const nLines = lineBoxes.length
  const bandH = noteBandHeights(block, lineBoxes)
  // how far line li may run past the page's text area (NoteStrip.slackPx)
  const slackAt = (li: number): number => {
    for (let k = 0; k <= li; k++) if (bandH?.[k]) return 0
    return strip.slackPx(lead)
  }
  const placeLine = (li: number): void => {
    if (bandH?.[li]) strip.take()
    place(lineBoxes[li].height + (bandH?.[li] ?? 0))
  }

  if (totalH > contentH) {
    // Word's orphan minimum still gates the first cut of an over-page paragraph:
    // fewer than two lines fitting here start it on the next page (a photo pair
    // whose turned second picture fills a page moves as a whole); float-pushed
    // lead is not a line to keep
    if (widowOn && nLines >= 2 && !pageEmpty() && !lineBoxes[0].lead) {
      let sumH = spaceBeforePx
      let fitting = 0
      for (; fitting < 2; fitting++) {
        sumH += lineBoxes[fitting].height + (bandH?.[fitting] ?? 0)
        if (!fits(sumH - slackAt(fitting))) break
      }
      if (fitting < 2) newPagePastPad()
    }
    // paragraph exceeds one page: hard line-level cut
    _hardCutLines(
      block,
      lineBoxes,
      spaceBeforePx,
      spaceAfterPx,
      fits,
      place,
      pageEmpty,
      newPage,
      curSection,
      strip,
    )
    return
  }

  // paragraph <= one page but doesn't fit on the current page: widow/orphan decision
  // count how many lines fit on the current page (a line with a footnote ref
  // demands its note's page-bottom reservation along with the line itself)
  let splitLine = -1 // line break point (-1 = push the whole paragraph)

  if (bandH) {
    let sumH = spaceBeforePx
    let li = 0
    while (li < nLines && fits(sumH + lineBoxes[li].height + bandH[li] - slackAt(li))) {
      sumH += lineBoxes[li].height + bandH[li]
      li++
    }
    const left = nLines - li - 1
    const divided =
      left >= 0 &&
      bandH[li] > 0 &&
      (!widowOn || ((li > 0 || nLines === 1) && left !== 1)) &&
      !(left > 0 && lineBoxes[li].hyphenEnd)
        ? divideLineNote(
            block,
            lineBoxes,
            li,
            spaceBeforePx,
            bandH[li],
            strip.roomPx() - sumH,
            strip,
          )
        : null
    if (divided) {
      strip.take()
      place(sumH + divided.placePx)
      strip.carry(divided.carry)
      if (left > 0) {
        newPage(block.top + spaceBeforePx + lineBoxes[li + 1].offsetInBlock, curSection)
        for (let k = li + 1; k < nLines; k++) placeLine(k)
        if (spaceAfterPx > 0) place(spaceAfterPx)
      }
      return
    }
  }

  if (widowOn && nLines >= 2) {
    let sumH = spaceBeforePx
    for (let li = 0; li < nLines; li++) {
      sumH += lineBoxes[li].height + (bandH?.[li] ?? 0)
      if (!fits(sumH - slackAt(li))) {
        splitLine = li // line li doesn't fit
        break
      }
    }
    if (splitLine === -1) {
      // only the trailing space overflows: the paragraph stays on this page and
      // the space overflows into the bottom margin (Word paginates by text only;
      // corpus 14 PDF measurement: end-of-page text stops at 758.9pt < bottom
      // bound 769.9, and the overflowing space-after doesn't push the paragraph)
      placeWhole()
      return
    }

    // widow/orphan adjustment: at least 2 lines at page bottom, at least 2 at page top
    // tailLines = lines on the current page, headLines = lines on the next page
    const tailLines = splitLine // splitLine lines stay on the current page (0..splitLine-1)
    // headLines = nLines - splitLine

    if (tailLines === 0) {
      // not even one line fits: push the whole paragraph
      splitLine = -1
    } else if (tailLines === 1) {
      // orphan at page bottom: drop one line (push line0 to the next page too)
      if (splitLine - 1 <= 0) {
        // nothing left after dropping: push the whole paragraph
        splitLine = -1
      } else {
        splitLine -= 1 // try tailLines = splitLine - 1
      }
    }

    if (splitLine > 0) {
      const newHead = nLines - splitLine
      if (newHead === 1) {
        // widow at page top: give up one line here so the next page gets 2 lines (Word)
        splitLine -= 1
        // fewer than 2 lines left at page bottom would be an orphan: push the whole paragraph
        if (splitLine < 2) splitLine = -1
      }
    }
  } else if (!widowOn) {
    // widowControl off: find the first line that doesn't fit
    let sumH = spaceBeforePx
    for (let li = 0; li < nLines; li++) {
      sumH += lineBoxes[li].height + (bandH?.[li] ?? 0)
      if (!fits(sumH - slackAt(li))) {
        splitLine = li
        break
      }
    }
    if (splitLine === -1) {
      // only the trailing space overflows (see the widow-control twin above)
      placeWhole()
      return
    }
  } else {
    // only 1 line: push the whole paragraph
    splitLine = -1
  }

  // Word 2013+ (useWord2013TrackBottomHyphenation) ends no page on a hyphenated
  // word: the line moves on with the rest of the paragraph, under the same
  // orphan minimum (a manuscript's Word print PDF: 8 pages leave that line's room empty,
  // none of 32 ends in a hyphen)
  if (splitLine > 0 && lineBoxes[splitLine - 1].hyphenEnd) {
    splitLine = bottomLineWhole(lineBoxes, splitLine, widowOn ? 2 : 1)
  }

  // equal-width column seam without a paint realization for a line cut (see
  // noCutColH): the head column's tail would run under the seam band and the
  // next column open with a hole where the tail was reserved. Push the
  // paragraph whole instead when it fits an empty column of this region
  // (otherwise the cut stays: a push could never fit and would only recreate
  // the overflow).
  if (noCutColH && splitLine > 0 && totalH - spaceAfterPx - lead <= noCutColH() + 0.01) {
    splitLine = -1
  }

  if (splitLine <= 0) {
    // push the whole paragraph to the next page
    pushWhole()
  } else {
    // break the page before line splitLine (each line carries its notes' reservation)
    if (spaceBeforePx > 0) place(spaceBeforePx)
    for (let li = 0; li < splitLine; li++) placeLine(li)
    // page break (line offsets are element-relative: they start after the space-before)
    newPage(block.top + spaceBeforePx + lineBoxes[splitLine].offsetInBlock, curSection)
    // place remaining lines on the new page
    for (let li = splitLine; li < nLines; li++) placeLine(li)
    if (spaceAfterPx > 0) place(spaceAfterPx)
  }
}

const BREAK_SNAP_SLACK_PX = 1

/**
 * Mid-paragraph page breaks (w:br type=page with text on both sides): the text
 * before each break is placed like a paragraph of its own, the page turns at
 * the break's line, and the rest continues at the new page top (Word). Breaks
 * snap to the line box holding them so the segments tile the line list; the
 * first segment keeps the space-before, the last the space-after and notes.
 * Returns false when no break falls inside the text (plain placement applies).
 */
function _placeBrokenPara(
  block: BlockBox,
  lineBoxes: LineBox[] | null,
  widowOn: boolean,
  spaceBeforePx: number,
  spaceAfterPx: number,
  contentH: number,
  fits: (h: number) => boolean,
  place: (h: number) => void,
  pageEmpty: () => boolean,
  newPage: (y: number, section: number) => void,
  curSection: number,
  multiCol: boolean,
  forcePage: (y: number, section: number) => void,
  noCutColH?: () => number,
  strip: NoteStrip = NO_NOTE_STRIP,
): boolean {
  const footnoteExtra = block.footnoteExtraPx ?? 0
  const textH = block.height - spaceBeforePx - spaceAfterPx - footnoteExtra
  const snap = (y: number): number => {
    // a line top derived from pixel-snapped ink rects lands up to 0.75px above the real one
    const at = y + BREAK_SNAP_SLACK_PX
    const lb = lineBoxes?.find((l) => l.offsetInBlock <= at && at < l.offsetInBlock + l.height)
    return lb ? lb.offsetInBlock : y
  }
  const snapped = [...new Set((block.innerBreaks ?? []).map(snap))]
  const cuts = snapped.filter((y) => y > 0.5 && y < textH - 0.5).sort((a, b) => a - b)
  // a cut inside the first line box (a leading break line the sampler did not
  // see) still turns the page: before the whole block
  if (snapped.some((y) => y <= 0.5) && !pageEmpty()) forcePage(block.top, curSection)
  if (cuts.length === 0) return false
  let segStart = 0
  cuts.push(textH)
  cuts.forEach((segEnd, i) => {
    const first = i === 0
    const last = i === cuts.length - 1
    const segLines = lineBoxes
      ?.filter((l) => l.offsetInBlock >= segStart - 0.5 && l.offsetInBlock < segEnd - 0.5)
      .map((l) => ({ offsetInBlock: l.offsetInBlock - segStart, height: l.height }))
    const bands = block.noteBands
      ?.filter((b) => b.offset >= segStart && (last || b.offset < segEnd))
      .map((b) => ({ ...b, offset: b.offset - segStart }))
    // the page-bottom note reservation rides with the referencing lines
    const segNotes = block.noteBands
      ? (bands ?? []).reduce((sum, b) => sum + b.height, 0)
      : last
        ? footnoteExtra
        : 0
    const sb = first ? spaceBeforePx : 0
    const sa = last ? spaceAfterPx : 0
    const seg: BlockBox = {
      ...block,
      top: block.top + (first ? 0 : spaceBeforePx + segStart),
      height: sb + (segEnd - segStart) + sa + segNotes,
      innerBreaks: undefined,
      lineBoxes: segLines?.length ? segLines : undefined,
      noteBands: bands?.length ? bands : undefined,
      footnoteExtraPx: segNotes || undefined,
    }
    // the text after a leading break keeps its space before at the new page top: the
    // window opens that far up the (blank) break line and the margin above it, which
    // the DOM lays out collapsed into the previous block's space after
    const lead =
      i === 1 && block.leadingBreakCut
        ? Math.min(
            block.breakLeadSpacePx ?? 0,
            segStart + Math.max(spaceBeforePx, block.marginBeforePx ?? 0),
          )
        : 0
    if (!first && !pageEmpty()) {
      forcePage(seg.top - lead, curSection)
      if (lead > 0) place(lead)
    }
    // a leading break's own line never pushes the paragraph: Word ends the
    // page right there even when the line does not fit the remainder (probe
    // 2026-10-27: 6.8pt left, the text starts the next page, no blank sheet)
    if (first && block.leadingBreakCut && !pageEmpty()) {
      place(0)
      segStart = segEnd
      return
    }
    _placeParaBlock(
      seg,
      seg.lineBoxes ?? null,
      widowOn,
      sb,
      sa,
      contentH,
      fits,
      place,
      pageEmpty,
      newPage,
      curSection,
      multiCol,
      undefined,
      noCutColH,
      strip,
    )
    segStart = segEnd
  })
  return true
}

/**
 * Hard-cut lines (best effort when the paragraph exceeds one page).
 */
function _hardCutLines(
  block: BlockBox,
  lineBoxes: LineBox[],
  spaceBeforePx: number,
  spaceAfterPx: number,
  fits: (h: number) => boolean,
  place: (h: number) => void,
  pageEmpty: () => boolean,
  newPage: (y: number, section: number) => void,
  curSection: number,
  strip: NoteStrip = NO_NOTE_STRIP,
) {
  const bandH = noteBandHeights(block, lineBoxes)
  const lead = block.lineLeadPx ?? 0
  if (spaceBeforePx > 0) {
    if (!fits(spaceBeforePx) && !pageEmpty()) {
      newPage(block.top, curSection)
    }
    place(spaceBeforePx)
  }
  for (let li = 0; li < lineBoxes.length; li++) {
    const lb = lineBoxes[li]
    const need = lb.height + (bandH?.[li] ?? 0)
    const noted = (bandH?.[li] ?? 0) > 0
    if (noted && !fits(need)) {
      const divided = divideLineNote(
        block,
        lineBoxes,
        li,
        spaceBeforePx,
        need - lb.height,
        strip.roomPx(),
        strip,
      )
      if (divided) {
        strip.take()
        place(divided.placePx)
        strip.carry(divided.carry)
        const next = lineBoxes[li + 1]
        if (!next) return
        newPage(block.top + spaceBeforePx + next.offsetInBlock, curSection)
        continue
      }
    }
    if (!lb.lead && !fits(need - (noted ? 0 : strip.slackPx(lead))) && !pageEmpty()) {
      newPage(block.top + spaceBeforePx + lb.offsetInBlock, curSection)
    }
    if (noted) strip.take()
    place(need)
  }
  if (spaceAfterPx > 0) {
    if (!fits(spaceAfterPx) && !pageEmpty()) {
      // geometric end of the block's text (height also carries the footnote reservation)
      newPage(block.top + block.height - spaceAfterPx - (block.footnoteExtraPx ?? 0), curSection)
    }
    place(spaceAfterPx)
  }
}

/**
 * evenPage/oddPage sections: insert a zero-height blank page slice when the section's
 * first page has the wrong physical parity. Parity is approximated by physical
 * page order (1-based) — exact when page numbers run from 1.
 */
export function insertParityBlanks(slices: PageSlice[], geoms: SectionGeom[]): PageSlice[] {
  const parityOf = (g: SectionGeom | undefined) =>
    g?.startType === 'evenPage' || g?.startType === 'oddPage' ? g.startType : g?.numberingParity
  if (!geoms.some((g) => parityOf(g))) return slices
  const out: PageSlice[] = []
  for (const s of slices) {
    const prev = out[out.length - 1]
    if (prev && s.section !== prev.section) {
      const st = parityOf(geoms[Math.max(0, Math.min(s.section, geoms.length - 1))])
      const ordinal = out.length + 1
      if ((st === 'evenPage' && ordinal % 2 === 1) || (st === 'oddPage' && ordinal % 2 === 0)) {
        out.push({ start: s.start, end: s.start, section: prev.section })
      }
    }
    out.push(s)
  }
  return out
}

/** Whether each page is the first page of its section (for section-level titlePg) */
export function sectionFirstPages(slices: PageSlice[]): boolean[] {
  let prev = -1
  return slices.map((s) => {
    const first = s.section !== prev && !s.continuedSection
    prev = s.section
    return first
  })
}

/** Page containing content-area Y (1-based) */
export function pageAt(slices: ReadonlyArray<{ start: number }>, y: number): number {
  let page = 1
  for (let i = 1; i < slices.length; i++) {
    if (y >= slices[i].start) page = i + 1
  }
  return page
}

/** key of a text column in SliceOutputs.noteReserve: where its page starts in the flow, and its index */
export const noteReserveKey = (pageStart: number, column: number): number =>
  Math.round(pageStart * 10) * 16 + column

/** 0-based page a block or line top belongs to: a top sitting on a page
 *  boundary (within `tol`) opens that page rather than closing the previous one */
export function pageOfY(slices: ReadonlyArray<{ start: number }>, top: number, tol = 0.5): number {
  return pageAt(slices, top + tol) - 1
}

/** the page a divided footnote goes on to, by its id and its reference's flow Y; null = it is whole */
export function noteCarryAt(
  slices: readonly PageSlice[],
  id: string,
  refY: number,
): (NoteCarry & { page: number }) | null {
  const page = slices.findIndex(
    ({ noteCarry: c }) => c && c.id === id && Math.abs(c.refY - refY) < 0.5,
  )
  return page < 0 ? null : { ...slices[page].noteCarry!, page }
}

/**
 * Pages the user can see: an even/odd-section parity blank shares its start with the
 * neighbouring slice and draws no page, so NUMPAGES, the status bar, and the gap
 * header/footer widgets all count only distinct slice starts (up to `upTo` slices).
 */
export function visiblePageCount(slices: PageSlice[], upTo = slices.length): number {
  let n = 0
  for (let i = 0; i < Math.min(upTo, slices.length); i++) {
    // a zero-height predecessor is a deliberate blank page (leading/double w:br,
    // even/odd parity): the page after it is still its own visible page
    if (
      i === 0 ||
      slices[i].start !== slices[i - 1].start ||
      slices[i - 1].end === slices[i - 1].start
    )
      n++
  }
  return n
}

/**
 * SECTIONPAGES per page: the visible pages of the run of slices sharing that page's
 * section, counted like visiblePageCount (a parity blank draws no page).
 */
export function sectionPageCounts(slices: PageSlice[]): number[] {
  const counts: number[] = []
  let runStart = 0
  let visible = 0
  const close = (end: number) => counts.push(...Array<number>(end - runStart).fill(visible))
  for (let i = 0; i < slices.length; i++) {
    if (i > 0 && slices[i].section !== slices[i - 1].section) {
      close(i)
      runStart = i
      visible = 0
    }
    if (
      i === 0 ||
      slices[i].start !== slices[i - 1].start ||
      slices[i - 1].end === slices[i - 1].start
    )
      visible++
  }
  close(slices.length)
  return counts
}

/**
 * Paragraphs cut at a line boundary between two consecutive column windows of
 * different widths (balanced or overflowing, within a region, across stacked
 * regions or across a page turn): the head keeps the first window's width and
 * the tail rewraps at the second's (ColumnBlockPlacement.split). The cut is
 * matched against the block's ColWrapTable when it has one, else against its
 * measured line boxes; a block spanning three windows gets one split only.
 */
export function columnLineSplits(
  blocks: BlockBox[],
  slices: PageSlice[],
  colWidthsOf: (section: number) => number[] | undefined,
): ColumnLineSplit[] {
  const out: ColumnLineSplit[] = []
  type Win = { start: number; w?: number }
  const wins: Win[] = []
  for (const slice of slices) {
    if (!slice.regions) {
      wins.push({ start: slice.start })
      continue
    }
    for (const region of slice.regions) {
      const ws = colWidthsOf(region.section)
      region.columns.forEach((col, c) => wins.push({ start: col.start, w: ws?.[c] }))
    }
  }
  const seen = new Set<number>()
  let bi = 0
  for (let i = 0; i + 1 < wins.length; i++) {
    const wc = wins[i].w
    const wn = wins[i + 1].w
    if (wc === undefined || wn === undefined || Math.abs(wc - wn) < 0.5) continue
    const cut = wins[i + 1].start
    while (bi < blocks.length && blocks[bi].top + blocks[bi].height <= cut + 0.5) bi++
    let idx = -1
    for (let j = bi; j < blocks.length && blocks[j].top < cut - 0.5; j++) {
      const x = blocks[j]
      if (x.floated || x.tableRows || x.fixedWidthPx !== undefined || !x.el) continue
      if (cut < x.top + x.height - 0.5) {
        idx = j
        break
      }
    }
    if (idx < 0 || seen.has(idx)) continue
    const b = blocks[idx]
    const off = cut - b.top
    const table = b.colWraps?.find(
      (t) => Math.abs(t.headWidthPx - wc) < 0.5 && Math.abs(t.tailWidthPx - wn) < 0.5,
    )
    // a balance cut comes from the table; an overflow cut from the measured
    // line boxes (the two can disagree while the DOM still wraps at another width)
    let k = -1
    if (table) {
      for (let m = 1; m < table.n; m++) {
        if (Math.abs(table.headH[m] - off) < 1.5) {
          k = m
          break
        }
      }
    }
    const fromTable = k >= 1
    if (!fromTable && b.lineBoxes) {
      k = b.lineBoxes.findIndex((lb, m) => m >= 1 && Math.abs(lb.offsetInBlock - off) < 1.5)
    }
    if (k < 1) continue
    seen.add(idx)
    out.push({
      bi: idx,
      line: k,
      headWidthPx: wc,
      tailWidthPx: wn,
      cutY: off,
      ...(fromTable && table ? { tailBottom: table.tailBottom[k], shapeY: table.shapeY[k] } : {}),
    })
  }
  return out
}
