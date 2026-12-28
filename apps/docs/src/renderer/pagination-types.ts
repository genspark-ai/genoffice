// Records shared by the pagination modules: measured blocks, page slices,
// section geometry and the patch outputs of a slicing pass.
import type {
  NoteParaFormat,
  RevisionInfo,
  SectionInfo,
  TextFlowDirection,
  TextOutline,
} from '@genoffice/docx-engine'
import type { NoteColumns } from './note-columns'

/** one placeable line of a block; `lead` marks ink-less space a float pushed the
 *  sole line past: the page bottom swallows it without a fit check */
export interface LineBox {
  offsetInBlock: number
  height: number
  lead?: boolean
  /** the line ends in an automatic hyphen and the document keeps such a line off
   *  the bottom of a page (useWord2013TrackBottomHyphenation) */
  hyphenEnd?: boolean
}
export interface BlockBox {
  top: number
  height: number
  /** paragraph pageBreakBefore: force a page break before the block */
  breakBefore?: boolean
  /** breakBefore comes from a leading w:br (real break character, not the
   *  pageBreakBefore property): honored even on the document's blank first page */
  breakBeforeBr?: boolean
  /** further leading w:br beyond the first: each turns the page again (a blank sheet per break) */
  extraBreaksBefore?: number
  /** block ends with a page-break field (w:br type=page, no text after it): force a page break after it */
  breakAfter?: boolean
  /** further trailing w:br beyond the first: blank sheets between this block and the next */
  extraBreaksAfter?: number
  /** mid-paragraph page breaks (w:br type=page with text on both sides):
   *  element-relative Y of the line starting after each break (same space as
   *  lineBoxes offsets); the engine turns the page there and the text before
   *  stays on the current page like Word */
  innerBreaks?: number[]
  /** the first inner break leads the paragraph (w:br page before any text): its
   *  break line needs no room on the page it ends, the text opens the next page */
  leadingBreakCut?: boolean
  /** a page-break-before paragraph lives inside a cell: the row data must exist
   *  even when the table fits its page, or the instruction is invisible */
  hasCellBreak?: boolean
  /** zero-height break carrier (floating-textbox anchor): the break survives a blank page */
  breakForce?: boolean
  /** block contains a column break (w:br type=column): force a column change after it (new page on last column) */
  colBreakAfter?: boolean
  /** the column break leads the block: the block itself opens the next column */
  colBreakBefore?: boolean
  /** source DOM block (filled during canvas measurement, used to position page-gap decorations) */
  el?: HTMLElement
  /** the element's own measured height (px at 100% zoom) before the inter-block
   *  margins and lead space are folded into `height` */
  domHeight?: number
  /** the block's docxIndex (DOM data-idx; new unsaved blocks lack one) */
  docxIndex?: number
  /** owning section index (filled by assignSections) */
  section?: number
  /** section-break paragraphs inserted this session (no docxIndex yet) right before this block */
  unsavedSectBreaksBefore?: number
  /** horizontal margin/padding/border total read while measuring (vertical-text
   *  blocks: their writing-mode decoration would remap those margins later) */
  inlineExtraPx?: number
  /** CSS-floated block (square/tight/through image wrap, w:tblpPr table): the
   *  wrapped text beside it carries the vertical extent, so it consumes no
   *  column height itself (block boxes in normal flow stack ignoring floats) */
  floated?: boolean
  /** float lifted above the flow position into the previous anchor's band (syncAnchorBands) */
  lifted?: boolean
  /** w:tblpPr table (floated or currently flowed by the engine, see floatFlowed) */
  floatTable?: true
  /** floating table the engine renders in normal flow because one of its rows
   *  is taller than a page (no row boundary can split it; a zero-height float
   *  would clip everything past the first page) */
  floatFlowed?: true
  /** height of the float-carry spacer already in front of this block (the
   *  anchor paragraph of a split floating table sits beside the last portion) */
  carryAppliedPx?: number
  /** floating-anchor wrapper whose height is a column-spanning wrap band:
   *  Word keeps the box on its anchor's page and lets the band overflow the
   *  bottom margin — fill the column instead of pushing the block whole */
  bandKeep?: boolean
  /** true bottom of the bandKeep wrapper's floating boxes (px, may exceed
   *  top + height by border/rounding): the closing page must reach it or the
   *  preview treats the box as spilling and re-pins it */
  floatBottom?: number
  /** flow-coord bottom of the paragraph's own side-wrapped picture where it hangs below the text */
  sideFloatBottom?: number
  /** floated w:tblpPr table with vertAnchor page/margin: target Y on the landing
   *  page (px from the page top for 'page', from the content top for 'margin');
   *  the engine resolves it into a --tblp-dy shift (SliceOutputs.floatVShifts) */
  pageRelVyPx?: number
  pageRelVAnchor?: 'page' | 'margin'
  /** w:tblpYSpec keyword: the target is the anchor box edge/centre minus the
   *  block's own height instead of a fixed Y */
  pageRelVSpec?: 'top' | 'center' | 'bottom'
  /** in-flow band (wrapTopAndBottom): the --tblp-dy already in the measured flow, px */
  pageRelVApplied?: number
  /** the engine's applied float shift (--tblp-dy) already subtracted from `top`, px */
  floatShiftPx?: number
  /** inline-flowed w:tblpPr table with a negative text-relative w:tblpY: the
   *  block starts this many px above its flow position (Word hangs it above
   *  the anchor paragraph, into the top margin on a page start) */
  liftPx?: number
  /** text-anchored w:tblpPr table (floated or flowed inline): Word starts it on
   *  the next page when it does not fit the rest of the current one (probe
   *  2026-10-13; the split at row boundaries only begins from there) */
  floatPushWhole?: true
  /** anchor paragraph whose side-wrapped drawings are page obstacles: Word
   *  turns the page before it when a drawing would pass the body bottom and
   *  cannot be pulled up to end there (probe 2026-10-13); floatBottom is the
   *  lowest drawing bottom, floatMaxH the tallest drawing */
  floatKeepWhole?: true
  floatMaxH?: number
  /** compatibilityMode >= 15: the page turn applies and the pull-up stops at the
   *  body bottom; legacy layout overflows the bottom margin (probe 2026-11-03) */
  modernFloatTurn?: true
  /** side-wrapped block picture (picture-only anchor paragraph, CSS float) */
  floatPicture?: true
  /** painted offset of a floatPicture's box below its measured slot (px) */
  anchorDyPx?: number
  /** the block paints off its flow slot (data-anchor-dy): the preview keeps
   *  its boxes on the page its slot lands on (PageCut.anchored) */
  anchorShifted?: true
  /** applied page-relative shift taken out of `top` (the DOM box sits at top + shiftAppliedPx) */
  shiftAppliedPx?: number
  /** in-block line boundaries (relative to block top, ascending, each = a line's starting Y): used to split page-crossing blocks by line */
  lineOffsets?: number[]
  /** min lines kept on each side of a split (widow/orphan control): paragraphs 2, table rows 1 (default) */
  splitMinLines?: number
  /** no visible text/image (empty paragraph mark): flows but doesn't count toward column-balance quotas */
  emptyPara?: boolean
  /** no text and no inline picture: the paragraph's only runs are anchored drawings
   *  (its flow footprint is the mark's strut line) */
  anchorOnly?: boolean
  /** non-reflowable block's rendered width (tables, protected textboxes/objects):
   *  such a block never advances into a narrower column (Word turns the page instead) */
  fixedWidthPx?: number
  /** rendered width (px) of a reflowable block: the unequal-column balance scales its height by measured / column width */
  widthPx?: number
  /** offscreen probes of this paragraph split between two columns of different
   *  widths (fillColWraps): for a cut after k lines wrapped at headWidthPx, the
   *  cut's in-block Y (headH[k]) and the height (tailH[k]) / bottom (tailBottom[k])
   *  of the remaining text rewrapped at tailWidthPx; k runs 0..n (n = line
   *  count at the head width). Same coordinate space as lineBoxes offsets. */
  colWraps?: ColWrapTable[]
  /** the mixed-column painter has no cut or turn shape for this block's kind
   *  (markSeamCutBlocks: a heading, list item, shaded/bordered or RTL paragraph,
   *  a node view): a seamCuts/seamTurns section moves it whole at a column
   *  seam or page turn, so the engine never
   *  reserves a tail the painter would paint in the head column */
  noSeamCut?: true

  // ── F2 line-level page-split extensions ─────────────────────────────────
  /**
   * Paragraph line-box list (from computeLineMetrics, for line-level page splitting).
   * When absent, degrades to F1 block-level greedy placement.
   */
  lineBoxes?: LineBox[]
  /** space before (px), from line-metrics output */
  spaceBeforePx?: number
  /** leading space-before folded into height (top moved up by it) */
  leadFoldPx?: number
  /** space-before laid out as padding inside the box (additive paragraph spacing);
   *  Word drops it when the paragraph opens a page by a natural break */
  padBeforePx?: number
  /** the BlockPlan's space before laid out as a block margin (px; 0 under
   *  additive spacing, where padBeforePx carries it): folded into spaceBeforePx
   *  at the page lead / a forced section start. Plan-less blocks read the
   *  computed margin there instead. */
  marginBeforePx?: number
  /** BlockPlan.dropAtPageTop of a planned block: a natural page lead drops its
   *  space before (absent for plan-less blocks: the section rule decides) */
  dropAtPageTop?: boolean
  /** BlockPlan.forcedLeadSpacePt (px): the space before an explicit break of
   *  this block keeps at the page top */
  forcedLeadSpacePx?: number
  /** BlockPlan.breakLeadSpacePt (px) */
  breakLeadSpacePx?: number
  /** BlockPlan.sectionLeadSpacePt (px): what the first paragraph of a forced
   *  section start keeps of its collapsed margin at the page top */
  sectionLeadSpacePx?: number
  /** forcedLeadSpacePx folded into spaceBeforePx (foldForcedLeadSpaceBefore):
   *  the margin the lead's DOM shows below the gap */
  leadMtPx?: number
  /** space after (px), from line-metrics output */
  spaceAfterPx?: number
  /** flow space to the next block as measured in the single natural flow (px):
   *  the collapsed margins between the two. Unset after a page/margin-anchored
   *  block, whose distance to the next block is not margins */
  flowSpaceAfterPx?: number
  /** auto-multiple extra leading of one line (px): a page's last line needs only
   *  its single-spacing extent, this much may overflow the bottom margin */
  lineLeadPx?: number
  /** total page-bottom footnote reservation folded into `height` by
   *  applyBlockMeta (never into spaceAfterPx: page-bottom exemptions must not
   *  hand it back) */
  footnoteExtraPx?: number
  metaApplied?: boolean
  /** per-reference reservations at their marker offsets (same in-block space
   *  as lineBoxes): a split paragraph charges each note on the page holding
   *  its reference line. Absent = the whole reservation rides the last line. */
  noteBands?: NoteBand[]
  /** break-only paragraph (page-break field, no other content): single line's height, drives absorb-vs-blank-page placement */
  breakOnlyLineH?: number
  /** ink height of the block's sole line when it exceeds the column capacity
   *  (an oversized inline picture): the line has no break points, so Word
   *  starts it at a fresh column top and overflow-clips it at the column
   *  bottom instead of painting into later pages (SliceOutputs.oversizeClips) */
  oversizeLineH?: number

  // ── F2 pagination constraints ───────────────────────────────────────────
  /** keepLines: all lines of the paragraph must be on the same page */
  keepLines?: boolean
  /** keepNext: the paragraph and the next paragraph's first line must be on the same page */
  keepNext?: boolean
  /** widowControl: false = widow/orphan protection off (Word default on) */
  widowControl?: boolean

  // ── F2 table row-level page-split extensions ─────────────────────────────
  /**
   * Table row data (from parseDocx).
   * When present, table rows become the page-split unit (instead of hard pixel cuts).
   */
  tableRows?: TableRowBox[]

  /** endnotes: the virtual end-of-document area (appendEndnotesBlock; no DOM/docxIndex), or one row at a section's end */
  isEndnotes?: boolean

  /** virtual trailing block reserving pages for overflowing floating boxes (appendFloatSpillBlock) */
  isFloatSpill?: boolean

  /** I9 shadow: the break flags the DOM scrape produced for a plan-driven block */
  shadowScrape?: Record<string, unknown>
  /** row keep policy from the BlockPlan; when present the sampler takes the
   *  flags from here instead of the tr attributes and the table XML */
  rowPlan?: RowPlan[]
  /** table block under Word 2013+ layout rules (see BlockMeta.modernTableHeaders) */
  modernTableHeaders?: boolean
  /** table block whose cell paragraphs run without widow/orphan control */
  cellWidowOff?: true
}

/** Model-side keep policy of one table row (pagination-plan.ts) */
export interface RowPlan {
  isHeader: boolean
  cantSplit: boolean
  /** first paragraph of the first cell keeps with next (Word probes 2026-09-17 / 2026-10-13) */
  keepNext?: true
  /** atLeast w:trHeight (pt) */
  minHPt?: number
  /** every cell continues a vertical merge */
  vMergeContinue?: true
  /** a cell paragraph carries pageBreakBefore: the row turns the page there */
  hasForcedBreak?: true
}

/**
 * Table row box (for F2 table row-level page splitting).
 */
export interface TableRowBox {
  /** row height (px) */
  height: number
  /** cantSplit: the row cannot be broken internally (whole row stays on one page) */
  cantSplit?: boolean
  /** tblHeader: the row is a header row, repeated at the top of the next page after a break */
  isHeader?: boolean
  /** a cell paragraph carries keepNext: the row stays on the page of the next row (Word "keep with next" for rows) */
  keepNext?: boolean
  /** vertical merge (vMerge continue): the row continues a merged row; its height is not counted independently */
  vMergeContinue?: boolean
  /** in-row safe cut points (relative to row top, px, ascending): spanning all cells without splitting any text line/image.
   *  Word allows in-row page breaks by default; without cut points or with cantSplit the row is atomic */
  cutYs?: number[]
  /** forced in-row cut points (relative to row top, px, ascending): page breaks the
   *  author instructed inside a cell (a page-break-before paragraph) — they turn the
   *  page at their position regardless of what fits, unlike the content-line cutYs */
  forcedCuts?: number[]
  /** bottom of the lowest content band (text/image rects) relative to row top (px, 0 = empty row):
   *  lets pagination clip declared-height fill below the content instead of pushing pages */
  contentBottom?: number
  /** declared atLeast trHeight (px): reserved space Word never breaks inside —
   *  when it overflows the page remainder the whole row pushes to the next page */
  minHPx?: number
  /** footnote heights of the row's references (px): the row only fits a page
   *  that also holds its notes */
  notesPx?: number
  /** per-cell line geometry of a multi-cell row (Word breaks each cell at its own
   *  line boundary); absent for single-cell rows and exact-height cells */
  cells?: RowCellBox[]
  /** px a previous split patch already added to the DOM tr (data-split-extra) */
  splitExtra?: number
  /** the row's own space below its tallest cell's content when that patch was
   *  made (data-split-pad): with it the natural height follows edits */
  splitPad?: number
  /** the pitch that patch holds the row at (px) */
  splitFill?: number
}

/** One cell of a splittable row, in top-aligned coordinates relative to the row top (px) */
export interface RowCellBox {
  /** clustered line bands [top, bottom], ascending */
  lines: Array<[number, number]>
  /** per line: index of the cell's direct child holding it (the preview's shift target) */
  childOf: number[]
  /** per line: paragraph id (lines sharing an id form one widow/orphan unit) */
  paraOf: number[]
  /** border-box [top, bottom] of each direct child of the cell (clip-path insets
   *  are box-relative; a line's ink sits half a leading inside its box) */
  childBox?: Array<[number, number]>
  /** per direct child: space-after that must fit below its last line when the
   *  cell goes on (px); absent = none */
  childAfter?: number[]
  /** per direct child: space-before a fragment opening at the child keeps (px);
   *  0 when the previous sibling's auto space-after already collapsed it */
  childBefore?: number[]
  /** offset the canvas' vertical-align (middle/bottom) already applied to the content; 0 for top */
  alignDy: number
  /** 0 top, 0.5 middle, 1 bottom */
  alignFrac: number
  /** per line: it ends in an automatic hyphen and the document keeps such a
   *  line off a page bottom (useWord2013TrackBottomHyphenation); absent = none */
  hyphenEnd?: boolean[]
}

/** One column of a multi-column page: a content range in the continuous flow (in-column break semantics match pages) */
export interface PageColumn {
  start: number
  end: number
  /** table continued into the column: header-row range repeated at column top (virtual coordinates) */
  repeatHeader?: { top: number; height: number }
  /** spilled leading of the column's last line (px), see PageSlice.leadSpill */
  leadSpill?: number
}

/** A column-flow region within a page (a continuous column-count change can stack multiple regions vertically on one page) */
export interface PageRegion {
  /** region top relative to the page content-area top (px) */
  top: number
  /** available height per column within the region (px) */
  height: number
  /** owning section index of the region (for column count/width) */
  section: number
  /** content ranges per column (ascending; single-column regions have length 1) */
  columns: PageColumn[]
}

/** Content range [start, end) shown on one page; height ≤ the owning section's page content height */
export interface PageSlice {
  start: number
  end: number
  /** owning section index of this page */
  section: number
  /**
   * tblHeader repetition: this page starts mid-table, so the source table's header
   * rows must render first. top/height is the header rows' range in the continuous
   * flow (virtual coordinates); the preview clones and crops accordingly.
   */
  repeatHeader?: { top: number; height: number }
  /** px the page's clip window opens above `start` (a lifted block hanging
   *  into the top margin, capped at the margin) */
  liftTop?: number
  /** the page's footnote area opens with the rest of a note begun on the page before */
  noteCarry?: NoteCarry
  /**
   * Column flow: provided when this page has cols>1 regions (omitted for single-column
   * pages; consumers use the original path). start/end is still the whole-page flow
   * range (= first column start .. last column end); the span can reach columns × column height.
   */
  regions?: PageRegion[]
  /**
   * Physical content height actually used on a regioned page (last region top +
   * its tallest column). The virtual span (end - start) can exceed the page's
   * content height by stacking columns; canvas gap padding/compression uses this.
   */
  physHeight?: number
  /**
   * The page opens with a native table block. The previous page's preview
   * window ends exactly at that table's top edge, and Chromium pixel-snaps the
   * collapsed top border onto the row the window still shows (markTableSeamSlices).
   */
  leadTable?: true
  /** The page opens inside a native table that began on an earlier page (markTableSeamSlices). */
  cutTable?: true
  /** The previous page ends exactly on a native table's bottom edge, so the outer
   *  half of the collapsed bottom border lies in this page's window (markTableSeamSlices). */
  tailTable?: true
  /** The owning section began mid-page on an earlier page (continuous break), so
   *  this is not its first page for w:titlePg header/footer selection. */
  continuedSection?: true
  /** how far the page's last line box runs past the content bottom (px): the
   *  auto-multiple leading of a paragraph kept by its single-spacing extent
   *  (applyLeadSpills); the preview window grows by it so no glyph is clipped */
  leadSpill?: number
}

/** Pagination geometry for one section */
export interface SectionGeom {
  contentHeight: number
  /** content height of the section's FIRST page when it differs (w:titlePg
   *  header/footer variant push-down); pages render per-variant margins, so
   *  slicing with the default capacity clips/underfills the first page */
  firstContentHeight?: number
  /** content height of the section's even-numbered pages when the even
   *  header/footer variant pushes differently (w:evenAndOddHeaders) */
  evenContentHeight?: number
  /** w:pgNumType w:start: the slicer tracks displayed numbers for the even capacity */
  pageNumberStart?: number
  /** content width (px, page width minus side margins); optional so height-only callers/tests can omit it */
  contentWidth?: number
  /** vertical text only: body height under the first-page / even header
   *  variants (the fill extent contentHeight is sideways and variant-free) */
  firstBodyHeight?: number
  evenBodyHeight?: number
  /** content-area top offset from the page edge (px, header-expanded top margin);
   *  resolves page-anchored w:tblpY targets into content coordinates */
  topPx?: number
  /** full page height (px): page-anchored bottom/center keyword targets */
  pageHeightPx?: number
  /** body bottom to paper edge (px, the larger of pgMar bottom and the footer
   *  extent): how far a legacy-layout anchored drawing may overflow the body;
   *  first/even variants like the content heights */
  marginBottomPx?: number
  firstMarginBottomPx?: number
  evenMarginBottomPx?: number
  /** section start forces a page break (nextPage/evenPage/oddPage, or continuous with different page geometry) */
  forceBreak: boolean
  /** section break type: evenPage/oddPage need physical blank pages inserted to align parity */
  startType?: SectionInfo['startType']
  /** a nextPage section restarting page numbers under w:evenAndOddHeaders: Word
   *  inserts a blank page when the restart number's parity does not match the
   *  physical page, exactly like an evenPage/oddPage break */
  numberingParity?: 'evenPage' | 'oddPage'
  /** equal-width column count (w:cols w:num, default 1): page capacity = columns × column height */
  cols?: number
  /** per-column widths (px, length cols) — differ under w:equalWidth="0" */
  colWidths?: number[]
  /** nextColumn start with the same column count as the previous section: advance one column at the boundary */
  colBreakStart?: boolean
  /** the canvas paints this section's columns through the mixed-column
   *  painter, which realizes a paragraph cut at a column seam inside a page
   *  (editor/column-layout.ts): plain paragraphs split line by line there,
   *  and a block the painter cannot cut moves whole */
  seamCuts?: true
  /** with seamCuts: the painter also realizes a cut at the page turn from the
   *  section's last column to the first column of its next page (ColumnTurnShape),
   *  so paragraphs split line by line there too instead of moving whole */
  seamTurns?: true
  /** sectPr w:textDirection vertical flow: the flow axis is horizontal, so
   *  contentHeight is the page's side-margin width (fill extent) and
   *  contentWidth the body height (line length) */
  vertical?: TextFlowDirection
}

/** A split declared-height row needs its DOM stretched: target total height for the row */
export interface RowFillPatch {
  /** owning table block's virtual top (block identity within one layout pass) */
  blockTop: number
  /** row index (same tr filtering/order as domTableRows) */
  row: number
  /** row total target height (px); the DOM tr gets it as a minimum */
  targetPx: number
  /** part of targetPx added for per-cell continuation shifts (stamped as data-split-extra) */
  extraPx?: number
  /** the row's natural height below its tallest cell's content (stamped as data-split-pad) */
  padPx?: number
}

/** Page-anchored floated table: downward shift placing it at its w:tblpY target */
export interface FloatVShiftPatch {
  /** owning table block's virtual top (block identity within one layout pass) */
  blockTop: number
  /** shift below the flow position (px, ≥0); applied as the --tblp-dy margin */
  dyPx: number
}

/** Floating table with an over-page row: rendered in normal flow so the row page-breaks */
export interface FloatFlowPatch {
  blockTop: number
}

/** Floating table split at row boundaries across pages (Word: the portions
 *  before the last page fill their pages alone, the anchor paragraph and the
 *  wrapping text start beside the last portion) */
export interface FloatSplitPatch {
  blockTop: number
  /** applied page/margin-anchored shift (the cuts are measured from top + dyPx) */
  dyPx: number
  /** virtual Y of each page turn inside the table (a following row's top) */
  cutYs: number[]
  /** virtual distance from the table's flow top to the last portion's top */
  carryPx: number
}

export interface FloatCarryPatch {
  /** carried block's own virtual top (without the spacer already applied) */
  blockTop: number
  /** total spacer height before the block (px) */
  carryPx: number
}

/** Single line taller than its column (oversized inline picture): renderer-baked page-bottom clip */
export interface OversizeClipPatch {
  /** owning block's virtual top (block identity within one layout pass) */
  blockTop: number
  /** landing column's capacity (px); the block DOM is clipped to it */
  clipPx: number
}

/** Word-style split of a multi-cell row: per fragment (page starting at flow y
 *  `from`) the preview positions each cell's children so the fragment's lines sit
 *  at its top and everything else is clipped or hidden */
export interface RowSplitRule {
  from: number
  cell: number
  /** direct child index; `tail` = this child and all following siblings */
  child: number
  tail?: true
  dy?: number
  /** px of the child's top / bottom to clip (lines shown on another page) */
  clipTop?: number
  clipBottom?: number
  hide?: true
}

/** Where one cell of a split row resumes on the page a fragment opens */
export interface RowCellCut {
  /** flow y of the fragment start, as RowSplitRule.from */
  from: number
  cell: number
  /** ink top of the cell's first line on that page (px from the row top) */
  lineY: number
  /** px that line sits above the page turn in the canvas */
  liftPx: number
  /** space-before the line keeps below the page top (px) */
  beforePx: number
}

export interface RowSplitPatch {
  blockTop: number
  row: number
  rules: RowSplitRule[]
  cuts?: RowCellCut[]
}

export interface SliceOutputs {
  /** slicer runs the fixed-point loop took, and where its time went (diagnostics) */
  iterations?: number
  /** the fixed-point loop hit its pass bound without settling */
  iterationsCapped?: boolean
  /** the column-turn safety net fired (content placed without page breaks) */
  runaway?: boolean
  /** row splits that ran out of fragments and fell back to the legacy cut path */
  rowSplitOverflows?: number
  fillMs?: number
  sliceRunMs?: number
  rowFills?: RowFillPatch[]
  rowSplits?: RowSplitPatch[]
  floatVShifts?: FloatVShiftPatch[]
  /** side-wrapped drawings pulled up (dyPx < 0) to the body bottom / paper edge */
  floatPullUps?: FloatVShiftPatch[]
  /** blocks turning the page under an overflowing drawing: a flow spacer carries them past it */
  floatCarries?: FloatCarryPatch[]
  floatFlows?: FloatFlowPatch[]
  floatSplits?: FloatSplitPatch[]
  oversizeClips?: OversizeClipPatch[]
  /** paragraphs the unequal-column balance wants to cut mid-paragraph but has no
   *  ColWrapTable for yet (fillColWraps measures them, then the slicer reruns) */
  colWrapRequests?: ColWrapRequest[]
  /** chain blocks the keepNext walk wants line data for although they lie on
   *  no page edge (fillLineBoxes samples them, then the slicer reruns) */
  lineRequests?: Set<BlockBox>
  /** the slicing before parity blanks were inserted (what a resumed pass builds on) */
  preParity?: PageSlice[]
  /**
   * input: height a column gives up to its page's footnote area beyond the notes
   * charged in the column itself, by page start and column (noteReserveKey). Set
   * on pages of text columns under a footnote area in columns (pagination-note-columns).
   */
  noteReserve?: Map<number, number>
  /**
   * input: called as a page opens at `y` of the flow, in front of `block` (the
   * block being placed; `first`: the run's first page). Footnote areas in columns
   * charge the notes after it as continuing this page. `shiftPx`: what the notes the
   * page opens with cost beyond what their lines already carry; `withNotes`: it
   * opens with notes, so it has a separator whatever their lines carry.
   */
  notePage?: (
    block: BlockBox | undefined,
    y: number,
    section: number,
    first: boolean,
  ) => { shiftPx: number; withNotes: boolean }
}

export interface ColWrapTable {
  headWidthPx: number
  tailWidthPx: number
  /** line count at the head width */
  n: number
  headH: number[]
  tailH: number[]
  /** content-box bottom of the split paragraph */
  tailBottom: number[]
  /** where the float shape's edge sits for a cut after k lines: the head's
   *  last ink bottom (head narrower) or the tail's first ink top (tail
   *  narrower) — the midpoint cut Y can fall inside the neighbouring line box */
  shapeY: number[]
}

export interface ColWrapRequest {
  blockTop: number
  headWidthPx: number
  tailWidthPx: number
}

/** A paragraph cut at a line boundary between two columns of different widths:
 *  the head lines wrap at the first column's width, the tail at the second's */
export interface ColumnLineSplit {
  /** block index */
  bi: number
  /** head line count */
  line: number
  headWidthPx: number
  tailWidthPx: number
  /** in-block Y of the cut (lineBoxes space) */
  cutY: number
  /** in-block Y of the split paragraph's content bottom when known from a ColWrapTable */
  tailBottom?: number
  /** ColWrapTable.shapeY for this cut */
  shapeY?: number
}

/** Per-section header/footer content heights (px); sectionGeoms uses these to compute body push-down */
export interface SectionHfHeights {
  headerPx: number
  footerPx: number
  /** titlePg first-page variant heights (only set for sections with w:titlePg):
   *  the section's first page renders these strips, so its capacity differs */
  firstHeaderPx?: number
  firstFooterPx?: number
  /** evenAndOddHeaders even-page variant heights (only set under the flag):
   *  even pages render these strips, so their capacity differs too */
  evenHeaderPx?: number
  evenFooterPx?: number
  /** how far above the paper's bottom edge a floating footer picture keeps the body
   *  (hfFooterRisePx), per variant; absent when no picture reaches up there */
  footerRisePx?: number
  firstFooterRisePx?: number
  evenFooterRisePx?: number
}

/** One block's mixed-column canvas placement (consumed by editor/column-layout.ts) */
export interface ColumnBlockPlacement {
  el: HTMLElement
  /** column width (px); absent in single-column regions */
  widthPx?: number
  /** owning section's content width (--doc-content-w): tables resolve their spill/centering caps against it */
  contentWPx?: number
  /** owning section's side margins (--doc-margin-left/right overrides) */
  marginLeftPx?: number
  marginRightPx?: number
  /** owning section's top margin (--doc-margin-top override) in docs whose sections disagree on it */
  marginTopPx?: number
  /** owning section's typed docGrid pitch (pt); 0 = untyped section in a
   *  mixed-grid doc (opts out like snapToGrid=0) */
  gridPitchPt?: number
  /** owning section's character-grid letter-spacing delta (pt, docGrid charSpace/4096) */
  charSpacePt?: number
  /** single-byte half of charSpacePt under balanceSingleByteDoubleByteWidth */
  charSpaceSbPt?: number
  /** owning section's character-cell pitch (pt, snapToChars) */
  charCellPt?: number
  /** owning section's w:adjustRightInd share (pt, sectionRightIndentPt) */
  rightIndentPt?: number
  dx: number
  dy: number
  /** region of its page and column of that region the block starts in ("region.column") */
  at?: string
  /** the part of dx owed to w:mirrorIndents: the export sheets, which place pages themselves, apply it alone */
  mirrorDx?: number
  /** left edge of the block's page on the shared paper (--page-cx): pages narrower
   *  than the paper are centered; separate from dx so page-relative anchors can
   *  undo the column shift alone */
  pageDx?: number
  /** block of a vertical-text section: rendered as a writing-mode box whose
   *  flow footprint is trimmed back to the measured horizontal one (marginBottomPx) */
  vertical?: VerticalBlockSpec
  /** paragraph straddling two columns of different widths: widthPx is the wider
   *  one and a leading float shape narrows the head or the tail lines. With a
   *  cut or a turn the painter moves the tail into its own column, and that
   *  shape's floats narrow the lines on the canvas instead */
  split?: ColumnSplitShape
  /** paragraph the engine cut line by line across consecutive equal-width
   *  columns of one region: painted as one multicol box (see ColumnCutShape) */
  cut?: ColumnCutShape
  /** paragraph the engine cut at a page turn, from its section's last column
   *  to the first column of the next page: dx is the tail's column, dy the
   *  head's (see ColumnTurnShape) */
  turn?: ColumnTurnShape
  /** first block of a section that opens a new page: clears the previous
   *  section's CSS floats so a page-bottom floating table cannot push it */
  sectionPageStart?: true
  /** table whose rows run on through several columns (ColumnTableShape); dx and
   *  dy place its container: the first track at the top of the first page */
  table?: ColumnTableShape
}

/**
 * Paint geometry of a paragraph cut at the seams of consecutive equal-width
 * columns (px). The element becomes a CSS multicol box of `count` fragments,
 * one per column: the fragment pitch (lineWidthPx + gapPx) is the column
 * pitch, and the box keeps its measured content height, so the flow below it
 * stays where the engine measured it. Each cut is a forced column break that
 * lifts the line after it onto its column's top.
 */
export interface ColumnCutShape {
  /** column fragments (cuts + 1) */
  count: number
  /** the paragraph's line width (content box) in one column */
  lineWidthPx: number
  /** fragment gap: column pitch minus the line width */
  gapPx: number
  /** measured content-box height: the multicol height */
  heightPx: number
  /** per cut: element-relative Y of the first line after it (lineBoxes space) */
  offsetsPx: number[]
  /** per cut: margin-top of the forced break (negative: up to the column top) */
  liftsPx: number[]
  /** per cut: DOM position where that line starts, resolved in the unsplit
   *  (measuring) state; the painter turns these into editor positions */
  anchors?: Array<{ node: Node; charOffset: number } | null>
  /** the two columns differ in width (one cut only): the fragments are as wide
   *  as the wider column and a float narrows the lines of the narrower one */
  narrow?: ColumnCutNarrow
}

/**
 * The float that narrows one part of a paragraph cut between two columns of
 * different widths (px). A narrower head gets it on the left, at the paragraph
 * start: its lines end at the column gap, and the box starts widthPx left of
 * the head's column. A narrower tail gets it on the right, after the cut.
 */
export interface ColumnCutNarrow {
  side: 'head' | 'tail'
  /** difference of the two column widths */
  widthPx: number
  /** content-box height of the narrowed lines */
  heightPx: number
}

/**
 * Paint geometry of a paragraph cut at a page turn of equal-width columns
 * (px): head lines at the bottom of the page's last column, tail lines at the
 * top of the next page's first column, the page gap between them inside the
 * paragraph. The element spans from the tail's column to the head's
 * (shiftPx wider) and is translated by the tail's column dx and the head's
 * column dy. A left float as tall as the head pushes the head lines over
 * into their column; a right float as tall as the tail, placed after the gap,
 * keeps the tail lines in theirs. The page gap inside takes liftPx less pull
 * (the tail lays out that much lower, so it paints at its own page top, the
 * gap where a block gap would be), and the element's bottom margin gives the
 * same distance back, so the next block stays where the engine measured it.
 */
export interface ColumnTurnShape {
  /** head column's left minus the tail column's left (a paragraph split off
   *  the turned one goes back to the head's column: dx + shiftPx) */
  shiftPx: number
  /** content-box heights of the head lines and of the tail lines */
  headPx: number
  tailPx: number
  /** how far the head's column paints above its stacked flow place (−dy) */
  liftPx: number
  /** margin-bottom that returns liftPx to the flow (collapsing with the next
   *  block's margin-top as the measured margins did) */
  marginBottomPx: number
  /** element-relative Y of the first tail line (lineBoxes space) */
  offsetPx: number
  /** DOM position where the first tail line starts, resolved in the unsplit
   *  (measuring) state */
  anchor?: { node: Node; charOffset: number } | null
  /** editor position of the tail start, when resolved before the page gaps
   *  change the paragraph's DOM (the gap at the turn sits there) */
  pos?: number
  /** how far below the head's end the page gap inside the paragraph sits on
   *  the canvas (px; set with the gap, turnGap): the head's column ends that
   *  much above the page's tallest one */
  gapDropPx?: number
  /** columns of different widths: how much wider than its column width
   *  (the wider of the two) the element is (shiftPx when absent) */
  spanPx?: number
  /** columns of different widths: width of the float that keeps the tail
   *  lines in their column (shiftPx when absent) */
  tailFloatPx?: number
}

/**
 * A table whose rows run on through several columns, on one page or over page
 * turns (doc-col-table): the element is painted as a multicol container whose
 * tracks are the columns the table uses, one row of tracks per page. A forced
 * break before the first row of each part moves it into its column; the rows
 * stay one table, so borders, selection and hit-testing are native.
 */
export interface ColumnTableShape {
  /** tracks a page takes; the columns the table uses sit on some or all of them */
  tracks: number
  trackWidthPx: number
  trackGapPx: number
  /** the section's columns fill right to left */
  rtl?: boolean
  /** height of a row of tracks */
  trackHeightPx: number
  /** space from the first track's top to the table's first row, through the
   *  tracks left empty before it */
  leadPx: number
  /** height the table keeps in the flow, so the next block stays where the
   *  engine measured it */
  flowPx: number
  /** the table's own width and column widths, as measured in the plain flow */
  widthPx: number
  colsPx: number[]
  /** bottom of the last row from the container's top */
  endPx: number
  parts: ColumnTablePart[]
  /** boxes that carry merged cells on past the breaks they cross */
  fills: ColumnTableFill[]
}

/** one grid slot of a merged cell below a break, drawn in row `row` before the
 *  row's own cell number `cell` */
export interface ColumnTableFill {
  row: number
  cell: number
  css: string
}

/** the rows from `row` on, up to the next part's */
export interface ColumnTablePart {
  row: number
  /** tracks forward from the part before (1: the next one) */
  breaks: number
  /** space above the part inside its track (repeated header rows follow it) */
  offsetPx: number
  /** height the engine reserved for repeated header rows above the part */
  headerPx: number
  /** the part opens this page (0-based): the page gap row sits before it */
  turnPage?: number
  /** top of that page gap from the container's top */
  gapTopPx?: number
  /** clones of the header rows (parts inside a page; a page gap brings its own) */
  headerEls?: HTMLElement[]
  headerKey?: string
}

/** Geometry of the float that rewraps part of a straddling paragraph (px,
 *  relative to the block's content-box top, same space as the float itself) */
export interface ColumnSplitShape {
  /** float width = difference of the two column widths */
  floatPx: number
  /** float height: the head's height (head narrower) or the tail's bottom (tail narrower) */
  heightPx: number
  /** shape-outside top inset: 0 for a narrower head, the head's height for a narrower tail */
  insetPx: number
  /** RTL section: the float sits on the left */
  rtl?: boolean
}

export interface VerticalBlockSpec {
  mode: TextFlowDirection
  marginBottomPx: number
  /** page-leading block keeps its space-before (it sets the flow start like a horizontal page) */
  firstOnPage: boolean
  /** an upright table: its measured height, which it gives back to the flow */
  table?: { heightPx: number }
  /** the block starts beside an upright table: its lines begin this far in */
  insetPx?: number
}

export interface MeasuredContent {
  blocks: BlockBox[]
  totalHeight: number
  /** absolutely-positioned boxes of floating-textbox anchors (virtual coords, shift-neutral) */
  floats: FloatBox[]
  /** docxIndex of section-break chips present in the DOM but excluded from the block
   *  list (zero-height in Word): liveSections must still see their boundaries */
  sectBreaks: Set<number>
}

/** one floating textbox/shape box: DOM element + gapless virtual position */
export interface FloatBox {
  el: HTMLElement
  top: number
  height: number
  /** gapless virtual position of the anchor wrapper (the box's page follows it) */
  anchorTop: number
  /** page-pinned box: `top` is raw page-relative Y, not a flow position */
  pinned: boolean
  /** page/margin-relative V rendered from the anchor: `top` - `anchorTop` is
   *  the page-relative Y; the box belongs at that offset on the anchor's page */
  pageRelV: boolean
  pageRelFromPage?: boolean
  /** wrapNone/front/behind box: stays clipped on its anchor's page, never opens a trailing page */
  noSpill?: boolean
}

/** a footnote continued on the next page: which one, and the px of it on each page */
export interface NoteCarry {
  /** the note's w:id: other notes of its line have the same refY, and stay whole */
  id?: string
  /** its reference's flow Y */
  refY: number
  headPx: number
  restPx: number
}

/** how a footnote may be divided between two pages: equal lines, at least `keep` on either */
export interface NoteCut {
  linePx: number
  count: number
  keep: number
}

/** one footnote reference's reservation inside its block */
export interface NoteBand {
  /** the note's w:id */
  id?: string
  offset: number
  /** px charged with the reference's line: the note's own height, or what it adds
   *  to a footnote area laid out in columns (pagination-note-columns) */
  height: number
  /** the note's line boxes, on pages whose footnote area can have columns */
  lines?: readonly number[]
  /** absent = the note stays on one page */
  cut?: NoteCut
  /** table blocks: the row holding the reference */
  row?: number
}

/** Page-bottom footnote entry (number/text/estimated height): shared by canvas page gaps and the pagination preview */
/** class of an endnote row drawn in the flow at a section's end (editor/section-endnotes.ts) */
export const SECT_NOTE_CLASS = 'page-sect-note'

/** spaces of a note paragraph drawn `px` narrower each: [from, to) in the paragraph's text */
export interface NoteSqueeze {
  from: number
  to: number
  px: number
}

export interface PageNoteItem {
  no: number
  /** w:numFmt of the note's section; absent = the kind's document format */
  fmt?: string
  id: string
  text: string
  /** note body has no self-reference mark run: Word draws the entry without a numeral */
  noRefMark?: true
  /** white space the file has between the number and the text (absent = one space) */
  markGap?: string
  /** the note's first paragraph is right-to-left in the file */
  bidi?: true
  height: number
  /** per paragraph, what its justified lines narrow (editor/note-squeeze) */
  squeezes?: NoteSqueeze[][]
  /** on the last page, a note with tracked changes as it reads with them accepted: what the
   *  canvas shows there, while the sheets that print keep the markup */
  accepted?: Omit<PageNoteItem, 'no' | 'id' | 'fmt' | 'cols' | 'part' | 'accepted'>
  /** the part of a note divided between two pages: `height` px of it from `fromPx` down */
  part?: { fromPx: number }
  /** the columns the note's section lays a footnote area out in; a page takes its first note's */
  cols?: NoteColumns
  /** resolved note-style line height (px): the renderers set it inline so the entry's line boxes match the reservation model */
  lineHeightPx?: number
  /** resolved note-style base font size (pt) */
  fontSizePt?: number
  /** resolved note font as a CSS family stack (run font over the style chain) */
  fontFamily?: string
  /** rich display runs (one group per paragraph); omitted for unformatted footnotes, rendering falls back to plain text */
  richParas?: Array<
    Array<{
      text: string
      bold?: boolean
      italic?: boolean
      underline?: boolean
      strike?: boolean
      color?: string
      sizeHalfPoints?: number
      fontAscii?: string
      caps?: 'all' | 'small' | 'none'
      textOutline?: TextOutline
      ins?: RevisionInfo
      del?: RevisionInfo
      vertAlign?: 'superscript' | 'subscript'
      refMark?: true
    }>
  >
  /** alignment and indents, one entry per paragraph; absent when every paragraph has the defaults */
  paraFormats?: NoteParaFormat[]
}

/**
 * Block-level pagination constraints (injection channel from parse-layer results into DOM-measured blocks).
 * The canvas/preview measureBlocks only has geometry; semantics like keepNext are attached by docxIndex.
 */
export interface BlockMeta {
  keepNext?: boolean
  keepLines?: boolean
  /** paragraph opted out of section line numbering (w:suppressLineNumbers) */
  suppressLineNumbers?: boolean
  /** the style chain's share of the flags above: a measured paragraph element takes its
   *  direct flags from its own data-para and only these from the parse layer */
  paraStyle?: {
    keepNext?: boolean
    keepLines?: boolean
    widowControl?: boolean
    suppressLineNumbers?: boolean
  }
  /** pageBreakBefore (direct or style-level): force a page break before the block */
  breakBefore?: boolean
  /** false only when explicitly disabled (Word default on) */
  widowControl?: false
  /** table blocks: per-tr header/unsplittable/reserved-height flags (applied by fillLineBoxes when collecting rows) */
  tableRowFlags?: Array<{
    isHeader: boolean
    cantSplit: boolean
    keepNext?: boolean
    minHPx?: number
  }>
  /** Word 2013+ table layout (settings compatibilityMode >= 15): a tblHeader block that doesn't fit the
   *  remaining space (or would stay alone at the page bottom) pushes the table to a fresh page, and
   *  widow/orphan control applies inside split cells */
  modernTableHeaders?: boolean
  /** Word 2013+ anchored-drawing page turn (see BlockBox.modernFloatTurn) */
  modernAnchorFloats?: boolean
  /** table block: the document default turns widow/orphan control off and no cell paragraph turns it back on */
  cellWidowOff?: true
  /** page-bottom height reserved for footnote refs inside the block (px): merged into the block height (consumes page capacity like Word's note area) */
  footnoteExtraPx?: number
  /** per-reference reservation heights in run order (matched to the block's
   *  marker elements so a split paragraph charges each note at its line) */
  footnoteBands?: Array<{
    id?: string
    heightPx: number
    lines?: readonly number[]
    cut?: NoteCut
  }>
}

export type BlockMetaOf = (docxIndex: number) => BlockMeta | undefined
