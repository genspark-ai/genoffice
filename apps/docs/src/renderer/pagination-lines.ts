// DOM line-box sampling for page-crossing blocks (cached per element), the
// line-split re-slice, table row cut positions and line anchors.
import { rangeSlot } from './dom-range'
import { applyBlockMeta, lineLeadPx, lineSampleFacts, unshiftRunRect } from './pagination-measure'
import { CapacityWindows, SortedYs } from './pagination-index'
import { blockInlineExtraPx } from './pagination-sections'
import {
  columnLineSplits,
  computeSectionedSlicesF2,
  insertParityBlanks,
  pageNoAfterOf,
  ROW_SEAM_TOL_PX,
  sectionFirstPages,
  type SliceResume,
} from './pagination-slices'
import type {
  BlockBox,
  BlockMetaOf,
  ColWrapRequest,
  ColWrapTable,
  PageSlice,
  ParagraphLineSample,
  RowCellBox,
  RowSplitPatch,
  RowSplitRule,
  SectionGeom,
  SliceOutputs,
  TableRowBox,
  TableLineSample,
  LineBox,
} from './pagination-types'

const rowRange = rangeSlot()
const lineRange = rangeSlot()
const charRange = rangeSlot()
const anchorRange = rangeSlot()

/**
 * Two-pass slicing: slice by block first, then collect DOM line-box boundaries for
 * blocks crossing page bounds and re-slice. Only blocks that cross a page or exceed
 * one page get line collection (at most one per page, negligible cost).
 * metaOf: docxIndex → parse-layer pagination constraints (keepNext/widow/table row flags).
 */
/**
 * Resume a pass from the first page whose slicing can differ from the previous
 * pass: the pages above it are taken over unchanged and only the blocks from
 * that page on are sliced (Word starts repagination at the changed page too).
 */
export interface PassResume {
  /** the previous pass's slicing before parity blanks (SliceOutputs.preParity) */
  prevSlices: PageSlice[]
  /** index into prevSlices of the first page to slice again */
  page: number
  /** index into blocks of that page's first block (its top is the page start) */
  block: number
  /** the previous pass's outputs: patches for blocks above the page are kept */
  prevOut?: SliceOutputs
}

const PATCH_KEYS = [
  'rowFills',
  'rowSplits',
  'floatVShifts',
  'floatPullUps',
  'floatCarries',
  'floatFlows',
  'floatSplits',
  'oversizeClips',
] as const

/**
 * Carry the previous pass's line/row samples onto the freshly measured blocks
 * of a streaming open's pass (genoffice#526): only the appended tail can
 * change layout, and fillLineBoxes skips blocks that already carry samples, so
 * the unchanged prefix pays no DOM sampling at all — the sampler's own
 * per-element cache still charges a full subtree signature per block per pass.
 *
 * Gated on pure appends: `dirty` is the first top-level index the pass was
 * triggered for, `lastPassChildCount` the document's child count at the last
 * pass. An edit below the append frontier (dirty < lastPassChildCount)
 * disables the carry outright — a same-height edit would keep stale line
 * boxes the height gate cannot see; an edit above it sits beyond the element
 * identity prefix and never matches. A webfont load reaches the pass with
 * dirty = null, so the gate drops the carry there too (line boxes shift
 * without height). Caller passes `pending` (a phased open is streaming) so
 * this module stays decoupled from the phased-open state.
 */
export function carryStreamedSamples(
  blocks: BlockBox[],
  lastBlocks: BlockBox[],
  opts: { pending: boolean; dirty: number | null; lastPassChildCount: number },
): number {
  if (!opts.pending || lastBlocks.length === 0) return 0
  if (opts.dirty === null || opts.dirty < opts.lastPassChildCount) return 0
  const n = Math.min(blocks.length, lastBlocks.length)
  let carried = 0
  for (let i = 0; i < n; i++) {
    const b = blocks[i]
    const p = lastBlocks[i]
    // element identity is the append frontier: once it diverges (user
    // insert/delete, remount), the arrays no longer align
    if (!b.el || b.el !== p.el) break
    if (Math.abs(b.height - p.height) > 0.01) continue
    if ((b.spaceAfterPx ?? 0) !== (p.spaceAfterPx ?? 0)) continue
    if ((b.widthPx ?? -1) !== (p.widthPx ?? -1)) continue
    if (p.lineBoxes) b.lineBoxes = p.lineBoxes
    if (p.tableRows) {
      b.tableRows = p.tableRows
      // the sampler skips a carried block, so its all-rows keepNext rides along
      if (p.tableRows.every((r) => r.keepNext)) b.keepNext = true
    }
    if (p.lineLeadPx !== undefined) b.lineLeadPx = p.lineLeadPx
    if (p.colWraps) b.colWraps = p.colWraps
    if (p.oversizeLineH !== undefined) b.oversizeLineH = p.oversizeLineH
    if (p.lineBoxes || p.tableRows) carried++
  }
  return carried
}

export function sliceWithLineSplit(
  blocks: BlockBox[],
  geoms: SectionGeom[],
  totalHeight: number,
  zoomFactor: number,
  metaOf?: BlockMetaOf,
  out?: SliceOutputs,
  resume?: PassResume,
): PageSlice[] {
  applyBlockMeta(blocks, metaOf, zoomFactor)
  const outs: SliceOutputs = out ?? {}
  const passes = lineSplitPasses(blocks, geoms, totalHeight, outs, resume)
  sigMemo = new Map()
  try {
    let pass = passes.next()
    while (!pass.done) {
      const { run, slices } = pass.value
      const sampling = prepareLineSampling(run, geoms, slices, outs.lineRequests)
      const changed = sampling.fill(zoomFactor, metaOf)
      const wrapped = fillColWraps(run, colWrapRequestsOf(run, slices, geoms, outs), zoomFactor)
      pass = passes.next(changed || wrapped)
    }
    return pass.value
  } finally {
    sigMemo = null
  }
}

/** Pause after each cut calculation so a windowed view can mount only the
 * requested source ranges, release them, and resume the same fixed-point loop. */
export function* lineSplitPasses(
  blocks: BlockBox[],
  geoms: SectionGeom[],
  totalHeight: number,
  outs: SliceOutputs,
  resume?: PassResume,
  range?: { start?: SliceResume; stopBefore?: number },
): Generator<{ run: BlockBox[]; slices: PageSlice[] }, PageSlice[], boolean> {
  outs.colWrapRequests ??= []
  outs.lineRequests ??= new Set()
  const prefix = resume ? resume.prevSlices.slice(0, resume.page) : []
  const run = resume ? blocks.slice(resume.block) : blocks
  const seed = resume ? resumeSeed(resume.prevSlices, resume.page, geoms) : range?.start
  const cut = () =>
    prefix.concat(computeSectionedSlicesF2(run, geoms, totalHeight, outs, seed, range?.stopBefore))
  let slices = cut()
  // re-slicing can surface new candidate blocks (a block pushed to a page top only
  // after an earlier block gained line data) — iterate to a fixed point, bounded.
  // The cascade can run one block per page boundary (a dense two-column grid doc
  // packs tighter on every pass: SAS prod_043 left whole paragraphs unsplit at
  // column bottoms with a bound of 3), so the bound follows the page count.
  const maxPasses = Math.max(3, Math.min(24, slices.length))
  outs.iterations = 1
  outs.iterationsCapped = true
  outs.fillMs = 0
  outs.sliceRunMs = 0
  for (let i = 0; i < maxPasses; i++) {
    const t0 = performance.now()
    const changed = yield { run, slices }
    outs.fillMs += performance.now() - t0
    if (!changed) {
      outs.iterationsCapped = false
      break
    }
    const t1 = performance.now()
    slices = cut()
    outs.sliceRunMs += performance.now() - t1
    outs.iterations++
  }
  if (resume?.prevOut) keepPatchesAbove(outs, resume.prevOut, resume.prevSlices[resume.page].start)
  outs.preParity = slices
  return insertParityBlanks(slices, geoms)
}

/**
 * Whether a pass can resume at page `page` of a previous slicing: a page of its
 * own (a blank sharing its start with the page before it is re-created by the
 * first block's extra breaks, so resuming there would double it) that opens
 * neither inside a table nor under a lifted block.
 */
export function isResumePage(prev: PageSlice[], page: number): boolean {
  const p = prev[page]
  if (page < 1 || !p || p.end <= p.start + 0.01) return false
  if (prev[page - 1].start >= p.start - 0.5) return false
  return !p.repeatHeader && !p.liftTop
}

function resumeSeed(prev: PageSlice[], page: number, geoms: SectionGeom[]): SliceResume {
  const p = prev[page]
  const continued = !!p.continuedSection
  const geomOf = (s: number) => geoms[Math.max(0, Math.min(s, geoms.length - 1))]
  let pageNo = 0
  for (let i = 0; i <= page; i++) {
    pageNo = pageNoAfterOf(geomOf, pageNo, i > 0 ? prev[i - 1].section : -1, prev[i].section)
  }
  return {
    y: p.start,
    section: p.section,
    firstOfSection: !continued && (page === 0 || prev[page - 1].section !== p.section),
    continued,
    pageNo,
  }
}

/** patches of the previous pass for blocks above `y` stay; the resumed run only produced the rest */
function keepPatchesAbove(outs: SliceOutputs, prev: SliceOutputs, y: number): void {
  type Patches = Record<string, Array<{ blockTop: number }> | undefined>
  const o = outs as Patches
  const p = prev as Patches
  for (const key of PATCH_KEYS) {
    const kept = p[key]?.filter((patch) => patch.blockTop < y - 0.5)
    if (kept?.length) o[key] = [...kept, ...(o[key] ?? [])]
  }
}

/** Balance requests plus the tables every line-cut paragraph between unequal
 *  columns needs for its split shape (tail height at the second width). */
export function colWrapRequestsOf(
  blocks: BlockBox[],
  slices: PageSlice[],
  geoms: SectionGeom[],
  out: SliceOutputs,
): ColWrapRequest[] {
  const reqs = [...(out.colWrapRequests ?? [])]
  const colWidthsOf = (s: number) => geoms[Math.max(0, Math.min(s, geoms.length - 1))]?.colWidths
  for (const sp of columnLineSplits(blocks, slices, colWidthsOf)) {
    if (sp.tailBottom !== undefined) continue
    reqs.push({
      blockTop: blocks[sp.bi].top,
      headWidthPx: sp.headWidthPx,
      tailWidthPx: sp.tailWidthPx,
    })
  }
  return reqs
}

const colWrapCache = new WeakMap<HTMLElement, { sig: string; tables: ColWrapTable[] }>()

/** Formatting the probe depends on: the paragraph's own text properties and the
 *  markup of its runs (inline sizes, indents); pagination widgets (the split
 *  float, in-block gaps) are layout state, not formatting. Width and height are
 *  deliberately absent: the split itself changes both. */
function colWrapSig(el: HTMLElement, zoomFactor: number): string {
  const cs = getComputedStyle(el)
  const props = [
    cs.fontFamily,
    cs.fontSize,
    cs.lineHeight,
    cs.textIndent,
    cs.textAlign,
    cs.letterSpacing,
    cs.wordSpacing,
    cs.paddingLeft,
    cs.paddingRight,
    cs.paddingTop,
    cs.paddingBottom,
    cs.marginLeft,
    cs.marginRight,
    cs.direction,
  ].join('|')
  let h = 5381
  for (const n of Array.from(el.childNodes)) {
    if (
      n instanceof Element &&
      (n.classList.contains('doc-col-split-float') || n.classList.contains('page-gap'))
    )
      continue
    const text = n instanceof Element ? n.outerHTML : (n.textContent ?? '')
    for (let i = 0; i < text.length; i++) h = ((h << 5) + h + text.charCodeAt(i)) | 0
  }
  return `${lineSampleFontEpoch}:${Math.round(zoomFactor * 1000)}:${props}:${h}`
}

export const sameWraps = (t: { headWidthPx: number; tailWidthPx: number }, r: ColWrapRequest) =>
  Math.abs(t.headWidthPx - r.headWidthPx) < 0.5 && Math.abs(t.tailWidthPx - r.tailWidthPx) < 0.5

/**
 * Attach the requested ColWrapTables (probeColWrap, cached per element and text
 * until the text or fonts change). Returns whether any block gained a table (the
 * caller re-slices).
 */
export function fillColWraps(
  blocks: BlockBox[],
  requests: ColWrapRequest[],
  zoomFactor: number,
  probe: typeof probeColWrap = probeColWrap,
): boolean {
  let changed = false
  for (const req of requests) {
    const b = blocks.find((x) => x.el && Math.abs(x.top - req.blockTop) < 0.5)
    if (!b?.el) continue
    if (b.colWraps?.some((t) => sameWraps(t, req))) continue
    const sig = colWrapSig(b.el, zoomFactor)
    let entry = colWrapCache.get(b.el)
    if (!entry || entry.sig !== sig) {
      entry = { sig, tables: [] }
      colWrapCache.set(b.el, entry)
    }
    let table = entry.tables.find((t) => sameWraps(t, req))
    if (!table) {
      const probed = probe(b.el, req.headWidthPx, req.tailWidthPx, zoomFactor)
      if (!probed) continue
      table = probed
      entry.tables.push(table)
    }
    b.colWraps = [...(b.colWraps ?? []), table]
    changed = true
  }
  return changed
}

/** Hidden probe copy of the canvas page: same classes/inline vars as the
 *  ProseMirror root (so the clone inherits every page rule), measuring state,
 *  zero-height overflow box that contains the probe's oversized float. */
function probeHost(pm: HTMLElement): HTMLElement | null {
  const parent = pm.parentElement
  if (!parent) return null
  const wrap = document.createElement('div')
  wrap.className = `${pm.className} measuring-columns doc-col-probe`
  const style = pm.getAttribute('style')
  if (style) wrap.setAttribute('style', style)
  const dir = pm.getAttribute('dir')
  if (dir) wrap.setAttribute('dir', dir)
  wrap.setAttribute('aria-hidden', 'true')
  Object.assign(wrap.style, {
    position: 'absolute',
    left: '0',
    top: '0',
    boxSizing: 'border-box',
    width: `${pm.offsetWidth}px`,
    height: '0',
    overflow: 'hidden',
    visibility: 'hidden',
    pointerEvents: 'none',
    columnCount: 'auto',
  })
  parent.appendChild(wrap)
  return wrap
}

/** The float that rewraps part of a straddling paragraph (same element in the
 *  probe and on the canvas, see setColumnLayout) */
export function splitFloatStyle(
  floatPx: number,
  heightPx: number,
  insetPx: number,
  rtl: boolean | undefined,
): string {
  const r = (n: number) => Math.round(n * 100) / 100
  return `float:${rtl ? 'left' : 'right'};width:${r(floatPx)}px;height:${r(heightPx)}px;shape-outside:inset(${r(insetPx)}px 0 0 0)`
}

const PROBE_FLOAT_H = 1e5

/**
 * Measure a paragraph split between two columns of different widths: a clone at
 * the wider width carries the same leading float shape the canvas will use, so
 * for every head line count k the probe reads the cut Y (lines wrapped at the
 * head width) and the bottom of the remaining lines rewrapped at the tail width.
 * Null when the paragraph has no measurable lines.
 */
export function probeColWrap(
  el: HTMLElement,
  headWidthPx: number,
  tailWidthPx: number,
  zoomFactor: number,
): ColWrapTable | null {
  const pm = el.parentElement
  if (!pm) return null
  const rtl = getComputedStyle(el).direction === 'rtl'
  const wrap = probeHost(pm)
  if (!wrap) return null
  try {
    const clone = el.cloneNode(true) as HTMLElement
    clone.removeAttribute('data-col-patch')
    clone.removeAttribute('data-idx')
    for (const g of Array.from(
      clone.querySelectorAll('.page-gap, .page-gap-inline, .page-float-host, .doc-col-split-float'),
    ))
      g.remove()
    clone.classList.add('doc-col-block')
    const wide = Math.max(headWidthPx, tailWidthPx)
    clone.style.setProperty('--col-w', `${Math.max(0, wide - blockInlineExtraPx(el))}px`)
    const fl = document.createElement('span')
    fl.className = 'doc-col-split-float'
    clone.insertBefore(fl, clone.firstChild)
    wrap.appendChild(clone)
    const cs = getComputedStyle(clone)
    const padTop = (parseFloat(cs.paddingTop) || 0) + (parseFloat(cs.borderTopWidth) || 0)
    const padBottom = (parseFloat(cs.paddingBottom) || 0) + (parseFloat(cs.borderBottomWidth) || 0)
    const contentBottom = () => clone.getBoundingClientRect().height / zoomFactor - padBottom
    const headNarrow = headWidthPx < tailWidthPx
    const floatPx = Math.abs(headWidthPx - tailWidthPx)
    const setFloat = (heightPx: number, insetPx: number) => {
      fl.style.cssText = splitFloatStyle(floatPx, heightPx, insetPx, rtl)
    }
    setFloat(headNarrow ? PROBE_FLOAT_H : 0, 0)
    const headLines = domLineRects(clone, zoomFactor)
    const n = headLines.length
    if (n === 0) return null
    const bounds = lineBreakBoundaries(headLines)
    if (bounds.length !== n - 1) return null
    const headH = [0, ...bounds, contentBottom()]
    // the float edge must not touch the line box on the other side of the cut
    const shapeY = headH.map((_, k) =>
      k === 0 ? 0 : k === n ? headH[n] : headNarrow ? headLines[k - 1].bottom : headLines[k].offset,
    )
    const tailH: number[] = new Array(n + 1).fill(0)
    const tailBottom: number[] = new Array(n + 1).fill(headH[n])
    for (let k = 0; k < n; k++) {
      const at = Math.max(shapeY[k] - padTop, 0)
      if (headNarrow) setFloat(at, 0)
      else setFloat(PROBE_FLOAT_H, at)
      const bottom = contentBottom()
      tailBottom[k] = bottom
      tailH[k] = Math.max(bottom - headH[k], 0)
    }
    return { headWidthPx, tailWidthPx, n, headH, tailH, tailBottom, shapeY }
  } finally {
    wrap.remove()
  }
}

/**
 * Collect DOM line-box data for pagination candidate blocks (F2 model): blocks that
 * cross a page bound, exceed one page, or were pushed wholesale to a page top (the
 * second pass may pull lines back to the previous page). Other blocks are skipped, so cost is negligible.
 * Table blocks → tableRows (tr boundaries; never cuts into text lines inside cells); text blocks → lineBoxes.
 * Returns whether any block was filled (true means the caller must re-slice).
 */
/**
 * DOM line/row sampling is the hot path of repeated repagination: the set of
 * page-crossing blocks is stable across edits, so raw samples are cached by
 * element identity plus a cheap content/geometry signature. Entries drop with
 * their element (WeakMap) or when the signature stops matching.
 */
const lineSampleCache = new WeakMap<
  HTMLElement,
  {
    sig: string
    paragraph?: ParagraphLineSample
    rows?: TableRowBox[]
  }
>()

// webfont loads shift line boxes without changing block height (explicit line
// heights), so the geometry/content signature alone cannot see them
let lineSampleFontEpoch = 0

export function bumpLineSampleFontEpoch(): void {
  lineSampleFontEpoch++
}

// the DOM does not change inside one slicing call, so its fixed-point iterations
// share the per-element signature reads instead of repeating them
let sigMemo: Map<HTMLElement, string> | null = null

function lineSampleSig(el: HTMLElement, textH: number): string {
  const memoKey = Math.round(textH * 4)
  const memoHit = sigMemo?.get(el)
  if (memoHit && memoHit.startsWith(`${memoKey}:`)) return memoHit.slice(memoHit.indexOf(':') + 1)
  const sig = computeLineSampleSig(el, textH)
  sigMemo?.set(el, `${memoKey}:${sig}`)
  return sig
}

function computeLineSampleSig(el: HTMLElement, textH: number): string {
  // djb2 over the text: equal-length edits must still invalidate
  const text = el.textContent ?? ''
  let h = 5381
  for (let i = 0; i < text.length; i++) h = ((h << 5) + h + text.charCodeAt(i)) | 0
  // width guards width-only reflows; descendant count guards nested (e.g. table
  // cell) structure changes that keep the direct-child count. A stale miss only
  // costs one re-sample, so quantization errs toward invalidating.
  const w = el.getBoundingClientRect().width
  const nodes = el.getElementsByTagName('*').length
  // justify-shrink decorations move wrap points without changing text, height
  // or (when a decoration migrates between lines) the descendant count (r177)
  let js = 0
  for (const sp of el.querySelectorAll<HTMLElement>('.doc-jshrink')) {
    const per = Math.round((parseFloat(sp.style.wordSpacing) || 0) * -100)
    js = (js * 33 + per + (sp.textContent?.length ?? 0)) | 0
  }
  // An interior border can redistribute row heights and cell lines without
  // changing the table's text, outer dimensions or number of descendants.
  const grid = el.firstElementChild
  const widths =
    grid?.tagName === 'COLGROUP'
      ? Array.from(grid.children, (col) => (col as HTMLElement).style.width).join(',')
      : ''
  const fills =
    el.tagName === 'TABLE'
      ? Array.from(
          el.querySelectorAll<HTMLTableRowElement>('tr[data-split-extra]'),
          (row) => `${row.rowIndex}=${row.dataset.splitExtra}`,
        ).join(',')
      : ''
  return `${lineSampleFontEpoch}:${Math.round(textH * 4)}:${Math.round(w * 4)}:${nodes}:${h}:${js}:${widths}:${fills}`
}

interface LineSampleCandidate {
  index: number
  capH: number
  contentH: number
  clipMarked?: true
  leadOnly: boolean
}

/** Index this pass's physical page and column boundaries once for every measurement window. */
export function prepareLineSampling(
  blocks: readonly BlockBox[],
  geoms: SectionGeom[],
  slices?: PageSlice[],
  requested?: ReadonlySet<BlockBox>,
  /** Scoped to one fixed-point solve of immutable measured geometry. A genuine
   * one-line paragraph has no split boundaries to attach to its BlockBox. */
  sampledAtCapacity?: Map<BlockBox, number>,
  startsAtPageBreak = false,
) {
  const geomOf = (s: number) => geoms[Math.max(0, Math.min(s, geoms.length - 1))]
  // cut bounds = page bounds + column bounds of multi-column pages (blocks crossing within a column also need line-level splits)
  const breaks: number[] = []
  // column windows of mixed-column pages and titlePg first pages, by start with
  // a running max end: a block top lies in at most the few windows the back
  // scan visits before the max end drops below it
  const windows: Array<{ start: number; end: number; cap: number }> = []
  ;(slices ?? []).forEach((s, i) => {
    if (i > 0 || startsAtPageBreak) breaks.push(s.start)
    for (const r of s.regions ?? []) {
      for (const c of r.columns) {
        if (c.start > 0.5) breaks.push(c.start)
        windows.push({ start: c.start, end: c.end, cap: r.height })
      }
    }
  })
  const firsts = sectionFirstPages(slices ?? [])
  slices?.forEach((s, si) => {
    if (!firsts[si]) return
    const fc = geomOf(s.section)?.firstContentHeight
    if (fc !== undefined) windows.push({ start: s.start, end: s.end, cap: fc })
  })
  const capWindows = new CapacityWindows(windows)
  const breakYs = new SortedYs(breaks)
  function* candidates(
    factsOf: (block: BlockBox) => ReturnType<typeof lineSampleFacts> | undefined,
    indexes?: ReadonlySet<number>,
    recordSample = false,
  ): Generator<LineSampleCandidate> {
    const order = indexes ? Array.from(indexes).sort((a, b) => a - b) : blocks.keys()
    for (const i of order) {
      const block = blocks[i]
      if (block.lineBoxes || block.tableRows) continue
      const facts = factsOf(block)
      // Anchored textbox/shape blocks are atomic like Word shapes: their inner
      // text lines (usually inside fixed, clipped boxes) are not page-break
      // points. Left line-less, an over-page block places whole and overlaps the
      // bottom margin; the next block turns the page (Word-like shape overflow).
      if (!facts || facts.lineSampleKind === 'atomic') continue
      const contentH = geomOf(block.section ?? 0)?.contentHeight ?? 0
      if (contentH <= 0) continue
      const bottom = block.top + block.height
      const crossing = breakYs.hasBetween(block.top, bottom)
      const atPageTop = breakYs.hasNear(block.top, 0.5)
      // region-aware capacity: a block in a mixed-column page's later region has
      // only the region's height, not the full page — a table there must get row
      // data even when its height fits a page (otherwise the first pass places
      // it whole as an "over-page" block and the collapse becomes a fixed point:
      // the ANSI table after a 3-col region). A block on a
      // section's FIRST page likewise has only the titlePg capacity.
      const capH = capWindows.capAt(block.top, contentH)
      if (sampledAtCapacity?.get(block) === capH) continue
      // a block already carrying the renderer-baked oversize clip measures at the
      // clipped (fitting) height, so it must bypass the fit gates to re-qualify —
      // otherwise the flag drops, the clip clears, and the layout oscillates
      const clipMarked = facts.clipMarked
      if (
        !clipMarked &&
        block.height <= capH &&
        !crossing &&
        !atPageTop &&
        !requested?.has(block) &&
        // a mid-paragraph page break splits the block at a line boundary
        !block.innerBreaks?.length &&
        // an in-cell page break needs row data to act on even without a crossing
        !block.hasCellBreak &&
        // chain anchors always need line/row data: the chain only keeps with the
        // anchor's first line(s)/row, so the whole-block height is misleading
        !(i > 0 && blocks[i - 1].keepNext && !block.keepNext)
      )
        continue
      // The line lead still matters for a fitting protected image at a page edge.
      const leadOnly =
        !clipMarked && facts.lineSampleKind === 'protectedImage' && block.height <= capH
      if (!leadOnly || block.lineLeadPx === undefined) {
        yield { index: i, capH, contentH, clipMarked, leadOnly }
        if (recordSample) sampledAtCapacity?.set(block, capH)
      }
    }
  }
  return {
    candidateIndexes() {
      return Array.from(
        candidates((b) => b.sourceKind && b),
        ({ index }) => index,
      )
    },
    fillRetained() {
      const retained = candidates(
        (b) => (b.paragraphLines || matchingTableLines(b)) && b,
        undefined,
        true,
      )
      return fillMeasuredLineBoxes(blocks, retained, 1)
    },
    fill(zoomFactor: number, metaOf?: BlockMetaOf, indexes?: ReadonlySet<number>) {
      const mounted = candidates(
        (b) => b.el && (b.sourceKind ? b : lineSampleFacts(b.el)),
        indexes,
        true,
      )
      return fillMeasuredLineBoxes(blocks, mounted, zoomFactor, metaOf)
    },
  }
}

export function fillLineBoxes(
  blocks: BlockBox[],
  geoms: SectionGeom[],
  zoomFactor: number,
  slices?: PageSlice[],
  metaOf?: BlockMetaOf,
  requested?: Set<BlockBox>,
): boolean {
  return prepareLineSampling(blocks, geoms, slices, requested).fill(zoomFactor, metaOf)
}

function textHeightOf(block: BlockBox) {
  return (
    block.height -
    (block.spaceAfterPx ?? 0) -
    (block.spaceBeforePx ?? 0) -
    (block.footnoteExtraPx ?? 0)
  )
}

function matchingTableLines(block: BlockBox) {
  const retained = block.tableLines
  return retained && Math.abs(textHeightOf(block) - retained.textHeight) < 0.01
    ? retained
    : undefined
}

function tableLineRows(
  block: BlockBox,
  el: HTMLElement,
  textHeight: number,
  zoomFactor: number,
  metaOf?: BlockMetaOf,
  signature?: string,
  captureInk?: (lines: readonly DomLineRect[]) => void,
  captureTracks?: (tracks: readonly RowTrack[], ink?: readonly RowTrackInk[]) => void,
) {
  const entry = signature === undefined ? undefined : lineSampleCache.get(el)
  const cached = entry?.sig === signature ? entry?.rows : undefined
  const rows = cached
    ? cached.map((row) => ({ ...row }))
    : domTableRows(el, textHeight, zoomFactor, captureInk, captureTracks)
  if (!cached && signature !== undefined)
    lineSampleCache.set(el, { sig: signature, rows: rows.map((row) => ({ ...row })) })
  if (block.rowPlan) {
    // model-side keep policy (pagination-plan.ts): the tr attributes and
    // the table XML are not consulted; vMergeContinue stays unapplied until
    // a shadow counterpart exists
    rows.forEach((r, i) => {
      const rp = block.rowPlan![i]
      if (!rp) return
      r.isHeader = rp.isHeader
      r.cantSplit = rp.cantSplit
      if (rp.keepNext) r.keepNext = true
      if (rp.minHPt !== undefined) r.minHPx = (rp.minHPt * 96) / 72
    })
  } else overlayLiveRowFlags(el, rows)
  if (!rows.length) return rows
  const flags =
    block.rowPlan || block.docxIndex === undefined
      ? undefined
      : metaOf?.(block.docxIndex)?.tableRowFlags
  if (flags)
    rows.forEach((r, i) => {
      // Editable native tables publish an explicit live value on each tr;
      // it must beat the source XML so turning repetition off takes effect
      // before the document is saved and reopened.
      if (r.isHeader === undefined && flags[i]?.isHeader) r.isHeader = true
      if (r.cantSplit === undefined && flags[i]?.cantSplit) r.cantSplit = true
      if (flags[i]?.keepNext) r.keepNext = true
      if (flags[i]?.minHPx) r.minHPx = flags[i].minHPx
    })
  const bands = block.docxIndex !== undefined ? metaOf?.(block.docxIndex)?.footnoteBands : undefined
  if (bands) applyRowNotes(el, rows, bands)
  return rows
}

/** Reading rows while the bounded DOM is already present avoids mounting a second view. */
export function retainNativeTableLines(
  block: BlockBox,
  el: HTMLElement,
  textHeight: number,
  metaOf?: BlockMetaOf,
  captureInk?: (lines: readonly DomLineRect[]) => void,
  captureTracks?: (tracks: readonly RowTrack[], ink?: readonly RowTrackInk[]) => void,
): TableLineSample {
  return {
    textHeight,
    lead: lineLeadPx(el),
    rows: tableLineRows(block, el, textHeight, 1, metaOf, undefined, captureInk, captureTracks),
  }
}

function fillMeasuredLineBoxes(
  blocks: readonly BlockBox[],
  candidates: Iterable<LineSampleCandidate>,
  zoomFactor: number,
  metaOf?: BlockMetaOf,
): boolean {
  let changed = false
  for (const { index, capH, contentH, clipMarked, leadOnly } of candidates) {
    const block = blocks[index]
    const el = block.el
    const retained = block.paragraphLines
    const table = matchingTableLines(block)
    if (!retained && !table && !el) continue
    if (block.lineLeadPx === undefined) {
      block.lineLeadPx = retained?.lead ?? table?.lead ?? lineLeadPx(el!)
      if (block.lineLeadPx > 0.5) changed = true
    }
    // a protected image block is atomic like a shape: the tiny lead line its
    // anchor marker / leading spaces form is not a page-break point (cutting
    // there left a sliver strip of a page-crossing photo behind). Over-page
    // images still fall through for the oversize-clip flag.
    if (leadOnly) continue

    // line boxes tile only the text area (block height includes the merged-in
    // space-after, any folded-in leading space-before, and the footnote
    // reservation, none of which lines may cover)
    const textH = textHeightOf(block)
    const sig = retained || !el ? '' : lineSampleSig(el, textH)
    const cached = el && !retained ? lineSampleCache.get(el) : undefined
    const hit = cached?.sig === sig ? cached : null

    if (table || (!retained && el?.querySelector('tr'))) {
      const rows = table
        ? table.rows.map((row) => ({ ...row }))
        : tableLineRows(block, el!, textH, zoomFactor, metaOf, sig)
      if (rows.length) {
        if (rows.every((row) => row.keepNext)) block.keepNext = true
        block.tableRows = rows
        changed = true
      }
      continue
    }
    // synthesized over-page cuts below mutate the list, so cached entries are copied out
    const paragraph =
      retained ?? hit?.paragraph ?? measureParagraphLines(el!, zoomFactor, block.lineLeadPx)
    if (!retained && !hit?.paragraph) lineSampleCache.set(el!, { sig, paragraph })
    const boundaries = [...paragraph.boundaries]
    // sole line taller than the column (oversized inline picture): no break
    // points exist, so flag the block for the atomic page-bottom clip instead
    // of cutting (Word overflow-clips the line; see the placement branch).
    // Any excess counts, even a sub-pixel one: cutting it would leave an
    // ink-less tail slice that opens a blank page. A block already clipped
    // measures at the capacity, so only its unclipped line extent can tell.
    // A text line counts by its own height: a short line pushed under a
    // page-tall float ends below the capacity too, but it belongs at the next
    // page top (the synthesized cut below), not under the clip.
    if (boundaries.length === 0 && paragraph.soleLine) {
      const { top: soleLineTop, bottom: soleLineBottom, replaced } = paragraph.soleLine
      const overCap = !replaced
        ? soleLineBottom - soleLineTop > capH + 0.5
        : clipMarked
          ? soleLineBottom > capH - 0.01
          : soleLineBottom > capH + 0.5 || block.height - (block.spaceAfterPx ?? 0) > capH + 0.01
      if (overCap) {
        if (block.oversizeLineH !== soleLineBottom) {
          block.oversizeLineH = soleLineBottom
          changed = true
        }
        continue
      }
      // the space above a line pushed under a page-tall float is ink-less lead:
      // the page bottom swallows it and the line opens the next page (Word).
      // Cutting it at page height would push the lead whole instead.
      if (!replaced && soleLineTop > 0.5 && block.height > contentH) {
        const boxes = tileBoxes([soleLineTop], textH)
        boxes[0].lead = true
        block.lineBoxes = boxes
        changed = true
        continue
      }
    }
    if (boundaries.length === 0 && block.height > contentH) {
      // over-page block with no in-flow lines at all (floated/absolute content):
      // synthesize cut points at page height, equivalent to hard pixel cuts;
      // a sub-pixel remainder is not a slice
      for (let y = contentH; y < block.height - 1; y += contentH) boundaries.push(y)
    }
    // a leading page break's line has no text rect, so its cut (the first text
    // line's ink top) lands inside the first sampled line box: make it a boundary
    for (const y of block.innerBreaks ?? []) {
      if (y > 0.5 && y < textH - 0.5 && (boundaries.length === 0 || y < boundaries[0] - 1.5))
        boundaries.unshift(y)
    }
    if (boundaries.length > 0) {
      block.lineBoxes = tileBoxes(boundaries, textH)
      changed = true
    }
  }
  return changed
}

/** Snapshot browser line ink before releasing the source block's DOM. */
export function measureParagraphLines(
  el: HTMLElement,
  zoom: number,
  lead = lineLeadPx(el),
  offsetOf?: (anchor: LineAnchor) => number,
): ParagraphLineSample {
  const lines = domLineRects(el, zoom)
  const sole = lines.length === 1 ? lines[0] : undefined
  return {
    lead,
    boundaries: lineBreakBoundaries(lines),
    ...(offsetOf &&
      lines.length > 1 && {
        continuationOffsets: lines.slice(1).map((line) => offsetOf(lineRectAnchor(line, zoom))),
      }),
    ...(sole && {
      soleLine: { top: sole.offset, bottom: sole.bottom, replaced: replacedSoleLine(el) },
    }),
  }
}

function replacedSoleLine(el: HTMLElement): boolean {
  if (el.classList.contains('doc-protected-image') || el.classList.contains('doc-protected-chart'))
    return true
  return el.querySelector('img') !== null && !(el.textContent ?? '').trim()
}

/** Boundary list (excluding 0) → line boxes tiling the block height (heights are adjacent-boundary diffs; the first box starts at 0) */
function tileBoxes(boundaries: number[], blockHeight: number): LineBox[] {
  const tops = [0, ...boundaries.filter((b) => b > 0.5 && b < blockHeight)]
  return tops.map((top, i) => ({
    offsetInBlock: top,
    height: (i + 1 < tops.length ? tops[i + 1] : blockHeight) - top,
  }))
}

/** Table block: one line box per tr, heights tiling the block height (borders folded into first/last rows).
 *  In-table page gaps (table-break decoration rows) don't count as rows; their height is subtracted from the offsets of rows below */
/** the outer table's real rows: nested-table trs are in-row content, and
 *  decoration rows (page gaps / repeated tblHeader clones) are not page-split
 *  units — counting them would add phantom boundaries and shift the
 *  tableRowFlags index alignment */
export function outerTableRows(el: HTMLElement): HTMLElement[] {
  return Array.from(el.querySelectorAll<HTMLElement>('tr')).filter(
    (tr) =>
      !tr.closest('.doc-nested-table') &&
      !tr.classList.contains('page-gap') &&
      !tr.classList.contains('page-repeat-header'),
  )
}

/** Preview rules for Word-style split rows: stamp each split tr (data-pv-split, cloned
 *  with the block) and, on the page each fragment lands on, translate / clip / hide
 *  the cells' children so only that fragment's lines show, at its top, while the
 *  clone stays a plain clip of the canvas flow */
export function rowSplitRuleStyle(r: RowSplitRule): string {
  const px = (v: number) => `${v.toFixed(1)}px`
  if (r.dy !== undefined) return `transform:translateY(${px(r.dy)})`
  if (r.clipTop !== undefined || r.clipBottom !== undefined)
    return `clip-path:inset(${px(r.clipTop ?? 0)} 0 ${px(r.clipBottom ?? 0)} 0)`
  return 'visibility:hidden'
}

/** A row can turn in several cells at different source positions. Each cell
 * child paints only its own visible portion, with its own vertical shift. */
export function fragmentTargetOffset(
  rules: readonly RowSplitRule[],
  cell: number,
  child: number,
  yInChild: number,
  childHeight: number,
): number | undefined {
  let dy = 0
  let top = 0
  let bottom = childHeight
  for (const rule of rules) {
    if (rule.cell !== cell || (rule.tail ? child < rule.child : child !== rule.child)) continue
    if (rule.hide) return
    if (rule.dy !== undefined) dy = rule.dy
    if (rule.clipTop !== undefined || rule.clipBottom !== undefined) {
      top = rule.clipTop ?? 0
      bottom = childHeight - (rule.clipBottom ?? 0)
    }
  }
  return yInChild >= top && yInChild < bottom ? dy : undefined
}

export function rowSplitRulePage(slices: readonly { start: number }[], y: number): number {
  let pg = 0
  while (pg + 1 < slices.length && slices[pg + 1].start <= y + ROW_SEAM_TOL_PX) pg++
  return pg
}

export function rowSplitCss(
  splits: RowSplitPatch[],
  blocks: BlockBox[],
  slices: Array<{ start: number }>,
): string {
  const root = blocks[0]?.el?.parentElement
  for (const el of root?.querySelectorAll('[data-pv-split]') ?? [])
    el.removeAttribute('data-pv-split')
  const out: string[] = []
  splits.forEach((split, n) => {
    // the preview's snapshot blocks were never sliced (no tableRows): the row is found by top
    let tr: HTMLElement | undefined
    for (const b of blocks) {
      if (!b.el || Math.abs(b.top - split.blockTop) >= 0.5) continue
      tr = outerTableRows(b.el)[split.row]
      if (tr) break
    }
    if (!tr) return
    tr.dataset.pvSplit = String(n)
    for (const r of split.rules) {
      out.push(
        `.pv-page[data-pv-page="${rowSplitRulePage(slices, r.from)}"] .pv-content tr[data-pv-split="${n}"] > :nth-child(${r.cell + 1}) > :nth-child(${r.tail ? 'n+' : ''}${r.child + 1}){${rowSplitRuleStyle(r)}}`,
      )
    }
  })
  return out.join('\n')
}

/** Charge each footnote's height to the row holding its reference (bands and
 *  refs are both in document order); a count mismatch keeps the block-level
 *  reservation placed after the table */
export function applyRowNotes(
  el: HTMLElement,
  rows: TableRowBox[],
  bands: Array<{ heightPx: number }>,
): void {
  const refs = Array.from(
    el.querySelectorAll('sup.doc-note-ref[data-note-kind="footnote"]'),
  ).filter((ref) => !ref.closest('.page-gap, .page-float-host, .page-repeat-header'))
  if (refs.length !== bands.length) return
  const trs = outerTableRows(el)
  refs.forEach((ref, i) => {
    const ri = trs.findIndex((tr) => tr.contains(ref))
    if (ri >= 0 && rows[ri]) rows[ri].notesPx = (rows[ri].notesPx ?? 0) + bands[i].heightPx
  })
}

/** tr attributes are live editor state (repeat header / cantSplit toggles change no text or
 *  geometry, so the sample cache would otherwise keep the stale flags) */
export function overlayLiveRowFlags(el: HTMLElement, rows: TableRowBox[]): void {
  const trs = outerTableRows(el)
  rows.forEach((row, i) => {
    const tr = trs[i]
    if (!tr) return
    if (tr.hasAttribute('data-repeat-header'))
      row.isHeader = tr.getAttribute('data-repeat-header') === '1'
    if (tr.hasAttribute('data-cant-split'))
      row.cantSplit = tr.getAttribute('data-cant-split') === '1'
  })
}

/** Row boxes paired to trs by index from each tr's measured top offset (trs[0] is
 *  pinned to 0: its own offset is only the collapsed-border half-width). Offsets are
 *  clamped monotonic, so a collapsed 0px row keeps its slot instead of being
 *  dropped and shifting every later row onto the wrong tr. */
export function indexedRowBoxes(rowTops: number[], blockHeight: number): LineBox[] {
  const tops: number[] = []
  for (let i = 0; i < rowTops.length; i++) {
    const prev = i === 0 ? 0 : tops[i - 1]
    tops.push(i === 0 ? 0 : Math.min(Math.max(rowTops[i], prev), blockHeight))
  }
  if (tops.length === 0) tops.push(0)
  return tops.map((top, i) => ({
    offsetInBlock: top,
    height: (i + 1 < tops.length ? tops[i + 1] : blockHeight) - top,
  }))
}

export interface RowTrackInk {
  row: number
  top: number
  bottom: number
  node: Text | Element
}

export interface RowTrack {
  borderHeight: number
  cuts: readonly number[]
}

/** Read authored line geometry once. Track sizing is applied later by the
 * document compositor and can request line cuts beyond the natural row edge. */
function domTableRows(
  el: HTMLElement,
  blockHeight: number,
  zoomFactor: number,
  captureInk?: (lines: readonly DomLineRect[]) => void,
  captureTracks?: (tracks: readonly RowTrack[], ink?: readonly RowTrackInk[]) => void,
): TableRowBox[] {
  const gaps = Array.from(el.querySelectorAll('.page-gap-inline')).map((g) =>
    g.getBoundingClientRect(),
  )
  const gapAbove = (top: number) => gaps.reduce((s, g) => (g.top <= top ? s + g.height : s), 0)
  const elTop = el.getBoundingClientRect().top
  const trs = outerTableRows(el)
  const rects = trs.map((tr) => tr.getBoundingClientRect())
  const tops = rects.map(({ top }) => (top - elTop - gapAbove(top)) / zoomFactor)
  // A native table's cell walker is also the source of its line anchors.
  // Other table bodies (e.g. captions) cannot prove that coverage.
  const native = captureInk && el instanceof HTMLTableElement ? el : undefined
  const ink: InkRect[] | undefined =
    native &&
    !native.caption &&
    native.rows.length === trs.length &&
    trs.every(
      (row, i) => native.rows[i] === row && native.rows[i].cells.length === row.children.length,
    )
      ? []
      : undefined
  const tracks: RowTrack[] | undefined = captureTracks && []
  const trackInk: RowTrackInk[] | undefined = tracks && ink && []
  const measuredRows = indexedRowBoxes(tops, blockHeight).map((b, i) => {
    if (!trs[i]) return { height: b.height }
    const rect = rects[i]
    const insideGaps = gaps.reduce(
      (sum, g) => sum + Math.max(0, Math.min(rect.bottom, g.bottom) - Math.max(rect.top, g.top)),
      0,
    )
    const inkStart = ink?.length ?? 0
    const { cuts, contentBottom, cells, forcedCuts } = rowCutYs(
      trs[i],
      b.offsetInBlock,
      tracks ? Infinity : b.height,
      elTop,
      gapAbove,
      zoomFactor,
      el,
      ink,
    )
    if (trackInk && ink) {
      for (let j = inkStart; j < ink.length; j++) {
        const { r, node } = ink[j]
        trackInk.push({
          row: i,
          node,
          top: (r.top - elTop - gapAbove(r.top)) / zoomFactor,
          bottom: (r.bottom - elTop - gapAbove(r.top)) / zoomFactor,
        })
      }
    }
    const borderHeight = (rect.height - insideGaps) / zoomFactor
    tracks?.push({ borderHeight, cuts })
    const clipped = tracks ? cuts.filter((y) => y < b.height - 2) : cuts
    const splitExtra = parseFloat(trs[i].dataset.splitExtra ?? '')
    return {
      height: b.height,
      outsideRowPx: b.height - borderHeight,
      contentBottom,
      ...(trs[i].hasAttribute('data-repeat-header')
        ? { isHeader: trs[i].getAttribute('data-repeat-header') === '1' }
        : {}),
      ...(trs[i].hasAttribute('data-cant-split')
        ? { cantSplit: trs[i].getAttribute('data-cant-split') === '1' }
        : {}),
      ...(clipped.length > 0 ? { cutYs: clipped } : {}),
      ...(forcedCuts && forcedCuts.length > 0 ? { forcedCuts } : {}),
      ...(cells ? { cells } : {}),
      ...(splitExtra > 0 ? { splitExtra } : {}),
    }
  })
  if (ink) captureInk!(groupLineRects(ink, elTop, gapAbove, zoomFactor))
  if (tracks && tracks.length === trs.length) captureTracks!(tracks, trackInk)
  return measuredRows
}

const PARA_SELECTOR = 'p, h1, h2, h3, h4, h5, h6, .doc-li'

/** In-row safe cut points (relative to row top, px, ascending): line-level candidates
 *  per cell (Word breaks between any two lines), rejecting cuts that would cross a
 *  line box in another cell. Also reports the lowest content-band bottom and, for
 *  multi-cell rows, each cell's own line geometry (per-cell Word-style splitting). */
/** Page-break offsets inside a row, relative to the row top (px, unscaled).
 *
 *  A break is what DocHardBreak renders for `w:br w:type="page"`, and nothing
 *  else in the pagination engine looks for it — so this is the only place the
 *  author's explicit page turn can reach the layout. jsdom does no layout, so
 *  this stays a pure function over rects and is exercised directly. */
export function forcedCutYs(
  breaks: ReadonlyArray<{ rect: DOMRect }>,
  elTop: number,
  rowTop: number,
  gapAbove: (top: number) => number,
  zoomFactor: number,
): number[] {
  const out: number[] = []
  for (const { rect } of breaks) {
    // rect.top rather than offsetTop: a collapsed <br> has no height but still
    // reports a position, and offsetTop lives in the offsetParent's coordinate
    // space, which is not the one elTop is measured in.
    out.push((rect.top - elTop - gapAbove(rect.top)) / zoomFactor - rowTop)
  }
  return out
}

function rowCutYs(
  tr: Element,
  rowTop: number,
  rowHeight: number,
  elTop: number,
  gapAbove: (top: number) => number,
  zoomFactor: number,
  table: HTMLElement,
  ink?: InkRect[],
): { cuts: number[]; contentBottom: number; cells?: RowCellBox[]; forcedCuts?: number[] } {
  const cells = Array.from(tr.children).filter((c) => c.tagName === 'TD' || c.tagName === 'TH')
  const range = rowRange()
  const cellBands: Array<Array<[number, number]>> = []
  const paraBands: Array<Array<[number, number]>> = []
  const cellBoxes: RowCellBox[] = []
  // Explicit page breaks the author typed inside this row. Measured, not
  // inferred: br.doc-page-br is what DocHardBreak renders, and an author who
  // pressed the break expects a page to turn even mid-line.
  // Explicit page breaks inside this row, as offsets from the row top (px).
  //
  // Two shapes reach a cell, and the editor produces the second one:
  //
  //  - `p.page-break-before` — Ctrl+Enter splits the paragraph and sets the
  //    flag on the new one. This is what the editor actually emits, and the
  //    block-level reader honours it only for top-level blocks, so inside a
  //    cell nobody was reading it.
  //  - `br.doc-page-br` — a `w:br w:type="page"` in the source. The editor
  //    only produces this when the caret sits at the very start of a paragraph,
  //    and `styles.css` hides it inside table cells, so a display:none node
  //    reports an all-zero rect and carries no usable position.
  //
  // A break is an instruction rather than a heuristic, so these are forced
  // cuts: exempt from the line-safety and widow/orphan filters, which exist to
  // avoid cutting text rather than to override the author. Word honours a
  // mid-line paragraph break too.
  // a page-break-before paragraph turns the page at its own top edge. (The
  // br.doc-page-br shape is deliberately not collected: styles.css hides it
  // inside table cells, so it measures a zero rect and carries no position.)
  const forcedCuts = forcedCutYs(
    [...tr.querySelectorAll('p.page-break-before')].map((p) => ({
      rect: p.getBoundingClientRect(),
    })),
    elTop,
    rowTop,
    gapAbove,
    zoomFactor,
  )
  // exact-height clip boxes and vertical text are not line-splittable content
  let cellsOk =
    cells.length >= 2 && !tr.querySelector(':scope > * > .cell-clip, :scope > * > .cell-vert')
  let paraSeq = 0
  for (const cell of cells) {
    const bands: Array<[number, number]> = []
    const byPara = new Map<Element, Array<[number, number]>>()
    const paraIds = new Map<Element, number>()
    const entries: Array<{ band: [number, number]; child: number; para: number }> = []
    const toBand = (r: DOMRect): [number, number] => [
      (r.top - elTop - gapAbove(r.top)) / zoomFactor - rowTop,
      (r.bottom - elTop - gapAbove(r.bottom)) / zoomFactor - rowTop,
    ]
    // A split-row paper band is mounted directly in a cell. Slicing rules
    // index authored children, including when the previous band is still mounted.
    const children = Array.from(cell.children).filter(
      (child) => !child.classList.contains('ProseMirror-widget'),
    )
    const childIndexOf = (node: Node | null): number => {
      let e: Node | null = node
      while (e && e.parentNode !== cell) e = e.parentNode
      return e instanceof Element ? children.indexOf(e) : -1
    }
    const paraIdOf = (para: Element | null, child: number) => {
      if (!para) return -1 - child
      let id = paraIds.get(para)
      if (id === undefined) {
        id = paraSeq++
        paraIds.set(para, id)
      }
      return id
    }
    const addEntry = (band: [number, number], node: Node, para: Element | null) => {
      const child = childIndexOf(node)
      if (child < 0) cellsOk = false
      else entries.push({ band, child, para: paraIdOf(para, child) })
    }
    const walker = document.createTreeWalker(cell, NodeFilter.SHOW_TEXT)
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const parent = n.parentElement
      if (parent?.closest('.page-gap, .page-float-host')) continue
      const para = parent?.closest(PARA_SELECTOR) ?? null
      range.selectNodeContents(n)
      for (const r of range.getClientRects()) {
        if (r.height <= 0 || r.width <= 0) continue
        const inkRect = unshiftRunRect(r, n, zoomFactor)
        const band = toBand(inkRect)
        ink?.push({ r: inkRect, node: n as Text })
        bands.push(band)
        addEntry(band, n, para)
        if (para) {
          const list = byPara.get(para) ?? []
          list.push(band)
          byPara.set(para, list)
        }
      }
    }
    for (const obj of cell.querySelectorAll('img, svg, canvas')) {
      // in-cell gap decorations may carry header/footer images: not row content
      if (obj.closest('.page-gap, .page-float-host')) continue
      const r = obj.getBoundingClientRect()
      if (r.height > 0 && r.width > 0) {
        if (
          ink &&
          obj instanceof HTMLImageElement &&
          inFlowWithin(obj, (obj.closest(PARA_SELECTOR) as HTMLElement | null) ?? table)
        )
          ink.push({ r, node: obj })
        const band = toBand(r)
        bands.push(band)
        addEntry(band, obj, obj.closest(PARA_SELECTOR))
      }
    }
    // empty paragraphs above the cell's content are lines Word breaks between;
    // trailing empty marks stay band-less (they drive the over-page tail fill)
    const contentB = bands.reduce((m, [, b]) => Math.max(m, b), -Infinity)
    for (const para of cell.querySelectorAll(PARA_SELECTOR)) {
      if (byPara.has(para) || para.closest('.page-gap, .page-float-host')) continue
      if (para.textContent?.trim() || para.querySelector('img, svg, canvas')) continue
      const r = para.getBoundingClientRect()
      if (r.height <= 0 || r.width <= 0) continue
      const band = toBand(r)
      if (band[0] >= contentB - 0.5) continue
      bands.push(band)
      byPara.set(para, [band])
      addEntry(band, para, para)
    }
    if (bands.length > 0) cellBands.push(bands)
    for (const list of byPara.values()) paraBands.push(list)
    if (cellsOk)
      cellBoxes.push(cellBoxOf(cell as HTMLElement, children, entries, zoomFactor, toBand))
  }
  const contentBottom = cellBands.reduce(
    (max, bands) => bands.reduce((m, [, b]) => Math.max(m, b), max),
    0,
  )
  // forced cuts travel separately from the content-line candidates: a forced
  // cut must turn the page even when the whole row fits, which the placement
  // gate would skip, and per-cell line splitting must not double-cut at it.
  // A row without cell boxes (single cell, exact-height cells) splits on the
  // cut list alone, so there the breaks have to ride along with it.
  const hasCells = cellsOk && cellBoxes.some((c) => c.lines.length > 0)
  return {
    cuts: cellCutYs(cellBands, rowHeight, paraBands, hasCells ? [] : forcedCuts),
    ...(forcedCuts.length > 0 ? { forcedCuts } : {}),
    contentBottom,
    ...(hasCells ? { cells: cellBoxes } : {}),
  }
}

/** Per-cell line geometry in top-aligned coordinates: a middle/bottom-aligned cell's
 *  content is measured where the canvas centered it, so the alignment offset is
 *  removed here (Word aligns within each row fragment, not the whole row) */
function cellBoxOf(
  cell: HTMLElement,
  children: Element[],
  entries: Array<{ band: [number, number]; child: number; para: number }>,
  zoomFactor: number,
  toBand: (r: DOMRect) => [number, number],
): RowCellBox {
  const va = cell.style.verticalAlign
  let alignDy = 0
  let alignFrac = 0
  const first = children[0]
  if ((va === 'middle' || va === 'bottom') && first && entries.length > 0) {
    alignFrac = va === 'middle' ? 0.5 : 1
    // rects are zoomed, computed lengths are not
    const cs = getComputedStyle(cell)
    const off =
      (first.getBoundingClientRect().top - cell.getBoundingClientRect().top) / zoomFactor -
      (parseFloat(getComputedStyle(first).marginTop) || 0) -
      (parseFloat(cs.paddingTop) || 0) -
      (parseFloat(cs.borderTopWidth) || 0)
    alignDy = Math.max(0, off)
  }
  const shifted = alignDy
    ? entries.map((e) => ({
        ...e,
        band: [e.band[0] - alignDy, e.band[1] - alignDy] as [number, number],
      }))
    : entries
  const childBox = children.map((ch): [number, number] => {
    const [t, b] = toBand(ch.getBoundingClientRect())
    return [t - alignDy, b - alignDy]
  })
  // Word probe 2026-10-20: a cell paragraph's space-after must fit below its
  // last line or the paragraph does not end on the page; a continuation that
  // opens at a new paragraph keeps that paragraph's space-before, except when
  // the previous paragraph's HTML auto space-after already collapsed it
  const childAfter = children.map((ch) => parseFloat(getComputedStyle(ch).marginBottom) || 0)
  const childBefore = children.map((ch, i) =>
    i > 0 && children[i - 1].classList.contains('sp-auto-a')
      ? 0
      : parseFloat(getComputedStyle(ch).marginTop) || 0,
  )
  return { ...cellLinesOf(shifted), childBox, childAfter, childBefore, alignDy, alignFrac }
}

/** Pure core of cellBoxOf: rect entries → clustered lines (same overlap rule as
 *  clusterLineBands), each line keeping the child index / paragraph id of its
 *  topmost rect */
export function cellLinesOf(
  entries: Array<{ band: [number, number]; child: number; para: number }>,
): Pick<RowCellBox, 'lines' | 'childOf' | 'paraOf'> {
  const sorted = [...entries].sort((a, b) => a.band[0] - b.band[0])
  const lines: Array<[number, number]> = []
  const childOf: number[] = []
  const paraOf: number[] = []
  for (const e of sorted) {
    const [top, bottom] = e.band
    const last = lines[lines.length - 1]
    const overlap = last ? last[1] - top : 0
    const minH = last ? Math.min(last[1] - last[0], bottom - top) : 0
    if (last && overlap > 1 && overlap > 0.4 * minH) last[1] = Math.max(last[1], bottom)
    else {
      lines.push([top, bottom])
      childOf.push(e.child)
      paraOf.push(e.para)
    }
  }
  return { lines, childOf, paraOf }
}

/** Rects sharing vertical overlap collapse into one line interval. Same-line rects
 *  overlap near-fully; adjacent tight table rows merely graze (line boxes 1-2px
 *  taller than the row pitch), and chain-merging them would swallow a whole
 *  nested table into one cut-less band (fdo48718), so a merge needs substantial
 *  overlap relative to the smaller band. */
function clusterLineBands(bands: Array<[number, number]>): Array<[number, number]> {
  const sorted = [...bands].sort((a, b) => a[0] - b[0])
  const lines: Array<[number, number]> = []
  for (const [top, bottom] of sorted) {
    const last = lines[lines.length - 1]
    const overlap = last ? last[1] - top : 0
    const minH = last ? Math.min(last[1] - last[0], bottom - top) : 0
    if (last && overlap > 1 && overlap > 0.4 * minH) last[1] = Math.max(last[1], bottom)
    else lines.push([top, bottom])
  }
  return lines
}

/** Pure core of rowCutYs (testable without DOM): per-cell rect bands → safe cut ys.
 *  Candidates are midpoints between a cell's consecutive lines (a zero gap still
 *  counts); a candidate falling inside any cell's line box is unsafe (0.5px
 *  tolerance for sub-pixel jitter). paraBands (per-paragraph line bands across
 *  all cells) add Word's widow/orphan rule to in-row breaks: a cut through a
 *  paragraph must leave at least two of its lines on each side, else the whole
 *  row pushes (Word pushes a row whose 2-line cell would split; corpus probe 2026-09).
 *
 *  forcedCuts are explicit page breaks the author typed (br.doc-page-br), as
 *  offsets from the row top. They are honoured whatever the heuristics say:
 *  a break is an instruction, not a suggestion, and it is the only thing that
 *  makes the page actually turn — the marker renders either way. They are
 *  exempt from the line-safety and widow/orphan filters for the same reason,
 *  because Word honours them mid-line too. Only the row-edge clamp applies, so
 *  a break at y=0 or at the very bottom is not a cut. */
export function cellCutYs(
  cellBands: Array<Array<[number, number]>>,
  rowHeight: number,
  paraBands?: Array<Array<[number, number]>>,
  forcedCuts: readonly number[] = [],
): number[] {
  const cellLines = cellBands.map(clusterLineBands)
  const paraLines = (paraBands ?? []).map(clusterLineBands)
  const candidates: number[] = []
  for (const lines of cellLines) {
    for (let i = 0; i + 1 < lines.length; i++) {
      candidates.push((lines[i][1] + lines[i + 1][0]) / 2)
    }
  }
  candidates.sort((a, b) => a - b)
  const cuts: number[] = []
  for (const y of candidates) {
    if (y <= 2 || y >= rowHeight - 2) continue
    // 2px tolerance: grazing line boxes of tight table rows overlap their row
    // boundary by ~1px, and the between-rows midpoint must stay a legal cut
    if (cellLines.some((lines) => lines.some(([t, b]) => y > t + 2 && y < b - 2))) continue
    if (
      paraLines.some((lines) => {
        const above = lines.filter(([, b]) => b <= y + 2).length
        const below = lines.filter(([t]) => t >= y - 2).length
        // the cut is inside this paragraph only when lines exist on both sides
        return above > 0 && below > 0 && (above < 2 || below < 2)
      })
    )
      continue
    if (cuts.length > 0 && y - cuts[cuts.length - 1] < 1) continue
    cuts.push(y)
  }
  const forced = [...forcedCuts].sort((a, b) => a - b)
  for (let i = 0; i < forced.length; i++) {
    const y = forced[i]
    // row edges only: a break there has no page above or below to separate
    if (y <= 2 || y >= rowHeight - 2) continue
    // de-duplicate against the previous *break*, not the previous cut: a break
    // landing 1px from another break is still one break, and comparing against a
    // heuristic cut would drop it for being near a line boundary instead
    if (i > 0 && y - forced[i - 1] < 1) continue
    cuts.push(y)
  }
  return cuts.sort((a, b) => a - b).filter((y, i, all) => i === 0 || y - all[i - 1] >= 1)
}

/**
 * In-block text lines (first rect of each line): offset is the virtual in-block Y
 * after subtracting inline gaps; left/top are screen coordinates; node is the text
 * node owning the line's first rect (DOM anchor for viewport-independent positioning),
 * or an in-flow inline image element when the line holds no text (picture-only lines).
 * Text inside gaps (e.g. footnotes) doesn't count as lines.
 */
export type DomLineRect = {
  offset: number
  /** virtual in-block Y of the line's lowest ink (same space as offset) */
  bottom: number
  left: number
  top: number
  node: Text | Element
}

type InkRect = { r: DOMRect; node: Text | Element }

export type DomLineRectsFn = (el: HTMLElement, zoomFactor: number) => DomLineRect[]

/**
 * Per-pass memo for domLineRects: one remeasure can query hundreds of cut anchors
 * against the same block, and each query re-walks every text rect (forced layout
 * reads). Scope the cache to a single pass — DOM/scroll are stable within it.
 */
export function createLineRectsCache(): DomLineRectsFn {
  const memo = new Map<HTMLElement, DomLineRect[]>()
  return (el, zoomFactor) => {
    let lines = memo.get(el)
    if (!lines) {
      lines = domLineRects(el, zoomFactor)
      memo.set(el, lines)
    }
    return lines
  }
}

/** In normal flow inside el (no floated/absolutely-positioned ancestor): only such
 *  content forms text lines — overlays and wrap-floats don't consume flow height. */
function inFlowWithin(node: Element, el: HTMLElement): boolean {
  for (let e: Element | null = node; e && e !== el; e = e.parentElement) {
    const cs = getComputedStyle(e)
    // jsdom leaves unset properties '' — treat as in flow
    if ((cs.float && cs.float !== 'none') || cs.position === 'absolute' || cs.position === 'fixed')
      return false
  }
  return true
}

/** the block plus the paragraphs joined onto it (measureBlocks folded them into its box) */
function joinedParagraphs(el: HTMLElement): HTMLElement[] {
  const out = [el]
  if (!el.classList.contains('doc-para-join-head')) return out
  for (let n = el.nextElementSibling; n; n = n.nextElementSibling) {
    if (getComputedStyle(n).display === 'none') continue
    if (!n.classList.contains('doc-para-join-tail')) break
    out.push(n as HTMLElement)
  }
  return out
}

export function domLineRects(el: HTMLElement, zoomFactor: number): DomLineRect[] {
  const roots = joinedParagraphs(el)
  const gaps = roots.flatMap((root) =>
    Array.from(root.querySelectorAll('.page-gap-inline')).map((g) => g.getBoundingClientRect()),
  )
  const gapAbove = (top: number) => gaps.reduce((s, g) => (g.top <= top ? s + g.height : s), 0)
  const range = lineRange()
  const rects: InkRect[] = []
  for (const root of roots) {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      if (n.parentElement?.closest('.page-gap, .page-float-host')) continue
      range.selectNodeContents(n)
      for (const r of range.getClientRects()) {
        if (r.height > 0 && r.width > 0)
          rects.push({ r: unshiftRunRect(r, n, zoomFactor), node: n as Text })
      }
    }
  }
  // in-flow inline pictures form lines too (a picture-only paragraph has no text
  // rect at all, which used to leave over-page image stacks without break points)
  for (const im of roots.flatMap((root) => Array.from(root.querySelectorAll('img')))) {
    if (im.closest('.page-gap, .page-float-host')) continue
    if (!inFlowWithin(im, (im.closest(PARA_SELECTOR) as HTMLElement | null) ?? el)) continue
    const r = im.getBoundingClientRect()
    if (r.height > 0 && r.width > 0) rects.push({ r, node: im })
  }
  return groupLineRects(rects, el.getBoundingClientRect().top, gapAbove, zoomFactor)
}

function groupLineRects(
  rects: InkRect[],
  elTop: number,
  gapAbove: (top: number) => number,
  zoomFactor: number,
) {
  rects.sort(
    (a, b) =>
      a.r.top - b.r.top || Number(a.node instanceof Element) - Number(b.node instanceof Element),
  )
  const lines: DomLineRect[] = []
  let lineBottom = -Infinity
  for (const { r, node } of rects) {
    // glyph boxes taller than the line pitch (Batang-class KR faces: 1.45em
    // content area under a 1.3029 line) overlap the next line by a few px; a
    // rect the open line covers less than half of starts a new line
    const overlap = lineBottom - r.top
    if (overlap <= 1 || overlap < r.height / 2) {
      lines.push({
        offset: (r.top - elTop - gapAbove(r.top)) / zoomFactor,
        bottom: (r.bottom - elTop - gapAbove(r.top)) / zoomFactor,
        left: r.left,
        top: r.top,
        node,
      })
      lineBottom = r.bottom
    } else {
      lineBottom = Math.max(lineBottom, r.bottom)
      const last = lines[lines.length - 1]
      if (last) {
        last.bottom = Math.max(last.bottom, (r.bottom - elTop - gapAbove(r.top)) / zoomFactor)
        if (r.left < last.left) last.left = r.left
        // text anchors the line whenever it has any (image rects only stand in
        // on text-less lines; char anchors keep RTL/offset resolution exact)
        if (last.node instanceof Element && !(node instanceof Element)) {
          last.node = node
          last.top = r.top
        }
      }
    }
  }
  return lines
}

/**
 * Convert DOM text-rect lines into safe line-break boundaries.
 *
 * The first rect is the glyph box inside the first line box, so its top can be
 * a few pixels below the block top. Treating it as a boundary creates a phantom
 * first line and lets pagination clip through glyphs. Only subsequent line
 * starts are valid page-break positions.
 *
 * A boundary sits midway between the previous line's ink bottom and the next
 * line's ink top (like cellCutYs), not at the ink top itself: a cut at the ink
 * top leaves zero clearance, and print rasterization (PDF y quantizes to
 * device pixels) slices the next line's glyph tops onto the page bottom
 * (prod100r4 088/099/049). Overlapping ink keeps the old ink-top cut.
 */
export function lineBreakBoundaries(lines: Array<{ offset: number; bottom: number }>): number[] {
  return lines
    .slice(1)
    .map((ln, i) => Math.min(ln.offset, (lines[i].bottom + ln.offset) / 2))
    .filter((off) => off > 0.5)
}

/** DOM anchor of a line start: the line's first text node + character offset within it
 *  (feed to view.posAtDOM), or the line's inline image element on text-less lines. */
export interface LineAnchor {
  node: Text | Element
  charOffset: number
}

/** Element an anchor hangs off (the element itself, or the text node's parent). */
export function anchorElement(a: LineAnchor): Element | null {
  return a.node instanceof Element ? a.node : a.node.parentElement
}

/**
 * Character offset within a text node where the line whose top is lineTop begins.
 * Uses per-character Range rects (layout data, not viewport hit-testing), so it works
 * for lines scrolled outside the viewport — posAtCoords/caretRangeFromPoint do not:
 * off-screen coordinates resolve to degenerate document positions, which used to drop
 * in-table cut markers before the table's first row where they inflate the canvas
 * table by an anonymous-row line-height and skew all pagination measurement below.
 */
function lineStartCharOffset(node: Text, lineTop: number, zoomFactor: number): number {
  const len = node.length
  if (len === 0) return 0
  const range = charRange()
  const topAt = (i: number): number => {
    range.setStart(node, i)
    range.setEnd(node, i + 1)
    for (const r of range.getClientRects())
      if (r.height > 0) return unshiftRunRect(r, node, zoomFactor).top
    // collapsed characters (e.g. wrap-point whitespace) have no rect: treat as belonging to an earlier line
    return -Infinity
  }
  // first character at/below the line top (character tops are non-decreasing in flowing text)
  let lo = 0
  let hi = len - 1
  let ans = 0
  while (lo <= hi) {
    const mid = (lo + hi) >> 1
    if (topAt(mid) >= lineTop - 1) {
      ans = mid
      hi = mid - 1
    } else {
      lo = mid + 1
    }
  }
  return ans
}

export const lineRectAnchor = (
  ln: { node: Text | Element; top: number },
  zoomFactor: number,
): LineAnchor =>
  ln.node instanceof Element
    ? { node: ln.node, charOffset: 0 }
    : { node: ln.node, charOffset: lineStartCharOffset(ln.node, ln.top, zoomFactor) }

/**
 * DOM anchor of the line start matching an in-block virtual Y (offsetInBlock)
 * (used to position mid-paragraph page-break decorations).
 * Returns null when no matching line is found (non-text block / hard pixel cut point).
 */
export function lineStartAnchor(
  el: HTMLElement,
  offsetInBlock: number,
  zoomFactor: number,
  rectsOf: DomLineRectsFn = domLineRects,
): LineAnchor | null {
  for (const ln of rectsOf(el, zoomFactor)) {
    if (Math.abs(ln.offset - offsetInBlock) < 1.5) return lineRectAnchor(ln, zoomFactor)
  }
  return null
}

/** DOM anchor of the first line at or after (≥) a given in-block Y: used by in-row cut points (cuts in inter-line gaps) to locate the next page's first line */
export function nextLineAnchor(
  el: HTMLElement,
  offsetInBlock: number,
  zoomFactor: number,
  rectsOf: DomLineRectsFn = domLineRects,
): LineAnchor | null {
  for (const ln of rectsOf(el, zoomFactor)) {
    if (ln.offset >= offsetInBlock - 1.5) return lineRectAnchor(ln, zoomFactor)
  }
  return null
}

/** Screen top of a cut anchor's line (the char rect at the anchor, else its parent box) */
function anchorLineTop(a: LineAnchor, zoomFactor: number): number | null {
  if (a.node instanceof Element) return a.node.getBoundingClientRect().top
  if (a.node.length > 0) {
    const range = anchorRange()
    range.setStart(a.node, Math.min(a.charOffset, a.node.length - 1))
    range.setEnd(a.node, Math.min(a.charOffset + 1, a.node.length))
    // jsdom has no Range.getClientRects: fall through to the parent box
    for (const r of range.getClientRects?.() ?? [])
      if (r.height > 0) return unshiftRunRect(r, a.node, zoomFactor).top
  }
  return a.node.parentElement?.getBoundingClientRect().top ?? null
}

/** Bottom (screen px) of a cell's content boxes (direct block children, pagination
 *  widgets excluded); -Infinity when the cell has no measurable content.
 *  Text-less blocks holding only spacer-gif struts (≤2px in one dimension, the
 *  HTML-era invisible layout filler) don't count as content. */
function cellContentBottom(cell: Element): number {
  let bottom = -Infinity
  for (const child of Array.from(cell.children)) {
    if (
      child.classList.contains('page-gap') ||
      child.classList.contains('page-gap-cut') ||
      child.classList.contains('page-float-host')
    )
      continue
    if ((child.textContent ?? '').trim() === '' && !child.querySelector('table, svg')) {
      const imgs = Array.from(child.querySelectorAll('img'))
      const isStrut = (im: Element) => {
        const r = im.getBoundingClientRect()
        return r.width <= 2.5 || r.height <= 2.5
      }
      // img-less empty blocks are NOT skipped: they still take real height
      // (an empty every() would be vacuously true) — measure them below
      if (imgs.length > 0 && imgs.every(isStrut)) continue
    }
    const r = child.getBoundingClientRect()
    if (r.height > 0 || r.width > 0) bottom = Math.max(bottom, r.bottom)
  }
  return bottom
}

/**
 * A cell of an earlier row spans down through this row, or this row's own cell
 * spans below it: the row sits inside a vertical merge. Height added inside one
 * of its cells then shifts every row the merge covers, the next measure sees
 * the shifted rows as new content, another boundary lands inside, another band
 * is anchored — the row inflates page by page (genoffice#2114). Such rows take
 * the zero-height cut marker, never an in-cell gap band.
 */
function insideVerticalMerge(row: Element): boolean {
  const table = (row as HTMLTableRowElement).closest('table')
  const rows = table
    ? Array.from(table.rows).filter(
        (tr) => !tr.classList.contains('page-gap') && !tr.classList.contains('page-repeat-header'),
      )
    : []
  const i = rows.indexOf(row as HTMLTableRowElement)
  if (i < 0) return false
  for (let k = 0; k <= i; k++) {
    for (const cell of Array.from(rows[k].cells)) {
      // the live rowSpan includes bridging's phantom rows; the authored span
      // is what the geometry runs on
      const span =
        Number(cell.getAttribute('data-base-rowspan')) ||
        (cell as HTMLTableCellElement).rowSpan ||
        1
      if (k < i ? span > i - k : span > 1) return true
    }
  }
  return false
}

/** In-row cut decoration policy: a single-cell row can host a real inline gap band
 *  (one cell spans the whole cut) — returns that cell. A multi-cell row can too when
 *  every other cell's content ends above the cut (nothing at the band's y to
 *  misalign — HTML→docx layout tables put whole articles in one cell next to
 *  spacer-gif sliver cells); otherwise the zero-height cut marker stays (same-y
 *  bands across cells are not modeled) — returns null. A row inside a vertical
 *  merge never hosts a band (see insideVerticalMerge). */
export function singleCutCell(
  row: Element | null,
  anchor?: LineAnchor | null,
  zoomFactor = 1,
): Element | null {
  const cells = row
    ? Array.from(row.children).filter((c) => c.tagName === 'TD' || c.tagName === 'TH')
    : []
  if (cells.length === 0) return null
  // a row inside a vertical merge never hosts an in-cell band: the band's
  // height shifts every row the merge covers and feeds back into the next
  // measure (genoffice#2114) — the zero-height cut marker carries the break
  if (insideVerticalMerge(row as HTMLTableRowElement)) return null
  if (cells.length === 1) return cells[0]
  if (!anchor) return null
  const anchorCell = anchorElement(anchor)?.closest('td, th')
  const host = anchorCell && cells.find((c) => c === anchorCell || c.contains(anchorCell))
  if (!host) return null
  const cutTop = anchorLineTop(anchor, zoomFactor)
  if (cutTop === null) return null
  for (const c of cells) {
    if (c !== host && cellContentBottom(c) > cutTop + 1) return null
  }
  return host
}
