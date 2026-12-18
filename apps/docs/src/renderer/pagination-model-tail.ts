import type { SectionInfo } from '@genoffice/docx-engine'
import type { MeasuredModelFlow } from './pagination-model'
import type { PageCut } from './pagination-cuts'
import type { ModelBlockPaint } from './editor/model-paint-facts'
import type { ModelRowFills } from './pagination-model-tables'
import { insertParityBlanks, type SliceResume } from './pagination-slices'
import { assignSections } from './pagination-sections'
import type {
  BlockBox,
  PageSlice,
  SectionGeom,
  PageRestart,
  SliceOutputs,
} from './pagination-types'

interface CompletedFlow {
  blocks: BlockBox[]
  cuts: PageCut[]
  out: SliceOutputs
  rowFills: ModelRowFills
  paint?: ReadonlyMap<number, ModelBlockPaint>
  floats: MeasuredModelFlow['floats']
}

export interface RetainedPageTail {
  block: number
  position: number
  oldPage: number
  page: number
  oldTop: number
  shift: number
}

export function markGridPublication(
  totalPages: number,
  out: Pick<SliceOutputs, 'reusedPages' | 'reusedPrefixPages'>,
  publishedPages?: number,
) {
  const name = 'docs:layout:grid-publication'
  const reusedPages = out.reusedPages ?? 0
  performance.clearMarks(name)
  performance.mark(name, {
    detail: {
      recomputedPages: totalPages - reusedPages,
      reusedPages,
      reusedPrefixPages: out.reusedPrefixPages ?? 0,
      publishedPages,
    },
  })
}

/** Start at a settled page whose first block can be placed independently.
 * A forced section turn can also establish where the old tail resumes. */
export function retainPages(
  flow: MeasuredModelFlow,
  old: CompletedFlow,
  geoms: SectionGeom[],
  position: number,
  sections: SectionInfo[] = [],
  sectionAt?: (pos: number) => number | undefined,
) {
  // Spill pages are a whole-flow constraint. Keep them on the ordinary solve.
  if (flow.floats.length || old.floats.length || old.blocks.length !== flow.blocks.length) return
  const slices = old.out.preParity
  if (!slices) return
  let begin: PageRestart | undefined
  let end: PageRestart | undefined
  const starts = old.out.restartPoints ?? []
  for (const entry of starts) {
    const preceding = old.blocks[entry.block - 1]
    const block = flow.blocks[entry.block]
    const pos = block?.sourcePos
    // A leading empty section can claim a blank page before the first block.
    // Let the solver allocate it with the rest of the prefix.
    if (!preceding || pos === undefined || preceding.top >= entry.top - 0.5) continue
    if (pos < position) {
      // A filled table may have shifted the settled pages after it. The fresh
      // natural flow can only resume at a point with the same flow coordinate.
      if (entry.firstOfSection || block.top === entry.top) begin = entry
    } else if (pos > position && entry.firstOfSection) {
      end = entry
      break
    }
  }
  if (!begin && !end) return
  const firstBlock = begin?.block ?? 0
  // The preceding block owns half of the section-start spacing calculation.
  const context = begin ? firstBlock - 1 : firstBlock
  const blocks = flow.blocks
    .slice(context, end ? end.block + 1 : undefined)
    .map((block) => ({ ...block }))
  if (sections.length)
    assignSections(blocks, sections, begin ? old.blocks[context].section : 0, sectionAt)
  let start: SliceResume | undefined
  let retainedPrefix: RetainedPagePrefix | undefined
  if (begin) {
    const first = blocks[1]
    const section = slices[begin.page].section
    const pages = old.cuts.findIndex((cut) => cut.section === section && cut.start === begin.top)
    if (
      first.top !== begin.top ||
      (first.section ?? 0) !== section ||
      first.sourcePos === undefined ||
      pages < 1
    )
      return
    retainedPrefix = { block: firstBlock, pages, position: first.sourcePos, top: begin.top }
    blocks.shift()
    start = {
      y: begin.top,
      section,
      firstOfSection: begin.firstOfSection,
      continued: false,
      pageNo: begin.number,
    }
  }
  const totalHeight = end
    ? blocks.reduce(
        (height, b) =>
          Math.max(height, b.top + (b.leadFoldPx ?? 0) + (b.floatShiftPx ?? 0) + b.domHeight!),
        0,
      )
    : flow.totalHeight
  const endSection = end ? slices[end.page].section : undefined
  const parityMatters =
    endSection !== undefined &&
    geoms
      .slice(endSection)
      .some(
        (geom) =>
          geom.startType === 'evenPage' ||
          geom.startType === 'oddPage' ||
          geom.numberingParity !== undefined ||
          geom.evenContentHeight !== undefined ||
          geom.evenMarginBottomPx !== undefined,
      )
  const prefixPages = begin?.page ?? 0
  const prefixTop = retainedPrefix?.top
  const prefixPosition = retainedPrefix?.position
  return {
    flow: { ...flow, blocks, totalHeight },
    range: { start, stopBefore: end && end.block - firstBlock },
    previousCuts: old.cuts,
    prefixFills: selectRowFills(old.rowFills, undefined, prefixPosition ?? 0),
    matches(next: PageRestart | undefined) {
      return !end || (!!next && (!parityMatters || (next.number - end.number) % 2 === 0))
    },
    join(head: {
      blocks: BlockBox[]
      out: SliceOutputs
      rowFills: ModelRowFills
      paint?: Map<number, ModelBlockPaint>
    }) {
      const next = head.out.stoppedAtSection
      const beforeTail = old.blocks.slice(0, firstBlock).concat(head.blocks.slice(0, next?.block))
      let preParity = slices.slice(0, prefixPages).concat(head.out.preParity!.slice(0, next?.page))
      let rowFills = appendTailFills(head.rowFills, old.rowFills, prefixPosition ?? 0, true)
      let out = appendTailPatches(head.out, old.out, prefixTop ?? -Infinity, 0, true)
      if (head.paint && prefixPosition !== undefined) {
        for (const key of head.paint.keys()) if (key < prefixPosition) head.paint.delete(key)
        for (const [key, value] of old.paint ?? [])
          if (key < prefixPosition) head.paint.set(key, value)
      }
      const restartPoints = starts
        .filter((entry) => begin && entry.block <= begin.block)
        .concat(
          (head.out.restartPoints ?? [])
            .filter((entry) => entry !== next)
            .map((entry) => ({
              ...entry,
              block: entry.block + firstBlock,
              page: entry.page + prefixPages,
            })),
        )
      if (!end || !next)
        return {
          blocks: beforeTail,
          slices: insertParityBlanks(preParity, geoms),
          rowFills,
          out: {
            ...out,
            restartPoints,
            preParity,
            reusedPages: prefixPages,
            reusedPrefixPages: prefixPages,
          },
          retainedPrefix,
          retainedTail: undefined,
        }

      const pos = old.blocks[end.block].sourcePos!
      const shift = next.top - end.top
      const pageShift = prefixPages + next.page - end.page
      preParity = preParity.concat(slices.slice(end.page).map((page) => shiftSlice(page, shift)))
      const slicesWithParity = insertParityBlanks(preParity, geoms)
      rowFills = appendTailFills(rowFills, old.rowFills, pos)
      if (head.paint) {
        for (const key of head.paint.keys()) if (key >= pos) head.paint.delete(key)
        for (const [key, value] of old.paint ?? []) if (key >= pos) head.paint.set(key, value)
      }
      // Recompute the first retained page's seam against the actual preceding row.
      const oldPage =
        old.cuts.findIndex((cut) => cut.section === endSection && cut.start === end.top) + 1
      const page = slicesWithParity.indexOf(preParity[prefixPages + next.page]) + 1
      const numberReset = geoms.findIndex(
        (geom, i) => i > endSection! && geom.pageNumberStart !== undefined,
      )
      restartPoints.push(
        ...starts
          .filter((entry) => entry.block >= end.block)
          .map((entry) => ({
            ...entry,
            top: entry.top + shift,
            page: entry.page + pageShift,
            number:
              numberReset < 0 || slices[entry.page].section < numberReset
                ? entry.number + next.number - end.number
                : entry.number,
          })),
      )
      out = {
        ...appendTailPatches(out, old.out, end.top, shift),
        preParity,
        reusedPages: prefixPages + slices.length - end.page,
        reusedPrefixPages: prefixPages,
        restartPoints,
      }
      return {
        blocks: beforeTail.concat(
          old.blocks.slice(end.block).map((block) => shiftBlock(block, shift)),
        ),
        slices: slicesWithParity,
        rowFills,
        out,
        retainedPrefix,
        retainedTail:
          oldPage > 0 &&
          page > 0 &&
          (!parityMatters || (page - oldPage) % 2 === 0) &&
          old.cuts.length - oldPage === slicesWithParity.length - page
            ? { block: end.block, position: pos, oldPage, page, oldTop: end.top, shift }
            : undefined,
      }
    },
  }
}

export interface RetainedPagePrefix {
  block: number
  pages: number
  position: number
  top: number
}

export function selectRowFills(fills: ModelRowFills, from = 0, to = Infinity): ModelRowFills {
  return new Map([...fills].filter(([key]) => key >= from && key < to))
}

export function appendTailFills(
  head: ModelRowFills,
  old: ModelRowFills,
  position: number,
  before = false,
): ModelRowFills {
  const inherited = before ? selectRowFills(old, 0, position) : selectRowFills(old, position)
  return before ? new Map([...inherited, ...head]) : new Map([...head, ...inherited])
}

export function appendTailPatches(
  head: SliceOutputs,
  old: SliceOutputs,
  top: number,
  shift: number,
  before = false,
): SliceOutputs {
  const carry = <T extends { blockTop: number }>(
    prefix: T[] | undefined,
    suffix: T[] | undefined,
    translate: (patch: T) => T = (patch) => ({ ...patch, blockTop: patch.blockTop + shift }),
  ) => {
    const inherited = (suffix ?? [])
      .filter((patch) => patch.blockTop < top === before)
      .map(translate)
    return before ? inherited.concat(prefix ?? []) : (prefix ?? []).concat(inherited)
  }
  return {
    ...head,
    rowFills: carry(head.rowFills, old.rowFills),
    rowSplits: carry(head.rowSplits, old.rowSplits, (patch) => ({
      ...patch,
      blockTop: patch.blockTop + shift,
      rules: patch.rules.map((rule) => ({ ...rule, from: rule.from + shift })),
    })),
    floatVShifts: carry(head.floatVShifts, old.floatVShifts),
    floatPullUps: carry(head.floatPullUps, old.floatPullUps),
    floatCarries: carry(head.floatCarries, old.floatCarries),
    floatFlows: carry(head.floatFlows, old.floatFlows),
    floatSplits: carry(head.floatSplits, old.floatSplits, (patch) => ({
      ...patch,
      blockTop: patch.blockTop + shift,
      cutYs: patch.cutYs.map((y) => y + shift),
    })),
    oversizeClips: carry(head.oversizeClips, old.oversizeClips),
  }
}

export function shiftBlock<T extends Pick<BlockBox, 'top' | 'floatBottom'>>(
  block: T,
  dy: number,
): T {
  return dy
    ? {
        ...block,
        top: block.top + dy,
        ...(block.floatBottom !== undefined && { floatBottom: block.floatBottom + dy }),
      }
    : block
}

export function shiftSlice(page: PageSlice, dy: number): PageSlice {
  if (!dy && !page.regions) return page
  const repeatHeader = (header: NonNullable<PageSlice['repeatHeader']>) => ({
    ...header,
    top: header.top + dy,
  })
  return {
    ...page,
    start: page.start + dy,
    end: page.end + dy,
    ...(page.repeatHeader && { repeatHeader: repeatHeader(page.repeatHeader) }),
    ...(page.regions && {
      regions: page.regions.map((region) => ({
        ...region,
        columns: region.columns.map((column) => ({
          ...column,
          start: column.start + dy,
          end: column.end + dy,
          ...(column.repeatHeader && { repeatHeader: repeatHeader(column.repeatHeader) }),
        })),
      })),
    }),
  }
}
