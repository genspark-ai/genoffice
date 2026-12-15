import type { MeasuredModelFlow } from './pagination-model'
import type { PageCut } from './pagination-cuts'
import type { ModelBlockPaint } from './editor/model-paint-facts'
import type { ModelRowFills } from './pagination-model-tables'
import { insertParityBlanks } from './pagination-slices'
import type {
  BlockBox,
  PageSlice,
  SectionGeom,
  SectionPageStart,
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
  reusedPages: number,
  publishedPages?: number,
) {
  const name = 'docs:layout:grid-publication'
  performance.clearMarks(name)
  performance.mark(name, {
    detail: { recomputedPages: totalPages - reusedPages, reusedPages, publishedPages },
  })
}

/** A forced section turn resets the page's allocation state. The retained
 * suffix starts at that turn, before the new section's first block is placed. */
export function sectionTail(
  flow: MeasuredModelFlow,
  old: CompletedFlow,
  geoms: SectionGeom[],
  position: number,
) {
  // Spill pages are a whole-flow constraint. Keep them on the ordinary solve.
  if (flow.floats.length || old.floats.length || old.blocks.length !== flow.blocks.length) return
  const slices = old.out.preParity
  if (!slices) return
  const start = old.out.sectionStarts?.find(({ block, top }) => {
    const pos = flow.blocks[block]?.sourcePos
    return pos !== undefined && pos > position && old.blocks[block - 1].top < top - 0.5
  })
  if (!start) return
  const pos = flow.blocks[start.block].sourcePos!
  const blocks = flow.blocks.slice(0, start.block + 1).map((block) => ({ ...block }))
  const totalHeight = blocks.reduce(
    (height, b) =>
      Math.max(height, b.top + (b.leadFoldPx ?? 0) + (b.floatShiftPx ?? 0) + b.domHeight!),
    0,
  )
  const parityMatters = geoms
    .slice(slices[start.page].section)
    .some(
      (geom) =>
        geom.startType === 'evenPage' ||
        geom.startType === 'oddPage' ||
        geom.numberingParity !== undefined ||
        geom.evenContentHeight !== undefined ||
        geom.evenMarginBottomPx !== undefined,
    )
  return {
    prefix: { ...flow, blocks, totalHeight },
    stopBefore: start.block,
    previousCuts: old.cuts,
    matches(next: SectionPageStart | undefined) {
      return !!next && (!parityMatters || (next.number - start.number) % 2 === 0)
    },
    join(head: {
      blocks: BlockBox[]
      out: SliceOutputs
      rowFills: ModelRowFills
      paint?: Map<number, ModelBlockPaint>
    }) {
      const next = head.out.stoppedAtSection!
      const shift = next.top - start.top
      const pageShift = next.page - start.page
      const preParity = head.out
        .preParity!.slice(0, next.page)
        .concat(slices.slice(start.page).map((page) => shiftSlice(page, shift)))
      const rowFills = appendTailFills(head.rowFills, old.rowFills, pos)
      if (head.paint) {
        for (const key of head.paint.keys()) if (key >= pos) head.paint.delete(key)
        for (const [key, value] of old.paint ?? []) if (key >= pos) head.paint.set(key, value)
      }
      const slicesWithParity = insertParityBlanks(preParity, geoms)
      const section = slices[start.page].section
      // Recompute the seam at the first reused page. Its predecessor can
      // now end in a different row even though the new section starts clean.
      const oldPage =
        old.cuts.findIndex((cut) => cut.section === section && cut.start === start.top) + 1
      const page = slicesWithParity.indexOf(preParity[next.page]) + 1
      const retainedTail: RetainedPageTail = {
        block: start.block,
        position: pos,
        oldPage,
        page,
        oldTop: start.top,
        shift,
      }
      const numberReset = geoms.findIndex(
        (geom, i) => i > section && geom.pageNumberStart !== undefined,
      )
      const out: SliceOutputs = {
        ...appendTailPatches(head.out, old.out, start.top, shift),
        preParity,
        reusedPages: preParity.length - next.page,
        sectionStarts: (head.out.sectionStarts ?? []).slice(0, -1).concat(
          (old.out.sectionStarts ?? [])
            .filter((entry) => entry.block >= start.block)
            .map((entry) => ({
              ...entry,
              top: entry.top + shift,
              page: entry.page + pageShift,
              number:
                numberReset < 0 || slices[entry.page].section < numberReset
                  ? entry.number + next.number - start.number
                  : entry.number,
            })),
        ),
      }
      return {
        blocks: head.blocks
          .slice(0, next.block)
          .concat(old.blocks.slice(start.block).map((block) => shiftBlock(block, shift))),
        slices: slicesWithParity,
        rowFills,
        out,
        ...(oldPage > 0 &&
          page > 0 &&
          (!parityMatters || (page - oldPage) % 2 === 0) &&
          old.cuts.length - oldPage === slicesWithParity.length - page && { retainedTail }),
      }
    },
  }
}

export function appendTailFills(prefix: ModelRowFills, suffix: ModelRowFills, position: number) {
  const fills = new Map(prefix)
  for (const [key, value] of suffix) if (key >= position) fills.set(key, value)
  return fills
}

export function appendTailPatches(
  head: SliceOutputs,
  old: SliceOutputs,
  top: number,
  shift: number,
): SliceOutputs {
  const carry = <T extends { blockTop: number }>(
    prefix: T[] | undefined,
    suffix: T[] | undefined,
    translate: (patch: T) => T = (patch) => ({ ...patch, blockTop: patch.blockTop + shift }),
  ) => (prefix ?? []).concat((suffix ?? []).filter((p) => p.blockTop >= top).map(translate))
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
