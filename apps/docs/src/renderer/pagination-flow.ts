import { appendEndnotesBlock, appendFloatSpillBlock } from './pagination-measure'
import type { BlockBox, FloatBox, PageNoteItem, SliceOutputs } from './pagination-types'

/** Resize the flow's virtual trailing pages after the first cut calculation
 * moves a floating box. Both the mounted and detached layouts use this order. */
export function documentFlowExtent(
  blocks: BlockBox[],
  totalHeight: number,
  floats: Omit<FloatBox, 'el'>[],
  notes: PageNoteItem[],
  separatorHeight: number,
  bottomOverhang: number,
) {
  const endnotes = appendEndnotesBlock(blocks, totalHeight, notes, separatorHeight)
  const base = endnotes?.totalHeight ?? totalHeight
  const spill = appendFloatSpillBlock(blocks, base, floats, bottomOverhang)
  const originalTops = floats.map((box) => box.top)
  const pull = (out: SliceOutputs) => {
    floats.forEach((box, i) => {
      box.top = originalTops[i]
    })
    for (const patch of out.floatPullUps ?? [])
      for (const box of floats)
        if (!box.pinned && !box.pageRelV && Math.abs(box.anchorTop - patch.blockTop) < 0.5)
          box.top += patch.dyPx
  }
  return {
    height: spill ?? base,
    pull,
    afterFirstSlice(out: SliceOutputs) {
      pull(out)
      if (spill === null || !out.floatPullUps?.length) return
      const i = blocks.findIndex((block) => block.isFloatSpill)
      if (i >= 0) blocks.splice(i, 1)
      const height = appendFloatSpillBlock(blocks, base, floats, bottomOverhang) ?? base
      if (height < spill - 0.5) return height
    },
  }
}
