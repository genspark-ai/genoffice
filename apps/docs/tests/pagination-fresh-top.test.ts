/**
 * A block that does not fit the room left on a page moves to the next page;
 * only a block at a page's true top, with nothing above it on that page,
 * stays and overflows (or clips). A continuous section moves its column top
 * down below the text above it, so its start is not such a top. In Word,
 * continuous sections running off a page go onto the next one: the overflow
 * check asks "at the top with nothing above on this page", not "at the
 * section's top". A picture over 9in tall below two-column text started
 * mid-page and ran past the page bottom.
 */
import { describe, expect, it } from 'vitest'
import { computeSectionedSlicesF2 } from '../src/renderer/pagination'
import type { BlockBox, SectionGeom, SliceOutputs } from '../src/renderer/pagination-types'

const block = (top: number, height: number, extra?: Partial<BlockBox>): BlockBox => ({
  top,
  height,
  ...extra,
})

describe('overflow checks ask for a fresh top, not a section top', () => {
  it('a block too tall for the rest of the page after a continuous break goes to the next page', () => {
    const geoms: SectionGeom[] = [
      { contentHeight: 200, forceBreak: false, startType: 'nextPage' },
      { contentHeight: 200, forceBreak: false, startType: 'continuous', cols: 2 },
      { contentHeight: 200, forceBreak: false, startType: 'continuous' },
    ]
    const blocks = [
      block(0, 60, { section: 0 }),
      block(60, 40, { section: 1 }),
      block(100, 40, { section: 1 }),
      // one column again, below the two columns: 120 does not fit the room left
      block(140, 120, { section: 2 }),
      block(260, 20, { section: 2 }),
    ]
    const slices = computeSectionedSlicesF2(blocks, geoms, 280)
    expect(slices.map((s) => s.start)).toEqual([0, 140])
  })

  it('an over-page picture line after a continuous break starts the next page and clips there', () => {
    const geoms: SectionGeom[] = [
      { contentHeight: 200, forceBreak: false, startType: 'nextPage', cols: 2 },
      { contentHeight: 200, forceBreak: false, startType: 'continuous' },
    ]
    const blocks = [
      block(0, 60, { section: 0 }),
      block(60, 60, { section: 0 }),
      block(120, 600, { section: 1, oversizeLineH: 600 }),
      block(720, 20, { section: 1 }),
    ]
    const out: SliceOutputs = { oversizeClips: [] }
    const slices = computeSectionedSlicesF2(blocks, geoms, 740, out)
    expect(slices[1].start).toBe(120)
    expect(out.oversizeClips).toEqual([{ blockTop: 120, clipPx: 200 }])
  })

  it('a block at the true top of a page still stays and overflows', () => {
    const geoms: SectionGeom[] = [{ contentHeight: 200, forceBreak: false }]
    const slices = computeSectionedSlicesF2([block(0, 260), block(260, 20)], geoms, 280)
    expect(slices.map((s) => s.start)).toEqual([0, 260])
  })
})
