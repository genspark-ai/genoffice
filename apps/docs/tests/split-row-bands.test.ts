import { describe, expect, it } from 'vitest'
import { splitCellLineShift } from '../src/renderer/editor/split-row-bands'

describe('native split table row paint', () => {
  it('follows the same per-cell clips and vertical alignment as the paginated output', () => {
    // A 300px row with 160px left on the first sheet. Its 4 ? 60px right
    // paragraph is centered in the original cell, 30px from its top.
    const place = splitCellLineShift(
      [
        {
          top: 160,
          height: 220,
          fragments: [
            [
              { from: 0, cell: 1, child: 0, tail: true, dy: -30 },
              { from: 0, cell: 1, child: 0, clipBottom: 120 },
            ],
            [
              { from: 160, cell: 1, child: 0, tail: true, dy: 10 },
              { from: 160, cell: 1, child: 0, clipTop: 120 },
            ],
          ],
        },
      ],
      1,
      1,
    )
    expect([0, 60, 120, 180].map((y) => 30 + y + place(0, 30, 240, y, y + 60))).toEqual([
      0, 60, 380, 440,
    ])
  })

  it('maps a widow-held complete child onto its continuation even above the natural cut', () => {
    const shift = splitCellLineShift(
      [
        {
          top: 200,
          height: 120,
          fragments: [
            [{ from: 0, cell: 0, child: 1, tail: true, hide: true }],
            [{ from: 200, cell: 0, child: 1, tail: true, dy: 45 }],
          ],
        },
      ],
      0,
      1,
    )
    expect(shift(1, 155, 30, 0, 30)).toBe(165)
  })
})
