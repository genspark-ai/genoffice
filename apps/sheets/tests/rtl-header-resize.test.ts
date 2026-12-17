import { describe, expect, it } from 'vitest'

import { mirrorSpanX } from '../src/renderer/rtl-grid-mirror'
import { rtlResizeDrag, rtlResizeTarget } from '../src/renderer/rtl-header-resize'

// Three 100px columns A, B, C with a 46px row header: LTR spans are
// A 46-146, B 146-246, C 246-346. Mirrored inside the 300px grid, C sits at
// the left and A at the right.
const total = 300
const header = 46
const span = (i: number): { startX: number; endX: number } =>
  mirrorSpanX(header + i * 100, header + (i + 1) * 100, total, header)
const spans = [span(0), span(1), span(2)] as const

describe('rtlResizeTarget', () => {
  it('mirrors the layout: A at the right edge, C at the left', () => {
    expect(spans[0]).toEqual({ startX: 246, endX: 346 })
    expect(spans[2]).toEqual({ startX: 46, endX: 146 })
  })

  it('targets the hovered column at its left edge, the end edge in RTL', () => {
    const { startX, endX } = spans[1]
    expect(rtlResizeTarget({ column: 1, startX, endX, x: startX + 2, handle: 12 })).toEqual({
      column: 1,
      left: startX - 6,
    })
  })

  it('targets the previous column at the right edge', () => {
    const { startX, endX } = spans[1]
    expect(rtlResizeTarget({ column: 1, startX, endX, x: endX - 2, handle: 12 })).toEqual({
      column: 0,
      left: endX - 6,
    })
  })

  it('offers no handle on the right edge of the first column', () => {
    const { startX, endX } = spans[0]
    expect(rtlResizeTarget({ column: 0, startX, endX, x: endX - 2, handle: 12 })).toBeNull()
  })

  it('offers no handle in the middle of the header cell', () => {
    const { startX, endX } = spans[1]
    expect(
      rtlResizeTarget({ column: 1, startX, endX, x: (startX + endX) / 2, handle: 12 }),
    ).toBeNull()
  })
})

describe('rtlResizeDrag', () => {
  const base = { startX: 100, cellStartX: 146, cellEndX: 246, viewLeft: 0 }

  it('widens the column when the pointer moves left', () => {
    const { deltaWidth, started } = rtlResizeDrag({ ...base, moveX: 70 })
    expect(deltaWidth).toBe(30)
    expect(started).toBe(true)
  })

  it('narrows the column when the pointer moves right', () => {
    expect(rtlResizeDrag({ ...base, moveX: 130 }).deltaWidth).toBe(-30)
  })

  it('keeps the minimum column width', () => {
    expect(rtlResizeDrag({ ...base, moveX: 500 }).deltaWidth).toBe(-98)
  })

  it('stops the resize line at the left edge of the viewport', () => {
    expect(rtlResizeDrag({ ...base, moveX: -400 }).deltaWidth).toBe(146)
  })

  it('does not start before the pointer travels the minimal offset', () => {
    expect(rtlResizeDrag({ ...base, moveX: 100 }).started).toBe(false)
  })
})
