import { describe, expect, it } from 'vitest'

import { scrollbarClip } from '../src/renderer/float-dom-scrollbar-clip'

const limit = { right: 988, bottom: 588 }

describe('scrollbarClip', () => {
  it('leaves a float that stays clear of the scrollbars alone', () => {
    expect(scrollbarClip({ startX: 100, startY: 100, endX: 400, endY: 300 }, limit)).toBe('')
    // the wrapper is 2px short of the reported box
    expect(scrollbarClip({ startX: 100, startY: 100, endX: 990, endY: 590 }, limit)).toBe('')
  })

  it('ends a picture at the horizontal bar, and at the vertical one for what hangs out of it', () => {
    expect(scrollbarClip({ startX: 100, startY: 400, endX: 400, endY: 600 }, limit)).toBe(
      'inset(-100000px -590px 10px -100000px)',
    )
  })

  it('ends it at the vertical bar', () => {
    expect(scrollbarClip({ startX: 900, startY: 100, endX: 1000, endY: 300 }, limit)).toBe(
      'inset(-100000px 10px -290px -100000px)',
    )
  })

  it('cuts both lanes for a float in the corner, rounding a fraction outwards', () => {
    expect(scrollbarClip({ startX: 900, startY: 500, endX: 995.4, endY: 1200 }, limit)).toBe(
      'inset(-100000px 6px 610px -100000px)',
    )
  })

  it('does not clip a wrapper Univer itself rotates', () => {
    expect(
      scrollbarClip({ startX: 900, startY: 500, endX: 1000, endY: 600, rotate: 30 }, limit),
    ).toBe('')
  })
})
