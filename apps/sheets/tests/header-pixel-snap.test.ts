import { describe, expect, it } from 'vitest'

import { wholePixelHeaderSize } from '../src/renderer/gridline-precision'

describe('header sizes on whole device pixels', () => {
  it("lands Excel for Mac's 100% on a whole pixel on either screen", () => {
    // 46 × 0.75 = 34.5 on a one-pixel-per-point screen: snapped to 35
    expect(wholePixelHeaderSize(46, 0.75, 1) * 0.75).toBe(35)
    // a Retina screen already lands on 69
    expect(wholePixelHeaderSize(46, 0.75, 2)).toBe(46)
  })

  it('snaps every zoom, so the headers and the grid share one origin', () => {
    for (const scale of [0.6, 0.675, 0.825, 0.9, 1.1]) {
      for (const pixelRatio of [1, 2]) {
        const device = wholePixelHeaderSize(46, scale, pixelRatio) * scale * pixelRatio
        expect(Math.abs(device - Math.round(device))).toBeLessThan(1e-9)
        expect(Math.abs(device - 46 * scale * pixelRatio)).toBeLessThanOrEqual(0.5)
      }
    }
  })

  it('leaves a hidden header alone', () => {
    expect(wholePixelHeaderSize(0, 0.75, 1)).toBe(0)
  })
})
