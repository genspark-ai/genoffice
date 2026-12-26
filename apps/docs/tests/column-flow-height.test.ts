import { describe, expect, it } from 'vitest'
import { flowHeightFix } from '../src/renderer/editor/column-layout'

describe('flowHeightFix: a table painted into columns keeps its zoom-1 height under the canvas zoom', () => {
  it('holds a table that lays out shorter under the zoom at its zoom-1 height', () => {
    // 20 rows, each 0.3px short at 70% (1px borders snapped to one device pixel on a 2x display)
    expect(flowHeightFix(562.25, 556.08 * 0.7, 0.7)).toEqual({ heightPx: 562.25 })
    // any zoom, not one constant: 130% loses less per row
    expect(flowHeightFix(562.25, 557.38 * 1.3, 1.3)).toEqual({ heightPx: 562.25 })
  })

  it('says how much taller a table lays out that cannot be made shorter', () => {
    // borders thinner than one device pixel are widened to it: the flow below makes room
    expect(flowHeightFix(225.5, 228.93 * 0.7, 0.7)).toEqual({ tallerPx: 3.43 })
  })

  it('leaves a table alone when the zoom keeps its height', () => {
    expect(flowHeightFix(562.25, 562.25 * 0.5, 0.5)).toEqual({})
    expect(flowHeightFix(562.25, 562.25 * 1.5, 1.5)).toEqual({})
    // sub-pixel noise of the zoomed layout is not a difference
    expect(flowHeightFix(225.5, 225.491 * 0.7, 0.7)).toEqual({})
  })

  it('has nothing to compare without a height or a zoom', () => {
    expect(flowHeightFix(0, 100, 0.7)).toEqual({})
    expect(flowHeightFix(100, 0, 0.7)).toEqual({})
    expect(flowHeightFix(100, 70, 0)).toEqual({})
  })
})
