import { describe, expect, it } from 'vitest'
import { gridAt } from '../src/renderer/geometry'

describe('gridAt', () => {
  it('draws the snapping grid itself, in full, at ordinary zooms', () => {
    expect(gridAt(1)).toEqual({ near: 24, far: 96, strength: 1 })
    expect(gridAt(0.75)).toEqual({ near: 18, far: 72, strength: 1 })
    expect(gridAt(4).near).toBe(96)
  })

  it('fades the marks as they close up and leaves every fourth one', () => {
    const half = gridAt(0.5)
    expect(half.near).toBe(12)
    expect(half.strength).toBeCloseTo(0.25)
    expect(gridAt(0.23).near).toBeCloseTo(22.08)
    expect(gridAt(0.23).strength).toBe(1)
  })

  it('never packs the marks closer than 10px, however far out', () => {
    for (let zoom = 4; zoom > 0.005; zoom *= 0.97) {
      expect(gridAt(zoom).near).toBeGreaterThan(10)
    }
  })

  it('changes from one grid to the next without a jump', () => {
    const before = gridAt(10.001 / 24)
    const after = gridAt(9.999 / 24)
    expect(before.strength).toBeLessThan(0.001)
    expect(after.strength).toBe(1)
    expect(after.near).toBeCloseTo(before.far, 1)
  })
})
