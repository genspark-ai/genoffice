import { describe, expect, it } from 'vitest'
import { stepOnGrid } from '../src/spin-field'

describe('stepOnGrid', () => {
  const space = { step: 6, min: 0, max: 400 }

  it('goes to the next value on the grid, not a full step from an uneven one', () => {
    expect(stepOnGrid(8, 1, space)).toBe(12)
    expect(stepOnGrid(8, -1, space)).toBe(6)
    expect(stepOnGrid(12, 1, space)).toBe(18)
    expect(stepOnGrid(12, -1, space)).toBe(6)
  })

  it('stops at the bounds', () => {
    expect(stepOnGrid(0, -1, space)).toBe(0)
    expect(stepOnGrid(399, 1, space)).toBe(400)
  })

  it('leaves a value already past a bound where it is', () => {
    expect(stepOnGrid(500, 1, space)).toBe(500)
    expect(stepOnGrid(-3, -1, space)).toBe(-3)
  })

  it('keeps fractional steps free of rounding noise', () => {
    const line = { step: 0.5, min: 0.06, max: 132 }
    expect(stepOnGrid(1.16, 1, line)).toBe(1.5)
    expect(stepOnGrid(1.5, -1, line)).toBe(1)
    expect(stepOnGrid(0.3, 1, { step: 0.1, min: 0, max: 1 })).toBe(0.4)
  })
})
