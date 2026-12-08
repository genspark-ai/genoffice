import { describe, expect, it } from 'vitest'

import { nextPickArmed } from '../src/renderer/grid-range-pick'

describe('nextPickArmed', () => {
  it('arms on a grid press', () => {
    expect(nextPickArmed(false, true, false)).toBe(true)
    expect(nextPickArmed(false, true, true)).toBe(true)
  })

  it('stays armed through presses elsewhere by default', () => {
    expect(nextPickArmed(true, false, false)).toBe(true)
    expect(nextPickArmed(false, false, false)).toBe(false)
  })

  it('a press elsewhere cancels a pending pick when picks are per press', () => {
    expect(nextPickArmed(true, false, true)).toBe(false)
  })
})
