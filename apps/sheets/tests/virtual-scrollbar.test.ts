import { describe, expect, it } from 'vitest'

import { virtualExtent } from '../src/renderer/virtual-scrollbar'

describe('virtual scrollbar extent', () => {
  it('gives an empty sheet an almost full-length thumb', () => {
    // 1000 rows of 15px behind an 800px view: Univer's thumb would be 800/15000
    const extent = virtualExtent(15_000, 0, 800, 800)
    expect(800 / extent).toBeGreaterThan(0.8)
  })

  it('sizes by the used range when it reaches past the view', () => {
    expect(virtualExtent(15_000, 3_000, 800, 800)).toBe(3_000 + 120)
  })

  it('follows the view on into empty rows, a slice of a screen ahead', () => {
    expect(virtualExtent(15_000, 0, 5_000, 800)).toBe(5_120)
  })

  it('never reaches past the real sheet', () => {
    expect(virtualExtent(15_000, 20_000, 800, 800)).toBe(15_000)
  })
})
