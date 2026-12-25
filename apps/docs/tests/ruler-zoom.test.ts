import { describe, expect, it } from 'vitest'
import { rulerTicks } from '../src/renderer/components/Ruler'

const labels = (zoom: number, unit: 'in' | 'cm' = 'in') =>
  rulerTicks(12240, 1440, unit, zoom).flatMap((tick) => (tick.kind === 'num' ? [tick.label] : []))

describe('ruler scale under zoom', () => {
  it('is the same scale at 100% and above', () => {
    expect(rulerTicks(12240, 1440, 'in', 2.6)).toEqual(rulerTicks(12240, 1440, 'in'))
  })
  it('numbers fewer majors when they would run together', () => {
    expect(labels(1, 'cm')).toContain('1')
    expect(labels(0.3, 'cm')).not.toContain('1')
    expect(labels(0.3, 'cm')).toContain('2')
  })
  it('never stands two marks closer than 4px', () => {
    for (const zoom of [0.1, 0.25, 0.5, 1]) {
      const at = rulerTicks(12240, 1440, 'cm', zoom)
        .map((tick) => (tick.pos / 15) * zoom)
        .sort((a, b) => a - b)
      for (let i = 1; i < at.length; i++) expect(at[i]! - at[i - 1]!).toBeGreaterThan(3.99)
    }
  })
})
