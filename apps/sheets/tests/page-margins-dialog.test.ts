import { describe, expect, it } from 'vitest'

import { marginFieldText, parseMarginField } from '../src/renderer/PageMarginsDialog'

describe('Custom Margins fields', () => {
  it('shows inches in the measurement unit', () => {
    expect(marginFieldText(0.75, 'in')).toBe('0.75')
    expect(marginFieldText(0.75, 'cm')).toBe('1.91')
    expect(marginFieldText(3, 'mm')).toBe('76.2')
  })

  it('reads a typed length back to inches', () => {
    expect(parseMarginField('1.5', 'in', 0.75)).toBe(1.5)
    expect(parseMarginField('2,54', 'cm', 0.75)).toBeCloseTo(1, 3)
    expect(parseMarginField(' 0 ', 'cm', 0.75)).toBe(0)
  })

  it('keeps the exact stored value of a field left as shown', () => {
    expect(parseMarginField('1.91', 'cm', 0.75)).toBe(0.75)
    expect(parseMarginField('1.78', 'cm', 0.7)).toBe(0.7)
  })

  it('accepts up to 3in and nothing negative, empty or non-numeric', () => {
    expect(parseMarginField('3', 'in', 1)).toBe(3)
    expect(parseMarginField('7.62', 'cm', 1)).toBe(3)
    expect(parseMarginField('3.01', 'in', 1)).toBeNull()
    expect(parseMarginField('7.7', 'cm', 1)).toBeNull()
    expect(parseMarginField('-0.5', 'in', 1)).toBeNull()
    expect(parseMarginField('', 'in', 1)).toBeNull()
    expect(parseMarginField('wide', 'in', 1)).toBeNull()
  })
})
