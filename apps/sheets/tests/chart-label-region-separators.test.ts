import type { ICellData } from '@univerjs/core'
import { afterEach, describe, expect, it } from 'vitest'

import { copyEmfCellDisplay } from '../src/renderer/copy-emf'
import {
  CANONICAL_SEPARATORS,
  separatorsForLocale,
  setNumberSeparators,
} from '../src/renderer/number-separators'
import { formatAxisValue, formatScatterTick } from '../src/renderer/WorkbookVisuals'

afterEach(() => setNumberSeparators(CANONICAL_SEPARATORS))

describe('numbers beside the grid follow the region separators', () => {
  it('chart axis values', () => {
    setNumberSeparators(separatorsForLocale('de-DE'))
    expect(formatAxisValue(1234567, undefined)).toBe('1.234.567')
    expect(formatAxisValue(3.5, 'General')).toBe('3,5')
    expect(formatAxisValue(3600.5, '#,##0.00')).toBe('3.600,50')
  })

  it('scatter ticks', () => {
    setNumberSeparators(separatorsForLocale('de-DE'))
    expect(formatScatterTick(0.25, undefined)).toBe('0,25')
    expect(formatScatterTick(0.25, '0.00')).toBe('0,25')
    setNumberSeparators(CANONICAL_SEPARATORS)
    expect(formatScatterTick(0.25, undefined)).toBe('0.25')
    expect(formatScatterTick(0.25, '0.00')).toBe('0.25')
  })

  it('the copied picture of a range', () => {
    setNumberSeparators(separatorsForLocale('de-DE'))
    expect(copyEmfCellDisplay({ v: 3.5 } as ICellData)).toEqual({ v: '3,5', a: 'r' })
    expect(
      copyEmfCellDisplay({ v: 3600.5, s: { n: { pattern: '#,##0.00' } } } as ICellData),
    ).toEqual({ v: '3.600,50', a: 'r' })
  })

  it('a decimal-point region is unchanged', () => {
    expect(formatAxisValue(1234567, undefined)).toBe('1,234,567')
    expect(formatAxisValue(3600.5, '#,##0.00')).toBe('3,600.50')
    expect(copyEmfCellDisplay({ v: 3.5 } as ICellData)).toEqual({ v: '3.5', a: 'r' })
  })
})
