import { describe, expect, it } from 'vitest'

import { numberFormatCategories } from '../src/renderer/number-format'
import { getSystemShortDate, setSystemShortDate } from '@genoffice/xlsx-gateway/shared/short-date'
import {
  DATE_PATTERNS,
  datePatterns,
  DEFAULT_NUMFMT_OPTIONS,
  FRACTION_PATTERNS,
  NEGATIVE_STYLES,
  numfmtOptionsOf,
  numfmtPattern,
  numfmtPreview,
  previewSerial,
  sampleValue,
  TIME_PATTERNS,
  todaySerial,
  type NumfmtOptions,
} from '../src/renderer/numfmt-dialog'

const options = (overrides: Partial<NumfmtOptions>): NumfmtOptions => ({
  ...DEFAULT_NUMFMT_OPTIONS,
  ...overrides,
})

describe('numfmtPattern', () => {
  it.each([
    [options({ category: 'general' }), 'General'],
    [options({ category: 'number' }), '0.00'],
    [options({ category: 'number', decimals: 0, thousands: true }), '#,##0'],
    [options({ category: 'number', negative: 'red' }), '0.00;[Red]0.00'],
    [
      options({ category: 'number', thousands: true, negative: 'red-parens' }),
      '#,##0.00_);[Red](#,##0.00)',
    ],
    [options({ category: 'currency', symbol: '$' }), '$#,##0.00'],
    [options({ category: 'currency', symbol: '$', negative: 'parens' }), '$#,##0.00_);($#,##0.00)'],
    [options({ category: 'currency', symbol: 'US$' }), '"US$"#,##0.00'],
    [
      options({ category: 'accounting', symbol: '$' }),
      '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
    ],
    [
      options({ category: 'accounting', symbol: '', decimals: 0 }),
      '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    ],
    [options({ category: 'percentage', decimals: 1 }), '0.0%'],
    [options({ category: 'scientific', decimals: 3 }), '0.000E+00'],
    [options({ category: 'text' }), '@'],
    [options({ category: 'custom', custom: '0.0"kg"' }), '0.0"kg"'],
  ])('%o → %s', (input, expected) => {
    expect(numfmtPattern(input)).toBe(expected)
  })
})

describe('round-trip', () => {
  it('number: every decimals × thousands × negative combination', () => {
    for (const decimals of [0, 2, 5, 30]) {
      for (const thousands of [false, true]) {
        for (const negative of NEGATIVE_STYLES) {
          const input = options({ category: 'number', decimals, thousands, negative })
          const parsed = numfmtOptionsOf(numfmtPattern(input))
          expect(parsed).toMatchObject({ category: 'number', decimals, thousands, negative })
        }
      }
    }
  })

  it('currency: symbols (incl. multi-char) × negatives', () => {
    for (const symbol of ['$', '¥', '€', 'US$', 'HK$']) {
      for (const negative of NEGATIVE_STYLES) {
        const input = options({ category: 'currency', symbol, negative, decimals: 2 })
        const parsed = numfmtOptionsOf(numfmtPattern(input))
        expect(parsed).toMatchObject({ category: 'currency', symbol, negative, decimals: 2 })
      }
    }
  })

  it('accounting: symbols × decimals', () => {
    for (const symbol of ['$', '¥', 'US$', '']) {
      for (const decimals of [0, 2, 4]) {
        const input = options({ category: 'accounting', symbol, decimals })
        const parsed = numfmtOptionsOf(numfmtPattern(input))
        expect(parsed).toMatchObject({ category: 'accounting', symbol, decimals })
      }
    }
  })

  it('date/time/fraction lists', () => {
    for (const datePattern of DATE_PATTERNS) {
      expect(numfmtOptionsOf(datePattern)).toMatchObject({ category: 'date', datePattern })
    }
    for (const timePattern of TIME_PATTERNS) {
      expect(numfmtOptionsOf(timePattern)).toMatchObject({ category: 'time', timePattern })
    }
    for (const fractionPattern of FRACTION_PATTERNS) {
      expect(numfmtOptionsOf(fractionPattern)).toMatchObject({
        category: 'fraction',
        fractionPattern,
      })
    }
  })

  it.each([
    ['General', 'general'],
    ['', 'general'],
    ['@', 'text'],
    ['0%', 'percentage'],
    ['0.00E+00', 'scientific'],
  ])('%s → %s', (pattern, category) => {
    expect(numfmtOptionsOf(pattern).category).toBe(category)
  })
})

describe('unparseable patterns land in custom', () => {
  it.each([
    '0.0"kg"',
    '0.00%;[Red]0.00%',
    'yyyy mm 0.00',
    '#,##0.00;',
    '[$USD-409] #,##0.00',
    'd-mmm-yyyy',
  ])('%s', (pattern) => {
    expect(numfmtOptionsOf(pattern)).toMatchObject({ category: 'custom', custom: pattern })
  })
})

describe('ribbon convergence', () => {
  it('dropdown patterns parse back into the matching dialog category', () => {
    const expected: Record<string, string> = {
      General: 'general',
      Number: 'number',
      Currency: 'currency',
      Accounting: 'accounting',
      'Short Date': 'date',
      'Long Date': 'date',
      Time: 'time',
      Percentage: 'percentage',
      Fraction: 'fraction',
      Scientific: 'scientific',
      Text: 'text',
    }
    for (const { label, pattern } of numberFormatCategories()) {
      expect(numfmtOptionsOf(pattern).category).toBe(expected[label])
    }
  })
})

describe('preview', () => {
  it('formats numbers with the pattern', () => {
    expect(numfmtPreview('#,##0.00', 1234.56)).toBe('1,234.56')
    expect(numfmtPreview('0.00%', 0.5)).toBe('50.00%')
    expect(numfmtPreview('', 1234.56)).toBe('1234.56')
  })

  it('renders negatives per style', () => {
    expect(numfmtPreview('#,##0.00_);(#,##0.00)', -1234.56)).toContain('(1,234.56)')
  })

  it('sampleValue prefers the anchor number, then category stand-ins', () => {
    expect(sampleValue('number', 42, 100)).toBe(42)
    expect(sampleValue('date', null, 45000)).toBe(45000)
    expect(sampleValue('text', 'abc', 100)).toBe('abc')
    expect(sampleValue('number', null, 100)).toBe(1234.56)
  })

  it('todaySerial is a plausible 1900-system serial', () => {
    const serial = todaySerial(new Date(2026, 0, 1, 12, 0, 0))
    expect(serial).toBeCloseTo(46023.5, 3)
  })

  it('previewSerial always lands on a day over 12, same month', () => {
    expect(previewSerial(new Date(2026, 11, 20, 12, 0, 0))).toBe(
      todaySerial(new Date(2026, 11, 20, 12, 0, 0)),
    )
    const shifted = previewSerial(new Date(2026, 1, 12, 12, 0, 0))
    expect(shifted).toBe(todaySerial(new Date(2026, 1, 26, 12, 0, 0)))
    expect(numfmtPreview('d/m/yyyy', shifted)).toBe('26/2/2026')
    expect(numfmtPreview('m/d/yyyy', shifted)).toBe('2/26/2026')
  })
})

describe('system short date', () => {
  it('classifies a non-US derived pattern as Date, listed first', () => {
    const previous = getSystemShortDate()
    try {
      setSystemShortDate('dd/mm/yyyy')
      expect(numfmtOptionsOf('dd/mm/yyyy').category).toBe('date')
      expect(numfmtOptionsOf('dd/mm/yyyy').datePattern).toBe('dd/mm/yyyy')
      expect(datePatterns()[0]).toBe('dd/mm/yyyy')
      // A pattern already in the static list moves to the front, no duplicate;
      // the one extra entry is the system long date.
      expect(datePatterns()).toHaveLength(DATE_PATTERNS.length + 1)
      setSystemShortDate('yyyy/m/d')
      expect(datePatterns()[0]).toBe('yyyy/m/d')
      expect(datePatterns()).toHaveLength(DATE_PATTERNS.length + 1)
    } finally {
      setSystemShortDate(previous)
    }
  })
})
