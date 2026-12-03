import { describe, expect, it } from 'vitest'
import { formatDateField, isDateField } from '../src/date-field'

describe('automatic date fields', () => {
  const afternoon = new Date(2026, 10, 9, 15, 4, 5)
  const night = new Date(2026, 0, 31, 0, 30, 9)

  it("formats the thirteen kinds as PowerPoint's English list does", () => {
    const all = (d: Date) =>
      Array.from({ length: 13 }, (_, i) => formatDateField(`datetime${i + 1}`, d))
    expect(all(afternoon)).toEqual([
      '11/9/2026',
      'Monday, November 9, 2026',
      '9 November 2026',
      'November 9, 2026',
      '9-Nov-26',
      'November 26',
      'Nov-26',
      '11/9/2026 3:04 PM',
      '11/9/2026 3:04:05 PM',
      '15:04',
      '15:04:05',
      '3:04 PM',
      '3:04:05 PM',
    ])
    expect(all(night).slice(9)).toEqual(['0:30', '0:30:09', '12:30 AM', '12:30:09 AM'])
  })

  it('knows a date field from the other fields', () => {
    expect(['datetime', 'datetime1', 'datetime13', 'datetimeFigureOut'].map(isDateField)).toEqual([
      true,
      true,
      true,
      true,
    ])
    expect(['slidenum', 'datetime14', 'datetime0', '', undefined].map(isDateField)).toEqual([
      false,
      false,
      false,
      false,
      false,
    ])
    expect(formatDateField('slidenum', afternoon)).toBeNull()
  })

  it("writes another language's date in that language, and falls back on a tag it cannot read", () => {
    expect(formatDateField('datetime1', afternoon, 'en-GB')).toBe('09/11/2026')
    expect(formatDateField('datetime1', afternoon, 'de-DE')).toBe('9.11.2026')
    expect(formatDateField('datetime10', afternoon, 'de-DE')).toBe('15:04')
    expect(formatDateField('datetime1', afternoon, 'not a tag')).toBe('11/9/2026')
  })
})
