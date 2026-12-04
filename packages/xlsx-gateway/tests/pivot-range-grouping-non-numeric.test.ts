import { describe, expect, it } from 'vitest'

import { groupValue } from '../src/domain/pivot-grouping'

describe('pivot range grouping of values that are not numbers', () => {
  const rule = { kind: 'range', rangeStep: 10 } as const

  it('keeps whitespace-only text out of the bucket that holds zero', () => {
    // Number('   ') is 0, but the cell holds text, not the number zero.
    expect(groupValue(rule, '   ')).toEqual({ label: '   ', sort: null })
    expect(groupValue(rule, '\t')).toEqual({ label: '\t', sort: null })
  })

  it('still groups numbers and numeric text', () => {
    expect(groupValue(rule, 0)).toEqual({ label: '0-10', sort: 0 })
    expect(groupValue(rule, ' 15 ')).toEqual({ label: '10-20', sort: 10 })
  })
})
