import { CellValueType } from '@univerjs/core'
import { describe, expect, it } from 'vitest'

import { cellFromLeadingSign, leadingSignFormula } from '../src/renderer/leading-sign-formula'

describe('leadingSignFormula (#3065)', () => {
  it.each([
    ['+20*20', '=+20*20'],
    ['-20*20', '=-20*20'],
    ['+B1*C1', '=+B1*C1'],
    ['-B1*C1', '=-B1*C1'],
    ['+$B$1/2', '=+$B$1/2'],
    ['-A1', '=-A1'],
    ['+SUM(A1:B2)', '=+SUM(A1:B2)'],
    ['+ROUND(A1, 2) * 3', '=+ROUND(A1, 2) * 3'],
    ['-(1+2)^2', '=-(1+2)^2'],
    ['+1-2', '=+1-2'],
    ['+NOW()', '=+NOW()'],
    ['+A1&B1', '=+A1&B1'],
    ['+A1>=2', '=+A1>=2'],
    ['+LOG10(100)', '=+LOG10(100)'],
  ])('%s commits as %s', (typed, formula) => {
    expect(leadingSignFormula(typed)).toBe(formula)
  })

  it.each([
    // values Univer already reads as numbers
    '+5',
    '-5',
    '-5.5',
    '-5%',
    '+1e3',
    // signs around one number: a number, also in decimal-comma regions
    '--5',
    '-1,5',
    // text
    '- note',
    '-abc',
    '-备注',
    '-',
    '+',
    '-A1 B1',
    '+SUM(A1',
    '+A1:',
    '+Sheet1!A1',
    '+"x"',
    // not starting with a sign
    '20*20',
    'abc',
  ])('%s stays as typed', (typed) => {
    expect(leadingSignFormula(typed)).toBeNull()
  })
})

describe('cellFromLeadingSign', () => {
  it('turns a typed + entry into a formula cell', () => {
    expect(cellFromLeadingSign({ v: '+20*20', f: null })).toEqual({ v: null, f: '=+20*20' })
  })

  it('keeps a text-formatted cell as typed', () => {
    const cell = { v: '+20*20', t: CellValueType.STRING }
    expect(cellFromLeadingSign(cell)).toBe(cell)
  })

  it('keeps an apostrophe entry as typed', () => {
    const cell = { v: '+20*20', t: CellValueType.FORCE_STRING }
    expect(cellFromLeadingSign(cell)).toBe(cell)
  })

  it('leaves formulas, rich text and non-strings alone', () => {
    const formula = { v: null, f: '=1+1' }
    expect(cellFromLeadingSign(formula)).toBe(formula)
    const rich = { v: '+1+1', p: { id: 'd', body: { dataStream: '+1+1\r\n' } } }
    expect(cellFromLeadingSign(rich as never)).toBe(rich)
    const number = { v: 5 }
    expect(cellFromLeadingSign(number)).toBe(number)
    expect(cellFromLeadingSign(null)).toBeNull()
  })
})
