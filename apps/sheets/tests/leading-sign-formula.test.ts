import { LexerTreeBuilder } from '@univerjs/engine-formula'
import { describe, expect, it } from 'vitest'

import {
  signedEntryFormula,
  signedEntryTakesReference,
  signedSnapshotAsFormula,
  type SignedEntryDeps,
} from '../src/renderer/leading-sign-formula'
import { separatorsForLocale } from '../src/renderer/number-separators'

const FUNCTIONS = new Set(['SUM', 'IF', 'NOW', 'INDEX'])
const deps: SignedEntryDeps = {
  lexer: new LexerTreeBuilder() as unknown as SignedEntryDeps['lexer'],
  isFunction: (name) => FUNCTIONS.has(name.toUpperCase()),
  isDefinedName: (name) => name === 'TaxRate',
}
const formulaOf = (text: string) => signedEntryFormula(text, deps)

describe('signedEntryFormula', () => {
  it('turns an expression typed after + or - into a formula', () => {
    for (const text of [
      '+20*20',
      '-B1*C1',
      '+A1',
      '-A1',
      '+Sheet2!A1',
      "-'My Sheet'!$A$1",
      '+A1:B2',
      '-(A1+2)',
      '+SUM(A1:A3)',
      '-SUM(A1:A3)',
      '+sum(a1,a2)',
      '+IF(A1>=0,"y","n")',
      '+A1<>B1',
      '+NOW()',
      '+SUM(1,,2)',
      '+"a"&B1',
      '+A1%',
      '-10%*A1',
      '+A1*-B1',
      '--5',
      '-1/2',
      '+1-800-555',
      '+ A1 * B1',
      '-TRUE',
      '+TaxRate*A1',
      '+{1,2}',
      '+A1:INDEX(B:B,2)',
      '-(5)',
      '+(5)',
      '-(5%)',
    ])
      expect(formulaOf(text), text).toBe(`=${text}`)
  })

  it('converts an entry whose brackets the commit closes', () => {
    expect(formulaOf('+SUM(A1:A3')).toBe('=+SUM(A1:A3')
    expect(formulaOf('-IF(A1>0,SUM(B1:B2')).toBe('=-IF(A1>0,SUM(B1:B2')
    expect(formulaOf('+SUM(A1,')).toBe('=+SUM(A1,')
  })

  it('leaves what the number parser takes as a value', () => {
    for (const text of [
      '-5',
      '+5',
      '-5%',
      '+5%',
      '+1.5e3',
      '-1E5',
      '-$5',
      '+$5',
      '-.5',
      '- 5',
      '-1,234',
      '+1,234',
      '+1,234.5',
      '+-5',
    ])
      expect(formulaOf(text), text).toBeNull()
  })

  it('leaves a signed time as it is rather than reading it as a row range', () => {
    for (const text of ['+12:30', '-1:30', '+1:30:15', '-25:00', '+1:30 PM', '- 12:30'])
      expect(formulaOf(text), text).toBeNull()
    expect(formulaOf('+A1:B2')).toBe('=+A1:B2')
  })

  it('leaves a lone sign and unfinished expressions as text', () => {
    for (const text of ['+', '-', '--', '+ ', '+A1+', '-B1*', '+(A1', '+A1)', '-()'])
      expect(formulaOf(text), text).toBeNull()
  })

  it('leaves text that is not an expression as text', () => {
    for (const text of [
      '-abc def',
      '- item one',
      '-abc',
      '+1 555 1234',
      '- 5 apples',
      '-A1 B1',
      '+A1 B1',
      '+foo(1)',
      '+SUM',
      '-x',
      '+1.2.3',
      '+A1,B1',
      '+A1;B1',
      '- item +A1',
      '+A1\n+B1',
      '+#REF!',
    ])
      expect(formulaOf(text), text).toBeNull()
  })

  it('ignores entries that do not start with a sign', () => {
    for (const text of ['20*20', '=+20*20', "'+20*20", ' +20*20', '', 'A1+B1'])
      expect(formulaOf(text), text).toBeNull()
  })

  it("reads the region's separators before deciding", () => {
    const ptBR = { ...deps, separators: separatorsForLocale('pt-BR') }
    expect(signedEntryFormula('-1,5', ptBR)).toBeNull()
    expect(signedEntryFormula('+1.234,5', ptBR)).toBeNull()
    expect(signedEntryFormula('+SUM(A1;B1)*1,5', ptBR)).toBe('=+SUM(A1;B1)*1,5')
    expect(signedEntryFormula('-A1*1,5', ptBR)).toBe('=-A1*1,5')
  })
})

describe('signedEntryTakesReference', () => {
  const takes = (text: string, caret = text.length) => signedEntryTakesReference(text, caret, deps)

  it('takes a picked cell where a reference completes the expression', () => {
    for (const text of ['+', '-', '+B1*', '-B1*', '+B1*C1-', '+SUM(', '+SUM(B1,', '-(', '+A1:'])
      expect(takes(text), text).toBe(true)
    expect(takes('+*C1', 1)).toBe(true)
    expect(takes('+SUM()', 5)).toBe(true)
  })

  it('does not take one after an operand, so the click commits the entry', () => {
    for (const text of ['+B1', '-B1*C1', '+5', '-5', '+SUM(A1)', '+"a"', '+A1%'])
      expect(takes(text), text).toBe(false)
  })

  it('does not take one in text or in an entry without a leading sign', () => {
    for (const text of ['- item ', '- item +', '-abc def ', '+1 555 ', 'B1*', '=B1*', '', '+foo('])
      expect(takes(text), text).toBe(false)
    expect(takes('+B1*', 0)).toBe(false)
    expect(takes('+B1*', 9)).toBe(false)
  })
})

describe('signedSnapshotAsFormula', () => {
  const snapshot = (text: string, extra: object = {}) => ({
    id: 'editor',
    documentStyle: {},
    body: { dataStream: `${text}\r\n`, textRuns: [{ st: 0, ed: 1, ts: { bl: 1 as const } }] },
    ...extra,
  })

  it('hands the commit a signed expression with = in front', () => {
    expect(signedSnapshotAsFormula(snapshot('+20*20'), deps).body).toEqual({
      dataStream: '=+20*20\r\n',
      textRuns: [],
    })
    expect(signedSnapshotAsFormula(snapshot('-B1*C1'), deps).body.dataStream).toBe('=-B1*C1\r\n')
  })

  it('returns values, text, formulas and cell images untouched', () => {
    for (const text of ['-5', '+', '- item one', '=+20*20', "'+20*20", 'plain']) {
      const typed = snapshot(text)
      expect(signedSnapshotAsFormula(typed, deps), text).toBe(typed)
    }
    const image = snapshot('+20*20', { drawingsOrder: ['image'] })
    expect(signedSnapshotAsFormula(image, deps)).toBe(image)
  })
})
