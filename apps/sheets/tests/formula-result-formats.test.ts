import { describe, expect, it } from 'vitest'

import {
  createEditJournal,
  recordFormulaResultFormats,
  recordSetNumfmt,
  recordSetRangeValues,
} from '../src/renderer/edit-journal'

const SHEET = 'sheet-1'
const rateResult = { 0: { 0: { v: -0.168, t: 2, s: { n: { pattern: '0%' } } } } }

describe('recordFormulaResultFormats', () => {
  it('saves the format the engine gives a formula typed this session', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, SHEET, { 0: { 0: { f: '=RATE(10,-100,0,500)' } } })
    const recorded = recordFormulaResultFormats(journal, SHEET, rateResult)
    expect(recorded).toHaveLength(1)
    const entry = journal.cells.get(SHEET)?.get('0:0')
    expect(entry?.formula).toBe('=RATE(10,-100,0,500)')
    expect(entry?.style?.numberFormat).toBe('0%')
  })

  it("leaves the file's own formula cells alone", () => {
    const journal = createEditJournal()
    expect(recordFormulaResultFormats(journal, SHEET, rateResult)).toEqual([])
    recordSetRangeValues(journal, SHEET, { 0: { 0: { v: 5 } } })
    expect(recordFormulaResultFormats(journal, SHEET, rateResult)).toEqual([])
  })

  it('keeps a format the user set', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, SHEET, { 0: { 0: { f: '=RATE(10,-100,0,500)' } } })
    recordSetNumfmt(journal, SHEET, {
      refMap: { a: { pattern: '0.000' } },
      values: { a: { ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }] } },
    })
    expect(recordFormulaResultFormats(journal, SHEET, rateResult)).toEqual([])
    expect(journal.cells.get(SHEET)?.get('0:0')?.style?.numberFormat).toBe('0.000')
  })

  it('ignores results without a format', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, SHEET, { 0: { 0: { f: '=A2*2' } } })
    expect(recordFormulaResultFormats(journal, SHEET, { 0: { 0: { v: 4, t: 2 } } })).toEqual([])
  })
})
