import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

import { installCriteriaCompareCacheFix } from '../src/renderer/criteria-compare-cache'
import { installEmptyTextFix } from '../src/renderer/empty-text'

// A2 returns an empty text, A3 is empty and D1 is a ticked checkbox.
const ROWS = [
  [
    { v: 3, t: 2 },
    { v: 1, t: 2 },
    { v: '<>', t: 1 },
    { v: 1, t: 3 },
  ],
  [{ f: '=IF(B2>1,"","x")' }, { v: 2, t: 2 }],
  [null, { v: 4, t: 2 }],
  [
    { v: 7, t: 2 },
    { v: 8, t: 2 },
  ],
  [
    { v: 'x', t: 1 },
    { v: 16, t: 2 },
  ],
]

describe('a formula that returns an empty text', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }[]

  beforeEach(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    const cellData = Object.fromEntries(
      ROWS.map((row, r) => [
        r,
        Object.fromEntries(row.flatMap((cell, c) => (cell ? [[c, cell]] : []))),
      ]),
    )
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 60, columnCount: 12, cellData } },
    })
    // Repeated comparisons only read the cells with the first one.
    installed = [installCriteriaCompareCacheFix(), installEmptyTextFix()]
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
  }, 30_000)

  afterEach(() => {
    for (const fix of installed) fix.dispose()
    univer.dispose()
  })

  const sheet = () => api.getActiveWorkbook()!.getActiveSheet()
  const calculated = () => new Promise((resolve) => setTimeout(resolve, 500))

  /// Calculates A2 and the formulas in the same go, and returns the results.
  async function calculate(formulas: string[]): Promise<unknown[]> {
    formulas.forEach((f, row) => sheet().getRange(row, 5).setValue({ f }))
    await calculated()
    sheet().getRange('B2').setValue(3)
    await calculated()
    sheet().getRange('B2').setValue(2)
    await calculated()
    return formulas.map((_, row) => sheet().getRange(row, 5).getValue())
  }

  async function expectResults(cases: [string, unknown][]): Promise<void> {
    const results = await calculate(cases.map(([formula]) => formula))
    expect(cases.map(([formula], i) => [formula, results[i]])).toEqual(cases)
  }

  it('is a text and not an empty cell', async () => {
    await expectResults([
      ['=COUNTA(A1:A5)', 4],
      ['=AVERAGEA(A1:A5)', 2.5],
      ['=IF(ISBLANK(A2),"empty","filled")', 'filled'],
      ['=IF(A2=0,"zero","text")', 'text'],
      ['=IF(A2>5,"more","less")', 'more'],
      ['=IF(B1>0,A2,"none")', ''],
      ['=IFERROR(A2,"none")', ''],
      ['=MATCH("",A1:A5,0)', 2],
      ['=VLOOKUP("",A1:B5,2,FALSE)', 2],
      ['=SWITCH(A2,"","nothing yet","done")', 'nothing yet'],
      ['=A2+1', '#VALUE!'],
      ['=UNICODE(A2)', '#VALUE!'],
      ['=HEX2DEC(A2)', 0],
    ])
  })

  it('is still equal to an empty cell and left out of sums', async () => {
    await expectResults([
      ['=IF(A2=A3,"same","different")', 'same'],
      ['=IF(A3=A2,"same","different")', 'same'],
      ['=IF(A2<>A3,"different","same")', 'same'],
      ['=IF(EXACT(A2,A3),"same","different")', 'same'],
      ['=COUNTBLANK(A1:A5)', 2],
      ['=SUM(A1:A5)', 10],
      ['=AVERAGE(A1:A5)', 5],
      ['=TEXTJOIN(",",TRUE,A1:A5)', '3,7,x'],
    ])
  })

  it('counts for "<>", but not for "="', async () => {
    await expectResults([
      ['=COUNTIF(A1:A5,"<>")', 4],
      ['=COUNTIF(A1:A5,C1)', 4],
      ['=COUNTIF(A1:A5,"=")', 1],
      ['=COUNTIF(A1:A5,"")', 2],
      ['=COUNTIF(A1:A5,A2)', 2],
      ['=SUM(COUNTIF(A1:A5,{"<>","="}))', 5],
      ['=COUNTIFS(A1:A5,"<>",B1:B5,">1")', 3],
      ['=SUMIF(A1:A5,"<>",B1:B5)', 27],
      ['=SUMIFS(B1:B5,A1:A5,"<>",B1:B5,">1")', 26],
      ['=AVERAGEIF(A1:A5,"<>",B1:B5)', 6.75],
      ['=AVERAGEIFS(B1:B5,A1:A5,"=")', 4],
      ['=MAXIFS(B1:B5,A1:A5,"=")', 4],
      ['=MINIFS(B1:B5,A1:A5,"=")', 4],
      // nothing after the operator, because E1 is empty
      ['=COUNTIF(A1:A5,">="&E1)', 0],
      ['=SUMIFS(B1:B5,A1:A5,"<="&E1)', 0],
    ])
  })

  it('gives the same results no matter when they are calculated', async () => {
    const formulas = ['=COUNTA(A1:A5)', '=IF(ISBLANK(A2),1,2)', '=COUNTIF(A1:A5,"<>")']
    const together = await calculate(formulas)
    // The new ones are calculated without A2.
    formulas.forEach((f, row) => sheet().getRange(row, 6).setValue({ f }))
    await calculated()
    expect(formulas.map((_, row) => sheet().getRange(row, 6).getValue())).toEqual(together)
    expect(together).toEqual([4, 2, 4])
  })

  it('is also a text in the cells next to an array formula', async () => {
    sheet().getRange('J1').setValue({ f: '=IF(B1:B5>2,"",B1:B5)' })
    const cases: [string, unknown][] = [
      ['=COUNTA(J1:J5)', 5],
      ['=COUNTIF(J1:J5,"<>")', 5],
    ]
    await expectResults(cases)
    cases.forEach(([f], row) => sheet().getRange(row, 6).setValue({ f }))
    await calculated()
    expect(cases.map((_, row) => sheet().getRange(row, 6).getValue())).toEqual([5, 5])
  })

  it('does not count a cell that somebody cleared', async () => {
    sheet().getRange('A5').setValue({ v: '' })
    await expectResults([
      ['=COUNTA(A1:A5)', 3],
      ['=COUNTIF(A1:A5,"<>")', 3],
      ['=COUNTIF(A1:A5,"=")', 2],
    ])
  })

  it('compares TRUE and FALSE with other values', async () => {
    await expectResults([
      ['=IF(D1<>"","done","open")', 'done'],
      ['=IF(""<>D1,"done","open")', 'done'],
      ['=IF(D1<>1,"different","same")', 'different'],
      ['=IF(D1<>TRUE,"different","same")', 'same'],
      ['=IF(D1<>FALSE,"different","same")', 'different'],
      ['=IF(FALSE<>A3,"different","same")', 'same'],
      ['=SUMPRODUCT(--(A1:D1<>""))', 4],
    ])
  })
})
