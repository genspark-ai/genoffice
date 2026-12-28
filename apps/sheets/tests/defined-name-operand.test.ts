import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { LexerTreeBuilder, UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import '@univerjs/engine-formula/facade'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import {
  definitionAsOperand,
  installDefinedNameOperandFix,
  withoutSpaceAfterSign,
} from '../src/renderer/defined-name-operand'
import {
  signedEntryFormula,
  signedEntryTakesReference,
  type SignedEntryDeps,
} from '../src/renderer/leading-sign-formula'
import type { UniverRuntime } from '../src/renderer/univer-state'

/** 100 is in Data!A1 and 50 in A2. */
const NAMES = {
  Loan: 'Data!$A$1',
  Total: 'Data!$A$1+Data!$A$2',
  Half: 'Data!$A$1/2',
  Net: 'Total-Half',
  Discount: '20%',
  Rate_: '.05',
  Active: 'TRUE',
  Amounts: 'Data!$A$1:$A$2',
}

describe('names in formulas', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }

  beforeEach(() => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    const cellData = { 0: { 0: { v: 100 } }, 1: { 0: { v: 50 } } }
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Data', cellData } },
    })
    installed = installDefinedNameOperandFix({ univer } as unknown as UniverRuntime)
    api = FUniver.newAPI(univer)
    for (const [name, definition] of Object.entries(NAMES)) {
      api.getActiveWorkbook()!.insertDefinedName(name, definition)
    }
  })

  afterEach(() => {
    installed.dispose()
    univer.dispose()
  })

  /** Enters the formulas in column C and waits for their values. */
  const expectValues = async (values: Record<string, unknown>) => {
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    const formulas = Object.keys(values)
    formulas.forEach((f, row) => sheet.getRange(row, 2).setValue({ f }))
    await vi.waitFor(() => {
      const results = formulas.map((f, row) => [f, sheet.getSheet().getCellRaw(row, 2)?.v])
      expect(Object.fromEntries(results)).toEqual(values)
    }, 10_000)
  }

  it('can have a minus in front', async () => {
    await expectValues({
      '=-Loan': -100,
      '=3--Loan': 103,
      '=2*-Loan': -200,
      '=ABS(-Loan)': 100,
      '=PMT(Rate_/12,24,-Loan)': expect.closeTo(4.3871, 4),
      '=-Total': -150,
      '=-Discount': -0.2,
      '=-Rate_': -0.05,
      '=-Active': -1,
    })
  }, 20_000)

  it('can have spaces around them', async () => {
    await expectValues({
      '=Loan * 2': 200,
      '= Loan + Discount': 100.2,
      '=SUM( Amounts )': 150,
      '=IF(Loan > 50, "yes", "no")': 'yes',
      '=Discount %': 0.002,
      '=- Loan * 2': -200,
      '=3 - - Loan': 103,
    })
  }, 20_000)

  it('can be in an entry with a sign and without =', () => {
    const lexer = univer.__getInjector().get(LexerTreeBuilder)
    const deps = {
      lexer: lexer as unknown as SignedEntryDeps['lexer'],
      isFunction: (name: string) => name === 'SUM',
      isDefinedName: (name: string) => name in NAMES,
    }
    for (const text of [
      '-Loan*2',
      '-Loan * 2',
      '- Loan * 2 ',
      '+A1 + TRUE ',
      '-SUM(Loan )',
      '-SUM( Amounts , - Loan )',
      '-A1 + Loan * 2',
    ])
      expect(signedEntryFormula(text, deps), text).toBe(`=${text}`)
    expect(signedEntryFormula('- Loan 2', deps)).toBeNull()
    // A click on a cell adds it here.
    expect(signedEntryTakesReference('+Loan + ', 8, deps)).toBe(true)
    expect(signedEntryTakesReference('+Loan ', 6, deps)).toBe(false)
  })

  it('are calculated before the formula around them', async () => {
    await expectValues({
      '=2*Total': 300,
      '=Total-Total': 0,
      '=Total%': 1.5,
      '=200/Half': 4,
      '=2*Net': 200,
      '=Discount%': 0.002,
    })
  }, 20_000)

  it('keep the minus and the spaces around them when they are renamed', async () => {
    await expectValues({ '=-Loan': -100, '=2*-Loan': -200, '=Loan * 3 - Loan ': 200 })
    const names = api.getActiveWorkbook()!.getDefinedNames()
    names.find((name) => name.getName() === 'Loan')!.setName('Credit')
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    const formulas = [0, 1, 2].map((row) => sheet.getRange(row, 2).getFormula())
    expect(formulas).toEqual(['=-Credit', '=2*-Credit', '=Credit * 3 - Credit '])
    sheet.getRange('A1').setValue(200)
    await vi.waitFor(() => {
      const results = [0, 1, 2].map((row) => sheet.getSheet().getCellRaw(row, 2)?.v)
      expect(results).toEqual([-200, -400, 400])
    }, 10_000)
  }, 20_000)

  it('are still references if they stand for cells', async () => {
    await expectValues({
      '=OFFSET(Loan,1,0)': 50,
      '=ROWS(Amounts)': 2,
      '=COUNTIF(Amounts,">60")': 1,
      '=SUM(Amounts)-MAX(Amounts)': 50,
    })
  }, 20_000)
})

describe('a minus with a space after it', () => {
  it.each([
    ['=- 5', '=-5'],
    ['=- SUM(A1:A2)', '=-SUM(A1:A2)'],
    ["=2 * - 'Q1 - Q2'!A1", "=2 * -'Q1 - Q2'!A1"],
    ['=SUM({1,- 2})', '=SUM({1,-2})'],
    ['=3 - - 2', '=3 - -2'],
    ['=A1 - B1', '=A1 - B1'],
    ['="(- " & A1', '="(- " & A1'],
    ['=- Table1[Change (- %)]', '=-Table1[Change (- %)]'],
    ["=SUM(Table1[[#All],[(- %)]:[a'] (- b]],- 2)", "=SUM(Table1[[#All],[(- %)]:[a'] (- b]],-2)"],
  ])('is a sign in %s', (formula, expected) => {
    expect(withoutSpaceAfterSign(formula)).toBe(expected)
  })
})

describe('definitionAsOperand', () => {
  it.each([
    'Data!$A$1:$B$2',
    "'Q1-Q2'!$A$1",
    'SUM(Data!$A$1-1,(2+3))',
    '{1,-2}',
    'Table1[[#All],[a-b]]',
    'Data!$1:$5',
  ])('leaves %s', (definition) => {
    expect(definitionAsOperand(definition)).toBe(definition)
    expect(definitionAsOperand(`=${definition}`)).toBe(definition)
  })

  it.each(['A1-A2', "'a''b'!A1*2", 'SUM(A1)/3', '"a"&"b"', 'A1>=5', '-5', '.5', '"a-b"', 'TRUE'])(
    'puts %s in parentheses',
    (definition) => {
      expect(definitionAsOperand(definition)).toBe(`(${definition})`)
      expect(definitionAsOperand(`=${definition}`)).toBe(`(${definition})`)
    },
  )
})
