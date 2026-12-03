/**
 * genoffice#2883: text numbers coerce by the session's separators, like Excel. The
 * reporter's workbook stores "15,68"-shaped text cells (pt-BR data), and
 * "=C6/5" refuses to compute — the en-US engine semantics leave the comma
 * shape at #VALUE! (the value the engine produces today, pinned below), and
 * the pt-language coercion turns it into 15.68. The harness computes the same
 * formulas on two sessions.
 */
import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { StringValueObject, UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import {
  installFormulaLocaleCoercion,
  localeUsesCommaDecimal,
  parseCommaDecimal,
} from '../src/renderer/formula-locale-coercion'

interface Session {
  read(cell: string): unknown
  dispose(): void
}

const settle = () => new Promise((resolve) => setTimeout(resolve, 1500))

// one engine per process: the session language is process-wide, so the two
// harness sessions share one live getter and the en unit computes before the
// pt switch (nothing recomputes its cells afterwards, the #VALUE! pins hold)
let sessionLang: 'en' | 'pt' = 'en'

async function session(lang: 'en' | 'pt'): Promise<Session> {
  sessionLang = lang
  const univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['s1'],
    sheets: { s1: { id: 's1', name: 'S1', rowCount: 20, columnCount: 8, cellData: {} } },
  })
  await settle()
  const api = FUniver.newAPI(univer)
  const sheet = api.getActiveWorkbook()!.getActiveSheet()
  // the reporter's data: measurements as comma-decimal TEXT cells
  sheet.getRange('C6').setValue('15,68')
  sheet.getRange('B3').setValue('5,47')
  sheet.getRange('A1').setValue('1.234,56')
  sheet.getRange('A2').setValue('15.68') // dot shape: the engine's own path, both sessions
  sheet.getRange('F6').setFormula('=C6/5')
  sheet.getRange('B4').setFormula('=B3*2')
  sheet.getRange('A3').setFormula('=A1*2')
  sheet.getRange('A4').setFormula('=A2/2')
  await settle()
  const read = (cell: string): unknown => sheet.getRange(cell).getCellData()?.v
  return {
    read,
    dispose: () => univer.dispose(),
  }
}

describe('text numbers coerce by the session separators (genoffice#2883)', () => {
  let en: Session
  let pt: Session
  let coercion: { dispose(): void }

  beforeAll(async () => {
    coercion = installFormulaLocaleCoercion(() => sessionLang)
    en = await session('en')
    pt = await session('pt')
  }, 45_000)

  afterAll(() => {
    en.dispose()
    pt.dispose()
    coercion.dispose()
  })

  it('a comma-decimal session computes; the en session keeps the engine shape', () => {
    // pt: "15,68" is 15.68 → 3.136; en engine: not a number → #VALUE!,
    // the shape the reporter saw
    expect(pt.read('F6')).toBeCloseTo(3.136, 6)
    expect(en.read('F6')).toBe('#VALUE!')
    expect(pt.read('B4')).toBeCloseTo(10.94, 6)
    // the dot shape stays the engine's own value in both sessions
    expect(pt.read('A4')).toBeCloseTo(7.84, 6)
    expect(en.read('A4')).toBeCloseTo(7.84, 6)
    // the pt wholesale shape "1.234,56" is 1234.56 in pt; the en engine
    // refuses it and *2 over #VALUE! stays #VALUE!
    expect(pt.read('A3')).toBeCloseTo(2469.12, 6)
    expect(en.read('A3')).toBe('#VALUE!')
  })

  it('the helper round-trips the strict shapes', () => {
    expect(localeUsesCommaDecimal('pt')).toBe(true)
    expect(localeUsesCommaDecimal('en')).toBe(false)
    expect(parseCommaDecimal('15,68')).toBe(15.68)
    expect(parseCommaDecimal('1.234,56')).toBe(1234.56)
    expect(parseCommaDecimal('5,47')).toBe(5.47)
  })

  it('a bare comma fraction reads as a decimal in a comma session, Excel-style', () => {
    // "1,234" is ambiguous in print but not in a session: Excel's pt-BR
    // engine reads the comma as the decimal separator, so the wrap does too
    expect(parseCommaDecimal('1,234')).toBe(1.234)
    expect(parseCommaDecimal('12,345')).toBe(12.345)
  })
})

describe('the wrap arms for every session and lets go once (#2904 review)', () => {
  it('a session that starts in a dot-decimal language picks up a later switch', async () => {
    let lang: 'en' | 'pt' = 'en'
    const univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'S1', rowCount: 20, columnCount: 8, cellData: {} } },
    })
    const coercion = installFormulaLocaleCoercion(() => lang)
    await settle()
    const sheet = FUniver.newAPI(univer).getActiveWorkbook()!.getActiveSheet()
    sheet.getRange('C6').setValue('15,68')
    sheet.getRange('F6').setFormula('=C6/5')
    await settle()
    // armed in an en session: the engine's own #VALUE!, unchanged
    expect(sheet.getRange('F6').getCellData()?.v).toBe('#VALUE!')
    // the switch lands on the next compute, no reinstall
    lang = 'pt'
    sheet.getRange('F6').setFormula('=C6/5')
    await settle()
    expect(sheet.getRange('F6').getCellData()?.v).toBeCloseTo(3.136, 6)
    coercion.dispose()
    univer.dispose()
  }, 45_000)

  it('a signed comma decimal coerces like the unsigned one', () => {
    const handle = installFormulaLocaleCoercion(() => 'pt')
    const read = (raw: string) =>
      (
        StringValueObject.create(raw).convertToNumberObjectValue() as { getValue(): unknown }
      ).getValue()
    expect(read('-15,68')).toBe(-15.68)
    expect(read('+1.234,5')).toBe(1234.5)
    handle.dispose()
  })

  it('two installs share one wrap; disposing in any order restores the engine once', async () => {
    const proto = StringValueObject.prototype as { convertToNumberObjectValue(): unknown }
    const before = proto.convertToNumberObjectValue
    const first = installFormulaLocaleCoercion(() => 'pt')
    const wrapped = proto.convertToNumberObjectValue
    const second = installFormulaLocaleCoercion(() => 'pt')
    expect(proto.convertToNumberObjectValue).toBe(wrapped)
    first.dispose()
    // the survivor keeps the wrap
    expect(proto.convertToNumberObjectValue).toBe(wrapped)
    second.dispose()
    expect(proto.convertToNumberObjectValue).toBe(before)
    // a late double-dispose is inert
    second.dispose()
    expect(proto.convertToNumberObjectValue).toBe(before)
  })
})
