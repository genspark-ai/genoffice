/**
 * `A1#` reads the whole range the formula in A1 spills into, and follows its size.
 */
import { afterEach, describe, expect, it } from 'vitest'

import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'

import { installFailedFormulaFix } from '../src/renderer/failed-formula'
import { installSpillReferenceFix } from '../src/renderer/formula-spill-ref'
import type { UniverRuntime } from '../src/renderer/univer-state'

const settle = (ms = 500) => new Promise((resolve) => setTimeout(resolve, ms))

/** H1 = 3 on both sheets is the length of the lists in the tests. */
async function session() {
  const univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  const runtime = { univer } as unknown as UniverRuntime
  // The app's order: this one replaces the parser first.
  const failed = installFailedFormulaFix(runtime)
  const fix = installSpillReferenceFix(runtime)
  const cellData = { 0: { 7: { v: 3 } } }
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['s1', 's2'],
    sheets: {
      s1: { id: 's1', name: 'Sheet1', rowCount: 30, columnCount: 12, cellData },
      s2: { id: 's2', name: 'My list', rowCount: 30, columnCount: 12, cellData },
    },
  } as never)
  await settle()
  const book = FUniver.newAPI(univer).getActiveWorkbook()!
  const sheet = book.getSheetByName('Sheet1')!
  return {
    sheet,
    other: book.getSheetByName('My list')!,
    async enter(address: string, entry: string | number, on = sheet) {
      if (typeof entry === 'string') on.getRange(address).setFormula(entry)
      else on.getRange(address).setValue(entry)
      await settle()
    },
    read: (...addresses: string[]) =>
      addresses.map((address) => sheet.getRange(address).getCellData()?.v),
    dispose() {
      fix.dispose()
      failed.dispose()
      univer.dispose()
    },
  }
}

describe('a spill reference', () => {
  let book: Awaited<ReturnType<typeof session>>
  afterEach(() => book.dispose())

  it('reads the whole spill and follows its size', async () => {
    book = await session()
    await book.enter('A1', '=SEQUENCE(H1)')
    await book.enter('B1', '=SUM(A1#)')
    await book.enter('C1', '=A1#')
    await book.enter('D1', '=-A1#')
    await book.enter('E1', '=Sheet1!$A$1#*2')
    expect(book.read('B1', 'C1', 'C3', 'D3', 'E3')).toEqual([6, 1, 3, -3, 6])
    await book.enter('H1', 4)
    expect(book.read('B1', 'C4', 'D4', 'E4')).toEqual([10, 4, -4, 8])
    await book.enter('H1', 2)
    expect(book.read('B1', 'C2', 'C3', 'E3')).toEqual([3, 2, undefined, undefined])
    // a result of one cell
    await book.enter('H1', 1)
    expect(book.read('B1', 'C1', 'C2')).toEqual([1, 1, undefined])
    await book.enter('H1', 3)
    expect(book.read('B1', 'C3')).toEqual([6, 3])
  }, 30_000)

  it('reads a spill on another sheet', async () => {
    book = await session()
    await book.enter('A1', '=SEQUENCE(H1)', book.other)
    await book.enter('B1', "=SUM('My list'!A1#)")
    await book.enter('C1', "='My list'!A1#")
    expect(book.read('B1', 'C1', 'C3')).toEqual([6, 1, 3])
    await book.enter('H1', 4, book.other)
    expect(book.read('B1', 'C4')).toEqual([10, 4])
  }, 30_000)

  it('is #REF! where nothing spills, until something does', async () => {
    book = await session()
    await book.enter('B1', '=SUM(A1#)')
    await book.enter('C1', '=A1#')
    await book.enter('D1', '=SUM(H1#)')
    await book.enter('E1', '=SUM(H:H#)')
    expect(book.read('B1', 'C1', 'D1', 'E1')).toEqual(['#REF!', '#REF!', '#REF!', '#REF!'])
    await book.enter('A1', '=SEQUENCE(H1)')
    expect(book.read('B1', 'C3')).toEqual([6, 3])
    // a value typed over the anchor ends the spill
    await book.enter('A1', 7)
    expect(book.read('B1', 'C1')).toEqual(['#REF!', '#REF!'])
  }, 30_000)

  it('never adds up a blocked spill', async () => {
    book = await session()
    await book.enter('A1', '=SEQUENCE(H1)')
    await book.enter('B1', '=SUM(A1#)')
    await book.enter('A2', 50)
    expect(book.read('A1')).toEqual(['#SPILL!'])
    expect(book.read('B1')).toEqual(['#SPILL!'])
  }, 30_000)

  it('keeps its anchor when it is filled or a row is inserted', async () => {
    book = await session()
    await book.enter('A1', '=SEQUENCE(H1)')
    await book.enter('B1', '=SUM($A$1#)')
    await book.enter('D1', '=SEQUENCE(H1)')
    await book.enter('D5', '=SEQUENCE(H1,1,11)')
    await book.enter('E1', '=SUM(D1#)')
    await book.sheet.getRange('B1').autoFill(book.sheet.getRange('B1:B3'))
    await book.sheet.getRange('E1').autoFill(book.sheet.getRange('E1:E5'))
    await settle()
    expect(book.read('B1', 'B3', 'E1', 'E5')).toEqual([6, 6, 6, 36])
    book.sheet.insertRowsBefore(0, 1)
    await settle()
    expect(book.sheet.getRange('B2').getFormula()).toBe('=SUM($A$2#)')
    expect(book.read('B2', 'E2')).toEqual([6, 6])
    await book.enter('H2', 4)
    expect(book.read('B2', 'E2')).toEqual([10, 10])
  }, 30_000)
})
