import { BooleanNumber, LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

// What the ribbon and Format Cells rely on to take one line off a cell that has both.
describe('one font line taken off leaves the other', () => {
  let univer: Univer
  let api: FUniver

  beforeAll(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverSheetsPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s'],
      sheets: { s: { id: 's', name: 'S', rowCount: 10, columnCount: 5, cellData: {} } },
    })
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
  })

  afterAll(() => univer.dispose())

  const clear = (type: 'ul' | 'st', row: number) => {
    const workbook = api.getActiveWorkbook()!
    const sheet = workbook.getActiveSheet()
    api.syncExecuteCommand('sheet.command.set-style', {
      unitId: workbook.getId(),
      subUnitId: sheet.getSheetId(),
      range: sheet.getRange(row, 0).getRange(),
      style: { type, value: null },
    })
  }
  const both = (row: number) => {
    const cell = api.getActiveWorkbook()!.getActiveSheet().getRange(row, 0)
    cell.setValue('text')
    cell.setFontWeight('bold')
    cell.setFontLine('underline')
    cell.setFontLine('line-through')
    return cell
  }
  const lines = (row: number) => {
    const style = api.getActiveWorkbook()!.getActiveSheet().getRange(row, 0).getCellStyleData()
    return {
      underline: style?.ul?.s === BooleanNumber.TRUE,
      strike: style?.st?.s === BooleanNumber.TRUE,
      bold: style?.bl === BooleanNumber.TRUE,
    }
  }

  it('underline off keeps the strikethrough', () => {
    both(0)
    expect(lines(0)).toEqual({ underline: true, strike: true, bold: true })
    clear('ul', 0)
    expect(lines(0)).toEqual({ underline: false, strike: true, bold: true })
  })

  it('strikethrough off keeps the underline', () => {
    both(1)
    clear('st', 1)
    expect(lines(1)).toEqual({ underline: true, strike: false, bold: true })
  })

  it('the facade takes both off, which is why it is not used for one', () => {
    both(2).setFontLine(null)
    expect(lines(2)).toEqual({ underline: false, strike: false, bold: true })
  })
})
