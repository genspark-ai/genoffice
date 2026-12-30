import {
  ICommandService,
  IUndoRedoService,
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  RedoCommand,
  Univer,
  UndoCommand,
  UniverInstanceType,
  type IRange,
} from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { AddDataValidationMutation, UniverDataValidationPlugin } from '@univerjs/data-validation'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { InsertRangeMoveDownCommand, UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import {
  AddConditionalRuleMutation,
  ConditionalFormattingRuleModel,
  UniverSheetsConditionalFormattingPlugin,
  type IConditionFormattingRule,
} from '@univerjs/sheets-conditional-formatting'
import {
  SheetDataValidationModel,
  UniverSheetsDataValidationPlugin,
} from '@univerjs/sheets-data-validation'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { afterEach, describe, expect, it } from 'vitest'

import { columnIndex, columnLabel } from '@genoffice/xlsx-gateway/domain/cell-address'
import { escapeXmlText } from '@genoffice/xlsx-gateway/gateway/xlsx-defined-names'
import {
  applyStructuralOps,
  type StructuralOp,
} from '@genoffice/xlsx-gateway/gateway/xlsx-structure'

import { CF_MUTATIONS, DV_MUTATIONS } from '../src/renderer/app-constants'
import { lineChange, moveWholeFormula } from '../src/renderer/rule-formula-moves'
import { installRuleMoves, withLimitsInCells } from '../src/renderer/rule-moves'
import type { UniverRuntime } from '../src/renderer/univer-state'

let univer: Univer | null = null
afterEach(() => {
  univer?.dispose()
  univer = null
})

function area(text: string): IRange {
  const [from, to = from] = text.split(':')
  const cell = (a1 = ''): { row: number; column: number } => {
    const [, letters = 'A', digits = '1'] = /^([A-Z]+)([0-9]+)$/.exec(a1) ?? []
    return { row: Number(digits) - 1, column: columnIndex(letters) }
  }
  const [start, end] = [cell(from), cell(to)]
  return {
    startRow: start.row,
    startColumn: start.column,
    endRow: end.row,
    endColumn: end.column,
  }
}

const a1 = (ranges: IRange[]): string =>
  ranges
    .map(
      ({ startRow, startColumn, endRow, endColumn }) =>
        `${columnLabel(startColumn)}${startRow + 1}:${columnLabel(endColumn)}${endRow + 1}`,
    )
    .join(' ')

/** Two sheets, `Data` with the rules and `Other`. */
function workbook() {
  univer = new Univer({
    locale: LocaleType.EN_US,
    locales: { [LocaleType.EN_US]: {} },
    logLevel: LogLevel.ERROR,
  })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsFormulaPlugin)
  univer.registerPlugin(UniverDataValidationPlugin)
  univer.registerPlugin(UniverSheetsDataValidationPlugin)
  univer.registerPlugin(UniverSheetsConditionalFormattingPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['s1', 's2'],
    sheets: {
      s1: { id: 's1', name: 'Data', rowCount: 100, columnCount: 26 },
      s2: { id: 's2', name: 'Other', rowCount: 100, columnCount: 26 },
    },
  })
  const api = FUniver.newAPI(univer)
  const injector = (
    univer as unknown as { __getInjector(): { get<T>(token: unknown): T } }
  ).__getInjector()
  const commands = injector.get<ICommandService>(ICommandService)
  injector.get(IUndoRedoService)
  injector.get<IUniverInstanceService>(IUniverInstanceService).focusUnit('wb')
  installRuleMoves({ univer, univerAPI: api } as unknown as UniverRuntime)
  const formats = injector.get<ConditionalFormattingRuleModel>(ConditionalFormattingRuleModel)
  const validations = injector.get<SheetDataValidationModel>(SheetDataValidationModel)
  const sheet = api.getActiveWorkbook()!.getSheetBySheetId('s1')!
  // the sheets whose rules the app writes when it saves
  const written = new Set<string>()
  commands.onCommandExecuted(({ id, params }) => {
    if (!CF_MUTATIONS.has(id) && !DV_MUTATIONS.has(id)) return
    const { subUnitId, movedInFile } = params as { subUnitId: string; movedInFile?: boolean }
    if (!movedInFile) written.add(subUnitId)
  })
  let next = 0
  return {
    api,
    written,
    format(ranges: string, formula: string, subUnitId = 's1') {
      const rule = {
        cfId: `cf${next++}`,
        ranges: ranges.split(' ').map(area),
        stopIfTrue: false,
        rule: { type: 'highlightCell', subType: 'formula', value: formula, style: {} },
      }
      commands.syncExecuteCommand(AddConditionalRuleMutation.id, { unitId: 'wb', subUnitId, rule })
    },
    /** A colour scale from 8 to 14, which may be the values of cells in the file. */
    scale(ranges: string, limitsInCells: boolean) {
      const format = {
        cfId: `cf${next++}`,
        ranges: ranges.split(' ').map(area),
        stopIfTrue: false,
        rule: {
          type: 'colorScale',
          config: [
            { index: 0, color: '#ff0000', value: { type: 'num', value: 8 } },
            { index: 1, color: '#00ff00', value: { type: 'num', value: 14 } },
          ],
        },
      } as unknown as IConditionFormattingRule
      const rule = limitsInCells ? withLimitsInCells(format) : format
      commands.syncExecuteCommand(AddConditionalRuleMutation.id, {
        unitId: 'wb',
        subUnitId: 's1',
        rule,
      })
    },
    validation(ranges: string, type: string, formula1: string, subUnitId = 's1') {
      const rule = { uid: `dv${next++}`, type, formula1, ranges: ranges.split(' ').map(area) }
      commands.syncExecuteCommand(AddDataValidationMutation.id, { unitId: 'wb', subUnitId, rule })
    },
    sheet,
    insertRows: (row: number, count = 1) => sheet.insertRowsBefore(row - 1, count),
    insertColumns: (column: string, count = 1) =>
      sheet.insertColumnsBefore(columnIndex(column), count),
    deleteRows: (row: number, count = 1) => sheet.deleteRows(row - 1, count),
    deleteColumns: (column: string, count = 1) => sheet.deleteColumns(columnIndex(column), count),
    undo: () => commands.executeCommand(UndoCommand.id),
    redo: () => commands.executeCommand(RedoCommand.id),
    formats: (subUnitId = 's1') =>
      (formats.getSubunitRules('wb', subUnitId) ?? []).map(
        ({ ranges, rule }) => `${a1(ranges)} ${(rule as { value?: unknown }).value}`,
      ),
    validations: (subUnitId = 's1') =>
      validations.getRules('wb', subUnitId).map(({ ranges, formula1 }) => {
        return `${a1(ranges)} ${formula1}`
      }),
  }
}

describe('conditional formats when rows or columns are inserted or removed', () => {
  it('colours a new row in a table by its own value', async () => {
    const book = workbook()
    book.format('A2:C20', '=$B2>5')
    await book.insertRows(5)
    expect(book.formats()).toEqual(['A2:C21 =$B2>5'])
    await book.undo()
    expect(book.formats()).toEqual(['A2:C20 =$B2>5'])
    await book.redo()
    expect(book.formats()).toEqual(['A2:C21 =$B2>5'])
  })

  it.each([
    [2, ['A2:C21 =$B2>5']],
    [1, ['A3:C21 =$B3>5']],
    [30, ['A2:C20 =$B2>5']],
  ])('keeps the formula and the range together for an insert at row %i', async (row, expected) => {
    const book = workbook()
    book.format('A2:C20', '=$B2>5')
    await book.insertRows(row)
    expect(book.formats()).toEqual(expected)
  })

  it('compares each row with the one above it, also around a change', async () => {
    const book = workbook()
    book.format('A3:A20', '=A3<>A2')
    await book.insertRows(10, 2)
    expect(book.formats()).toEqual(['A3:A22 =A3<>A2'])
    await book.deleteRows(6)
    expect(book.formats()).toEqual(['A3:A21 =A3<>A2'])
  })

  it('moves a fixed cell and a fixed range', async () => {
    const book = workbook()
    book.format('A2:C20', '=$B2>MAX($E$10,AVERAGE($B$2:$B$20))')
    book.format('A1:C9', '=A1=Data!$E$10', 's2')
    await book.insertRows(5)
    expect(book.formats()).toEqual(['A2:C21 =$B2>MAX($E$11,AVERAGE($B$2:$B$21))'])
    expect(book.formats('s2')).toEqual(['A1:C9 =A1=Data!$E$11'])
    await book.deleteRows(11)
    expect(book.formats()).toEqual(['A2:C20 =$B2>MAX(#REF!,AVERAGE($B$2:$B$20))'])
    expect(book.formats('s2')).toEqual(['A1:C9 =A1=#REF!'])
  })

  it('keeps a rule for a whole column on the sheet', async () => {
    const book = workbook()
    book.format('A2:C1048576', '=$B2>5')
    book.format('A1:A1048576', '=A1<>A1048576')
    await book.insertRows(1)
    expect(book.formats()).toEqual(['A1:A1048576 =A1<>A1048576', 'A3:C1048576 =$B3>5'])
  })

  it('writes a rule for a whole column again even if it stays the same', async () => {
    const book = workbook()
    book.format('A1:A1048576', '=A1<>A1048576')
    book.written.clear()
    await book.insertRows(5)
    expect(book.formats()).toEqual(['A1:A1048576 =A1<>A1048576'])
    expect(book.written).toEqual(new Set(['s1']))
  })

  it('leaves a rule to the save that moves it in the same way', async () => {
    const book = workbook()
    book.format('A2:C20', '=$B2>$H$1')
    book.written.clear()
    await book.insertRows(5)
    await book.insertColumns('F')
    await book.deleteRows(9)
    expect(book.formats()).toEqual(['A2:C20 =$B2>$I$1'])
    expect(book.written).toEqual(new Set())
    // the first cell is gone, and the save would refuse to move the formula
    await book.deleteRows(2)
    expect(book.formats()).toEqual(['A2:C19 =$B2>$I$1'])
    expect(book.written).toEqual(new Set(['s1']))
  })

  it.each([
    // The first cells would refer to a row above the sheet: only the window leaves them out.
    ['A3:A20', 'A1<0', 'A3:A19 =A1<0', 'A2:A19 =A1<0', 'rows', 2, 1],
    // The first cell goes: the save keeps what most of the others compare with, three rows up.
    ['B4:B15', 'E1>5', 'B4:B13 =E1>5', 'B3:B13 =E1048576>5', 'rows', 3, 2],
    ['A5:A30', '$B1="x"', 'A5:A28 =$B1="x"', 'A3:A28 =$B1="x"', 'rows', 2, 2],
    ['C2:T9', 'A2<0', 'C2:S9 =A2<0', 'B2:S9 =A2<0', 'columns', 2, 1],
    ['A9:A20 C3:C20', 'A1<0', 'A8:A19 C3:C19 =A1<0', 'A8:A19 C2:C19 =A1<0', 'rows', 2, 1],
    // The save counts from M1, and column N is only between the cells of M and theirs.
    ['H9:K20 M1:M9', 'O1<P1', 'H9:K20 M1:M9 =O1<P1', 'H9:K20 M1:M9 =N1<O1', 'columns', 14, 1],
    // the same in both
    ['A5:A30', '$B5="x"', 'A3:A28 =$B3="x"', 'A3:A28 =$B3="x"', 'rows', 2, 2],
    ['A3:A20', 'A2<$C$9', 'A2:A19 =A1<$C$8', 'A2:A19 =A1<$C$8', 'rows', 1, 1],
    ['C2:T9 V2:V9', 'B2<$X$1', 'C2:T9 =B2<$W$1', 'C2:T9 =B2<$W$1', 'columns', 22, 1],
  ])(
    'leaves %s =%s to the save only if the file gets the same: %s, %s',
    async (ranges, formula, inWindow, inFile, kind, first, count) => {
      const book = workbook()
      book.format(ranges, `=${formula}`)
      book.written.clear()
      if (kind === 'rows') await book.deleteRows(first, count)
      else await book.deleteColumns(columnLabel(first - 1), count)
      expect(book.formats()).toEqual([inWindow])

      const op = { kind: kind === 'rows' ? 'remove-rows' : 'remove-cols', index: first - 1, count }
      const rule = `<cfRule type="expression"><formula>${escapeXmlText(formula)}</formula></cfRule>`
      const saved = applyStructuralOps(
        `<worksheet><sheetData/><conditionalFormatting sqref="${ranges}">${rule}</conditionalFormatting></worksheet>`,
        [op as StructuralOp],
        'Data',
      )
      const [, sqref, text] = /sqref="(.+?)".*<formula>(.+)<\/formula>/.exec(saved) ?? []
      expect(`${sqref} =${text}`).toBe(escapeXmlText(inFile))
      expect(book.written.has('s1')).toBe(inFile !== inWindow)
    },
  )

  it.each([
    ['numbers', false, []],
    ['cells in the file, where the save would leave them behind', true, ['s1']],
  ])('writes a colour scale again if its limits are %s: %s', async (_what, inCells, written) => {
    const book = workbook()
    book.scale('C2:C20', inCells)
    book.written.clear()
    await book.insertRows(5)
    await book.insertRows(9)
    expect(book.formats()[0]).toContain('C2:C22')
    expect(book.written).toEqual(new Set(written))
  })

  it('has nothing to write after an insert that was undone', async () => {
    const book = workbook()
    book.format('A2:C20', '=$B2>5')
    book.written.clear()
    await book.insertRows(5)
    await book.undo()
    expect(book.formats()).toEqual(['A2:C20 =$B2>5'])
    expect(book.written).toEqual(new Set())
  })

  it('writes the rules after a deletion that was undone, which can be in the file already', async () => {
    const book = workbook()
    book.format('A1:A9', '=A1>MAX(Data!A$2:A$10)', 's2')
    book.written.clear()
    await book.deleteRows(2)
    expect(book.formats('s2')).toEqual(['A1:A9 =A1>MAX(Data!A$2:A$9)'])
    expect(book.written).toEqual(new Set())
    await book.undo()
    expect(book.formats('s2')).toEqual(['A1:A9 =A1>MAX(Data!A$2:A$10)'])
    expect(book.written).toEqual(new Set(['s2']))
  })

  it('moves with columns', async () => {
    const book = workbook()
    book.format('A2:C20', '=$B2>5')
    book.format('D2:F20', '=D2<>C2')
    await book.insertColumns('B')
    expect(book.formats()).toEqual(['E2:G20 =E2<>D2', 'A2:D20 =$C2>5'])
  })

  it.each([
    // the column of the reference moves, the rule doesn't, and the other way round
    ['A2:A20', '=D2>5', 'A2:A20 =E2>5'],
    ['D2:D20', '=a2>5', 'E2:E20 =A2>5'],
    ['A2:A20', '=SUM(B2:D2)>5', 'A2:A20 =SUM(B2:E2)>5'],
    // both move
    ['D2:D20', '=F2>5', 'E2:E20 =G2>5'],
    ['A1:B1048576', '=A1<>D1', 'A1:B1048576 =A1<>E1'],
  ])('follows a relative reference to another column: %s %s', async (ranges, formula, moved) => {
    const book = workbook()
    book.format(ranges, formula)
    await book.insertColumns('C')
    expect(book.formats()).toEqual([moved])
    await book.deleteColumns('C')
    expect(book.formats()).toEqual([`${ranges} ${formula.toUpperCase()}`])
  })

  it('goes on comparing the same cells of two sheets', async () => {
    const book = workbook()
    const compare = 'A1:C20 =A1<>Other!A1'
    book.format('A1:C20', '=A1<>Other!A1')
    // the new row belongs to the piece above it
    await book.insertRows(5)
    expect(book.formats()).toEqual(['A1:C5 =A1<>Other!A1', 'A6:C21 =A6<>Other!A5'])
    await book.deleteRows(5)
    expect(book.formats()).toEqual(['A1:C4 =A1<>Other!A1', 'A5:C20 =A5<>Other!A5'])
    await book.undo()
    await book.undo()
    expect(book.formats()).toEqual([compare])
    // there is nothing above row 1 to compare it with
    await book.insertRows(1)
    expect(book.formats()).toEqual(['A2:C21 =A2<>Other!A1'])
    await book.undo()
    // and the same if the rows are inserted on the other sheet
    const other = book.api.getActiveWorkbook()!.getSheetBySheetId('s2')!
    await other.insertRowsBefore(4, 1)
    expect(book.formats()).toEqual(['A1:C4 =A1<>Other!A1', 'A5:C20 =A5<>Other!A6'])
    await book.undo()
    expect(book.formats()).toEqual([compare])
  })

  it('goes on comparing the same cells of two tables', async () => {
    const book = workbook()
    book.format('A2:C10', '=A2<>A22')
    await book.insertRows(25)
    expect(book.formats()).toEqual(['A2:C4 =A2<>A22', 'A5:C10 =A5<>A26'])
    await book.insertRows(15)
    expect(book.formats()).toEqual(['A2:C4 =A2<>A23', 'A5:C10 =A5<>A27'])
  })

  it('has no reference left if the column of all its cells is deleted', async () => {
    const book = workbook()
    book.format('A2:A20', '=D2>5')
    book.format('A2:B20', '=E2>5')
    await book.deleteColumns('D')
    expect(book.formats()).toEqual(['A2:B20 =D2>5', 'A2:A20 =#REF!>5'])
  })

  it('stays with its rows if the first ones are deleted together with rows above', async () => {
    const book = workbook()
    book.format('A5:C20', '=$B5>5')
    await book.deleteRows(3, 4)
    expect(book.formats()).toEqual(['A3:C16 =$B3>5'])
  })

  it('counts from the top left range', async () => {
    const book = workbook()
    book.format('A10:A20 A2:A5', '=$B2>5')
    await book.insertRows(7)
    expect(book.formats()).toEqual(['A11:A21 A2:A5 =$B2>5'])
  })

  it('changes the rules of the sheet that loses rows, not of the active one', async () => {
    const book = workbook()
    book.format('A2:C20', '=$B2>$E$10')
    book.format('A2:C20', '=$B2>$E$10', 's2')
    await book.api.getActiveWorkbook()!.getSheetBySheetId('s2')!.deleteRows(4, 1)
    expect(book.formats()).toEqual(['A2:C20 =$B2>$E$10'])
    expect(book.formats('s2')).toEqual(['A2:C19 =$B2>$E$9'])
  })

  it('starts below the cells that lose their reference at the top of the sheet', async () => {
    const book = workbook()
    book.format('A2:B20', '=A2<>A1')
    await book.deleteRows(1)
    expect(book.formats()).toEqual(['A2:B19 =A2<>A1'])
  })

  it('drops a rule with its last cell, and undo brings it back', async () => {
    const book = workbook()
    book.format('A5:C6', '=$B5>5')
    book.format('A2:C20', '=$B2>5')
    await book.deleteRows(5, 2)
    expect(book.formats()).toEqual(['A2:C18 =$B2>5'])
    await book.undo()
    expect(book.formats()).toEqual(['A2:C20 =$B2>5', 'A5:C6 =$B5>5'])
  })
})

describe('data validation when rows or columns are inserted or removed', () => {
  it('keeps all entries of a dropdown list', async () => {
    const book = workbook()
    book.validation('C2:C20', 'list', '=$A$2:$A$10')
    book.validation('C2:C20', 'list', '=Data!$A$2:$A$10', 's2')
    book.validation('D2:D20', 'list', 'Yes,No')
    await book.insertRows(5)
    expect(book.validations()).toEqual(['C2:C21 =$A$2:$A$11', 'D2:D21 Yes,No'])
    expect(book.validations('s2')).toEqual(['C2:C20 =Data!$A$2:$A$11'])
    await book.undo()
    expect(book.validations()).toEqual(['C2:C20 =$A$2:$A$10', 'D2:D20 Yes,No'])
    expect(book.validations('s2')).toEqual(['C2:C20 =Data!$A$2:$A$10'])
  })

  it('leaves a list to the save if only its entries move', async () => {
    const book = workbook()
    book.validation('C2:C20', 'list', '=$H$2:$H$10')
    // the cells of both rules overlap: neither may take them from the other
    book.validation('C15:C30', 'list', '=$J$2:$J$10')
    book.written.clear()
    await book.insertColumns('F')
    expect(book.validations()).toEqual(['C2:C20 =$I$2:$I$10', 'C15:C30 =$K$2:$K$10'])
    expect(book.written).toEqual(new Set())
    await book.undo()
    expect(book.validations()).toEqual(['C2:C20 =$H$2:$H$10', 'C15:C30 =$J$2:$J$10'])
    expect(book.written).toEqual(new Set())
    // the source has another sheet's name, which the app writes in its own way
    book.validation('E2:E20', 'list', '=Data!$H$2:$H$10')
    book.written.clear()
    await book.insertColumns('F')
    expect(book.validations()[2]).toBe('E2:E20 =Data!$I$2:$I$10')
    expect(book.written).toEqual(new Set(['s1']))
  })

  it('writes a list of another sheet again, but no conditional format', async () => {
    const book = workbook()
    book.format('A1:C9', '=A1=Data!$E$10', 's2')
    book.written.clear()
    await book.insertRows(5)
    await book.undo()
    await book.redo()
    expect(book.formats('s2')).toEqual(['A1:C9 =A1=Data!$E$11'])
    expect(book.written).toEqual(new Set())
    book.validation('C2:C20', 'list', '=Data!$A$2:$A$10', 's2')
    book.written.clear()
    await book.insertRows(5)
    expect(book.validations('s2')).toEqual(['C2:C20 =Data!$A$2:$A$11'])
    expect(book.written).toEqual(new Set(['s2']))
  })

  it('moves a formula without "=" as it comes from a file, and no text or time', async () => {
    const book = workbook()
    book.validation('C2:C20', 'whole', '$E$12')
    book.validation('D2:D20', 'time', '10:30')
    book.validation('E2:E20', 'list', 'A12,A13')
    await book.insertRows(5)
    expect(book.validations()).toEqual(['C2:C21 $E$13', 'D2:D21 10:30', 'E2:E21 A12,A13'])
  })

  it('checks each row by its own cells', async () => {
    const book = workbook()
    book.validation('C2:C20', 'custom', '=$B2>5')
    await book.insertRows(5)
    expect(book.validations()).toEqual(['C2:C21 =$B2>5'])
    await book.deleteRows(2, 20)
    expect(book.validations()).toEqual([])
    await book.undo()
    expect(book.validations()).toEqual(['C2:C21 =$B2>5'])
  })

  it('leaves other changes to Univer', async () => {
    const book = workbook()
    book.validation('A2:C20', 'custom', '=$B2>5')
    await book.api.executeCommand(InsertRangeMoveDownCommand.id, { range: area('B5') })
    // one piece for each formula, as without rule-moves.ts
    expect(book.validations()).toHaveLength(2)
  })
})

describe('moveWholeFormula', () => {
  const removed = lineChange('row', false, [
    { start: 9, end: 10 },
    { start: 4, end: 4 },
  ])
  it.each([
    ['=$B$20', '=$B$17'],
    ['=$B$10:$B$12', '=$B$9:$B$9'],
    ['=$B$10:$B$11', '=#REF!'],
    ['=B$5:B$9', '=B$5:B$8'],
    ['=$5:$20', '=$5:$17'],
    ['=$B:$C', '=$B:$C'],
    ['=Other!$B$20&"$B$20"', '=Other!$B$20&"$B$20"'],
    ["=COUNTIF('Data'!$B$20:$B20,B20)", "=COUNTIF('Data'!$B$17:$B17,B17)"],
  ])('%s becomes %s when rows 5, 10 and 11 are removed', (formula, moved) => {
    const onData = (qualifier: string | undefined): boolean => qualifier !== 'Other'
    expect(moveWholeFormula(formula, removed, onData)).toBe(moved)
  })
})
