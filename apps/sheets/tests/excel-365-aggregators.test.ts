/**
 * GROUPBY / PIVOTBY: the executors, and the lexer rewrite that lets a bare
 * function name (GROUPBY's third argument, the shape Excel writes) travel
 * into the calculation as a string. The data set follows Excel's own
 * documentation examples. One shared workbook: the engine's settle timers
 * outlive an early dispose, so the cases run in sequence on one instance.
 */
import {
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  Univer,
  UniverInstanceType,
} from '@univerjs/core'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { describe, expect, it } from 'vitest'

import { installExcel365Aggregators } from '../src/renderer/excel-365-aggregators'
import { installExcel365Functions } from '../src/renderer/excel-365-functions'
import type { UniverRuntime } from '../src/renderer/univer-state'

const settle = () => new Promise((resolve) => setTimeout(resolve, 1200))

describe('GROUPBY and PIVOTBY', () => {
  it('groups, pivots, totals, sorts and filters — and the bare function name travels', async () => {
    const univer = new Univer({ logLevel: LogLevel.ERROR, locale: LocaleType.EN_US, locales: {} })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    const injector = univer.__getInjector()
    const runtime = { univer, univerAPI: null as never } as unknown as UniverRuntime
    installExcel365Functions(runtime) // PERCENTOF
    installExcel365Aggregators(runtime)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb1',
      sheetOrder: ['s1'],
      name: 'wb',
      styles: {},
      sheets: {
        s1: {
          id: 's1',
          name: 'S1',
          rowCount: 40,
          columnCount: 8,
          // Excel's documentation table: Product | Category | Sales
          cellData: {
            0: {
              0: { v: 'Product', t: 1 },
              1: { v: 'Category', t: 1 },
              2: { v: 'Sales', t: 1 },
            },
            1: { 0: { v: 'Apple', t: 1 }, 1: { v: 'Fruit', t: 1 }, 2: { v: 10 } },
            2: { 0: { v: 'Banana', t: 1 }, 1: { v: 'Fruit', t: 1 }, 2: { v: 20 } },
            3: { 0: { v: 'Carrot', t: 1 }, 1: { v: 'Veg', t: 1 }, 2: { v: 30 } },
            4: { 0: { v: 'Durian', t: 1 }, 1: { v: 'Veg', t: 1 }, 2: { v: 5 } },
            5: { 0: { v: 'Ambrosia', t: 1 }, 1: { v: 'Fruit', t: 1 }, 2: { v: 7 } },
          },
        },
      },
    } as never)
    const commandService = injector.get(ICommandService)
    let cursor = 10
    const rawAt = (at: number) => {
      const workbook = injector.get(IUniverInstanceService).getUnit('wb1') as unknown as {
        getSheetBySheetId(id: string): {
          getCellRaw(row: number, column: number): { v?: unknown } | undefined
        }
      }
      return workbook.getSheetBySheetId('s1').getCellRaw(at, 0)?.v
    }
    /** set one formula below the data, settle, return the raw value */
    const calc = async (formula: string) => {
      const at = cursor++
      await commandService.executeCommand('sheet.command.set-range-values', {
        unitId: 'wb1',
        subUnitId: 's1',
        range: { startRow: at, endRow: at + 1, startColumn: 0, endColumn: 1 },
        // the value keys are absolute row numbers, not range offsets
        value: { [at]: { 0: { f: formula } } },
      })
      await settle()
      return rawAt(at)
    }

    /** the whole results of several formulas, cells joined by |, in one settle */
    const spill = async (formulas: string[]) => {
      const start = cursor
      const value = formulas.map((f, i) => [start + i, { 0: { f: `=TEXTJOIN("|",FALSE,${f})` } }])
      cursor += formulas.length
      await commandService.executeCommand('sheet.command.set-range-values', {
        unitId: 'wb1',
        subUnitId: 's1',
        range: { startRow: start, endRow: cursor, startColumn: 0, endColumn: 1 },
        value: Object.fromEntries(value),
      })
      await settle()
      return formulas.map((_, i) => rawAt(start + i))
    }

    // the bare SUM in the function position is the shape Excel writes; the
    // lexer rewrite carries it into the executor as a string. Automatic
    // headers (values open with text over a number) plus the grand total
    // Excel shows by default: 30 + 30 + 60
    expect(await calc('=SUM(GROUPBY(B1:B4,C1:C4,SUM))')).toBe(120)
    // auto headers shown: the detected header row, then the groups
    expect(await calc('=INDEX(GROUPBY(B1:B4,C1:C4,SUM),1,1)')).toBe('Category')
    expect(await calc('=INDEX(GROUPBY(B1:B4,C1:C4,SUM),2,1)')).toBe('Fruit')
    // numeric values argue no headers, groups sort ascending
    // by the row field, and the grand total is there without asking
    expect(await calc('=INDEX(GROUPBY(B2:B4,C2:C4,SUM),1,1)')).toBe('Fruit')
    expect(await calc('=INDEX(GROUPBY(B2:B4,C2:C4,SUM),1,2)')).toBe(30)
    expect(await calc('=INDEX(GROUPBY(B2:B4,C2:C4,SUM),2,1)')).toBe('Veg')
    expect(await calc('=INDEX(GROUPBY(B2:B4,C2:C4,SUM),2,2)')).toBe(30)
    expect(await calc('=INDEX(GROUPBY(B2:B4,C2:C4,SUM),3,1)')).toBe('Total')
    expect(await calc('=INDEX(GROUPBY(B2:B4,C2:C4,SUM),3,2)')).toBe(60)
    // the default sort: source order starts at Apple, ascending starts at
    // Ambrosia
    expect(await calc('=INDEX(GROUPBY(A2:A6,C2:C6,SUM),1,1)')).toBe('Ambrosia')
    // field_headers 1: headers exist but stay hidden
    expect(await calc('=INDEX(GROUPBY(B1:B4,C1:C4,SUM,1),1,1)')).toBe('Fruit')
    expect(await calc('=SUM(GROUPBY(B1:B4,C1:C4,SUM,1))')).toBe(120)
    // field_headers 2: no headers in the data, positional labels generated
    expect(await calc('=INDEX(GROUPBY(B2:B4,C2:C4,SUM,2),1,1)')).toBe('Field 1')
    expect(await calc('=INDEX(GROUPBY(B2:B4,C2:C4,SUM,2),1,2)')).toBe('Value 1')
    expect(await calc('=INDEX(GROUPBY(B2:B4,C2:C4,SUM,2),2,1)')).toBe('Fruit')
    // field_headers 3: headers exist and show
    expect(await calc('=INDEX(GROUPBY(B1:B4,C1:C4,SUM,3),1,1)')).toBe('Category')
    expect(await calc('=SUM(GROUPBY(B1:B4,C1:C4,SUM,3))')).toBe(120)
    // total_depth 0 stays the way to ask for no grand total
    expect(await calc('=SUM(GROUPBY(B1:B4,C1:C4,SUM,3,0))')).toBe(60)
    // a nested SUM(...) keeps its own semantics (30+30 groups + 60 Total)
    expect(await calc('=SUM(INDEX(GROUPBY(B1:B4,C1:C4,SUM,0,1),0,2))')).toBe(120)
    // headers off, grand total on: one Fruit group of 30 with a Total row
    expect(await calc('=INDEX(GROUPBY(B2:B3,C2:C3,SUM,0,1,-1),1,2)')).toBe(30)
    expect(await calc('=INDEX(GROUPBY(B2:B3,C2:C3,SUM,0,1,-1),2,1)')).toBe('Total')
    // the filter array drops Banana before grouping: 10 + 30
    expect(await calc('=SUM(GROUPBY(B1:B4,C1:C4,SUM,3,0,0,{TRUE;TRUE;FALSE;TRUE}))')).toBe(40)
    // a filter shorter than the data is an error, not a quiet drop of the unmatched rows
    expect(await calc('=SUM(GROUPBY(B1:B4,C1:C4,SUM,3,0,0,{TRUE;TRUE}))')).toBe('#VALUE!')
    // PIVOTBY: the column keys always ride the first row (they are the pivot's
    // column axis, not a header), blank corner without field names, and the
    // grand total column and row Excel shows by default
    expect(await calc('=INDEX(PIVOTBY(A2:A4,B2:B4,C2:C4,SUM,0),1,2)')).toBe('Fruit')
    expect(await calc('=INDEX(PIVOTBY(A2:A4,B2:B4,C2:C4,SUM,0),1,3)')).toBe('Veg')
    expect(await calc('=INDEX(PIVOTBY(A2:A4,B2:B4,C2:C4,SUM,0),1,4)')).toBe('Total')
    // Apple under Fruit = 10; Carrot under Veg = 30 (rows shifted by the keys row)
    expect(await calc('=INDEX(PIVOTBY(A2:A4,B2:B4,C2:C4,SUM,0),2,2)')).toBe(10)
    expect(await calc('=INDEX(PIVOTBY(A2:A4,B2:B4,C2:C4,SUM,0),4,3)')).toBe(30)
    // an empty intersection is blank and does not take the workbook down
    expect(String(await calc('=INDEX(PIVOTBY(A2:A4,B2:B4,C2:C4,SUM,0),2,3)'))).toBe('')
    // col_sort_order -1 puts the column keys in descending order
    expect(await calc('=INDEX(PIVOTBY(A2:A4,B2:B4,C2:C4,SUM,0,1,1,1,-1),1,2)')).toBe('Veg')
    // PIVOTBY's automatic headers: detected and shown — the row field's name
    // rides the keys row's corner
    expect(await calc('=INDEX(PIVOTBY(A1:A4,B1:B4,C1:C4,SUM),1,1)')).toBe('Product')
    // a GROUPBY total row over two row fields: the label cells past the first
    // are blanks a reader can touch without crashing
    expect(String(await calc('=INDEX(GROUPBY(A2:B4,C2:C4,SUM),4,2)'))).toBe('')
    // each total switch works on its own axis: row_total_depth is the Total
    // row, col_total_depth the Total column
    const table = '{"East";"East";"West";"West"},{"Q1";"Q2";"Q1";"Q2"},{100;50;30;20},SUM'
    expect(
      await spill([
        `PIVOTBY(${table})`,
        `PIVOTBY(${table},0,1,,1)`,
        `PIVOTBY(${table},0,0)`,
        `PIVOTBY(${table},0,,,0)`,
        `PIVOTBY(${table},0,0,,0)`,
        // with sorts: Q2 (70) before Q1 (130), West (50) before East (150)
        `PIVOTBY(${table},0,0,2,1,2)`,
        `PIVOTBY(${table},0,1,2,0,2)`,
        // and a filter that leaves out the 20
        `PIVOTBY(${table},0,0,,,,{TRUE;TRUE;TRUE;FALSE})`,
        // two row fields: the label cell of each row field stays
        'PIVOTBY({"a","x";"a","y"},{"Q1";"Q1"},{1;2},SUM,0,1,,0)',
        // GROUPBY's one switch is the Total row
        'GROUPBY({"East";"West"},{150;50},SUM,0,0)',
        'GROUPBY({"East";"West"},{150;50},SUM,0,1)',
        // PERCENTOF of the grand total, one switch off at a time
        `PIVOTBY(${table.replace('SUM', 'PERCENTOF')},0,0,,,,,2)`,
        `PIVOTBY(${table.replace('SUM', 'PERCENTOF')},0,,,0,,,2)`,
      ]),
    ).toEqual([
      '|Q1|Q2|Total|East|100|50|150|West|30|20|50|Total|130|70|200',
      '|Q1|Q2|Total|East|100|50|150|West|30|20|50|Total|130|70|200',
      '|Q1|Q2|Total|East|100|50|150|West|30|20|50',
      '|Q1|Q2|East|100|50|West|30|20|Total|130|70',
      '|Q1|Q2|East|100|50|West|30|20',
      '|Q2|Q1|Total|West|20|30|50|East|50|100|150',
      '|Q2|Q1|West|20|30|East|50|100|Total|70|130',
      '|Q1|Q2|Total|East|100|50|150|West|30||30',
      '||Q1|a|x|1|a|y|2|Total||3',
      'East|150|West|50',
      'East|150|West|50|Total|200',
      '|Q1|Q2|Total|East|0.5|0.25|0.75|West|0.15|0.1|0.25',
      '|Q1|Q2|East|0.5|0.25|West|0.15|0.1|Total|0.65|0.35',
    ])
    // sort numbers past the row fields name the values columns: -2 is the
    // largest total first, as in Excel's own examples of both functions
    const rows = 'A2:A6,C2:C6,SUM'
    const fields = 'HSTACK(B2:B6,A2:A6),C2:C6,SUM'
    const pivot = 'A2:A6,B2:B6,C2:C6,SUM'
    const noNumber = 'A2:A6,IF(C2:C6=30,"x",C2:C6),AVERAGE'
    const someText = 'A2:A6,IF(C2:C6=30,NA(),"x"),CONCAT'
    expect(
      await spill([
        `GROUPBY(${rows},,,-2)`,
        `GROUPBY(${rows},,,2)`,
        'GROUPBY(A1:A6,C1:C6,SUM,3,0,-2)',
        // equal totals keep the source order both ways
        'GROUPBY(B2:B4,C2:C4,SUM,,0,-2)',
        'GROUPBY(B2:B4,C2:C4,SUM,,0,2)',
        // the second values column; a number past every column still sorts nothing
        'GROUPBY(A2:A6,HSTACK(C2:C6,0-C2:C6),SUM,,0,3)',
        `GROUPBY(${rows},,0,9)`,
        // two row fields: Fruit (37) before Veg (35), though Carrot leads alone
        `GROUPBY(${fields},,0,-3)`,
        `GROUPBY(${fields},,0,3)`,
        // a total that is an error comes last either way
        `INDEX(GROUPBY(${noNumber},,0,-2),{1;5},1)`,
        `INDEX(GROUPBY(${noNumber},,0,2),{1;5},1)`,
        // after text totals too
        `INDEX(GROUPBY(${someText},,0,-2),{1;5},1)`,
        `INDEX(GROUPBY(${someText},,0,2),{1;5},1)`,
        // an outer total reads its rows in sheet order: X is 123, not 132
        'GROUPBY(HSTACK({"Y";"X";"X";"X"},{"c";"a";"b";"a"}),{127;1;2;3},CONCAT,,0,3)',
        // PIVOTBY sorts each axis by its own totals
        `PIVOTBY(${pivot},0,1,-2)`,
        `INDEX(PIVOTBY(${pivot},0,1,1,1,-2),1,0)`,
        `INDEX(PIVOTBY(${pivot},0,1,1,1,2),1,0)`,
      ]),
    ).toEqual([
      'Carrot|30|Banana|20|Apple|10|Ambrosia|7|Durian|5|Total|72',
      'Durian|5|Ambrosia|7|Apple|10|Banana|20|Carrot|30|Total|72',
      'Product|Sales|Carrot|30|Banana|20|Apple|10|Ambrosia|7|Durian|5',
      'Fruit|30|Veg|30',
      'Fruit|30|Veg|30',
      'Carrot|30|-30|Banana|20|-20|Apple|10|-10|Ambrosia|7|-7|Durian|5|-5',
      'Apple|10|Banana|20|Carrot|30|Durian|5|Ambrosia|7',
      'Fruit|Banana|20|Fruit|Apple|10|Fruit|Ambrosia|7|Veg|Carrot|30|Veg|Durian|5',
      'Veg|Durian|5|Veg|Carrot|30|Fruit|Ambrosia|7|Fruit|Apple|10|Fruit|Banana|20',
      'Banana|Carrot',
      'Durian|Carrot',
      'Apple|Carrot',
      'Apple|Carrot',
      'X|a|13|X|b|2|Y|c|127',
      '|Fruit|Veg|Total|Carrot||30|30|Banana|20||20|Apple|10||10|Ambrosia|7||7|Durian||5|5|Total|37|35|72',
      '|Fruit|Veg|Total',
      '|Veg|Fruit|Total',
    ])
    // PERCENTOF divides each group by the rows that it is a share of. For
    // GROUPBY that is every row that the filter leaves
    const region = '{"West";"East";"West";"East"},{20;100;30;50}'
    const twoFields = '{"E","x";"E","y";"W","x"},{2;1;1}'
    // North 6, 1, 1 (8) over South 2, 3, 3 (8): columns 8, 4, 4, all 16
    const quarters =
      '{"N";"N";"N";"S";"S";"S"},{"Q1";"Q2";"Q3";"Q1";"Q2";"Q3"},{6;1;1;2;3;3},PERCENTOF'
    // North has nothing in Q2: rows 4 and 4, columns 6 and 2
    const gap = '{"N";"S";"S"},{"Q1";"Q1";"Q2"},{4;2;2},PERCENTOF'
    expect(
      await spill([
        `GROUPBY(${region},PERCENTOF)`,
        `GROUPBY(${region},PERCENTOF,,0,-2)`,
        `GROUPBY(${region},PERCENTOF,,0,2)`,
        // without the 100 of East: 50 and 50 of 100
        `GROUPBY(${region},PERCENTOF,,,,{TRUE;FALSE;TRUE;TRUE})`,
        // the header row is no part of the whole
        'GROUPBY({"Region";"East";"West"},{"Sales";150;50},PERCENTOF,3)',
        // each values column has its own whole: 4 and 8
        'GROUPBY({"a";"b"},{3,2;1,6},PERCENTOF)',
        `GROUPBY(${twoFields},PERCENTOF)`,
        `GROUPBY(${twoFields},PERCENTOF,,0,3)`,
        // a whole of 0
        'IFERROR(GROUPBY({"a";"b"},{1;-1},PERCENTOF),"error")',
        // text adds nothing
        'GROUPBY({"a";"b";"c"},VSTACK(3,1,"x"),PERCENTOF)',
        `PIVOTBY(${quarters})`,
        `PIVOTBY(${quarters},,,,,,,0)`,
        `PIVOTBY(${quarters},,,,,,,1)`,
        `PIVOTBY(${quarters},,,,,,,2)`,
        // only the 6 and the 2 of Q1 stay
        `PIVOTBY(${quarters},,,,,,{TRUE;FALSE;FALSE;TRUE;FALSE;FALSE})`,
        // a combination without rows stays blank
        `PIVOTBY(${gap},,,,,,,1)`,
        // every column total is 100% of itself: the columns keep their order
        `INDEX(PIVOTBY(${gap},,,,,-2,,0),1,0)`,
        `INDEX(PIVOTBY(${gap},,,,,2,,0),1,0)`,
        'PIVOTBY({"a";"b"},{"Q1";"Q1"},{1;3},PERCENTOF,,,-2,,,,1)',
        // the parent totals, and numbers that name nothing, are errors
        ...[3, 4, 5, -1, 0.5].map((to) => `IFERROR(PIVOTBY(${quarters},,,,,,,${to}),"error")`),
        // relative_to means nothing to a function of one argument
        'PIVOTBY({"N";"S"},{"Q1";"Q2"},{4;2},SUM,,,,,,,3)',
        `GROUPBY(${region},SUM)`,
      ]),
    ).toEqual([
      'East|0.75|West|0.25|Total|1',
      'East|0.75|West|0.25',
      'West|0.25|East|0.75',
      'East|0.5|West|0.5|Total|1',
      'Region|Sales|East|0.75|West|0.25|Total|1',
      'a|0.75|0.25|b|0.25|0.75|Total|1|1',
      'E|x|0.5|E|y|0.25|W|x|0.25|Total||1',
      'W|x|0.25|E|y|0.25|E|x|0.5',
      'a|error|b|error|Total|error',
      'a|0.75|b|0.25|c|0|Total|1',
      '|Q1|Q2|Q3|Total|N|0.75|0.25|0.25|0.5|S|0.25|0.75|0.75|0.5|Total|1|1|1|1',
      '|Q1|Q2|Q3|Total|N|0.75|0.25|0.25|0.5|S|0.25|0.75|0.75|0.5|Total|1|1|1|1',
      '|Q1|Q2|Q3|Total|N|0.75|0.125|0.125|1|S|0.25|0.375|0.375|1|Total|0.5|0.25|0.25|1',
      '|Q1|Q2|Q3|Total|N|0.375|0.0625|0.0625|0.5|S|0.125|0.1875|0.1875|0.5|Total|0.5|0.25|0.25|1',
      '|Q1|Total|N|0.75|0.75|S|0.25|0.25|Total|1|1',
      '|Q1|Q2|Total|N|1||1|S|0.5|0.5|1|Total|0.75|0.25|1',
      '|Q1|Q2|Total',
      '|Q1|Q2|Total',
      '|Q1|Total|a|1|1|b|1|1|Total|1|1',
      ...Array(5).fill('error'),
      '|Q1|Q2|Total|N|4||4|S||2|2|Total|4|2|6',
      'East|150|West|50|Total|200',
    ])
    // PIVOTBY with several values columns: each has its own cell under every
    // column key and in the totals, side by side as Excel lays them out
    const two = '{"East";"East";"West";"West"},{"Q1";"Q2";"Q1";"Q2"},{100,1;50,2;30,3;20,4},SUM'
    const named =
      '{"Region";"East";"East";"West"},{"Quarter";"Q1";"Q2";"Q1"},{"Sales","Deals";100,1;50,2;30,3},SUM'
    expect(
      await spill([
        `PIVOTBY(${two},0)`,
        `PIVOTBY(${two},0,0,,0)`,
        // shown headers name the values columns under the column keys
        `PIVOTBY(${named},3)`,
        `PIVOTBY(${named},3,0,,0)`,
        // hidden ones do not, and a combination without rows is blank in both
        `PIVOTBY(${named},1)`,
        `PIVOTBY(${two},2,0,,0)`,
        // sorted by the first (East 150, Q1 130) and the second (West 7, Q2 6)
        `INDEX(PIVOTBY(${two},0,0,-2),{2;3},1)`,
        `INDEX(PIVOTBY(${two},0,0,-3),{2;3},1)`,
        `INDEX(PIVOTBY(${two},0,0,,1,-2),1,0)`,
        `INDEX(PIVOTBY(${two},0,0,,1,-3),1,0)`,
        // each values column is a share of its own total: 4 and 8
        'PIVOTBY({"a";"b"},{"Q1";"Q1"},{3,2;1,6},PERCENTOF,0,1,,0)',
        'PIVOTBY({"a";"a"},{"Q1";"Q2"},{3,2;1,6},PERCENTOF,0,0,,1,,,1)',
      ]),
    ).toEqual([
      '|Q1|Q1|Q2|Q2|Total|Total|East|100|1|50|2|150|3|West|30|3|20|4|50|7|Total|130|4|70|6|200|10',
      '|Q1|Q1|Q2|Q2|East|100|1|50|2|West|30|3|20|4',
      '|Quarter||||||' +
        '|Q1|Q1|Q2|Q2|Total|Total|Region|Sales|Deals|Sales|Deals|Sales|Deals' +
        '|East|100|1|50|2|150|3|West|30|3|||30|3|Total|130|4|50|2|180|6',
      '|Quarter|||||Q1|Q1|Q2|Q2|Region|Sales|Deals|Sales|Deals|East|100|1|50|2|West|30|3||',
      '|Q1|Q1|Q2|Q2|Total|Total|East|100|1|50|2|150|3|West|30|3|||30|3|Total|130|4|50|2|180|6',
      '|Field 2|||||Q1|Q1|Q2|Q2|Field 1|Value 1|Value 2|Value 1|Value 2' +
        '|East|100|1|50|2|West|30|3|20|4',
      'East|West',
      'West|East',
      '|Q1|Q1|Q2|Q2|Total|Total',
      '|Q2|Q2|Q1|Q1|Total|Total',
      '|Q1|Q1|a|0.75|0.25|b|0.25|0.75|Total|1|1',
      '|Q1|Q1|Q2|Q2|Total|Total|a|0.75|0.25|0.25|0.75|1|1',
    ])
    // the workbook still calculates plainly afterwards
    expect(await calc('=SUM(C2:C4)')).toBe(60)
    univer.dispose()
  }, 60_000)
})
