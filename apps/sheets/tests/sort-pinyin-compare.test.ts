import {
  CellValueType,
  ICommandService,
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  Univer,
  UniverInstanceType,
  type ICellData,
} from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsSortPlugin } from '@univerjs/preset-sheets-sort'
import { SortType } from '@univerjs/preset-sheets-sort'
import { afterEach, describe, expect, it } from 'vitest'

import {
  installPinyinSortCompare,
  pinyinCellCompare,
  cellSortText,
} from '../src/renderer/sort-pinyin-compare'
import type { UniverRuntime } from '../src/renderer/univer-state'

const SORT_COMMAND = 'sheet.command.sort-range'

let univer: Univer | null = null
afterEach(() => {
  univer?.dispose()
  univer = null
})

function setup(rows: Array<string | ICellData>) {
  univer = new Univer({ locale: LocaleType.EN_US, logLevel: LogLevel.ERROR })
  univer.registerPlugin(UniverFormulaEnginePlugin)
  univer.registerPlugin(UniverSheetsPlugin)
  univer.registerPlugin(UniverSheetsSortPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'wb',
    sheetOrder: ['s1'],
    sheets: {
      s1: {
        id: 's1',
        name: 'Data',
        rowCount: 20,
        columnCount: 10,
        cellData: Object.fromEntries(
          rows.map((row, rowIndex) => [
            rowIndex,
            { 0: typeof row === 'string' ? { v: row } : row },
          ]),
        ),
      },
    },
  })
  const api = FUniver.newAPI(univer)
  const injector = (
    univer as unknown as { __getInjector(): { get<T>(token: unknown): T } }
  ).__getInjector()
  injector.get<IUniverInstanceService>(IUniverInstanceService).focusUnit('wb')
  const commands = injector.get<ICommandService>(ICommandService)
  const sheet = api.getActiveWorkbook()!.getActiveSheet()
  const values = () => rows.map((_, row) => sheet.getRange(row, 0).getValue())
  const sort = () =>
    commands.executeCommand(SORT_COMMAND, {
      unitId: 'wb',
      subUnitId: 's1',
      range: { startRow: 0, endRow: rows.length - 1, startColumn: 0, endColumn: 0 },
      hasTitle: false,
      orderRules: [{ colIndex: 0, type: SortType.ASC }],
    })
  const runtime = { univer, univerAPI: api } as unknown as UniverRuntime
  return { values, sort, runtime }
}

describe('Univer sort Chinese ordering', () => {
  it('sorts Han by pinyin once the pinyin compare fn is installed', async () => {
    const wb = setup(['\u5b89', '\u6a59', '\u767d'])
    installPinyinSortCompare(wb.runtime)
    await wb.sort()
    expect(wb.values()).toEqual(['\u5b89', '\u767d', '\u6a59'])
  })
})

describe('pinyinCellCompare', () => {
  const cell = (v: string) => ({ v })
  it('compares two CJK strings by pinyin and orients desc', () => {
    // bai (U+767D) vs cheng (U+6A59): pinyin orders the first before the second; code point order is the reverse.
    expect(pinyinCellCompare(SortType.ASC, cell('\u767d'), cell('\u6a59'))).toBeLessThan(0)
    expect(pinyinCellCompare(SortType.ASC, cell('\u6a59'), cell('\u767d'))).toBeGreaterThan(0)
    expect(pinyinCellCompare(SortType.DESC, cell('\u767d'), cell('\u6a59'))).toBeGreaterThan(0)
    expect(pinyinCellCompare(SortType.ASC, cell('\u5b89'), cell('\u767d'))).toBeLessThan(0)
  })

  it('orders every non-blank string pair with one transitive order', () => {
    // Pure Latin uses the default collator (apple < banana); a Latin-led bridge
    // run sorts before the Han run, so DOP precedes EU and both precede the
    // Han-led row instead of falling back to code-unit order.
    expect(pinyinCellCompare(SortType.ASC, cell('apple'), cell('banana'))).toBeLessThan(0)
    expect(pinyinCellCompare(SortType.ASC, cell('\u82f9\u679c'), cell('apple'))).toBeGreaterThan(0)
    expect(
      pinyinCellCompare(SortType.ASC, cell('DOP \u5e73\u53f0 69'), cell('EU-BU 143')),
    ).toBeLessThan(0)
    expect(
      pinyinCellCompare(SortType.ASC, cell('EU-BU 143'), cell('\u8d22\u52a1\u4e2d\u5fc3 116')),
    ).toBeLessThan(0)
  })

  it('keeps the built-in hyphen/apostrophe and lexical-digit behavior', () => {
    expect(pinyinCellCompare(SortType.ASC, cell('a-b'), cell('ab'))).toBe(0)
    expect(pinyinCellCompare(SortType.ASC, cell("a'b"), cell('ab'))).toBe(0)
    // Toolbar text sort is lexical: 1.25 precedes 1.5.
    expect(pinyinCellCompare(SortType.ASC, cell('1.5'), cell('1.25'))).toBeGreaterThan(0)
  })

  it('defers NUMBER-typed cells and non-string/blank cells to built-ins', () => {
    // t=NUMBER with a string v must keep numeric ranking (parseFloat path).
    expect(
      pinyinCellCompare(
        SortType.ASC,
        { t: CellValueType.NUMBER, v: '3' } as ICellData,
        cell('\u82f9\u679c'),
      ),
    ).toBeNull()
    expect(
      pinyinCellCompare(SortType.ASC, cell('\u82f9\u679c'), {
        t: CellValueType.NUMBER,
        v: '3',
      } as ICellData),
    ).toBeNull()
    expect(pinyinCellCompare(SortType.ASC, { v: 3 } as ICellData, cell('\u82f9\u679c'))).toBeNull()
    expect(pinyinCellCompare(SortType.ASC, null, cell('\u82f9\u679c'))).toBeNull()
    expect(pinyinCellCompare(SortType.ASC, cell(''), cell('\u82f9\u679c'))).toBeNull()
  })

  it('reads rich-text dataStream as the cell text', () => {
    const rich = { p: { body: { dataStream: '\u6a59\u5b50' } } } as unknown as ICellData
    expect(cellSortText(rich)).toBe('\u6a59\u5b50')
  })
})

describe('mixed-column sort is order-independent (H1 transitivity)', () => {
  // The issue's column mixes pure-Latin rows, Latin-prefixed CJK bridge
  // rows and pure-CJK rows. Every permutation must sort to one order.
  const bridgeRows = ['DOP \u5e73\u53f0 69', 'EU-BU 143', '\u8d22\u52a1\u4e2d\u5fc3 116']

  function permutations<T>(items: readonly T[]): T[][] {
    if (items.length <= 1) return [[...items]]
    const out: T[][] = []
    items.forEach((item, index) => {
      const rest = [...items.slice(0, index), ...items.slice(index + 1)]
      for (const perm of permutations(rest)) out.push([item, ...perm])
    })
    return out
  }

  it('returns the same order regardless of input permutation', async () => {
    const outcomes = new Set<string>()
    for (const order of permutations(bridgeRows)) {
      const wb = setup(order)
      installPinyinSortCompare(wb.runtime)
      await wb.sort()
      outcomes.add(JSON.stringify(wb.values()))
      wb.runtime.univer.dispose()
    }
    expect(outcomes.size).toBe(1)
    expect([...outcomes][0]).toBe(
      JSON.stringify(['DOP \u5e73\u53f0 69', 'EU-BU 143', '\u8d22\u52a1\u4e2d\u5fc3 116']),
    )
  })
})

describe('Univer sort command type handling', () => {
  it('keeps NUMBER-typed string values in numeric order through the real command', async () => {
    // Without the t=NUMBER gate the toolbar comparator would rank these
    // lexically (10 before 2); the built-in numeric path must win.
    const wb = setup([
      { t: CellValueType.NUMBER, v: '10' },
      { t: CellValueType.NUMBER, v: '2' },
    ])
    installPinyinSortCompare(wb.runtime)
    await wb.sort()
    expect(wb.values()).toEqual([2, 10])
  })

  it('sorts text decimals lexically through the real command', async () => {
    const wb = setup([
      { t: CellValueType.STRING, v: '1.5' },
      { t: CellValueType.STRING, v: '1.25' },
    ])
    installPinyinSortCompare(wb.runtime)
    await wb.sort()
    expect(wb.values()).toEqual(['1.25', '1.5'])
  })

  it('pins the reviewer prefix of the reporter 24-row column through the command', async () => {
    const wb = setup([
      '\u8d22\u52a1\u4e2d\u5fc3 116',
      'X-BU 191',
      'NA-BU 241',
      'JP-BU 152',
      'IoT-BU 267',
      'EU-BU 143',
      'DOP \u5e73\u53f0 69',
    ])
    installPinyinSortCompare(wb.runtime)
    await wb.sort()
    expect(wb.values()).toEqual([
      'DOP \u5e73\u53f0 69',
      'EU-BU 143',
      'IoT-BU 267',
      'JP-BU 152',
      'NA-BU 241',
      'X-BU 191',
      '\u8d22\u52a1\u4e2d\u5fc3 116',
    ])
  })
})
