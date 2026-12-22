import {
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

function setup(keys: string[]) {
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
        cellData: Object.fromEntries(keys.map((key, row) => [row, { 0: { v: key } }])),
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
  const values = () => keys.map((_, row) => sheet.getRange(row, 0).getValue())
  const sort = () =>
    commands.executeCommand(SORT_COMMAND, {
      unitId: 'wb',
      subUnitId: 's1',
      range: { startRow: 0, endRow: keys.length - 1, startColumn: 0, endColumn: 0 },
      hasTitle: false,
      orderRules: [{ colIndex: 0, type: SortType.ASC }],
    })
  const runtime = { univer, univerAPI: api } as unknown as UniverRuntime
  return { values, sort, runtime }
}

describe('Univer sort Chinese ordering', () => {
  it('sorts Han by pinyin once the pinyin compare fn is installed', async () => {
    const wb = setup(['安', '橙', '白'])
    installPinyinSortCompare(wb.runtime)
    await wb.sort()
    expect(wb.values()).toEqual(['安', '白', '橙'])
  })
})

describe('pinyinCellCompare', () => {
  const cell = (v: string) => ({ v })
  it('compares two CJK strings by pinyin and orients desc', () => {
    // 白(bai, U+767D) vs 橙(cheng, U+6A59): pinyin orders 白 before 橙, code point does the reverse.
    expect(pinyinCellCompare(SortType.ASC, cell('白'), cell('橙'))).toBeLessThan(0)
    expect(pinyinCellCompare(SortType.ASC, cell('橙'), cell('白'))).toBeGreaterThan(0)
    expect(pinyinCellCompare(SortType.DESC, cell('白'), cell('橙'))).toBeGreaterThan(0)
    expect(pinyinCellCompare(SortType.ASC, cell('安'), cell('白'))).toBeLessThan(0)
  })

  it('claims every non-blank string pair with one transitive order', () => {
    // Pure Latin uses the default collator (apple < banana); a CJK bridge is
    // grouped after non-CJK text, so the pair never falls back to code-unit.
    expect(pinyinCellCompare(SortType.ASC, cell('apple'), cell('banana'))).toBeLessThan(0)
    expect(pinyinCellCompare(SortType.ASC, cell('苹果'), cell('apple'))).toBeGreaterThan(0)
    expect(pinyinCellCompare(SortType.ASC, cell('DOP 平台 69'), cell('EU-BU 143'))).toBeGreaterThan(
      0,
    )
  })

  it('defers non-string and blank cells to the built-in comparators', () => {
    expect(pinyinCellCompare(SortType.ASC, { v: 3 } as ICellData, cell('苹果'))).toBeNull()
    expect(pinyinCellCompare(SortType.ASC, null, cell('苹果'))).toBeNull()
    expect(pinyinCellCompare(SortType.ASC, cell(''), cell('苹果'))).toBeNull()
  })

  it('reads rich-text dataStream as the cell text', () => {
    const rich = { p: { body: { dataStream: '橙子' } } } as unknown as ICellData
    expect(cellSortText(rich)).toBe('橙子')
  })
})

describe('mixed-column sort is order-independent (H1 transitivity)', () => {
  // The issue's column mixes pure-Latin rows, Latin-prefixed Chinese bridge
  // rows and pure-Chinese rows. Every permutation must sort to one order.
  const bridgeRows = ['DOP 平台 69', 'EU-BU 143', '财务中心 116']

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
    expect([...outcomes][0]).toBe(JSON.stringify(['EU-BU 143', '财务中心 116', 'DOP 平台 69']))
  })
})
