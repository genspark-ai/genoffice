import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { describe, expect, it, vi } from 'vitest'

import { createEditJournal, recordTableAdd } from '../src/renderer/edit-journal'
import { t } from '../src/renderer/i18n/locale'
import type { LazyWorkbookState, UniverRuntime } from '../src/renderer/univer-state'

vi.mock('../src/renderer/univer-sync', () => ({
  ensureLazyRangeLoaded: vi.fn(() => Promise.resolve(true)),
  loadVisibleRange: vi.fn(() => Promise.resolve()),
}))
vi.mock('../src/renderer/workbook-ops', () => ({
  applyAiTableAdd: vi.fn(),
  applySessionTableTheme: vi.fn(),
}))

const flush = () => new Promise((resolve) => setTimeout(resolve, 0))

function fakeSheet(rows: number) {
  const activated: number[][] = []
  const range = {
    getValues: () => [[null, null]],
    setValue: () => range,
    setValues: () => range,
    clearContent: () => range,
    activate: () => activated.push([1]),
  }
  const worksheet = {
    getSheetId: () => 's1',
    getRange: () => range,
    getLastRow: () => rows - 1,
    getLastColumn: () => 1,
  }
  const runtime = {
    univerAPI: {
      getActiveWorkbook: () => ({
        getActiveSheet: () => worksheet,
        getActiveRange: () => null,
      }),
    },
  } as unknown as UniverRuntime
  const state = {
    file: { sheets: [{ id: 's1', name: 'Data', tables: [], rowCount: rows, columnCount: 2 }] },
    editJournal: createEditJournal(),
    loadedRanges: new Map(),
    frozenStripKeys: new Set(),
  } as unknown as LazyWorkbookState
  return { runtime, state, activated }
}

describe('Create Table completion signal', () => {
  it('fires onTableCreated after the asynchronous create succeeds', async () => {
    const { handleTableDesignCommand } = await import('../src/renderer/table-design-actions')
    const { runtime, state, activated } = fakeSheet(10)
    const created = vi.fn()
    const messages: string[] = []
    handleTableDesignCommand(
      {
        univerRef: { current: runtime },
        lazyWorkbookRef: { current: state },
        setMessage: (message) => messages.push(message),
        setPendingEdits: () => undefined,
        refreshSelection: () => undefined,
        onTableCreated: created,
      },
      'table-create:A1:B4:1',
    )
    expect(created).not.toHaveBeenCalled()
    await flush()
    expect(created).toHaveBeenCalledTimes(1)
    expect(activated).toHaveLength(1)
    expect(messages).toEqual([t('appTableCreated')])
  })

  it('does not signal when the create fails', async () => {
    const { handleTableDesignCommand } = await import('../src/renderer/table-design-actions')
    const { runtime, state } = fakeSheet(10)
    const created = vi.fn()
    handleTableDesignCommand(
      {
        univerRef: { current: runtime },
        lazyWorkbookRef: { current: state },
        setMessage: () => undefined,
        setPendingEdits: () => undefined,
        refreshSelection: () => undefined,
        onTableCreated: created,
      },
      'table-create:not-a-range:1',
    )
    await flush()
    expect(created).not.toHaveBeenCalled()
  })
})

/// A real grid with the list in A1:B4, as the table commands see it.
function openList() {
  const univer = new Univer({
    locale: LocaleType.EN_US,
    locales: { [LocaleType.EN_US]: {} },
    logLevel: LogLevel.ERROR,
  })
  univer.registerPlugin(UniverSheetsPlugin)
  univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
    id: 'book',
    sheetOrder: ['s1'],
    sheets: {
      s1: {
        id: 's1',
        cellData: {
          0: { 0: { v: 'Item' }, 1: { v: 'Stock' } },
          1: { 0: { v: 'Bolt' }, 1: { v: 30 } },
          2: { 0: { v: 'Nut' }, 1: { s: { bl: 1 } } },
          3: { 0: { v: 'Cap' }, 1: { v: 20 } },
        },
      },
    },
  })
  const univerAPI = FUniver.newAPI(univer)
  const sheet = univerAPI.getActiveWorkbook()!.getActiveSheet()
  const { state } = fakeSheet(10)
  const ctx = {
    univerRef: { current: { univer, univerAPI } as unknown as UniverRuntime },
    lazyWorkbookRef: { current: state },
    setMessage: () => undefined,
    setPendingEdits: () => undefined,
    refreshSelection: () => undefined,
  }
  return { univer, sheet, state, ctx }
}

describe('cells that a table moves', () => {
  it('keep their rows when a new header pushes them down', async () => {
    const { handleTableDesignCommand } = await import('../src/renderer/table-design-actions')
    const { univer, sheet, ctx } = openList()
    handleTableDesignCommand(ctx, 'table-create:A2:B4:0')
    await flush()
    expect(sheet.getRange('A1:B5').getValues()).toEqual([
      ['Item', 'Stock'],
      [null, null], // the header names, which the mocked add_table writes
      ['Bolt', 30],
      ['Nut', null],
      ['Cap', 20],
    ])
    univer.dispose()
  })

  it('are still in the totals row after a resize', async () => {
    const { handleTableDesignCommand } = await import('../src/renderer/table-design-actions')
    const { univer, sheet, state, ctx } = openList()
    recordTableAdd(state.editJournal, {
      sheetId: 's1',
      area: { startRow: 0, startColumn: 0, endRow: 3, endColumn: 1 },
      name: 'Table1',
      columnNames: ['Item', 'Stock'],
      bandedRows: true,
      totalsRow: true,
    })
    sheet.getRange('A1').activate()
    handleTableDesignCommand(ctx, 'table-resize:A1:B6')
    await flush()
    expect(sheet.getRange('A4:B6').getValues()).toEqual([
      [null, null],
      [null, null],
      ['Cap', 20],
    ])
    univer.dispose()
  })
})
