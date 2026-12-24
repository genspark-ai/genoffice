import { describe, expect, it } from 'vitest'

import { handleRibbonCommand, type RibbonCommandContext } from '../src/renderer/ribbon-actions'
import { handleExportCsv, type CsvExportContext } from '../src/renderer/csv-export'
import { createEditJournal } from '../src/renderer/edit-journal'
import type { LazyWorkbookState } from '../src/renderer/univer-state'

type Value = string | number | null

function lazyState(options: {
  formulaMode: boolean
  preloadComplete: boolean
  rowCount?: number
  formulaCells?: readonly string[]
}): LazyWorkbookState {
  return {
    formulaMode: options.formulaMode,
    file: {
      sheets: [
        { id: 'sheet-1', name: 'Sheet1', rowCount: options.rowCount ?? 60_000, columnCount: 2 },
      ],
    },
    flags: { preloadComplete: options.preloadComplete, preloadRunning: false },
    editJournal: createEditJournal(),
    formulaText: new Map([
      ['sheet-1', new Map((options.formulaCells ?? []).map((key) => [key, '=1']))],
    ]),
    formulaTextTruncated: new Set<string>(),
    sharedFormulaGroups: new Map(),
  } as unknown as LazyWorkbookState
}

function harness(state: LazyWorkbookState | null, grid: Value[][]) {
  const messages: string[] = []
  const verdicts: string[] = []
  const writes: { row: number; column: number; values: Value[][] }[] = []
  const width = grid[0]?.length ?? 0
  const worksheet = {
    getSheetId: () => 'sheet-1',
    getRange: (row: number, column: number) => ({
      setValues: (values: Value[][]) => writes.push({ row, column, values }),
    }),
  }
  const range = {
    getRow: () => 0,
    getColumn: () => 0,
    getWidth: () => width,
    getHeight: () => grid.length,
    getValues: () => grid,
    getCellStyleData: () => ({}),
  }
  const workbook = { getActiveSheet: () => worksheet, getActiveRange: () => range }
  const ctx = {
    univerRef: { current: { univerAPI: { getActiveWorkbook: () => workbook } } },
    lazyWorkbookRef: { current: state },
    setMessage: (message: string) => messages.push(message),
    reportFullLoadGate: (verdict: string) => verdicts.push(verdict),
  } as unknown as RibbonCommandContext
  return { ctx, messages, verdicts, writes }
}

const DUPLICATED: Value[][] = [
  ['a', 1],
  ['b', 2],
  ['a', 1],
  ['c', 3],
]

describe('remove duplicates on a large workbook', () => {
  it('offers Load all while the workbook is only streamed in', () => {
    const h = harness(lazyState({ formulaMode: false, preloadComplete: false }), DUPLICATED)
    handleRibbonCommand(h.ctx, 'remove-duplicates:0')
    expect(h.messages).toEqual([])
    expect(h.verdicts).toEqual(['offerFullLoad'])
    expect(h.writes).toHaveLength(0)
  })

  it('reports a workbook over the load budget as too large', () => {
    const state = lazyState({ formulaMode: false, preloadComplete: false, rowCount: 20_000_000 })
    const h = harness(state, DUPLICATED)
    handleRibbonCommand(h.ctx, 'remove-duplicates:0')
    expect(h.verdicts).toEqual(['workbookTooLarge'])
  })

  it('runs once the workbook is fully loaded, without live formulas', () => {
    const h = harness(lazyState({ formulaMode: false, preloadComplete: true }), DUPLICATED)
    handleRibbonCommand(h.ctx, 'remove-duplicates:0')
    expect(h.verdicts).toHaveLength(0)
    expect(h.writes).toEqual([
      {
        row: 2,
        column: 0,
        values: [
          ['c', 3],
          [null, null],
        ],
      },
    ])
  })

  it('refuses a range holding formulas the engine does not hold', () => {
    const state = lazyState({ formulaMode: false, preloadComplete: true, formulaCells: ['1:1'] })
    const h = harness(state, DUPLICATED)
    handleRibbonCommand(h.ctx, 'remove-duplicates:0')
    expect(h.verdicts).toEqual(['valueModeFormulas'])
    expect(h.writes).toHaveLength(0)
  })

  it('keeps the header row and writes nothing when no row repeats', () => {
    const grid: Value[][] = [
      ['name', 1],
      ['name', 1],
      ['x', 2],
    ]
    const h = harness(null, grid)
    handleRibbonCommand(h.ctx, 'remove-duplicates:1')
    expect(h.writes).toHaveLength(0)
    expect(h.messages).toHaveLength(1)
  })
})

describe('CSV export on a streamed workbook', () => {
  function csvHarness(targetPath?: string) {
    const messages: string[] = []
    const verdicts: string[] = []
    const ctx = {
      univerRef: {
        current: {
          univerAPI: {
            getActiveWorkbook: () => ({ getActiveSheet: () => ({}), getSheets: () => [{}] }),
          },
        },
      },
      lazyWorkbookRef: { current: lazyState({ formulaMode: false, preloadComplete: false }) },
      setMessage: (message: string) => messages.push(message),
      reportFullLoadGate: (verdict: string) => verdicts.push(verdict),
      requestSaveAs: () => undefined,
    } as unknown as CsvExportContext
    return { ctx, messages, verdicts, run: () => handleExportCsv(ctx, targetPath) }
  }

  it('offers Load all to a user who picked Export', async () => {
    const h = csvHarness()
    await h.run()
    expect(h.verdicts).toEqual(['offerFullLoad'])
    expect(h.messages).toHaveLength(0)
  })

  it('only reports to a scripted export, which cannot answer an offer', async () => {
    const h = csvHarness('/tmp/out.csv')
    await h.run()
    expect(h.verdicts).toHaveLength(0)
    expect(h.messages).toHaveLength(1)
  })
})
