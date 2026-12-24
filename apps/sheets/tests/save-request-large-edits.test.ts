/**
 * One edit can cover every row of a sheet: deleting old records, or a filter
 * that leaves a few of many rows. A save is checked in the preload and again in
 * the main process, and neither may refuse such an edit: the journal keeps it,
 * so every later save would fail as well.
 */
import { describe, expect, it, vi } from 'vitest'

import { workbookSaveRequestSchema } from '../src/shared/desktop-api'
import type { DesktopApi, WorkbookSaveRequest } from '../src/shared/desktop-api'

const { exposed, invoke } = vi.hoisted(() => ({
  exposed: {} as Record<string, unknown>,
  invoke: vi.fn(),
}))
vi.mock('electron', () => ({
  contextBridge: {
    exposeInMainWorld: (name: string, api: unknown) => {
      exposed[name] = api
    },
  },
  ipcRenderer: { invoke, on: vi.fn(), off: vi.fn(), send: vi.fn(), removeListener: vi.fn() },
  webFrame: {},
  webUtils: {},
}))

const SHEET_ROWS = 1_048_576
const EMPTY: WorkbookSaveRequest = {
  sessionId: '5d4f6f7a-1c2b-4e3d-9a8f-0b1c2d3e4f5a',
  mode: 'save',
  edits: [],
  structuralOps: [],
  chartEdits: [],
  visualEdits: [],
  visualAdditions: [],
  tableAdditions: [],
  pivotAdditions: [],
  sheetOps: [],
  sheetOrder: [],
  filterStates: [],
  hyperlinkEdits: [],
  cfStates: [],
  dvStates: [],
  pageSetupStates: [],
  noteStates: [],
  formulaValues: [],
  pivotCacheRefreshPaths: [],
  pivotRefreshUpdates: [],
  sheetProtections: [],
  sparklineAdditions: [],
  definedNamesState: null,
  themeState: null,
  workbookProtectionState: null,
  protectedRangeStates: [],
  redactionStates: null,
  slicerState: null,
  externalLinkOps: null,
}

/** The request as the main process gets it, or the error that refuses the save. */
async function save(changes: Partial<WorkbookSaveRequest>): Promise<WorkbookSaveRequest> {
  await import('../src/preload/index')
  const answer = new Error('the main process has the request')
  invoke.mockReset().mockRejectedValue(answer)
  const desktopApi = exposed['desktopApi'] as DesktopApi
  await expect(desktopApi.saveWorkbookEdits({ ...EMPTY, ...changes })).rejects.toBe(answer)
  return workbookSaveRequestSchema.parse(invoke.mock.calls[0]![1])
}

describe('a save with an edit that covers a whole sheet', () => {
  it.each([
    { sheetId: 's1', kind: 'remove-rows', index: 1, count: SHEET_ROWS - 1 },
    { sheetId: 's1', kind: 'insert-rows', index: 0, count: SHEET_ROWS },
    { sheetId: 's1', kind: 'move-rows', index: 1, count: SHEET_ROWS - 2, before: SHEET_ROWS },
  ] as const)('takes $kind', async (op) => {
    expect((await save({ structuralOps: [op] })).structuralOps).toEqual([op])
  })

  it('takes a filter that hides every row below the header', async () => {
    const range = { startRow: 0, startColumn: 0, endRow: SHEET_ROWS - 1, endColumn: 3 }
    const state = {
      sheetId: 's1',
      filter: { range, columns: [{ colId: 0, values: ['nothing has this'] }] },
      hiddenRows: Array.from({ length: SHEET_ROWS - 1 }, (_, index) => index + 1),
      visibilityRange: range,
    }
    expect((await save({ filterStates: [state] })).filterStates[0]?.hiddenRows).toHaveLength(
      SHEET_ROWS - 1,
    )
  })

  it('still refuses more rows than a sheet has', async () => {
    const op = { sheetId: 's1', kind: 'remove-rows', index: 0, count: SHEET_ROWS + 1 } as const
    await expect(save({ structuralOps: [op] })).rejects.toThrow()
  })
})
