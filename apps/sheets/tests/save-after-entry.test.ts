import { afterEach, describe, expect, it, vi } from 'vitest'

import { createEditJournal, recordSetRangeValues } from '../src/renderer/edit-journal'
import { handleSave, type SaveContext } from '../src/renderer/save-actions'

/**
 * A1 was changed from 2 to 50. B1 is =A1*3, with the value 6 in the file, until the engine
 * is done with its calculation.
 */
function setup() {
  const editJournal = createEditJournal()
  recordSetRangeValues(editJournal, 'sheet-1', { 0: { 0: { v: 50 } } })
  const state = {
    editJournal,
    recalc: { overlay: new Map(), externalOverlay: new Map(), incompleteRuns: new Set() },
    flags: { preloadComplete: true },
    file: { sessionId: 'session', sheets: [] },
    formulaText: new Map([['sheet-1', new Map([['0:1', '=A1*3']])]]),
    cachedFormulaValues: new Map([['sheet-1', new Map([['0:1', 6]])]]),
    sharedFormulaGroups: new Map(),
  }
  let value = 6
  let finish = (): void => undefined
  const calculation = new Promise<void>((resolve) => {
    finish = () => {
      value = 150
      resolve()
    }
  })
  const session = { waitForLatestApplied: () => calculation }
  const lazyWorkbookRef = { current: state as unknown }
  const ctx = {
    univerRef: {
      current: {
        univer: { __getInjector: () => ({ get: () => session }) },
        univerAPI: { getActiveWorkbook: () => null },
      },
    },
    lazyWorkbookRef,
    readCells: () => ({ B1: { formula: '=A1*3', value, rawValue: value } }),
    stashViewRestore: () => undefined,
    setMessage: () => undefined,
    setPendingEdits: () => undefined,
    openLazyWorkbook: async () => true,
  } as unknown as SaveContext
  const saveWorkbookEdits = vi.fn().mockResolvedValue({ canceled: true })
  const writeWorkbookRecovery = vi.fn().mockResolvedValue({ ok: true })
  vi.stubGlobal('window', { desktopApi: { saveWorkbookEdits, writeWorkbookRecovery } })
  return { ctx, finish, lazyWorkbookRef, saveWorkbookEdits, writeWorkbookRecovery }
}

afterEach(() => vi.unstubAllGlobals())

describe('a save right after an entry', () => {
  it('has the results of the entry', async () => {
    const { ctx, finish, saveWorkbookEdits } = setup()
    const saved = handleSave(ctx, 'save', true)
    await new Promise((resolve) => setTimeout(resolve, 20))
    expect(saveWorkbookEdits).not.toHaveBeenCalled()
    finish()
    await saved
    expect(saveWorkbookEdits.mock.calls[0]![0].formulaValues).toEqual([
      { sheetId: 'sheet-1', row: 0, column: 1, value: 150 },
    ])
  })

  it('does not write to a workbook that was opened in the meantime', async () => {
    const { ctx, finish, lazyWorkbookRef, saveWorkbookEdits } = setup()
    const saved = handleSave(ctx, 'save', true)
    lazyWorkbookRef.current = { ...(lazyWorkbookRef.current as object) }
    finish()
    expect(await saved).toEqual({ ok: false })
    expect(saveWorkbookEdits).not.toHaveBeenCalled()
  })

  it('does not hold up the copy for a crash recovery', async () => {
    const { ctx, writeWorkbookRecovery } = setup()
    expect(await handleSave(ctx, 'recovery')).toEqual({ ok: true })
    expect(writeWorkbookRecovery).toHaveBeenCalledTimes(1)
  })
})
