import { afterEach, describe, expect, it, vi } from 'vitest'

import {
  createEditJournal,
  recordDefinedNamesChange,
  recordSheetOrderChange,
} from '../src/renderer/edit-journal'
import { handleSave, type SaveContext } from '../src/renderer/save-actions'
import { applyDefinedNames, collectDefinedNamesState } from '../src/renderer/univer-sync'
import type { LazyWorkbookState, UniverRuntime } from '../src/renderer/univer-state'

interface Name {
  name: string
  formulaOrRefString: string
  localSheetId: string
}

const FILE = {
  definedNames: [
    { name: 'Total', formula: 'Data!$A$1' },
    { name: 'Total', formula: 'Copy!$A$1', sheetIndex: 1 },
    { name: 'Total', formula: '#REF!', sheetIndex: 2 },
    { name: 'Local', formula: 'Notes!$B$2', sheetIndex: 2 },
  ],
  sheets: [
    { id: 'sheet-1', name: 'Data' },
    { id: 'sheet-2', name: 'Copy' },
    { id: 'sheet-3', name: 'Notes' },
  ],
}

/// The workbook after opening FILE. Like Univer, it takes each name only once.
function open() {
  const names: Name[] = []
  const workbook = {
    newDefinedNameBuilder: () => ({ load: (name: Name) => ({ build: () => name }) }),
    insertDefinedNameBuilder(name: Name) {
      if (names.some((other) => other.name === name.name)) throw new Error('The name exists.')
      names.push(name)
    },
    getDefinedNames: () =>
      names.map((name) => ({
        getName: () => name.name,
        getFormulaOrRefString: () => name.formulaOrRefString,
        getLocalSheetId: () => name.localSheetId,
      })),
    getActiveSheet: () => null,
    getSheets: () => ['sheet-3', 'sheet-1', 'sheet-2'].map((id) => ({ getSheetId: () => id })),
  }
  const runtime = {
    univerAPI: { getActiveWorkbook: () => workbook },
  } as unknown as UniverRuntime
  const state = {
    file: FILE,
    editJournal: createEditJournal(),
    uninstalledDefinedNames: new Set(),
  } as unknown as LazyWorkbookState
  applyDefinedNames(runtime, FILE as never, state)
  return { workbook, runtime, state }
}

describe('collectDefinedNamesState', () => {
  it('saves nothing until a name changes', () => {
    const { runtime, state } = open()
    expect(collectDefinedNamesState(runtime, state, [])).toBeNull()
  })

  it('keeps the same name of other sheets, each with its sheet', () => {
    const { runtime, state } = open()
    recordDefinedNamesChange(state.editJournal)
    expect(collectDefinedNamesState(runtime, state, [])).toEqual({
      names: [
        { name: 'Total', formula: 'Data!$A$1' },
        { name: 'Local', formula: 'Notes!$B$2', sheetIndex: 2 },
      ],
      preserveNames: [
        { name: 'Total', sheetIndex: 1 },
        { name: 'Total', sheetIndex: 2 },
      ],
    })
  })

  it('leaves names with their sheets when the tabs change places', () => {
    const { workbook, runtime, state } = open()
    workbook.insertDefinedNameBuilder({
      name: 'Own',
      formulaOrRefString: 'New!$C$3',
      localSheetId: 'new-sheet',
    })
    recordDefinedNamesChange(state.editJournal)
    const order = ['sheet-3', 'new-sheet', 'sheet-1', 'sheet-2']
    expect(collectDefinedNamesState(runtime, state, order)).toEqual({
      names: [
        { name: 'Total', formula: 'Data!$A$1' },
        { name: 'Local', formula: 'Notes!$B$2', sheetIndex: 0 },
        { name: 'Own', formula: 'New!$C$3', sheetIndex: 1 },
      ],
      preserveNames: [
        { name: 'Total', sheetIndex: 3 },
        { name: 'Total', sheetIndex: 0 },
      ],
    })
  })

  it('drops the names of a deleted sheet', () => {
    const { runtime, state } = open()
    recordDefinedNamesChange(state.editJournal)
    expect(collectDefinedNamesState(runtime, state, ['sheet-1', 'sheet-2'])).toEqual({
      names: [{ name: 'Total', formula: 'Data!$A$1' }],
      preserveNames: [{ name: 'Total', sheetIndex: 1 }],
    })
  })
})

describe('handleSave', () => {
  afterEach(() => vi.unstubAllGlobals())

  it('writes the names after the moved tabs, for the new places', async () => {
    const { runtime, state } = open()
    recordDefinedNamesChange(state.editJournal)
    recordSheetOrderChange(state.editJournal)
    const saveWorkbookEdits = vi.fn().mockResolvedValue({
      canceled: false,
      file: FILE,
      touchedEntries: [],
    })
    vi.stubGlobal('window', { desktopApi: { saveWorkbookEdits } })
    const ctx = {
      univerRef: { current: runtime },
      lazyWorkbookRef: { current: state },
      setMessage: () => {},
      openLazyWorkbook: () => {},
      stashViewRestore: () => {},
    } as SaveContext

    expect(await handleSave(ctx, 'save')).toMatchObject({ ok: true })
    expect(saveWorkbookEdits.mock.calls.map(([request]) => request.definedNamesState)).toEqual([
      null,
      {
        names: [
          { name: 'Total', formula: 'Data!$A$1' },
          { name: 'Local', formula: 'Notes!$B$2', sheetIndex: 0 },
        ],
        preserveNames: [
          { name: 'Total', sheetIndex: 2 },
          { name: 'Total', sheetIndex: 0 },
        ],
      },
    ])
  })
})
