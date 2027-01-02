/**
 * A streamed workbook's grid holds only the cells around the viewport, and
 * formula cells there as their results. The values Univer keeps for undo are
 * therefore blank for unloaded rows and lack formulas, and journaling them
 * would save that loss. The undo of a cell write instead puts the edit journal
 * back to what it was before the write.
 *
 * A fully loaded workbook has such results too: of a formula with a defined name,
 * with a function the engine lacks, or of a list that Excel spilled.
 *
 * A save starts a new session whose file holds the written cells, so that
 * journal state no longer applies: undo steps that need it are not carried
 * over the save (carriableSuffix).
 */
import { LocalUndoRedoService } from '@univerjs/core'
import { SetRangeValuesMutation } from '@univerjs/sheets'
import type { JournalEntry } from './edit-journal'
import type { LazyWorkbookState } from './univer-state'

interface JournalBefore {
  readonly sessionId: string
  readonly cells: Record<string, JournalEntry | null>
}

interface WriteParams {
  subUnitId?: string
  cellValue?: Record<string, Record<string, unknown>>
  journalBefore?: JournalBefore
  uncarriable?: boolean
}

/** Shifting rows, columns or sheets moves the journal's keys under us. */
const MOVES_CELLS = /\.mutation\.(insert|remove|move|reorder)-(row|col|range|sheet)/

/** Keyed by the params object of the write, until its undo step is pushed. */
const written = new WeakMap<object, JournalBefore>()

function keysOf(cellValue: WriteParams['cellValue']): string[] {
  return Object.entries(cellValue ?? {}).flatMap(([row, cells]) =>
    Object.keys(cells ?? {}).map((column) => `${row}:${column}`),
  )
}

/** Call before the write is journaled. */
export function rememberJournalBefore(state: LazyWorkbookState, params: object): void {
  const { subUnitId, cellValue } = params as WriteParams
  if (!subUnitId) return
  const journaled = state.editJournal.cells.get(subUnitId)
  const cells: Record<string, JournalEntry | null> = {}
  for (const key of keysOf(cellValue)) cells[key] = journaled?.get(key) ?? null
  written.set(params, { sessionId: state.file.sessionId, cells })
}

/** Call after the undo of a write is journaled. */
export function restoreJournalBefore(state: LazyWorkbookState, params: object): void {
  const { subUnitId, cellValue, journalBefore } = params as WriteParams
  if (!subUnitId || journalBefore?.sessionId !== state.file.sessionId) return
  const journaled = state.editJournal.cells.get(subUnitId) ?? new Map<string, JournalEntry>()
  for (const key of keysOf(cellValue)) {
    const before = journalBefore.cells[key]
    if (before) journaled.set(key, before)
    else if (before === null) journaled.delete(key)
  }
  if (journaled.size) state.editJournal.cells.set(subUnitId, journaled)
  else state.editJournal.cells.delete(subUnitId)
}

/** Whether the grid lacked something of this cell that the file has. */
function gridIsPartial(state: LazyWorkbookState, sheetId: string, key: string): boolean {
  const [row, column] = key.split(':').map(Number) as [number, number]
  const loaded = state.loadedRanges.get(sheetId)
  return (
    !loaded ||
    row < loaded.startRow ||
    row > loaded.endRow ||
    column < loaded.startColumn ||
    column > loaded.endColumn ||
    state.formulaText.get(sheetId)?.has(key) === true ||
    state.sharedFormulaGroups.get(sheetId)?.textAt(row, column) !== undefined
  )
}

interface UndoItem {
  undoMutations: { id: string; params?: unknown }[]
  redoMutations: { id: string; params?: unknown }[]
}

/** Moves what each write remembered onto the mutation that undoes it. */
export function attachJournalBefore(state: LazyWorkbookState, item: UndoItem): void {
  const before = new Map<string, Record<string, JournalEntry | null>>()
  let sessionId: string | undefined
  for (const { params } of item.redoMutations) {
    const entry = params ? written.get(params) : undefined
    if (!entry) continue
    sessionId = entry.sessionId
    const sheetId = (params as WriteParams).subUnitId!
    // the first write of a cell saw the state to go back to
    before.set(sheetId, { ...entry.cells, ...before.get(sheetId) })
  }
  if (!sessionId || item.redoMutations.some(({ id }) => MOVES_CELLS.test(id))) return
  for (const { id, params } of item.undoMutations) {
    if (id !== SetRangeValuesMutation.id || !params) continue
    const write = params as WriteParams
    const sheet = write.subUnitId ? before.get(write.subUnitId) : undefined
    if (!sheet) continue
    const keys = keysOf(write.cellValue).filter((key) => key in sheet)
    write.journalBefore = {
      sessionId,
      cells: Object.fromEntries(keys.map((key) => [key, sheet[key]!])),
    }
    write.uncarriable =
      !state.formulaMode && keys.some((key) => gridIsPartial(state, write.subUnitId!, key))
  }
}

let activeWorkbook: { readonly current: LazyWorkbookState | null } | null = null
let installed = false

export function installUndoJournal(lazyWorkbookRef: {
  readonly current: LazyWorkbookState | null
}): {
  dispose(): void
} {
  activeWorkbook = lazyWorkbookRef
  if (!installed) {
    installed = true
    // Patch the prototype: the injector hands out a lazy proxy, and Univer's
    // own commands call the real instance behind it (univer-state.ts).
    const proto = LocalUndoRedoService.prototype as unknown as {
      pushUndoRedo(item: UndoItem): void
    }
    const push = proto.pushUndoRedo
    proto.pushUndoRedo = function (this: unknown, item: UndoItem) {
      const state = activeWorkbook?.current
      if (state) attachJournalBefore(state, item)
      push.call(this, item)
    }
  }
  return {
    dispose() {
      if (activeWorkbook === lazyWorkbookRef) activeWorkbook = null
    },
  }
}
