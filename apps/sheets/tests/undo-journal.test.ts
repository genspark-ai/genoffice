import { describe, expect, it } from 'vitest'
import { createEditJournal, recordSetRangeValues } from '../src/renderer/edit-journal'
import { carriableSuffix } from '../src/renderer/undo-carry'
import {
  attachJournalBefore,
  rememberJournalBefore,
  restoreJournalBefore,
} from '../src/renderer/undo-journal'
import type { LazyWorkbookState } from '../src/renderer/univer-state'

const SHEET = 'sheet-1'
const SET = 'sheet.mutation.set-range-values'

function workbook(overrides: Partial<Record<string, unknown>> = {}) {
  return {
    formulaMode: false,
    file: { sessionId: 'session-1' },
    editJournal: createEditJournal(),
    loadedRanges: new Map([[SHEET, { startRow: 0, endRow: 9, startColumn: 0, endColumn: 9 }]]),
    formulaText: new Map(),
    sharedFormulaGroups: new Map(),
    ...overrides,
  } as unknown as LazyWorkbookState
}

/** A write and its undo, as the grid sees them; `old` is what the grid held. */
function write(state: LazyWorkbookState, row: number, value: string, old: unknown = null) {
  const redo = { subUnitId: SHEET, cellValue: { [row]: { 0: { v: value } } } }
  const undo = { subUnitId: SHEET, cellValue: { [row]: { 0: old } } }
  rememberJournalBefore(state, redo)
  recordSetRangeValues(state.editJournal, SHEET, redo.cellValue)
  const item = {
    redoMutations: [{ id: SET, params: redo }],
    undoMutations: [{ id: SET, params: undo }],
  }
  attachJournalBefore(state, item)
  return { item, undo }
}

function undoWrite(state: LazyWorkbookState, undo: ReturnType<typeof write>['undo']) {
  recordSetRangeValues(state.editJournal, SHEET, undo.cellValue)
  restoreJournalBefore(state, undo)
}

const journaled = (state: LazyWorkbookState, key: string) =>
  state.editJournal.cells.get(SHEET)?.get(key)

describe('undo of a cell write on a streamed workbook', () => {
  it('leaves nothing to save for a row the grid never held', () => {
    const state = workbook()
    const { undo } = write(state, 500, 'pasted')
    undoWrite(state, undo)
    expect(state.editJournal.cells.has(SHEET)).toBe(false)
  })

  it('goes back one write at a time', () => {
    const state = workbook()
    const first = write(state, 500, 'first')
    const second = write(state, 500, 'second')
    undoWrite(state, second.undo)
    expect(journaled(state, '500:0')?.value).toBe('first')
    undoWrite(state, first.undo)
    expect(journaled(state, '500:0')).toBeUndefined()
  })

  it('does not apply the old journal to the session a save opened', () => {
    const state = workbook()
    const { undo } = write(state, 2, 'pasted', { v: 'old' })
    const saved = workbook({ file: { sessionId: 'session-2' } })
    undoWrite(saved, undo)
    expect(journaled(saved, '2:0')?.value).toBe('old')
  })

  it('carries a step over a save only when the grid held all of it', () => {
    const state = workbook({
      formulaText: new Map([[SHEET, new Map([['3:0', 'A1*2']])]]),
    })
    const carried = (row: number) => {
      const { item } = write(state, row, 'pasted', { v: 'old' })
      return carriableSuffix([{ unitID: 'unit', ...item }]).length
    }
    expect(carried(2)).toBe(1) // loaded value
    expect(carried(3)).toBe(0) // formula the grid holds only as its result
    expect(carried(500)).toBe(0) // unloaded row
  })

  it('keeps the formula of a cell that a fully loaded workbook shows as its result', () => {
    // =Rate*2 in the file, 8 in the grid
    const state = workbook({
      formulaMode: true,
      formulaText: new Map([[SHEET, new Map([['3:0', '=Rate*2']])]]),
    })
    const { undo } = write(state, 3, 'typed', { v: 8 })
    expect(journaled(state, '3:0')?.value).toBe('typed')
    undoWrite(state, undo)
    expect(journaled(state, '3:0')).toBeUndefined()
  })

  it('carries every step of a fully loaded workbook over a save', () => {
    const state = workbook({ formulaMode: true })
    const { item } = write(state, 500, 'pasted', { v: 'old' })
    expect(carriableSuffix([{ unitID: 'unit', ...item }])).toHaveLength(1)
  })
})
