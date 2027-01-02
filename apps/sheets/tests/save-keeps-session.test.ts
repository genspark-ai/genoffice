/**
 * The periodic AutoSave writes cell edits to the file and leaves the open
 * workbook alone: no reopen, so the grid is not rebuilt and a cell editor
 * opened during the save survives. The journal stays (the session's save base
 * is still the file as opened) and reads as saved until it changes.
 */
import { beforeEach, describe, expect, it, vi } from 'vitest'
import { handleSave, type SaveContext } from '../src/renderer/save-actions'
import {
  captureJournalFlush,
  commitJournalFlush,
  createEditJournal,
  journalHasEdits,
  journalSize,
  recordBulkConstantFill,
  recordFilterChange,
  recordSetRangeValues,
  type EditJournal,
} from '../src/renderer/edit-journal'

const saveWorkbookEdits = vi.fn()
const writeWorkbookRecovery = vi.fn()

beforeEach(() => {
  saveWorkbookEdits.mockReset()
  writeWorkbookRecovery.mockReset().mockResolvedValue({ ok: true })
  ;(globalThis as unknown as { window: unknown }).window = {
    desktopApi: { saveWorkbookEdits, writeWorkbookRecovery },
  }
})

function flushed(journal: EditJournal): void {
  const flush = captureJournalFlush(journal)
  if (flush === null) throw new Error('journal is not cells-only')
  commitJournalFlush(journal, flush)
}

describe('a flushed journal', () => {
  it('reads as saved while it stays exactly as written', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'a' } }, 1: { 0: { v: 'b' } } })
    expect(journalSize(journal)).toBe(2)
    flushed(journal)
    expect(journalSize(journal)).toBe(0)
    expect(journalHasEdits(journal)).toBe(true)
  })

  it('a new cell makes the whole journal unsaved again', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'a' } } })
    flushed(journal)
    recordSetRangeValues(journal, 'sheet-1', { 1: { 0: { v: 'b' } } })
    expect(journalSize(journal)).toBe(2)
  })

  it('a re-edit of a written cell is unsaved although the count is the same', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'a' } } })
    flushed(journal)
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'changed' } } })
    expect(journalSize(journal)).toBe(1)
  })

  it('an edit that is undone leaves the journal saved again', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'a' } } })
    flushed(journal)
    recordSetRangeValues(journal, 'sheet-1', { 1: { 0: { v: 'b' } } })
    expect(journalSize(journal)).toBe(2)
    journal.cells.get('sheet-1')?.delete('1:0')
    expect(journalSize(journal)).toBe(0)
  })

  it('a change outside the cells is unsaved', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'a' } } })
    flushed(journal)
    recordFilterChange(journal, 'sheet-1')
    expect(journalSize(journal)).toBe(2)
  })

  it('a fill counts like a cell', () => {
    const journal = createEditJournal()
    recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 0,
      endRow: 9,
      startColumn: 0,
      endColumn: 0,
      value: 1,
    })
    flushed(journal)
    expect(journalSize(journal)).toBe(0)
    recordBulkConstantFill(journal, {
      sheetId: 'sheet-1',
      startRow: 0,
      endRow: 9,
      startColumn: 1,
      endColumn: 1,
      value: 2,
    })
    expect(journalSize(journal)).toBe(2)
  })

  it('is not captured when the journal holds more than cells', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'a' } } })
    recordFilterChange(journal, 'sheet-1')
    expect(captureJournalFlush(journal)).toBeNull()
  })
})

describe('handleSave with keepSession', () => {
  function setup(journal: EditJournal, file: { unsavedNew?: boolean } = {}) {
    const state = {
      editJournal: journal,
      recalc: {
        timer: null,
        generation: 0,
        failed: false,
        formulaCells: new Map(),
        overlay: new Map(),
      },
      flags: { preloadComplete: true },
      file: {
        sessionId: '11111111-1111-4111-8111-111111111111',
        needsSaveAs: false,
        restoredFromRecovery: false,
        ...file,
      },
    }
    const lazyWorkbookRef = { current: state }
    const setPendingEdits = vi.fn()
    const openLazyWorkbook = vi.fn(async () => true)
    const ctx: SaveContext = {
      univerRef: { current: null },
      stashViewRestore: () => {},
      lazyWorkbookRef: lazyWorkbookRef as never,
      setMessage: () => {},
      setPendingEdits,
      openLazyWorkbook,
    }
    return { ctx, setPendingEdits, openLazyWorkbook }
  }
  const autoSave = (ctx: SaveContext) => handleSave(ctx, 'save', true, undefined, undefined, 'keep')
  const kept = { canceled: false, sessionKept: true, touchedEntries: [] }

  it('asks the main process to keep the session and does not reopen', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'typed' } } })
    const { ctx, setPendingEdits, openLazyWorkbook } = setup(journal)
    saveWorkbookEdits.mockResolvedValue(kept)
    await expect(autoSave(ctx)).resolves.toMatchObject({ ok: true })
    expect(saveWorkbookEdits.mock.calls[0]?.[0]).toMatchObject({ keepSession: true })
    expect(openLazyWorkbook).not.toHaveBeenCalled()
    expect(setPendingEdits).toHaveBeenLastCalledWith(0)
    expect(journal.cells.get('sheet-1')?.get('0:0')?.value).toBe('typed')
  })

  it('a cell committed while the save is in flight stays unsaved', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'typed' } } })
    const { ctx, setPendingEdits } = setup(journal)
    saveWorkbookEdits.mockImplementation(async () => {
      recordSetRangeValues(journal, 'sheet-1', { 1: { 0: { v: 'late' } } })
      return kept
    })
    await autoSave(ctx)
    expect(setPendingEdits).toHaveBeenLastCalledWith(2)
  })

  it('the next save replays the whole journal, the written cells included', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'first' } } })
    const { ctx } = setup(journal)
    saveWorkbookEdits.mockResolvedValue(kept)
    await autoSave(ctx)
    recordSetRangeValues(journal, 'sheet-1', { 1: { 0: { v: 'second' } } })
    await autoSave(ctx)
    const edits = saveWorkbookEdits.mock.calls[1]?.[0].edits as { value: unknown }[]
    expect(edits.map((edit) => edit.value)).toEqual(['first', 'second'])
  })

  it('with nothing changed since, neither an AutoSave nor a manual save writes again', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'typed' } } })
    const { ctx } = setup(journal)
    saveWorkbookEdits.mockResolvedValue(kept)
    await autoSave(ctx)
    await expect(autoSave(ctx)).resolves.toMatchObject({ ok: false, reason: 'no-edits' })
    await expect(handleSave(ctx, 'save')).resolves.toMatchObject({ ok: false, reason: 'no-edits' })
    await expect(handleSave(ctx, 'recovery')).resolves.toMatchObject({ ok: false })
    expect(saveWorkbookEdits).toHaveBeenCalledTimes(1)
    expect(writeWorkbookRecovery).not.toHaveBeenCalled()
  })

  it('writes the file again when everything an AutoSave wrote is undone', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'typed' } } })
    const { ctx } = setup(journal)
    saveWorkbookEdits.mockResolvedValue(kept)
    await autoSave(ctx)
    journal.cells.delete('sheet-1') // what undo-journal.ts does
    expect(journalSize(journal)).toBe(1)
    await expect(autoSave(ctx)).resolves.toMatchObject({ ok: true })
    expect(saveWorkbookEdits.mock.calls[1]?.[0]).toMatchObject({ edits: [], keepSession: true })
    expect(journalSize(journal)).toBe(0)
    await expect(autoSave(ctx)).resolves.toMatchObject({ ok: false, reason: 'no-edits' })
  })

  it('a new workbook can still be saved when an AutoSave has left nothing to write', async () => {
    const { ctx } = setup(createEditJournal(), { unsavedNew: true })
    saveWorkbookEdits.mockResolvedValue({ canceled: true })
    await handleSave(ctx, 'save', false, undefined, undefined, 'keep')
    expect(saveWorkbookEdits.mock.calls[0]?.[0]).toMatchObject({ mode: 'save-as', edits: [] })
    expect(saveWorkbookEdits.mock.calls[0]?.[0]).not.toHaveProperty('keepSession')
    await expect(autoSave(ctx)).resolves.toMatchObject({ ok: false, reason: 'no-edits' })
    expect(saveWorkbookEdits).toHaveBeenCalledTimes(1)
  })

  it('a caller that reads the session next gets the written edits saved again and reopened', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'typed' } } })
    const { ctx, openLazyWorkbook } = setup(journal)
    saveWorkbookEdits.mockResolvedValueOnce(kept).mockResolvedValueOnce({
      canceled: false,
      file: { sessionId: '22222222-2222-4222-8222-222222222222', sha256: 'b' },
    })
    await autoSave(ctx)
    await handleSave(ctx, 'save', true, undefined, undefined, 'reopen')
    expect(saveWorkbookEdits).toHaveBeenCalledTimes(2)
    expect(openLazyWorkbook).toHaveBeenCalledTimes(1)
  })

  it('marks the file already carries do not force the reopen; changed marks do', async () => {
    const marks = [{ sheetName: 'Sheet1', marks: [] }]
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'typed' } } })
    const { ctx } = setup(journal)
    saveWorkbookEdits.mockResolvedValue(kept)
    await autoSave({ ...ctx, redactionStates: () => marks, redactionsPending: () => false })
    expect(saveWorkbookEdits.mock.calls[0]?.[0]).toMatchObject({ keepSession: true })
    recordSetRangeValues(journal, 'sheet-1', { 1: { 0: { v: 'more' } } })
    await autoSave({ ...ctx, redactionStates: () => marks, redactionsPending: () => true })
    expect(saveWorkbookEdits.mock.calls[1]?.[0]).not.toHaveProperty('keepSession')
  })

  it('a save with more than cell edits goes through the reopen', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'typed' } } })
    journal.hyperlinks.set('sheet-1', new Map([['0:0', 'https://example.com']]))
    const { ctx, openLazyWorkbook } = setup(journal)
    saveWorkbookEdits.mockResolvedValue({
      canceled: false,
      file: { sessionId: '22222222-2222-4222-8222-222222222222', sha256: 'b' },
    })
    await autoSave(ctx)
    expect(saveWorkbookEdits.mock.calls[0]?.[0]).not.toHaveProperty('keepSession')
    expect(openLazyWorkbook).toHaveBeenCalledTimes(1)
  })

  it('keeps a cell-only Save interactive without reopening over the next edit', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'first' } } })
    const { ctx, openLazyWorkbook } = setup(journal)
    saveWorkbookEdits.mockResolvedValue(kept)
    await handleSave(ctx, 'save', false, undefined, undefined, 'keep')
    const request = saveWorkbookEdits.mock.calls[0]?.[0]
    expect(request).toMatchObject({ mode: 'save', keepSession: true })
    expect(request).not.toHaveProperty('quiet')
    expect(openLazyWorkbook).not.toHaveBeenCalled()
    expect(journalSize(journal)).toBe(0)
  })

  it('a save without an explicit keep request still reopens', async () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', { 0: { 0: { v: 'typed' } } })
    const { ctx, openLazyWorkbook } = setup(journal)
    saveWorkbookEdits.mockResolvedValue({
      canceled: false,
      file: { sessionId: '22222222-2222-4222-8222-222222222222', sha256: 'b' },
    })
    await handleSave(ctx, 'save')
    expect(saveWorkbookEdits.mock.calls[0]?.[0]).not.toHaveProperty('keepSession')
    expect(openLazyWorkbook).toHaveBeenCalledTimes(1)
  })
})
