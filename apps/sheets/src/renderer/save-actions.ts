/**
 * The ⌘S save flow: serializes the edit journal and Univer-owned states
 * (filters, CF, DV, notes, defined names) into one saveWorkbookEdits call,
 * with the two-phase split when structural changes entangle additions.
 * Extracted from App.tsx; the App component passes a SaveContext built fresh
 * per call so refs and state never go stale.
 */
import type { WorkbookFile, WorkbookFilterState, WorkbookSaveRequest } from '../shared/desktop-api'
import {
  carryLateJournalCells,
  isSheetRemoved,
  captureJournalFlush,
  commitJournalFlush,
  journalSize,
  snapshotJournalCells,
  type JournalCellSnapshot,
  toSaveChartEdits,
  toSaveBulkConstantFills,
  toSaveEdits,
  toSaveHyperlinkEdits,
  toSavePageSetupStates,
  toSavePivotAdds,
  toSaveSheetOps,
  toSaveSparklineAdds,
  toSaveStructuralOps,
  toSaveTableAdds,
  toSaveTableEdits,
  toSaveVisualAdds,
  toSaveVisualEdits,
  toSaveCellImageAdds,
  toSaveCellImageRemovals,
  undoneSinceFlush,
} from './edit-journal'
import {
  activeCsvSheet,
  cellPatternLookup,
  handleExportCsv,
  serializeActiveSheetCsv,
} from './csv-export'
import { lastEditsCalculated, settleFormulas } from './formula-settle'
import type { CellScalar, CellState } from '@genoffice/xlsx-gateway/domain/workbook.types'
import type { SheetRedactionState } from '@genoffice/xlsx-gateway/gateway/xlsx-redaction'
/// The slicerState member of a save request (zod: non-strict object shape).
type WorkbookSlicerSaveState = NonNullable<WorkbookSaveRequest['slicerState']>
import type { ExternalLinkOps } from '../shared/desktop-api'
import { isWriteRefused, SAVE_REFUSED_LABELS } from '@genoffice/ui'
import { formatAddress } from '@genoffice/xlsx-gateway/domain/cell-address'
import { isErrorResult, verifiedFormulaValues } from './formula-values'
import { COORDINATE_SHIFTING_OPS } from './formula-cached-fallback'
import { getLang, t } from './i18n/locale'
import { abortStagedEditsTransfer, stageEditsForSave, type StagedEdits } from './save-edits-staging'
import { EXCEL_MAX_ROW_HEIGHT_PT } from './axis-size-limit'
import { captureWorkbookView, type WorkbookView } from './save-view-carry'
import { viewPositionStates, withViewPositions } from './sheet-view-position'
import { showToast } from './toast-bus'
import { captureUndoCarry, hasPendingUndoCarry, stashUndoCarry } from './undo-carry'
import {
  collectCfStates,
  collectDefinedNamesState,
  collectDvStates,
  collectFilterStates,
  collectNoteStates,
  modelCellValue,
  recalcResultKeepsCache,
} from './univer-sync'
import type { LazyWorkbookState, PinnedClosureCell, UniverRuntime } from './univer-state'

/** The App refs/state the save flow needs; built fresh per call. */
export interface SaveContext {
  univerRef: { readonly current: UniverRuntime | null }
  lazyWorkbookRef: { readonly current: LazyWorkbookState | null }
  setMessage: (message: string) => void
  /** `continueChat`: the reopen is a session swap over the same document, so
      the AI conversation carries on rather than rehydrating from the store. */
  openLazyWorkbook: (
    opened: WorkbookFile,
    opts?: { continueChat?: boolean; onInitialRangeLoaded?: () => void },
  ) => void | Promise<boolean>
  /** pending-edit badge; the reopen resets it to 0 before late edits are carried over */
  setPendingEdits?: (count: number) => void
  /** live cell readout, for the cached values of formulas an MCP batch wrote (optional in tests) */
  readCells?: (addresses: string[], sheetId: string) => Record<string, CellState>
  /**
   * The cells the reader withheld from the model, keyed by sheet name as the
   * package part is. A save carries them even when nothing else is pending: a
   * workbook whose only change is a newly withheld cell is still one that has
   * to be written, and a save that dropped the marks would leave the file
   * claiming nothing is hidden.
   */
  redactionStates?: () => readonly SheetRedactionState[] | null
  /** The marks differ from the ones the file was opened with. */
  redactionsPending?: () => boolean
  /**
   * Slicer panels to persist as OOXML parts on this save, null when the
   * session changed nothing slicer-related (any file parts stay
   * byte-identical). Like redactionStates it can be the only change pending.
   * Timelines are session-only and never ride a save.
   */
  slicerState?: (() => WorkbookSlicerSaveState | null) | undefined
  /** External-link breaks and source retargets pending this save (the links
      panel). Consumed with the save that carries them; the caller clears the
      pending state once the save settles. */
  externalLinkOps?: () => ExternalLinkOps | null
  /** Saving swaps the session and reinstalls the workbook, which resets the
      view to the first sheet's A1 — stash where the user was so the
      reinstall lands there instead. */
  stashViewRestore: (view: WorkbookView | null) => void
}

/// CSV files whose "keep this format?" question was already answered with
/// "Continue as CSV" — asked once per file, like modern Excel's banner.
const confirmedCsvSaves = new Set<string>()

/// One formula cell's value the recalc overlay contributes to a save request.
export type RecalculatedFormulaValue = {
  sheetId: string
  row: number
  column: number
  value: string | number | boolean | null | { error: string }
}

/// Recalculated formula results: the engine's values are on screen but
/// deliberately kept out of the journal (they must not become literals). A save
/// sends them separately so it refreshes each formula cell's cached `<v>`,
/// keeping its `<f>`.
///
/// A journaled formula is excluded: the overlay may still hold the previous
/// formula's result when the user saves immediately after entering a
/// replacement. A sheet whose run kept any cached value is excluded wholesale:
/// the engine evaluated an incomplete model there, so a dependent of the gap may
/// carry a clean wrong value (IFERROR over an unsupported precedent collapses to
/// its literal); the file's own cached results stay, and fullCalcOnLoad already
/// asks Excel to recalculate the session's edits on open.
function formulaValueEntry(
  state: LazyWorkbookState,
  sheetId: string,
  key: string,
  cell: PinnedClosureCell,
): RecalculatedFormulaValue | null {
  // #ERROR! is IronCalc's own failure, never a value Excel would cache.
  if (cell.v === undefined || cell.v === '#ERROR!') return null
  if (state.editJournal.cells.get(sheetId)?.get(key)?.formula !== undefined) return null
  const [row, column] = key.split(':').map(Number)
  if (row === undefined || column === undefined) return null
  const value = cell.isError && typeof cell.v === 'string' ? { error: cell.v } : cell.v
  return { sheetId, row, column, value }
}

/**
 * The formula caches a save refreshes from the external-links panel's overlay:
 * a fresh sidecar computation, kept out of the engine overlay so an incomplete
 * engine run cannot release it. These are pending work of their own — a save
 * with nothing else to write still has to write them.
 */
function externalLinkFormulaValues(state: LazyWorkbookState): RecalculatedFormulaValue[] {
  const values: RecalculatedFormulaValue[] = []
  for (const [sheetId, cells] of state.recalc?.externalOverlay ?? []) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    for (const [key, cell] of cells) {
      const entry = formulaValueEntry(state, sheetId, key, cell)
      if (entry !== null) values.push(entry)
    }
  }
  return values
}

/** How many external-link formula caches a save would write (see handleSave's total). */
export function externalLinkFormulaValueCount(state: LazyWorkbookState): number {
  return externalLinkFormulaValues(state).length
}

export function recalculatedFormulaValues(state: LazyWorkbookState): RecalculatedFormulaValue[] {
  // keyed sheet|row:column so an external-link value overrides an engine value
  // for the same cell: the panel's sidecar computation is the fresh one
  const values = new Map<string, RecalculatedFormulaValue>()
  const add = (entry: RecalculatedFormulaValue) =>
    values.set(entry.sheetId + '|' + entry.row + ':' + entry.column, entry)
  for (const [sheetId, cells] of state.recalc?.overlay ?? []) {
    if (isSheetRemoved(state.editJournal, sheetId) || state.recalc?.incompleteRuns?.has(sheetId)) {
      continue
    }
    for (const [key, cell] of cells) {
      const entry = formulaValueEntry(state, sheetId, key, cell)
      if (entry !== null) add(entry)
    }
  }
  for (const entry of externalLinkFormulaValues(state)) add(entry)
  return [...values.values()]
}

/// One entry per cell, the last list's value winning: callers order their
/// lists freshest-last (overlay < live comparison < verified journal reads).
function dedupeFormulaValues(values: RecalculatedFormulaValue[]): RecalculatedFormulaValue[] {
  const byCell = new Map<string, RecalculatedFormulaValue>()
  for (const value of values) {
    byCell.set(value.sheetId + '|' + value.row + ':' + value.column, value)
  }
  return [...byCell.values()]
}

/// How many non-journal formula cells one save compares against its file
/// cache. Journal-owned cells are always read. The cap exists for streamed
/// giants, where the overlay and fullCalcOnLoad already carry the fresh
/// values and reading half a million cells would outgrow the benefit.
const CACHE_COMPARE_MAX = 50_000

/// Numbers agree within a relative tolerance: a file saved by another engine
/// can differ in the last ulp of a transcendental result, and rewriting the
/// sheet for that is noise no reader would ever see. A real change (6 → 10)
/// sits orders of magnitude outside it.
function agreesWithCache(cache: string | number | boolean, live: CellScalar): boolean {
  if (typeof cache === 'number' && typeof live === 'number') {
    if (!Number.isFinite(live)) return false
    return Math.abs(cache - live) <= 1e-9 * Math.max(1, Math.abs(cache), Math.abs(live))
  }
  return cache === live
}

/**
 * One cell a save reads live: the key the caller works with ('row:col'), the
 * A1 address the reader takes, and the file cache to compare against when the
 * cell is a comparison cell (journal reads carry none: they always
 * contribute).
 */
interface PendingFormulaRead {
  readonly key: string
  readonly address: string
  readonly row: number
  readonly column: number
  readonly cache?: string | number | boolean
}

/**
 * The A1 address and coordinates of a 'row:col' key.
 *
 * The live read speaks A1: the app's cell reader parses every address it is
 * handed and throws on anything else, so a 'row:col' key would take the
 * whole sheet's read down with it — and the read is caught, so the sheet
 * would silently contribute nothing.
 */
function locateKey(key: string): { address: string; row: number; column: number } | null {
  const [rowText, columnText] = key.split(':')
  const row = Number(rowText)
  const column = Number(columnText)
  if (!Number.isInteger(row) || !Number.isInteger(column) || row < 0 || column < 0) return null
  return { address: formatAddress(row, column), row, column }
}

/// The height an auto-mode row shows, in points; undefined when the row is
/// fixed or at the sheet default (the grid never fits a row below it).
function fittedRowHeightPt(
  runtime: UniverRuntime | null,
  sheetId: string,
  row: number,
): number | undefined {
  const sheet = runtime?.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sheetId)?.getSheet()
  const data = sheet?.getRowManager().getRow(row)
  if (!sheet || !data || data.ia === 0) return undefined
  const pixels = typeof data.ah === 'number' && data.ah > 0 ? data.ah : data.h
  if (typeof pixels !== 'number' || pixels <= sheet.getConfig().defaultRowHeight) return undefined
  return Math.min(Math.round(pixels * 0.75 * 100) / 100, EXCEL_MAX_ROW_HEIGHT_PT)
}

/**
 * True when the sheet saw a row/column renumbering op. The formula text is
 * then in file coordinates while the cached values and the live grid are in
 * screen coordinates, so the two cannot be paired up (see univer-sync.ts).
 */
function hasCoordinateShift(state: LazyWorkbookState, sheetId: string): boolean {
  const ops = state.editJournal.structuralOps.get(sheetId)
  return ops !== undefined && ops.some((op) => COORDINATE_SHIFTING_OPS.has(op.kind))
}

/**
 * The formula text of a cell: its own, or the shared group's (a follower
 * carries no text of its own) — the same resolution the recalc overlay uses.
 */
function formulaTextOf(
  state: LazyWorkbookState,
  sheetId: string,
  pending: PendingFormulaRead,
): string | undefined {
  return (
    state.formulaText.get(sheetId)?.get(pending.key) ??
    state.sharedFormulaGroups.get(sheetId)?.textAt(pending.row, pending.column)
  )
}

/**
 * Cache refreshes the recalc overlay cannot contribute, read from the live
 * model at save time (genoffice#2466). In closure 'idle' — the full-load path
 * where Univer's own engine computes every formula — no sidecar recalc ever
 * runs, so until now a formula typed into the grid was saved as text alone
 * (the journal deliberately drops the engine's `fromFormula` results) and a
 * dependent kept the cached `<v>` from before its precedent's edit. Two kinds:
 *
 * - journal-owned formula cells, read unconditionally: the journal is the
 *   freshest definition of their content and carries no computed value;
 * - every other formula cell the session knows (`formulaText`) whose live
 *   value disagrees with the file cache it streamed in under — transitive
 *   dependents included, since the comparison replaces a dependency graph.
 *
 * Guards keep the comparison from writing anything dubious: the model must
 * still carry the cell's formula (a withheld or mid-commit cell answers
 * without one), the file cache must be known (unknown means the session never
 * saw the cell's saved form — streaming gap or the cache cap), cells the
 * recalc or external-link overlays already contribute are skipped, and the
 * engine's own verdicts the overlay path refuses to trust (`#NAME?` for a
 * function the engine lacks, a blank or an error before any edit) never
 * replace Excel's own cached value.
 *
 * A sheet whose rows or columns moved is skipped whole: its formula text is
 * in file coordinates while its cache and its live grid are in screen
 * coordinates, so the comparison would pair up the wrong cells.
 */
export function liveFormulaCacheValues(
  state: LazyWorkbookState,
  read: (addresses: string[], sheetId: string) => Record<string, CellState>,
): RecalculatedFormulaValue[] {
  const journalCells = new Map<string, Set<string>>()
  const journalFormulaCells = new Map<string, string[]>()
  // Once content changed anywhere, a computed blank or error over the file's
  // cache may be the true result of the new inputs: dependents live on other
  // sheets too, so the flag is workbook-wide like the recalc overlay's.
  let hasEdits = false
  for (const [sheetId, cells] of state.editJournal.cells) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    let owned = journalCells.get(sheetId)
    if (!owned) {
      owned = new Set()
      journalCells.set(sheetId, owned)
    }
    for (const [key, entry] of cells) {
      owned.add(key)
      if (entry.hasValue || entry.formula !== undefined) hasEdits = true
      if (entry.formula !== undefined) {
        const formulas = journalFormulaCells.get(sheetId)
        if (formulas) formulas.push(key)
        else journalFormulaCells.set(sheetId, [key])
      }
    }
  }

  // sheet → the cells to read, with the file cache to compare against when
  // the cell is a comparison cell (journal reads carry none: they always
  // contribute)
  const reads = new Map<string, PendingFormulaRead[]>()
  const queue = (sheetId: string, key: string, cache?: string | number | boolean): void => {
    const at = locateKey(key)
    if (at === null) return
    const pending: PendingFormulaRead = cache === undefined ? { key, ...at } : { key, ...at, cache }
    const list = reads.get(sheetId)
    if (list) list.push(pending)
    else reads.set(sheetId, [pending])
  }
  for (const [sheetId, keys] of journalFormulaCells) {
    for (const key of keys) queue(sheetId, key)
  }
  let compared = 0
  compare: for (const [sheetId, cells] of state.formulaText) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    // The formula text is in file coordinates after a row/column shift while
    // the cache and the live grid are in screen coordinates: comparing them
    // would read (and rewrite) the wrong cells.
    if (hasCoordinateShift(state, sheetId)) continue
    const cached = state.cachedFormulaValues.get(sheetId)
    if (!cached) continue
    const owned = journalCells.get(sheetId)
    const overlay = state.recalc?.overlay.get(sheetId)
    const external = state.recalc?.externalOverlay.get(sheetId)
    for (const key of cells.keys()) {
      if (owned?.has(key)) continue
      // the overlays already contribute these cells to the save
      if (overlay?.has(key) || external?.has(key)) continue
      const cache = cached.get(key)
      if (cache === undefined) continue
      if (compared >= CACHE_COMPARE_MAX) break compare
      compared++
      queue(sheetId, key, cache)
    }
  }

  const values: RecalculatedFormulaValue[] = []
  for (const [sheetId, pending] of reads) {
    let cells: Record<string, CellState>
    try {
      cells = read(
        pending.map((entry) => entry.address),
        sheetId,
      )
    } catch {
      continue
    }
    for (const entry of pending) {
      const cell = cells[entry.address]
      // no formula in the model: a withheld cell (redactions answer without
      // one), a cell mid-commit, or a formula already replaced
      if (!cell || cell.formula === undefined) continue
      const live = modelCellValue(cell)
      // `#ERROR!` is IronCalc's own failure, never a value Excel would cache
      if (live === null || live === undefined || live === '#ERROR!') continue
      if (entry.cache !== undefined) {
        if (agreesWithCache(entry.cache, live)) continue
        // The guards the recalc overlay applies to a sidecar result (see
        // univer-sync.ts): a verdict that only means "the engine cannot
        // compute this" must not replace Excel's own cached value.
        const formatted = typeof live === 'string' ? live : String(live)
        const formulaText = formulaTextOf(state, sheetId, entry)
        if (recalcResultKeepsCache(formatted, formulaText, entry.cache, hasEdits)) continue
      }
      values.push({
        sheetId,
        row: entry.row,
        column: entry.column,
        value: isErrorResult(live) ? { error: live } : live,
      })
    }
  }
  return values
}

/** What a save actually did — the MCP bridge needs the outcome, fire-and-forget callers ignore it. */
export interface SaveOutcome {
  ok: boolean
  /** absolute path of the written file when ok */
  path?: string
  /** the main-process refusal, verbatim, when the save request itself failed */
  error?: string
  /**
   * `'no-edits'`: nothing was pending, so no save request was made. Callers
   * that only need the disk to match the grid (the external-links panel's
   * pre-Update save) treat this as a no-op success; every other caller keeps
   * treating it as a failed save.
   */
  reason?: 'no-edits'
}

/**
 * mode 'recovery': assemble the very same payload but hand it to the
 * crash-recovery writer instead of the save pipeline — no dialogs, no status
 * messages, no session swap, the opened file untouched.
 *
 * explicitTarget: MCP save_sheet — a dialog-free Save As to an exact path
 * (main enforces the overwrite policy; the request carries it). Callers pass
 * mode 'save-as' with it.
 */
export async function handleSave(
  ctx: SaveContext,
  mode: 'save' | 'save-as' | 'recovery',
  quiet = false,
  explicitTarget?: { path: string; overwrite: boolean },
  defaultName?: string,
  /// 'keep' (AutoSave and Save from the grid): write the file but leave the open
  /// workbook as it is where the save allows it, so the grid is not rebuilt
  /// under the reader. 'reopen': the caller reads the session next, so edits
  /// such an AutoSave left in the journal are written again and the session
  /// reopened over them.
  session?: 'keep' | 'reopen',
): Promise<SaveOutcome> {
  const state = ctx.lazyWorkbookRef.current
  if (mode !== 'recovery') {
    // Ctrl+S right after an entry: without this, the file gets the results from
    // before it, and the window reads them back from the file.
    await lastEditsCalculated(ctx.univerRef.current)
    if (ctx.lazyWorkbookRef.current !== state) return { ok: false }
  }
  // Captured at save start (the Ctrl+S moment): the post-save session swap
  // reinstalls the workbook and would otherwise bounce the view to A1.
  const viewAtSave = captureWorkbookView(ctx.univerRef.current)
  if (!state) {
    if (mode !== 'recovery') ctx.setMessage(t('appDemoNoSave'))
    return { ok: false }
  }
  const edits = toSaveEdits(
    state.editJournal,
    (sheetId, row, column) =>
      ctx.univerRef.current?.univerAPI
        .getActiveWorkbook()
        ?.getSheetBySheetId(sheetId)
        ?.getSheet()
        .getComposedCellStyleByCellData(row, column, null).ht,
  )
  const cellsAtSave = snapshotJournalCells(state.editJournal)
  const flushAtSave = captureJournalFlush(state.editJournal)
  const unsavedInJournal = journalSize(state.editJournal)
  const bulkConstantFills = toSaveBulkConstantFills(state.editJournal)
  const structuralOps = toSaveStructuralOps(state.editJournal, (sheetId, row) =>
    fittedRowHeightPt(ctx.univerRef.current, sheetId, row),
  )
  const chartEdits = toSaveChartEdits(state.editJournal)
  const visualEdits = toSaveVisualEdits(state.editJournal)
  const visualAdditions = toSaveVisualAdds(state.editJournal)
  const cellImageAdditions = toSaveCellImageAdds(state.editJournal)
  const cellImageRemovals = toSaveCellImageRemovals(state.editJournal)
  const tableAdditions = toSaveTableAdds(state.editJournal)
  const tableEdits = toSaveTableEdits(state.editJournal)
  const pivotAdditions = toSavePivotAdds(state.editJournal)
  const sparklineAdditions = toSaveSparklineAdds(state.editJournal)
  const sheetOps = toSaveSheetOps(state.editJournal)
  const hyperlinkEdits = toSaveHyperlinkEdits(state.editJournal)
  let filterStates: WorkbookFilterState[]
  try {
    filterStates = collectFilterStates(ctx.univerRef.current, state)
  } catch (error: unknown) {
    const failed = error instanceof Error ? error.message : t('appFilterSnapshotFailed')
    ctx.setMessage(failed)
    if (mode !== 'recovery' && !quiet) showToast(failed, 'error')
    return { ok: false }
  }
  const cfStates = collectCfStates(ctx.univerRef.current, state)
  const dvStates = collectDvStates(ctx.univerRef.current, state)
  const sheetProtections = [...state.editJournal.sheetProtection]
    .filter(([sheetId]) => !isSheetRemoved(state.editJournal, sheetId))
    .map(([sheetId, desired]) => ({
      sheetId,
      protected: desired.protected,
      allow: desired.allow,
      password: desired.password,
      verified: true,
    }))
  const pageSetupStates = toSavePageSetupStates(state.editJournal)
  // Not pending work of their own: they ride whatever this save writes.
  const viewPositions = viewPositionStates(
    state.file,
    viewAtSave,
    new Set([
      ...structuralOps.map((ops) => ops.sheetId),
      ...pageSetupStates
        .filter((setup) => setup.frozenRows !== undefined || setup.frozenColumns !== undefined)
        .map((setup) => setup.sheetId),
    ]),
    sheetOps.some((op) => op.kind !== 'set-sheet-tab-color'),
  )
  const noteStates = collectNoteStates(ctx.univerRef.current, state)
  const pivotCacheRefreshPaths = [...state.editJournal.pivotCacheRefresh]
  // Output-area expansion after layout growth (location ref write-back); the
  // count folds into cacheRefresh.
  const pivotRefreshUpdates = [...state.editJournal.pivotRefreshUpdates].map(
    ([cachePath, update]) => ({
      cachePath,
      sheetId: update.sheetId,
      newOutputRef: update.newOutputRef,
      ...(update.relayout === undefined ? {} : { relayout: update.relayout }),
    }),
  )
  // Sheet ops rebuild workbook.xml's tab list, so the save needs the final
  // on-screen order.
  const sheetOrder =
    sheetOps.length === 0
      ? []
      : (ctx.univerRef.current?.univerAPI
          .getActiveWorkbook()
          ?.getSheets()
          .map((sheet) => sheet.getSheetId()) ?? [])
  const definedNamesState = collectDefinedNamesState(ctx.univerRef.current, state, sheetOrder)
  const workbookProtectionState =
    state.editJournal.workbookProtection.desired === null
      ? null
      : { lockStructure: state.editJournal.workbookProtection.desired }
  const protectedRangeStates = [...state.editJournal.protectedRangesDirty]
    .filter((sheetId) => !isSheetRemoved(state.editJournal, sheetId))
    .map((sheetId) => ({
      sheetId,
      ranges: (state.sheetProtectedRanges.get(sheetId) ?? []).map(({ name, sqref, password }) => ({
        name,
        sqref,
        ...(password ? { password } : {}),
      })),
    }))
  const themeState =
    state.editJournal.theme.colors === undefined && state.editJournal.theme.fonts === undefined
      ? null
      : {
          ...(state.editJournal.theme.colors === undefined
            ? {}
            : { colors: state.editJournal.theme.colors }),
          ...(state.editJournal.theme.fonts === undefined
            ? {}
            : { fonts: state.editJournal.theme.fonts }),
        }
  // Journaled formulas an MCP batch saw settle (see formula-values.ts) were left
  // out of the overlay above because it could be stale; their values are read
  // live here.
  const journaledValues = ctx.readCells ? verifiedFormulaValues(ctx.readCells) : []
  // The session's remaining formula cells, also read live at save time: a
  // formula typed into the grid reaches the journal without a value (the
  // engine's fromFormula results are dropped on purpose), and a dependent
  // keeps the cached value from before its precedent's edit — the recalc
  // overlay only covers the sidecar's streamed-mode windows, never the
  // engine-backed full-load path (genoffice#2466).
  const refreshedValues = ctx.readCells ? liveFormulaCacheValues(state, ctx.readCells) : []
  // freshest last: the overlay's sidecar windows < this save's live reads
  const formulaValues = dedupeFormulaValues([
    ...recalculatedFormulaValues(state),
    ...refreshedValues,
    ...journaledValues,
  ])
  // Withheld cells travel in a package part of their own, so they ride with
  // this save rather than in the journal. Copied into the request's own shape
  // so the renderer never hands main a readonly view of its state.
  const redactionStates =
    (ctx.redactionStates?.() ?? null)?.map((state) => ({
      sheetName: state.sheetName,
      marks: state.marks.map((mark) => ({ ...mark })),
    })) ?? null
  // read with the marks above: by the time the save decides, they may differ
  const redactionsUnchanged = ctx.redactionsPending?.() === false
  // Slicer panels only ride the save when the session changed something
  // slicer-related (create/edit/delete); null keeps every file part raw.
  const slicerState = ctx.slicerState?.() ?? null
  // External-link breaks/retargets are one-shot: the panel sets them, this
  // save carries them, and the caller clears them once it settles.
  const externalLinkOps = ctx.externalLinkOps?.() ?? null
  // The gateway fails closed when these additions ride with structural or
  // sheet changes (their coordinates entangle). Instead of bouncing the
  // user, hold them back and save in two sequential phases: structure
  // first, then the additions against the reopened session. Pre-existing
  // sheet ids are stable across saves (`sheet-<sheetId attr>`), so the
  // held ops stay addressable — ops on sheets created this session are
  // the exception and keep the explicit error.
  const sheetStructureOps = sheetOps.filter((op) => op.kind !== 'set-sheet-tab-color')
  const hasShifts = structuralOps.length > 0 || sheetStructureOps.length > 0
  const heldPivots = hasShifts ? pivotAdditions : []
  const heldTables = structuralOps.length > 0 ? tableAdditions : []
  // Only resizes pin coordinates; renames and style flags ride phase one.
  const heldTableEdits =
    structuralOps.length > 0 ? tableEdits.filter((edit) => edit.area !== undefined) : []
  const phaseOneTableEdits = tableEdits.filter((edit) => !heldTableEdits.includes(edit))
  const heldNames = hasShifts ? definedNamesState : null
  // Slicer parts address their host sheet by name; the same rename hazard as
  // pivots, so they ride phase two of a split save.
  const heldSlicerState = hasShifts ? slicerState : null
  const splitSave =
    heldPivots.length > 0 ||
    heldTables.length > 0 ||
    heldTableEdits.length > 0 ||
    heldNames !== null ||
    heldSlicerState !== null
  if (splitSave) {
    const addedSheetIds = state.editJournal.sheets.added
    const strandedHeld = [
      ...heldPivots.flatMap((pivot) => [pivot.sheetId, pivot.sourceSheetId]),
      ...heldTables.map((table) => table.sheetId),
      ...heldTableEdits.map((edit) => edit.sheetId),
    ].some((sheetId) => addedSheetIds.has(sheetId))
    if (strandedHeld) {
      if (mode !== 'recovery') {
        ctx.setMessage(t('appSaveHeldStranded'))
        if (!quiet) showToast(t('appSaveHeldStranded'), 'error')
      }
      return { ok: false }
    }
  }
  const total =
    edits.length +
    bulkConstantFills.length +
    structuralOps.length +
    chartEdits.length +
    sheetOps.length +
    filterStates.length +
    hyperlinkEdits.length +
    cfStates.length +
    dvStates.length +
    pageSetupStates.length +
    noteStates.length +
    pivotCacheRefreshPaths.length +
    sheetProtections.length +
    (definedNamesState === null ? 0 : 1) +
    (workbookProtectionState === null ? 0 : 1) +
    (themeState === null ? 0 : 1) +
    protectedRangeStates.length +
    visualAdditions.length +
    cellImageAdditions.length +
    cellImageRemovals.length +
    visualEdits.length +
    tableAdditions.length +
    tableEdits.length +
    pivotAdditions.length +
    sparklineAdditions.length +
    // A save with nothing else pending but newly withheld cells or a slicer
    // change is still a save: skipping it would drop the change.
    (redactionStates?.length ?? 0) +
    (slicerState === null ? 0 : 1) +
    // A link break/retarget is a file change on its own: the journal can be
    // clean (every referencing cell carries an error cache, so the literal
    // journal skips it) or only defined names may reference the link. Without
    // this the panel's ops would answer "No edits to save" and never reach
    // the file.
    (externalLinkOps === null ? 0 : 1) +
    // External-link values the panel applied are pending work too: without
    // this the post-Update save would be skipped as "no edits to save" and the
    // file would keep the old cached <v>s.
    externalLinkFormulaValueCount(state)
  // A restored crash-recovery session carries its changes in the workbook
  // bytes themselves, not the journal: a plain Save with nothing pending must
  // still write back to the original file (and clear the recovery copy).
  const restoreWriteBack = mode === 'save' && state.file.restoredFromRecovery === true
  // An unsaved new workbook's Save is its first Save As, journal or not: a
  // quiet AutoSave may already have moved the work into the backing file.
  const firstSaveAs = mode === 'save' && state.file.unsavedNew === true && !quiet
  const outsideJournalCells = total - edits.length - bulkConstantFills.length
  // An AutoSave that kept the session left its edits in the journal; with
  // nothing changed since, the file already has them.
  const unsaved = unsavedInJournal === 0 && session !== 'reopen' ? outsideJournalCells : total
  // Nothing to apply, but the file has edits that are undone since: the save
  // writes the opened file again, which is what this session still has.
  const takesBack = mode === 'save' && total === 0 && undoneSinceFlush(state.editJournal)
  if (unsaved === 0 && mode !== 'save-as' && !restoreWriteBack && !firstSaveAs && !takesBack) {
    // A quiet save is background work (autosave, the links panel's pre-Update
    // save): nothing to write is a no-op there, not a status message.
    if (mode !== 'recovery' && !quiet) ctx.setMessage(t('appNoEditsToSave'))
    return { ok: false, reason: 'no-edits' }
  }
  // CSV session: Save keeps the CSV identity — Excel's "keep this format?"
  // question once per file, then the active sheet rides the save request as
  // serialized CSV text for the main process to write back.
  let csvContent: string | undefined
  if (mode === 'save' && state.file.csvPath !== undefined) {
    const csvPath = state.file.csvPath
    // The format question comes BEFORE the full-load guard: a large streamed
    // session never reaches preloadComplete, so guarding first dead-ended ⌘S
    // forever ("wait for loading to finish") with the Save-As-.xlsx escape
    // hatch unreachable. Streamed sessions that insist on CSV still get the
    // message (and are asked again next time instead of being remembered).
    if (!confirmedCsvSaves.has(csvPath)) {
      const choice = await window.desktopApi.confirmCsvSave()
      if (choice === 'cancel') {
        ctx.setMessage(t('appSaveCanceled'))
        return { ok: false }
      }
      if (choice === 'xlsx') {
        return await handleSave(ctx, 'save-as', quiet, explicitTarget)
      }
      if (state.flags.preloadComplete) confirmedCsvSaves.add(csvPath)
    }
    if (!state.flags.preloadComplete) {
      ctx.setMessage(t('appCsvExportNeedsFullLoad'))
      return { ok: false }
    }
    const runtime = ctx.univerRef.current
    await settleFormulas(runtime)
    if (ctx.lazyWorkbookRef.current !== state) return { ok: false }
    const active = activeCsvSheet(runtime)
    const serialized =
      active === null || runtime === null
        ? null
        : serializeActiveSheetCsv(
            active.sheet,
            state,
            cellPatternLookup(runtime, active.sheet.getSheetId(), state.file.date1904 === true),
          )
    if (serialized === 'too-large') {
      ctx.setMessage(t('appCsvExportTooLarge'))
      return { ok: false }
    }
    if (serialized === null) {
      ctx.setMessage(t('appSaveFailed'))
      return { ok: false }
    }
    csvContent = serialized
  }
  if (sheetOps.length > 0 && sheetOrder.length === 0) {
    if (mode !== 'recovery') {
      ctx.setMessage(t('appSheetOrderReadFailed'))
      if (!quiet) showToast(t('appSheetOrderReadFailed'), 'error')
    }
    return { ok: false }
  }
  // Edit sets above the inline IPC cap are uploaded to the main process in
  // chunks first; the request then references the transfer instead.
  let staged: StagedEdits
  try {
    staged = await stageEditsForSave(window.desktopApi, state.file.sessionId, edits)
  } catch (error: unknown) {
    if (mode === 'recovery') return { ok: false }
    const message = stripIpcErrorWrapper(error instanceof Error ? error.message : '')
    const failed = message || t('appSaveFailed')
    ctx.setMessage(failed)
    if (!quiet) showToast(failed, 'error')
    return { ok: false }
  }
  const payload = {
    sessionId: state.file.sessionId,
    mode: mode === 'recovery' ? ('save' as const) : mode,
    // MCP explicit-path save: main skips the Save-As dialog and enforces the
    // overwrite policy from these two fields
    ...(explicitTarget
      ? { targetPath: explicitTarget.path, overwrite: explicitTarget.overwrite }
      : {}),
    edits: staged.edits,
    bulkConstantFills,
    ...(staged.editsTransferId === undefined ? {} : { editsTransferId: staged.editsTransferId }),
    structuralOps,
    chartEdits,
    visualEdits,
    visualAdditions,
    cellImageAdditions,
    cellImageRemovals,
    tableAdditions,
    tableEdits,
    pivotAdditions,
    sheetOps,
    sheetOrder,
    filterStates,
    hyperlinkEdits,
    cfStates,
    dvStates,
    pageSetupStates,
    noteStates,
    pivotCacheRefreshPaths,
    pivotRefreshUpdates,
    sheetProtections,
    sparklineAdditions,
    formulaValues,
    definedNamesState,
    themeState,
    workbookProtectionState,
    protectedRangeStates,
    redactionStates,
    slicerState,
    externalLinkOps,
  }
  if (mode === 'recovery') {
    // Best-effort; a failure only means this tick's copy is skipped — but an
    // unconsumed transfer must not sit in main-process memory until expiry.
    const written = await window.desktopApi.writeWorkbookRecovery(payload).catch(async () => {
      await abortStagedEditsTransfer(
        window.desktopApi,
        state.file.sessionId,
        staged.editsTransferId,
      )
      return { ok: false }
    })
    return { ok: written.ok === true }
  }
  // Only cell edits and fills: everything else either needs the reopened
  // session (two-phase saves, sheets created this session) or is handed to
  // the save once and would be lost to the next one replaying the journal.
  const keepsSession =
    (session === 'keep' || takesBack) &&
    mode === 'save' &&
    !firstSaveAs &&
    flushAtSave !== null &&
    // marks the file already carries ride every save unchanged
    outsideJournalCells === (redactionsUnchanged ? (redactionStates?.length ?? 0) : 0) &&
    csvContent === undefined &&
    !restoreWriteBack
  try {
    ctx.setMessage(t('appSavingEdits', { count: total }))
    const result = await window.desktopApi.saveWorkbookEdits({
      sessionId: state.file.sessionId,
      // a plain save with nothing left in the journal would be refused
      mode: firstSaveAs ? 'save-as' : mode,
      ...(restoreWriteBack ? { restoreWriteBack: true } : {}),
      ...(quiet ? { quiet: true } : {}),
      ...(keepsSession ? { keepSession: true } : {}),
      ...(csvContent === undefined ? {} : { csvContent }),
      // a name the reader (or the model, via the ribbon) chose for the dialog
      ...(defaultName === undefined ? {} : { defaultName }),
      // MCP explicit-path save: main skips the Save-As dialog for these
      ...(explicitTarget
        ? { targetPath: explicitTarget.path, overwrite: explicitTarget.overwrite }
        : {}),
      edits: staged.edits,
      bulkConstantFills,
      ...(staged.editsTransferId === undefined ? {} : { editsTransferId: staged.editsTransferId }),
      structuralOps,
      chartEdits,
      visualEdits,
      visualAdditions,
      cellImageAdditions,
      cellImageRemovals,
      tableAdditions: splitSave && heldTables.length > 0 ? [] : tableAdditions,
      tableEdits: phaseOneTableEdits,
      pivotAdditions: splitSave && heldPivots.length > 0 ? [] : pivotAdditions,
      sheetOps,
      sheetOrder,
      filterStates,
      hyperlinkEdits,
      cfStates,
      dvStates,
      pageSetupStates: withViewPositions(pageSetupStates, viewPositions),
      noteStates,
      pivotCacheRefreshPaths,
      pivotRefreshUpdates,
      sheetProtections,
      sparklineAdditions,
      formulaValues,
      definedNamesState: splitSave ? null : definedNamesState,
      themeState,
      workbookProtectionState,
      protectedRangeStates,
      redactionStates,
      // Held slicers ride phase two (heldSlicerState carries them there).
      slicerState: hasShifts ? null : slicerState,
      externalLinkOps,
    })
    if (ctx.lazyWorkbookRef.current !== state) return { ok: false }
    if (result.canceled) {
      if (result.csvSaveAsPath !== undefined) {
        // The user picked CSV in the Save As dialog: no xlsx was written —
        // serialize the active sheet to the chosen path instead. The journal
        // stays pending; the session keeps its identity (a copy semantics).
        await handleExportCsv(
          {
            univerRef: ctx.univerRef,
            lazyWorkbookRef: ctx.lazyWorkbookRef,
            setMessage: ctx.setMessage,
            reportFullLoadGate: (_verdict, tooLarge) => ctx.setMessage(tooLarge),
            requestSaveAs: () => void handleSave(ctx, 'save-as', quiet),
          },
          result.csvSaveAsPath,
        )
        return { ok: false }
      }
      ctx.setMessage(t('appSaveCanceled'))
      return { ok: false }
    }
    if ('sessionKept' in result) {
      if (flushAtSave !== null) commitJournalFlush(state.editJournal, flushAtSave)
      ctx.setPendingEdits?.(journalSize(state.editJournal))
      const saved = t('appSaved')
      ctx.setMessage(saved)
      if (!quiet) showToast(saved)
      return { ok: true }
    }
    if (!splitSave) {
      // Cross-save undo: carry the Univer undo stack over the session swap.
      // Saves with sheet add/remove/rename ops opt out — sheets created this
      // session get their real ids assigned by the gateway, so carried
      // mutations could address the wrong sheet after the reopen. A still
      // pending stash means the previous reopen has not finished its undo
      // bookkeeping, so the stack is not capturable yet either.
      stashUndoCarry(
        sheetStructureOps.length === 0 && !hasPendingUndoCarry()
          ? captureUndoCarry(ctx.univerRef.current, result.file.sha256)
          : null,
      )
      ctx.stashViewRestore(viewAtSave)
      if (!(await reopenCarryingLateEdits(ctx, state, cellsAtSave, result.file))) {
        return { ok: false }
      }
      const saved = t('appSaved')
      ctx.setMessage(saved)
      if (!quiet) showToast(saved)
      return { ok: true, ...(result.file.path !== undefined ? { path: result.file.path } : {}) }
    }
    // Two-phase saves reopen twice with structural entanglement; v1 does not
    // carry undo history across them (and clears any stale stash).
    stashUndoCarry(null)
    try {
      const second = await window.desktopApi.saveWorkbookEdits({
        sessionId: result.file.sessionId,
        mode: 'save',
        // an unsaved new workbook's quiet save writes its backing file in
        // place; without the flag the second phase would open Save As
        ...(quiet ? { quiet: true } : {}),
        edits: [],
        bulkConstantFills: [],
        structuralOps: [],
        chartEdits: [],
        visualEdits: [],
        visualAdditions: [],
        cellImageAdditions: [],
        tableAdditions: heldTables,
        tableEdits: heldTableEdits,
        pivotAdditions: heldPivots,
        sheetOps: [],
        sheetOrder: [],
        filterStates: [],
        hyperlinkEdits: [],
        cfStates: [],
        dvStates: [],
        pageSetupStates: [],
        noteStates: [],
        pivotCacheRefreshPaths: [],
        pivotRefreshUpdates: [],
        sheetProtections: [],
        sparklineAdditions: [],
        slicerState: heldSlicerState,
        // The first phase already refreshed the cached values
        formulaValues: [],
        definedNamesState: heldNames,
        themeState: null,
        workbookProtectionState: null,
        protectedRangeStates: [],
        // Phase one already wrote the marks, re-keyed for the renames it
        // performed. Sending them again would rewrite the part under the names
        // this session loaded — the pre-rename ones — and orphan it.
        redactionStates: null,
        // link ops rode with the first phase; a second phase carries none
        externalLinkOps: null,
      })
      if (ctx.lazyWorkbookRef.current !== state) return { ok: false }
      if (second.canceled) {
        ctx.stashViewRestore(viewAtSave)
        if (!(await reopenCarryingLateEdits(ctx, state, cellsAtSave, result.file))) {
          return { ok: false }
        }
        ctx.setMessage(t('appSaveSecondCanceled'))
        return { ok: false }
      }
      if ('sessionKept' in second) return { ok: false }
      ctx.stashViewRestore(viewAtSave)
      if (!(await reopenCarryingLateEdits(ctx, state, cellsAtSave, second.file))) {
        return { ok: false }
      }
      const saved = t('appSavedTwoPhase')
      ctx.setMessage(saved)
      if (!quiet) showToast(saved)
      return { ok: true, ...(second.file.path !== undefined ? { path: second.file.path } : {}) }
    } catch (error: unknown) {
      if (ctx.lazyWorkbookRef.current !== state) return { ok: false }
      ctx.stashViewRestore(viewAtSave)
      if (!(await reopenCarryingLateEdits(ctx, state, cellsAtSave, result.file))) {
        return { ok: false }
      }
      const failed = t('appSaveSecondFailed', {
        reason: error instanceof Error ? error.message : String(error),
      })
      ctx.setMessage(failed)
      if (!quiet) showToast(failed, 'error')
      return { ok: false }
    }
  } catch (error: unknown) {
    // The save may have failed before consuming the chunked transfer (e.g.
    // request validation); freeing it is a no-op when it was consumed.
    await abortStagedEditsTransfer(window.desktopApi, state.file.sessionId, staged.editsTransferId)
    const message = stripIpcErrorWrapper(error instanceof Error ? error.message : '')
    const failed = localizeSaveError(message) ?? (message || t('appSaveFailed'))
    ctx.setMessage(failed)
    if (!quiet) showToast(failed, 'error')
    return { ok: false, error: message || failed }
  }
}

/// Cells edited while the save IPC was in flight were not in the request;
/// the swapped-in session must keep them pending (and show them: range
/// installs overlay the journal) or the reopen silently drops them.
async function reopenCarryingLateEdits(
  ctx: SaveContext,
  state: LazyWorkbookState,
  cellsAtSave: JournalCellSnapshot,
  file: WorkbookFile,
): Promise<boolean> {
  if ((await ctx.openLazyWorkbook(file, { continueChat: true })) === false) {
    // not consumed: the next workbook to open is not this one
    ctx.stashViewRestore(null)
    return false
  }
  const next = ctx.lazyWorkbookRef.current
  if (!next || next === state) return true
  if (carryLateJournalCells(state.editJournal, cellsAtSave, next.editJournal) > 0) {
    ctx.setPendingEdits?.(journalSize(next.editJournal))
  }
  return true
}

/// Errors thrown by main-process handlers arrive wrapped as
/// "Error invoking remote method 'workbook:save': Error: <message>" —
/// only <message> is meant for the user.
export function stripIpcErrorWrapper(message: string): string {
  return message.replace(/^Error invoking remote method '[^']+': (?:Error: )?/, '')
}

/// What the main process said, without the wrapper: the reason why a file did not open.
export function mainProcessReason(error: unknown): string | undefined {
  return (error instanceof Error && stripIpcErrorWrapper(error.message)) || undefined
}

/// Gateway save errors users can trigger through normal editing, keyed by a
/// stable substring; unmatched messages surface verbatim (English) as before.
const SAVE_ERROR_PATTERNS = [
  ['cannot shift here', 'appStructuralShiftBlocked'],
  ['Multi-select list rules', 'appSaveErrMultiSelectList'],
  ['extended conditional formatting (x14)', 'appSaveErrX14Cf'],
  ['data-bar extension format (x14)', 'appSaveErrX14Cf'],
  ['A new pivot cannot be saved together with sheet management', 'appSaveErrPivotWithSheetOps'],
  ['A new pivot cannot be saved together with row/column', 'appSaveErrPivotWithRowCol'],
  ['A new table cannot be saved together with row/column', 'appSaveErrTableWithRowCol'],
  ['Defined-name edits cannot be saved together', 'appSaveErrNamesWithStructural'],
  // Only the mid-save race from the gateway: the pre-save disk-changed error
  // arrives from the main process already localized (and advises Save As,
  // which stays usable), so it must pass through untouched.
  ['The workbook changed on disk while saving', 'appSaveErrChangedOnDisk'],
  ['The save target is locked by another program', 'appSaveErrTargetLocked'],
  ['style edits cannot be saved', 'appSaveErrStylesheetLimited'],
  ['Saving would change the workbook package structure', 'appSaveErrPackageGuard'],
  ['charts support', 'appSaveErrChartUnsupported'],
  ['Converting a', 'appSaveErrChartUnsupported'],
  ['Replacing series on a', 'appSaveErrChartUnsupported'],
  ['overlaps the moved rows', 'appSaveErrMoveOverlap'],
  ['Moving the header row of table', 'appSaveErrMoveOverlap'],
  ['Moving the totals row of table', 'appSaveErrMoveOverlap'],
  ['off the end of the sheet', 'appSaveErrPushedOff'],
] as const

export function localizeSaveError(message: string): string | null {
  const hit = SAVE_ERROR_PATTERNS.find(([pattern]) => message.includes(pattern))
  if (hit) return t(hit[1])
  return isWriteRefused(message) ? SAVE_REFUSED_LABELS[getLang()] : null
}
