/**
 * Shared Univer runtime types and lazy-workbook streaming state.
 *
 * Used by both the App component (App.tsx) and the module-level sync
 * helpers (univer-sync.ts).
 */
import type { SheetPasswordHash } from '@genoffice/xlsx-gateway/gateway/xlsx-protection-hash'
import type { SheetProtectionInfo } from './sheet-protection'
import { BorderType, LocalUndoRedoService, Worksheet, type IRange } from '@univerjs/core'
import { SheetInterceptorService } from '@univerjs/sheets'

import type {
  WorkbookFile,
  WorkbookPagePrintSettings,
  WorkbookPivotDefinition,
} from '../shared/desktop-api'
import type { createUniver } from './create-univer'
import type { EditJournal } from './edit-journal'
import type { SharedFormulaLookup } from './shared-formula-index'
import type { SheetOutlineState } from './outline-model'
import { netAxisDelta } from './view-transform'

export type UniverRuntime = ReturnType<typeof createUniver>
export type ActiveWorkbook = NonNullable<
  ReturnType<UniverRuntime['univerAPI']['getActiveWorkbook']>
>
export type UniverWorksheet = NonNullable<ReturnType<ActiveWorkbook['getActiveSheet']>>

export interface ActiveCellEditor {
  isCellEditing(): boolean
  endEditingAsync(save?: boolean): Promise<boolean>
}

export function pendingEditsForClose(journalSize: number, editorDirty: boolean): number {
  return journalSize + (editorDirty ? 1 : 0)
}

export async function commitActiveCellEditor(
  editor: ActiveCellEditor | null | undefined,
): Promise<boolean> {
  if (!editor?.isCellEditing()) return true
  return editor.endEditingAsync(true)
}

export async function runAfterCellEditorCommit(
  editor: ActiveCellEditor | null | undefined,
  action: () => void | Promise<unknown>,
): Promise<boolean> {
  if (!(await commitActiveCellEditor(editor))) return false
  await action()
  return true
}

/// Column intervals (inclusive) of one row whose cells fed a wrap measure.
export type WrapMeasureCoverage = Array<readonly [number, number]>

export interface LazyWorkbookState {
  /// Replaced when progressive counts arrive or a recovered sidecar session
  /// takes over. Range requests read the current sessionId from here.
  file: WorkbookFile
  /// Sheet owning the currently mounted floating drawings.
  installedVisualSheetId?: string
  readonly generation: number
  readonly loadedRanges: Map<string, IRange>
  /// Sheets duplicated this session from a streaming source: Univer's copy
  /// cloned only the resident window, so the copy streams from its source's
  /// worksheet part (the save clones that part) until the workbook reloads.
  readonly streamAliases: Map<string, string>
  readonly loadingKeys: Map<string, string>
  readonly retryTimers: Map<string, ReturnType<typeof setTimeout>>
  readonly appliedMerges: Map<string, Set<string>>
  readonly appliedRowKeys: Map<string, Set<string>>
  /// Per-sheet, per-row column intervals already run through the load-time
  /// wrap auto-fit measure. Streamed windows re-patch constantly (indexing
  /// growth, evict/reload) and a re-measure of an unchanged row still emits
  /// row-height mutations — find-replace re-searches on every mutation and
  /// re-scrolls to its match, so an unmemoized measure keeps the grid
  /// oscillating for as long as the stream runs. A row is only
  /// measured again when a window brings wrap cells in columns no earlier
  /// measure of that row has seen.
  readonly measuredWrapRows: Map<string, Map<number, WrapMeasureCoverage>>
  /// Per-sheet union of IStyleData keys carried by <row s= customFormat> and
  /// <col style=> defaults. Univer composes row/col styles into every cell
  /// per-property, but an OOXML cell xf is complete: styled cells null these
  /// keys out so nothing bleeds through (Excel semantics).
  readonly rowColStyleKeys: Map<string, Set<string>>
  readonly appliedCfSheets: Set<string>
  readonly appliedFilterSheets: Set<string>
  readonly appliedDvSheets: Set<string>
  /// Sheets whose last range read predated the sidecar's indexingComplete:
  /// conditional formatting / filters / validations were not yet available,
  /// so an already-loaded range must not satisfy the next load request.
  readonly decorationsPendingSheets: Set<string>
  readonly metadataScanFailedSheets?: Set<string>
  onMetadataScanFailed?(sheetId: string): void
  /// Refresh the view once a progressively opened sheet has its full file state.
  onProgressiveSheetReady?(sheetId: string): void
  onProgressiveCountsChanged?(recalcFitsBudget: boolean): void
  readonly deferredSparklines?: Map<string, WorkbookFile['sheets'][number]['sparklines']>
  /// File-side worksheet protection, delivered at open by the current sidecar.
  readonly sheetProtections: Map<string, SheetProtectionInfo>
  /// File-side manual page breaks (0-based index of the row/column after the
  /// break, file coordinates), known once a sheet finishes indexing.
  readonly sheetPageBreaks: Map<string, { rowBreaks: number[]; colBreaks: number[] }>
  /// File-side saved print settings (pageSetup / margins / headerFooter),
  /// known once a sheet finishes indexing.
  readonly sheetFilePageSetups: Map<string, WorkbookPagePrintSettings>
  /// File-side allow-edit ranges, delivered at open by the current sidecar.
  readonly sheetProtectedRanges: Map<
    string,
    {
      name: string
      sqref: string
      hasPassword: boolean
      password?: SheetPasswordHash
    }[]
  >
  /// Defined names the Univer engine rejected at install — preserved verbatim
  /// by the declarative defined-names save. The engine takes a name only once,
  /// so the same name of another scope is here, too.
  readonly uninstalledDefinedNames: Set<{
    readonly name: string
    readonly sheetIndex?: number | undefined
  }>
  readonly hyperlinkTargets: Map<string, Map<string, string>>
  readonly frozenStripKeys: Map<string, string>
  /// Same bookkeeping for the frozen ROW strip (loadFrozenRowStrip).
  readonly frozenRowStripKeys: Map<string, string>
  /// Where each sheet's filter button came from: the worksheet's own
  /// autoFilter (saveable) or a table part (whose filter lives in the table
  /// XML — editing it is blocked).
  readonly filterOrigins: Map<string, { origin: 'worksheet' | 'table'; range: IRange }>
  /// Data-row span of a filter whose file criteria were restored at install:
  /// the filter model owns row visibility there, so streamed hidden="1" rows
  /// feed its filtered-out cache instead of becoming manual row hides.
  readonly restoredFilterSpans: Map<string, { startRow: number; endRow: number }>
  /// Sheets whose view shows formulas instead of values
  /// (sheetView/@showFormulas): seeded from the file, flipped by the
  /// Formulas-tab toggle, applied
  /// to the global raw-formula render key on sheet activation.
  readonly showFormulaSheets: Set<string>
  /// Small workbooks are fully loaded with formulas handed to Univer's engine
  /// for live recalculation; large ones stream cached values only.
  formulaMode: boolean
  readonly editJournal: EditJournal
  /// preloadRunning: preloadEntireWorkbook is filling the model — viewport
  /// loads must not evict installed rows or shrink loadedRanges meanwhile.
  readonly flags: { preloadComplete: boolean; preloadRunning: boolean }
  /// Closure mode: on streamed workbooks whose formula dependency closure is
  /// small, the closure cells are installed once and pinned (re-applied after
  /// viewport eviction) so the engine recalculates them live.
  readonly closure: {
    status: 'idle' | 'pending' | 'active' | 'unavailable'
    /// Progressive workbooks settle each visited sheet and its precedents.
    bySheet?: Map<string, 'pending' | 'active' | 'unavailable'>
    readonly pinned: Map<string, Map<string, PinnedClosureCell>>
  }
  /// Formula text per sheet ('row:col', file coordinates) harvested from
  /// readWorkbookFormulas, so the formula bar can show formulas even when the
  /// closure gave up and the engine never sees them. Display-only.
  readonly formulaText: Map<string, Map<string, string>>
  /// Sheets whose formulaText overflowed and was dropped (see storeFormulaText).
  readonly formulaTextTruncated: Set<string>
  /// Shared-formula groups per sheet (file coordinates) from the formula
  /// index: followers carry no text of their own there, so their formula is
  /// derived from the master on demand.
  readonly sharedFormulaGroups: Map<string, SharedFormulaLookup>
  /// File-cached formula results per sheet ('row:col', screen coordinates),
  /// shown in place of the engine's result when its recalculation errors
  /// (unsupported function, unresolved name). Display-only.
  readonly cachedFormulaValues: Map<string, Map<string, string | number | boolean>>
  /// Parsed pivot definitions keyed by part path, loaded eagerly at open so
  /// pivot refresh stays synchronous.
  readonly pivotDefinitions: Map<string, WorkbookPivotDefinition>
  /// File-declared hidden rows per sheet, recorded as row properties stream
  /// in — lets the viewport loader budget its window by VISIBLE rows.
  readonly hiddenFileRows: Map<string, Set<number>>
  /// Row-property stream coverage per sheet, contiguous from row 0. Beyond
  /// this row the hidden set is incomplete, so consumers ranking by VISIBLE
  /// order (filtered-table stripes) must fall back to physical parity.
  readonly hiddenRowsCoveredThrough: Map<string, number>
  /// Known row/column outline levels per sheet (file reads + this session's
  /// group edits). Rows outside loaded ranges default to level 0.
  readonly outline: Map<string, SheetOutlineState>
  /// IronCalc fallback when closure mode is unavailable: file formula-cell
  /// keys per sheet, engine values overlaid on viewport patches, and a
  /// session kill switch after the engine rejects the workbook repeatedly.
  readonly recalc: {
    timer: ReturnType<typeof setTimeout> | null
    generation: number
    /// consecutive engine failures; a success resets it
    failures: number
    /// Budget based on the current file size and grid extent.
    engineOverBudget: boolean
    /// a sheet's formula list came back truncated (>100k formulas): a cold
    /// IronCalc import of such a workbook grinds for minutes and gigabytes,
    /// so the engine fallback is off for the session — cached values stand
    /// (unless the file has none: see truncatedIndexRetiresEngine)
    formulaIndexRetired?: boolean
    readonly formulaCells: Map<string, ReadonlySet<number>>
    readonly overlay: Map<string, Map<string, PinnedClosureCell>>
    /// Sheets whose latest engine run had to keep at least one cached value
    /// (the model lacks a function or reference, so every value derived from
    /// the gap is suspect): the save must not refresh cached <v>s from such
    /// an overlay — the file's own results are Excel's and stay authoritative.
    readonly incompleteRuns: Set<string>
    /// Values the external-links panel applied: a fresh sidecar computation,
    /// not engine output. Kept out of `overlay` so an incomplete engine run
    /// cannot release them, and a save counts them as pending work.
    readonly externalOverlay: Map<string, Map<string, PinnedClosureCell>>
    /// per-sheet: viewport row the last SUCCESSFUL overlay window was
    /// anchored at and whether it covered every formula band; a partial
    /// window re-anchors when the user scrolls far from it. Written only
    /// after the sidecar run succeeds — early writes latched stale flags on
    /// failure.
    readonly follow: Map<string, { anchorRow: number; complete: boolean }>
    /// re-anchor throttle: no new run while one is in flight, and at most
    /// one every few seconds — each run reads thousands of sidecar cells
    running: boolean
    lastRunAt: number
  }
}

export interface PinnedClosureCell {
  readonly f?: string
  readonly v?: string | number | boolean | null
  readonly isError?: boolean
}

/// Data extent in screen coordinates: the file extent shifted by this
/// session's structural row/column ops. Null when the sheet is unknown.
export function lazySheetScreenExtent(
  state: LazyWorkbookState,
  sheetId: string,
): { rows: number; columns: number } | null {
  const sheet = lazySheetMeta(state, sheetId)
  if (!sheet) return null
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  return {
    rows: Math.max(sheet.rowCount + netAxisDelta(ops, 'row'), 0),
    columns: Math.max(sheet.columnCount + netAxisDelta(ops, 'column'), 0),
  }
}

/// The file sheet a grid sheet streams from: itself, or the end of its
/// duplicate chain.
export function lazyFileSheetId(state: LazyWorkbookState, sheetId: string): string {
  let current = sheetId
  for (let hops = 0; hops < 64; hops += 1) {
    const source = state.streamAliases?.get(current)
    if (source === undefined) break
    current = source
  }
  return current
}

export function lazySheetMeta(
  state: LazyWorkbookState,
  sheetId: string,
): WorkbookFile['sheets'][number] | undefined {
  const fileSheetId = lazyFileSheetId(state, sheetId)
  return state.file.sheets.find((candidate) => candidate.id === fileSheetId)
}

/// Budget for closure mode: formula cells plus every precedent they read.
export const CLOSURE_MAX_CELLS = 50_000

/// Streaming re-installs viewport cells through the same mutation user edits
/// produce; this flag keeps programmatic patches out of the edit journal AND
/// out of the undo stack (installJournalSuppressionUndoFilter patches the
/// Univer undo service to drop entries while it is active) — otherwise a
/// freshly opened workbook already "has undo", and undoing would strip loaded
/// file content/layout instead of user edits.
/// Shared mutable state between App.tsx and univer-sync.ts.
export const journalSuppression = { active: false }

/// An AI batch whose applied payload exceeds this many cells keeps no undo
/// entry: the stack retains the full mutation matrices both ways (five
/// 200k-cell copies held ~336MB), and entries accumulate across proposals.
/// The apply path surfaces a "too large to undo" notice instead.
export const AI_UNDO_CELL_BUDGET = 100_000

/// Raised around an AI plan apply. Batching merges each command's small item
/// into the stack-top entry, so the budget must be tracked cumulatively over
/// the activation; `dropped` reports the batch entry was discarded.
export const aiBulkUndoGate: {
  active: boolean
  dropped: boolean
  cells: number
  pushed: number
  /** the workbook the activation edits */
  unitId: string | null
  /** that workbook's stack entry the activation's commands merge into */
  entry: object | null
} = { active: false, dropped: false, cells: 0, pushed: 0, unitId: null, entry: null }

export interface UndoRedoItemLike {
  readonly unitID: string
  readonly redoMutations?: readonly { params?: unknown }[]
}

/// Bounded: stops counting past `cap` (the budget check needs no exact total).
export function undoPayloadCells(item: UndoRedoItemLike, cap: number): number {
  let cells = 0
  for (const mutation of item.redoMutations ?? []) {
    const cellValue = (mutation.params as { cellValue?: Record<string, object> } | undefined)
      ?.cellValue
    if (!cellValue || typeof cellValue !== 'object') continue
    for (const rowKey in cellValue) {
      const row = cellValue[rowKey]
      if (!row || typeof row !== 'object') continue
      cells += Object.keys(row).length
      if (cells > cap) return cells
    }
  }
  return cells
}

interface BatchedUndoItem {
  redoMutations: unknown[]
  undoMutations: unknown[]
}

let undoFilterInstalled = false

/// Drops undo-stack entries pushed while journalSuppression is active.
/// This must patch LocalUndoRedoService.prototype: the DI injector hands out
/// a lazy redi proxy, so assigning a wrapper onto the resolved instance only
/// shadows the proxy — Univer-internal command handlers resolve the real
/// instance and would keep calling the unwrapped method (which is exactly how
/// file opens used to leak load-time set-range-values entries into undo).
export function installJournalSuppressionUndoFilter(): void {
  if (undoFilterInstalled) return
  undoFilterInstalled = true
  const proto = LocalUndoRedoService.prototype as unknown as {
    pushUndoRedo(item: UndoRedoItemLike): void
  }
  const originalPush = proto.pushUndoRedo
  proto.pushUndoRedo = function (this: unknown, item: UndoRedoItemLike) {
    if (journalSuppression.active) return
    if (aiBulkUndoGate.active) {
      if (aiBulkUndoGate.dropped) return
      aiBulkUndoGate.cells += undoPayloadCells(item, AI_UNDO_CELL_BUDGET + 1)
      if (aiBulkUndoGate.cells > AI_UNDO_CELL_BUDGET) {
        aiBulkUndoGate.dropped = true
        aiBulkUndoGate.entry = null
        // Chunks already merged into the stack-top batch entry must go too —
        // keeping them would make undo revert only part of the operation.
        const service = this as {
          _getUndoStack?: (unitId: string) => unknown[] | undefined
          _getRedoStack?: (unitId: string) => unknown[] | undefined
          _updateStatus?: () => void
        }
        if (aiBulkUndoGate.pushed > 0) {
          const stack = service._getUndoStack?.(item.unitID)
          if (Array.isArray(stack) && stack.length > 0) stack.pop()
        }
        // The original push clears redo on entry; a batch dropped on its
        // first item must not leave a stale redo replayable over the change.
        const redoStack = service._getRedoStack?.(item.unitID)
        if (Array.isArray(redoStack)) redoStack.length = 0
        service._updateStatus?.()
        return
      }
      // other units push too (a cell editor's own document): only the workbook's entry counts
      if (!aiBulkUndoGate.entry && item.unitID === aiBulkUndoGate.unitId) {
        aiBulkUndoGate.entry = item
      }
      aiBulkUndoGate.pushed += 1
    }
    originalPush.call(this, item)
  }
  // Univer appends a batched item's undo after the earlier ones, so the batch
  // undoes oldest first: a write followed by a bold of the same cell then
  // comes back, because the bold's undo restores the cell it found.
  const batching = LocalUndoRedoService.prototype as unknown as {
    _tryBatchingElements(item: BatchedUndoItem, newItem: BatchedUndoItem): void
  }
  batching._tryBatchingElements = function (item, newItem) {
    item.redoMutations.push(...newItem.redoMutations)
    item.undoMutations.unshift(...newItem.undoMutations)
  }
}

/// Excel never re-measures row heights when opening a file: a row shows its
/// stored ht (or the sheet default) and wrapped/tall content is clipped.
/// Univer's AutoHeightController re-measures every auto (ia≠0) row touched by
/// SetRangeValues-style commands, so streaming file content into the grid
/// ballooned wrapped rows. While this flag is up, the auto-height interceptor
/// yields nothing; rows keep ia=1 so later USER edits still auto-fit.
export const loadAutoHeightSuppression = { active: false }

let autoHeightGateInstalled = false

/// Same prototype-patch shape as the undo filter above: command handlers
/// resolve the real service, so wrapping the resolved instance is not enough.
export function installLoadAutoHeightGate(): void {
  if (autoHeightGateInstalled) return
  autoHeightGateInstalled = true
  type AutoHeightMutations = {
    preUndos: unknown[]
    undos: unknown[]
    preRedos: unknown[]
    redos: unknown[]
  }
  const proto = SheetInterceptorService.prototype as unknown as {
    generateMutationsOfAutoHeight(ctx: unknown): AutoHeightMutations
  }
  const original = proto.generateMutationsOfAutoHeight
  proto.generateMutationsOfAutoHeight = function (this: unknown, ctx: unknown) {
    if (loadAutoHeightSuppression.active) {
      return { preUndos: [], undos: [], preRedos: [], redos: [] }
    }
    return original.call(this, ctx)
  }
  // SetRangeValuesCommand measures every written cell's height (a canvas
  // text layout each) BEFORE asking for the auto-height mutations, so the
  // gate above alone still paid the measure on every streamed window.
  const worksheetProto = Worksheet.prototype as unknown as {
    getCellHeight(row: number, col: number): number
  }
  const originalCellHeight = worksheetProto.getCellHeight
  worksheetProto.getCellHeight = function (this: unknown, row: number, col: number) {
    if (loadAutoHeightSuppression.active) return 0
    return originalCellHeight.call(this, row, col)
  }
}

export const BORDER_COMMAND_TYPES: Record<string, BorderType> = {
  all: BorderType.ALL,
  outer: BorderType.OUTSIDE,
  'thick-outer': BorderType.OUTSIDE,
  top: BorderType.TOP,
  bottom: BorderType.BOTTOM,
  left: BorderType.LEFT,
  right: BorderType.RIGHT,
  none: BorderType.NONE,
}
