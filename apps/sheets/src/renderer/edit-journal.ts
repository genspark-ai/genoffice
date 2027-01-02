import { BorderStyleTypes, CellValueType } from '@univerjs/core'

import type {
  WorkbookCellEdit,
  WorkbookBulkConstantFill,
  WorkbookChartEdit,
  WorkbookHyperlinkEdit,
  WorkbookRichRun,
  WorkbookSheetOp,
  WorkbookStructuralOp,
  WorkbookPivotAdd,
  WorkbookStyleEdit,
  WorkbookTableAdd,
  WorkbookTableEdit,
  WorkbookVisualAdd,
  WorkbookVisualEdit,
  WorkbookVisualObject,
  WorkbookCellImageAdd,
  WorkbookCellImageRemoval,
} from '../shared/desktop-api'
import { columnLabel, parseRange } from '@genoffice/xlsx-gateway/domain/cell-address'
import { fillDisplayColor, resolveStyleColor } from '@genoffice/xlsx-gateway/domain/style-color'
import { splitSheetRef } from '@genoffice/xlsx-gateway/domain/chart-visual'
import { CHART_CATEGORY_WIRE_MAX, CHART_TEXT_WIRE_MAX } from '../shared/desktop-api'
import type { PageMarginsSetting } from '@genoffice/xlsx-gateway/shared/edit-schemas'
import { MAX_GRID_COLUMNS, MAX_GRID_ROWS } from '@genoffice/xlsx-gateway/shared/grid-bounds'
import { ADDABLE_SHAPE_TYPES } from '@genoffice/xlsx-gateway/shared/shape-types'
import { CENTER_ACROSS_ALIGN } from './center-across'
import { INDENT_STEP_PX } from './selection-format'
import { mapAreasToScreen, mapTitleRowsToScreen } from './print-settings'
import type { SharedFormulaResolver } from './shared-formula-journal'
import type { SheetProtectionInfo } from './sheet-protection'
import { fileToScreen } from './view-transform'

/// Tracks the user's cell edits on a streamed external workbook. Streaming
/// evicts and re-installs viewport cells, so the journal is both the save
/// payload and the overlay that re-applies edits after each re-install.
export interface JournalEntry {
  readonly row: number
  readonly column: number
  /// true when the user changed the cell's content (not just its style).
  readonly hasValue: boolean
  readonly value: string | number | boolean | null
  readonly formula?: string
  readonly style?: WorkbookStyleEdit
  /// Per-run styling of a rich-text cell; value holds the concatenated text.
  readonly rich?: readonly WorkbookRichRun[]
  /// Clear Formats / Clear All: the cell returns to the default style before
  /// any remaining `style` delta applies.
  readonly styleReset?: boolean
  /// The cell has no horizontal alignment of its own (one was undone, or its
  /// format was cleared or moved in without one) and shows its row's or
  /// column's; a save writes whatever that is at the time.
  readonly followsHorizontal?: boolean
}

interface JournalBulkConstantFill extends WorkbookBulkConstantFill {
  readonly journalId: number
}

let bulkConstantFillSequence = 0

/// alignment/@textRotation → Univer tr: 1-90 counter-clockwise, 91-180
/// encodes clockwise as 90+deg, 255 is vertically stacked; 0 clears.
export function ooxmlTextRotationToUniver(value: number): { a: number; v?: number } | null {
  if (value === 255) return { a: 0, v: 1 }
  if (value > 180) return null
  // Univer draws a positive angle clockwise; OOXML 1-90 is counterclockwise
  if (value > 90) return { a: value - 90 }
  return value > 0 ? { a: -value } : null
}

export type StructuralJournalOp =
  | {
      readonly kind: 'insert-rows' | 'remove-rows' | 'insert-cols' | 'remove-cols'
      readonly index: number
      readonly count: number
    }
  /// Whole-row move: rows [index, index+count) relocate before the pre-move
  /// row `before` — a bijection over the row axis (never deletes anything).
  | {
      readonly kind: 'move-rows'
      readonly index: number
      readonly count: number
      readonly before: number
    }
  | {
      readonly kind: 'merge-cells' | 'unmerge-cells'
      readonly range: {
        readonly startRow: number
        readonly endRow: number
        readonly startColumn: number
        readonly endColumn: number
      }
    }
  | {
      readonly kind: 'set-row-size' | 'set-col-size'
      readonly start: number
      readonly end: number
      /// File units: points for rows, character width for columns. null resets
      /// to the sheet default (auto height / default width).
      readonly size: number | null
      /// Save payload only: `size` is the row's auto-fit height.
      readonly fitted?: boolean
    }
  | {
      readonly kind: 'set-rows-hidden' | 'set-cols-hidden'
      readonly start: number
      readonly end: number
      readonly hidden: boolean
    }
  | {
      readonly kind: 'set-col-style'
      readonly start: number
      readonly end: number
      /// Column default format (Excel select-all semantics): new cells in the
      /// span inherit it at any row after reopen.
      readonly style: WorkbookStyleEdit
    }
  | {
      readonly kind: 'set-rows-outline' | 'set-cols-outline'
      readonly start: number
      readonly end: number
      /// Absolute outline level 0-7; 0 removes the attribute. An omitted
      /// collapsed leaves the file's collapsed flag untouched.
      readonly level: number
      readonly collapsed?: boolean
    }
  | {
      readonly kind: 'set-outline-pr'
      readonly summaryBelow: boolean
      readonly summaryRight: boolean
    }

/// Normalized sheet-level operations. Removing a sheet only marks it (its
/// cell entries stay, so an undo that re-inserts the sheet loses nothing);
/// the save payload skips everything belonging to marked sheets.
export interface SheetJournal {
  /// Univer sheet id → user-visible name, for sheets created this session.
  /// Duplicates carry the id of the sheet they were copied from.
  readonly added: Map<string, { name: string; sourceSheetId?: string }>
  /// Removed sheet ids — original sheets and added ones alike.
  readonly removed: Set<string>
  /// Original sheet id → new name (dropped when renamed back).
  readonly renamed: Map<string, string>
  /// Sheet id → desired visibility (dropped when toggled back to original).
  readonly hidden: Map<string, boolean>
  /// Sheet id → desired tab color (#RRGGBB, null clears); dropped when set
  /// back to the file's color.
  readonly tabColor: Map<string, string | null>
  /// The tab order changed; the save sends the final on-screen order.
  orderDirty: boolean
}

/// A picture embedded in a cell this session: the bytes stay as a data URL so
/// the in-session overlay renders without a media round trip, and the save
/// splits off the base64 payload.
export interface CellImageAdd {
  readonly sheetId: string
  readonly row: number
  readonly column: number
  readonly mediaType: 'image/png' | 'image/jpeg' | 'image/gif'
  readonly dataUrl: string
  /// Cleared along with its cell; the entry stays so undo can bring it back.
  readonly cleared?: true
}

/// A picture the reader put into a note this session: the bytes stay as a
/// data URL so the in-session view can show them, and the save splits off the
/// base64 payload. `picture: null` takes a picture away.
export interface NotePictureAdd {
  readonly sheetId: string
  readonly row: number
  readonly column: number
  readonly picture: {
    readonly mediaType: 'image/png' | 'image/jpeg' | 'image/gif'
    readonly dataUrl: string
    readonly widthPx: number
    readonly heightPx: number
    readonly name: string
  } | null
}

export interface EditJournal {
  readonly cells: Map<string, Map<string, JournalEntry>>
  /// Constant range fills stay declarative so whole-column AI operations do
  /// not allocate one JournalEntry (and one save object) per cell.
  readonly bulkConstantFills: Map<string, JournalBulkConstantFill[]>
  /// Ordered per sheet; cell entries are kept in post-operation coordinates.
  readonly structuralOps: Map<string, StructuralJournalOp[]>
  /// Keyed by chart part path; successive edits to one chart merge.
  readonly chartEdits: Map<string, Omit<WorkbookChartEdit, 'chartPath'>>
  /// Floating visuals created this session; the save writes each as a new
  /// drawing/chart part pair.
  readonly visualAdds: WorkbookVisualObject[]
  /// Pictures embedded in cells this session ("Place in Cell"); the save
  /// writes each into the workbook's Excel rich-value parts and marks its
  /// host cell with vm=. Coordinates live in post-operation space, like
  /// cell entries.
  readonly cellImageAdds: CellImageAdd[]
  /// File pictures in cells cleared this session, per sheet, as
  /// `fileRow:fileColumn`: file coordinates follow the picture through later
  /// row/column operations without a shift of their own.
  readonly cellImageRemovals: Map<string, Set<string>>
  /// Edits to visuals already in the file, keyed by visual id: an anchor
  /// rewrite (move/resize) or a removal, located by (drawingPath, index).
  readonly visualEdits: Map<string, VisualEditEntry>
  /// Tables created this session; the save writes each as a new xl/tables
  /// part registered on its worksheet.
  readonly tableAdds: WorkbookTableAdd[]
  /// Table Design changes to file tables, keyed by sheet + open-time name;
  /// successive edits to one table merge.
  readonly tableEdits: Map<string, WorkbookTableEdit>
  /// Pivots created this session; the baked cells ride the normal cell
  /// journal, the save additionally writes native pivot parts.
  readonly pivotAdds: WorkbookPivotAdd[]
  /// Sparkline groups created this session (x14 extLst on save).
  readonly sparklineAdds: SparklineAddEntry[]
  readonly sheets: SheetJournal
  /// Sheets whose filter changed; the save snapshots their live filter model
  /// instead of replaying mutations.
  readonly filterDirty: Set<string>
  /// Sheets whose conditional formatting changed; the save snapshots the full
  /// rule set declaratively (same recipe as filters).
  readonly cfDirty: Set<string>
  /// Sheets whose data validation changed; saved like cfDirty.
  readonly dvDirty: Set<string>
  /// Desired sheet-protection state (dropped when unprotecting an
  /// unprotected sheet).
  readonly sheetProtection: Map<string, SheetProtectionInfo>
  /// Desired workbook structure-protection state (null = untouched).
  readonly workbookProtection: { desired: boolean | null }
  /// Sheets whose allow-edit-range set changed; the save snapshots the live
  /// set (same recipe as filters).
  readonly protectedRangesDirty: Set<string>
  /// Document theme change; only the halves the user touched are present.
  readonly theme: {
    colors?: { name: string; values: string[] }
    fonts?: { name: string; major: string; minor: string }
  }
  /// The defined-name set changed; the save snapshots the full model.
  readonly definedNames: { dirty: boolean }
  /// sheetId → "row:column" → link target ('#Sheet!A1' internal, URL
  /// external), or null for a removed link. Coordinates live in the same
  /// post-operation space as cell entries.
  readonly hyperlinks: Map<string, Map<string, string | null>>
  /// sheetId → accumulated Page Layout settings; only fields the user touched
  /// this session are present, everything else stays verbatim in the file.
  readonly pageSetup: Map<string, PageSetupJournalState>
  /// Sheets whose notes changed; the save snapshots the live note set (same
  /// recipe as filters).
  readonly noteDirty: Set<string>
  /// Pictures put into notes this session, keyed by cell. The save sends them
  /// with the note they belong to; a picture the note was already carrying
  /// needs no entry, because the saver keeps it.
  readonly notePictures: NotePictureAdd[]
  /// pivotCacheDefinition part paths whose pivots were recomputed this
  /// session; the save flags them refreshOnLoad so Excel rebuilds its cache.
  readonly pivotCacheRefresh: Set<string>
  /// Pivots whose layout grew during refresh: cachePath → new output area. On
  /// save, the pivotTableDefinition's location ref is widened to the new area
  /// (multiple refreshes of the same pivot keep only the last one). When relayout
  /// (an A3 layout edit) is present, the saver regenerates from the new layout
  /// definition/cacheDefinition.
  readonly pivotRefreshUpdates: Map<
    string,
    {
      sheetId: string
      newOutputRef: string
      relayout?: WorkbookPivotAdd
    }
  >
  /// Set by a save that wrote the journal to the file but kept this session
  /// (and so the journal) alive; see JournalFlush.
  readonly flushed: { mark: JournalFlush | null; inFile: boolean }
}

/// The journal as a background save wrote it while the workbook stayed open.
/// The session's save base is still the file as opened, so the entries stay
/// in the journal for the next save to replay; while they are exactly these,
/// nothing is unsaved. Only a journal of cell edits and fills is marked: both
/// are immutable objects, so identity tells a later change apart.
export interface JournalFlush {
  readonly cells: ReadonlyMap<string, ReadonlyMap<string, JournalEntry>>
  readonly fills: ReadonlyMap<string, readonly JournalBulkConstantFill[]>
  readonly size: number
}

/// One printed header or footer: Excel's left/center/right sections. Text
/// carries Excel field codes verbatim (&P page, &N pages, &D date, &T time,
/// &F file name, &A sheet name, && literal ampersand).
export interface HeaderFooterParts {
  readonly left?: string
  readonly center?: string
  readonly right?: string
}

export interface PageSetupJournalState {
  orientation?: 'portrait' | 'landscape'
  /// OOXML paper-size code (1 = Letter, 9 = A4, …).
  paperSize?: number
  scale?: number
  /// 0 = automatic.
  fitToWidth?: number
  fitToHeight?: number
  /// Scale and fit are exclusive; whichever the user touched last wins.
  fitToPage?: boolean
  /// A preset, or Custom Margins: six distances in inches.
  margins?: PageMarginsSetting
  printGridlines?: boolean
  printHeadings?: boolean
  showGridlines?: boolean
  /// sheetView/@zoomScale (10-400): normal-view zoom percent. Excel persists
  /// zoom in the file; unjournaled, the post-save session reload snapped the
  /// view back to the file's stored zoom.
  zoomScale?: number
  /// sheetView/@showFormulas: the sheet renders formulas instead of values.
  showFormulas?: boolean
  /// sheetView/@showRowColHeaders: row/column heading strips.
  showHeadings?: boolean
  /// sheetView/@rightToLeft: the grid is mirrored (column A at the right).
  rightToLeft?: boolean
  /// A1 range to print, or null to clear the print area.
  printArea?: string | null
  /// Rows repeated at the top of every page ("1:2"), or null to clear.
  printTitles?: string | null
  /// Frozen pane counts (0/0 = unfrozen); saved as sheetView <pane>.
  frozenRows?: number
  frozenColumns?: number
  /// Printed header/footer, or null to clear; saved as <headerFooter>.
  header?: HeaderFooterParts | null
  footer?: HeaderFooterParts | null
  /// Manual page breaks (0-based index of the row/column after the break).
  /// Presence replaces the sheet's break set; [] clears all manual breaks.
  rowBreaks?: number[]
  colBreaks?: number[]
}

interface CellRange {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

export function createEditJournal(): EditJournal {
  return {
    cells: new Map(),
    bulkConstantFills: new Map(),
    structuralOps: new Map(),
    chartEdits: new Map(),
    visualAdds: [],
    visualEdits: new Map(),
    cellImageAdds: [],
    cellImageRemovals: new Map(),
    tableAdds: [],
    tableEdits: new Map(),
    pivotAdds: [],
    sparklineAdds: [],
    sheets: {
      added: new Map(),
      removed: new Set(),
      renamed: new Map(),
      hidden: new Map(),
      tabColor: new Map(),
      orderDirty: false,
    },
    filterDirty: new Set(),
    cfDirty: new Set(),
    dvDirty: new Set(),
    sheetProtection: new Map(),
    workbookProtection: { desired: null },
    protectedRangesDirty: new Set(),
    theme: {},
    definedNames: { dirty: false },
    hyperlinks: new Map(),
    pageSetup: new Map(),
    noteDirty: new Set(),
    flushed: { mark: null, inFile: false },
    notePictures: [],
    pivotCacheRefresh: new Set(),
    pivotRefreshUpdates: new Map(),
  }
}

export function recordNoteChange(journal: EditJournal, sheetId: string): void {
  journal.noteDirty.add(sheetId)
}

export function recordPivotCacheRefresh(journal: EditJournal, cachePath: string): void {
  journal.pivotCacheRefresh.add(cachePath)
}

/// Records one pivot output-area expansion after layout growth (location ref
/// write-back); when relayout is present it is an A3 layout edit, and the saver
/// regenerates definition/cacheDefinition from it.
export function recordPivotRefreshUpdate(
  journal: EditJournal,
  cachePath: string,
  sheetId: string,
  newOutputRef: string,
  relayout?: WorkbookPivotAdd,
): void {
  journal.pivotRefreshUpdates.set(cachePath, {
    sheetId,
    newOutputRef,
    ...(relayout === undefined ? {} : { relayout }),
  })
}

export function recordPageSetup(
  journal: EditJournal,
  sheetId: string,
  patch: PageSetupJournalState,
): void {
  const state = journal.pageSetup.get(sheetId) ?? {}
  journal.pageSetup.set(sheetId, { ...state, ...patch })
}

export function toSavePageSetupStates(
  journal: EditJournal,
): ({ sheetId: string } & PageSetupJournalState)[] {
  return [...journal.pageSetup]
    .filter(([sheetId]) => !isSheetRemoved(journal, sheetId))
    .filter(([, state]) => Object.keys(state).length > 0)
    .map(([sheetId, state]) => ({ sheetId, ...state }))
}

export function recordDefinedNamesChange(journal: EditJournal): void {
  journal.definedNames.dirty = true
}

export function recordWorkbookProtection(
  journal: EditJournal,
  desired: boolean,
  original: boolean,
): void {
  journal.workbookProtection.desired = desired === original ? null : desired
}

export function recordProtectedRangesChange(journal: EditJournal, sheetId: string): void {
  journal.protectedRangesDirty.add(sheetId)
}

export function recordThemeColors(
  journal: EditJournal,
  name: string,
  values: readonly string[],
): void {
  journal.theme.colors = { name, values: [...values] }
}

export function recordThemeFonts(
  journal: EditJournal,
  name: string,
  major: string,
  minor: string,
): void {
  journal.theme.fonts = { name, major, minor }
}

export function recordSheetProtection(
  journal: EditJournal,
  sheetId: string,
  desired: SheetProtectionInfo,
  original: SheetProtectionInfo | undefined,
): void {
  if (!desired.protected && !(original?.protected ?? false)) journal.sheetProtection.delete(sheetId)
  else journal.sheetProtection.set(sheetId, desired)
}

export function recordCfChange(journal: EditJournal, sheetId: string): void {
  journal.cfDirty.add(sheetId)
}

export function recordDvChange(journal: EditJournal, sheetId: string): void {
  journal.dvDirty.add(sheetId)
}

export function recordHyperlinkEdit(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
  target: string | null,
): void {
  const links = journal.hyperlinks.get(sheetId) ?? new Map<string, string | null>()
  links.set(`${row}:${column}`, target)
  journal.hyperlinks.set(sheetId, links)
}

export function hyperlinkEditAt(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
): string | null | undefined {
  return journal.hyperlinks.get(sheetId)?.get(`${row}:${column}`)
}

export function toSaveHyperlinkEdits(journal: EditJournal): WorkbookHyperlinkEdit[] {
  const edits: WorkbookHyperlinkEdit[] = []
  for (const [sheetId, links] of journal.hyperlinks) {
    if (isSheetRemoved(journal, sheetId)) continue
    for (const [key, target] of links) {
      const [row, column] = key.split(':').map(Number)
      if (row === undefined || column === undefined) continue
      edits.push({ sheetId, row, column, target })
    }
  }
  return edits
}

export function recordFilterChange(journal: EditJournal, sheetId: string): void {
  journal.filterDirty.add(sheetId)
}

export function recordSheetInsert(journal: EditJournal, sheetId: string, name: string): void {
  // A re-insert of a previously removed sheet (undo of the removal) just
  // clears the mark; its journal entries were kept and stay valid.
  if (journal.sheets.removed.delete(sheetId)) return
  journal.sheets.added.set(sheetId, { name })
}

export function recordSheetRemove(journal: EditJournal, sheetId: string): void {
  journal.sheets.removed.add(sheetId)
}

/// Records a sheet copy. The save clones the source's worksheet part, so the
/// journal only needs the source's *pending* edits copied across — they bring
/// the clone up to the source's on-screen state at duplication time.
export function recordSheetDuplicate(
  journal: EditJournal,
  sheetId: string,
  name: string,
  sourceSheetId: string,
): void {
  if (journal.sheets.removed.delete(sheetId)) return
  journal.sheets.added.set(sheetId, { name, sourceSheetId })
  const sourceCells = journal.cells.get(sourceSheetId)
  if (sourceCells && sourceCells.size > 0) {
    journal.cells.set(sheetId, new Map(sourceCells))
  }
  const sourceFills = journal.bulkConstantFills.get(sourceSheetId)
  if (sourceFills && sourceFills.length > 0) {
    const copiedIds = new Map<number, number>()
    journal.bulkConstantFills.set(
      sheetId,
      sourceFills.map((fill) => {
        let journalId = copiedIds.get(fill.journalId)
        if (journalId === undefined) {
          journalId = ++bulkConstantFillSequence
          copiedIds.set(fill.journalId, journalId)
        }
        return { ...fill, sheetId, journalId }
      }),
    )
  }
  const sourceLinks = journal.hyperlinks.get(sourceSheetId)
  if (sourceLinks && sourceLinks.size > 0) {
    journal.hyperlinks.set(sheetId, new Map(sourceLinks))
  }
  const sourceOps = journal.structuralOps.get(sourceSheetId)
  if (sourceOps && sourceOps.length > 0) {
    journal.structuralOps.set(sheetId, [...sourceOps])
  }
  const sourceTabColor = journal.sheets.tabColor.get(sourceSheetId)
  if (sourceTabColor !== undefined) journal.sheets.tabColor.set(sheetId, sourceTabColor)
}

/// Walks duplicate-of-duplicate chains back to a sheet that exists in the
/// file. Returns undefined when the chain ends at a sheet created this
/// session — its content is entirely journal-owned, so a blank part works.
export function resolveDuplicateSource(journal: EditJournal, sheetId: string): string | undefined {
  let current = sheetId
  for (;;) {
    const added = journal.sheets.added.get(current)
    if (!added) return current
    if (added.sourceSheetId === undefined) return undefined
    current = added.sourceSheetId
  }
}

export function recordSheetRename(
  journal: EditJournal,
  sheetId: string,
  name: string,
  originalName: string | undefined,
): void {
  const added = journal.sheets.added.get(sheetId)
  if (added) {
    // Keep the duplicate provenance: dropping sourceSheetId here made a
    // renamed copy save as a BLANK added sheet (duplicate_sheet with a name
    // renames immediately, so the copied part silently lost all content).
    journal.sheets.added.set(sheetId, { ...added, name })
    return
  }
  if (name === originalName) journal.sheets.renamed.delete(sheetId)
  else journal.sheets.renamed.set(sheetId, name)
}

export function isSheetRemoved(journal: EditJournal, sheetId: string): boolean {
  return journal.sheets.removed.has(sheetId)
}

export function recordSheetOrderChange(journal: EditJournal): void {
  journal.sheets.orderDirty = true
}

export function recordSheetHidden(
  journal: EditJournal,
  sheetId: string,
  hidden: boolean,
  originallyHidden: boolean,
): void {
  if (hidden === originallyHidden) journal.sheets.hidden.delete(sheetId)
  else journal.sheets.hidden.set(sheetId, hidden)
}

export function normalizeTabColor(color: unknown): string | null {
  if (typeof color !== 'string') return null
  const hex = /^#?([0-9a-f]{6})$/i.exec(color.trim())
  return hex ? `#${hex[1]!.toUpperCase()}` : null
}

export function recordSheetTabColor(
  journal: EditJournal,
  sheetId: string,
  color: unknown,
  originalColor: unknown,
): void {
  const desired = normalizeTabColor(color)
  if (desired === normalizeTabColor(originalColor)) journal.sheets.tabColor.delete(sheetId)
  else journal.sheets.tabColor.set(sheetId, desired)
}

export function sheetOpCount(journal: EditJournal): number {
  const { added, removed, renamed, hidden, tabColor, orderDirty } = journal.sheets
  let total = orderDirty ? 1 : 0
  for (const sheetId of added.keys()) if (!removed.has(sheetId)) total += 1
  for (const sheetId of removed) if (!added.has(sheetId)) total += 1
  for (const sheetId of renamed.keys()) if (!removed.has(sheetId)) total += 1
  for (const sheetId of hidden.keys()) if (!removed.has(sheetId)) total += 1
  for (const sheetId of tabColor.keys()) if (!removed.has(sheetId)) total += 1
  return total
}

export function toSaveSheetOps(journal: EditJournal): WorkbookSheetOp[] {
  const { added, removed, renamed, hidden, tabColor, orderDirty } = journal.sheets
  const ops: WorkbookSheetOp[] = []
  for (const [sheetId, sheet] of added) {
    if (removed.has(sheetId)) continue
    const source =
      sheet.sourceSheetId === undefined
        ? undefined
        : resolveDuplicateSource(journal, sheet.sourceSheetId)
    ops.push(
      source === undefined
        ? { kind: 'add-sheet', sheetId, name: sheet.name }
        : { kind: 'duplicate-sheet', sheetId, name: sheet.name, sourceSheetId: source },
    )
  }
  for (const sheetId of removed) {
    if (!added.has(sheetId)) ops.push({ kind: 'remove-sheet', sheetId })
  }
  for (const [sheetId, newName] of renamed) {
    if (!removed.has(sheetId)) ops.push({ kind: 'rename-sheet', sheetId, newName })
  }
  for (const [sheetId, isHidden] of hidden) {
    if (!removed.has(sheetId)) ops.push({ kind: 'set-sheet-hidden', sheetId, hidden: isHidden })
  }
  for (const [sheetId, color] of tabColor) {
    if (!removed.has(sheetId)) ops.push({ kind: 'set-sheet-tab-color', sheetId, color })
  }
  if (orderDirty) ops.push({ kind: 'reorder-sheets' })
  return ops
}

export function recordChartEdit(
  journal: EditJournal,
  chartPath: string,
  edit: Omit<WorkbookChartEdit, 'chartPath'>,
): void {
  let previous = journal.chartEdits.get(chartPath)
  if (edit.seriesSet && previous) {
    // A full series replacement invalidates any earlier per-index series
    // edits and per-series colors — their indices refer to dropped series.
    const {
      series: _series,
      seriesColors: _colors,
      pointColors: _points,
      pointExplosions: _explosions,
      ...rest
    } = previous
    previous = rest
  }
  journal.chartEdits.set(chartPath, {
    ...previous,
    ...edit,
    ...(previous?.seriesColors || edit.seriesColors
      ? { seriesColors: { ...previous?.seriesColors, ...edit.seriesColors } }
      : {}),
    ...(previous?.pointColors || edit.pointColors
      ? { pointColors: mergePointColorEdits(previous?.pointColors, edit.pointColors) }
      : {}),
    ...(previous?.pointExplosions || edit.pointExplosions
      ? { pointExplosions: { ...previous?.pointExplosions, ...edit.pointExplosions } }
      : {}),
    ...(previous?.axisTitles || edit.axisTitles
      ? { axisTitles: { ...previous?.axisTitles, ...edit.axisTitles } }
      : {}),
    ...(previous?.valueAxis || edit.valueAxis
      ? { valueAxis: { ...previous?.valueAxis, ...edit.valueAxis } }
      : {}),
    ...(previous?.series || edit.series
      ? { series: mergeSeriesEdits(previous?.series, edit.series) }
      : {}),
  })
}

/// Point-color edits merge per series, then per point index.
function mergePointColorEdits(
  previous: WorkbookChartEdit['pointColors'],
  next: WorkbookChartEdit['pointColors'],
): NonNullable<WorkbookChartEdit['pointColors']> {
  const merged: Record<string, Record<string, string>> = { ...previous }
  for (const [seriesKey, points] of Object.entries(next ?? {})) {
    merged[seriesKey] = { ...merged[seriesKey], ...points }
  }
  return merged
}

/// Successive edits to one series merge field-by-field, keyed by index.
function mergeSeriesEdits(
  previous: WorkbookChartEdit['series'],
  next: WorkbookChartEdit['series'],
): NonNullable<WorkbookChartEdit['series']> {
  const byIndex = new Map<number, NonNullable<WorkbookChartEdit['series']>[number]>()
  for (const entry of [...(previous ?? []), ...(next ?? [])]) {
    byIndex.set(entry.index, { ...byIndex.get(entry.index), ...entry })
  }
  return [...byIndex.values()]
}

export function recordTableAdd(journal: EditJournal, table: WorkbookTableAdd): void {
  journal.tableAdds.push(table)
}

/// Updates the stored area and optionally columnNames of a session-added table.
/// Returns false when no matching table is found (fail-closed: caller should throw).
export function updateTableAdd(
  journal: EditJournal,
  sheetId: string,
  name: string,
  patch: Partial<Omit<WorkbookTableAdd, 'sheetId'>>,
): boolean {
  const index = journal.tableAdds.findIndex(
    (t) => t.sheetId === sheetId && t.name.toLowerCase() === name.toLowerCase(),
  )
  if (index < 0) return false
  const existing = journal.tableAdds[index]!
  const next: WorkbookTableAdd = { ...existing }
  for (const [key, value] of Object.entries(patch)) {
    if (value === undefined) continue
    ;(next as Record<string, unknown>)[key] =
      key === 'columnNames' ? [...(value as readonly string[])] : value
  }
  journal.tableAdds[index] = next
  return true
}

function tableEditKey(sheetId: string, tableName: string): string {
  return `${sheetId}\u0000${tableName.toLowerCase()}`
}

/// Merges a Table Design change into the file table's pending edit; a
/// removal collapses everything recorded before it.
export function recordTableEdit(journal: EditJournal, edit: WorkbookTableEdit): void {
  const key = tableEditKey(edit.sheetId, edit.tableName)
  if (edit.remove) {
    journal.tableEdits.set(key, { sheetId: edit.sheetId, tableName: edit.tableName, remove: true })
    return
  }
  const previous = journal.tableEdits.get(key)
  const merged: WorkbookTableEdit = { ...(previous ?? {}), ...edit }
  journal.tableEdits.set(key, merged)
}

export function tableEditFor(
  journal: EditJournal,
  sheetId: string,
  tableName: string,
): WorkbookTableEdit | undefined {
  return journal.tableEdits.get(tableEditKey(sheetId, tableName))
}

export function toSaveTableEdits(journal: EditJournal): WorkbookTableEdit[] {
  return [...journal.tableEdits.values()].filter((edit) => !isSheetRemoved(journal, edit.sheetId))
}

export function recordPivotAdd(journal: EditJournal, pivot: WorkbookPivotAdd): void {
  journal.pivotAdds.push(pivot)
}

export interface SparklineAddEntry {
  readonly id: string
  readonly sheetId: string
  readonly type: 'line' | 'column' | 'stacked'
  readonly color?: string | undefined
  readonly cells: readonly { cell: string; sourceRef: string }[]
}

export function recordSparklineAdd(journal: EditJournal, entry: SparklineAddEntry): void {
  journal.sparklineAdds.push(entry)
}

export function removeSparklineAdd(journal: EditJournal, id: string): boolean {
  const index = journal.sparklineAdds.findIndex((entry) => entry.id === id)
  if (index < 0) return false
  journal.sparklineAdds.splice(index, 1)
  return true
}

export function toSaveSparklineAdds(journal: EditJournal): {
  sheetId: string
  type: 'line' | 'column' | 'stacked'
  color?: string
  cells: { cell: string; sourceRef: string }[]
}[] {
  return journal.sparklineAdds
    .filter((entry) => !isSheetRemoved(journal, entry.sheetId))
    .map((entry) => ({
      sheetId: entry.sheetId,
      type: entry.type,
      ...(entry.color === undefined ? {} : { color: entry.color }),
      cells: entry.cells.map((cell) => ({ ...cell })),
    }))
}

/// Removes a session-added table (convert-to-range semantics: the baked
/// cells stay). False for file-native tables — they are view-only.
export function removeTableAdd(journal: EditJournal, sheetId: string, name: string): boolean {
  const index = journal.tableAdds.findIndex(
    (table) => table.sheetId === sheetId && table.name.toLowerCase() === name.toLowerCase(),
  )
  if (index < 0) return false
  journal.tableAdds.splice(index, 1)
  return true
}

/// Session pivot adds for the save request; pivots whose output or source
/// sheet was removed drop.
export function toSavePivotAdds(journal: EditJournal): WorkbookPivotAdd[] {
  // Field names and item captions are cell texts; the wire schema caps them
  // at 255 (Excel's pivot caption limit), so truncate rather than fail.
  const clampCaptions = (items: readonly string[]): string[] =>
    items.map((item) => clampWireText(item, 255))
  return journal.pivotAdds
    .filter(
      (pivot) =>
        !isSheetRemoved(journal, pivot.sheetId) && !isSheetRemoved(journal, pivot.sourceSheetId),
    )
    .map((pivot) => ({
      ...pivot,
      fieldNames: clampCaptions(pivot.fieldNames),
      rowItems: clampCaptions(pivot.rowItems),
      ...(pivot.rowLevelItems === undefined
        ? {}
        : { rowLevelItems: pivot.rowLevelItems.map(clampCaptions) }),
      ...(pivot.columnItems === undefined ? {} : { columnItems: clampCaptions(pivot.columnItems) }),
      ...(pivot.colLevelItems === undefined
        ? {}
        : { colLevelItems: pivot.colLevelItems.map(clampCaptions) }),
    }))
}

export function recordVisualAdd(journal: EditJournal, visual: WorkbookVisualObject): void {
  journal.visualAdds.push(visual)
}

/// Records a picture embedded in a cell; a second embed on the same cell
/// replaces the earlier bytes (the save writes one picture per cell).
/// Returns the session picture the new one displaces from that cell, if any.
export function recordCellImageAdd(
  journal: EditJournal,
  entry: CellImageAdd,
): CellImageAdd | undefined {
  const displaced = removeCellImageAdd(journal, entry.sheetId, entry.row, entry.column)
  journal.cellImageAdds.push(entry)
  return displaced
}

export function removeCellImageAdd(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
): CellImageAdd | undefined {
  const at = journal.cellImageAdds.findIndex(
    (existing) =>
      existing.sheetId === sheetId && existing.row === row && existing.column === column,
  )
  return at >= 0 ? journal.cellImageAdds.splice(at, 1)[0] : undefined
}

export function cellImageAddAt(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
): CellImageAdd | undefined {
  return journal.cellImageAdds.find(
    (entry) =>
      !entry.cleared && entry.sheetId === sheetId && entry.row === row && entry.column === column,
  )
}

export interface FileCellImage {
  readonly id: string
  readonly row: number
  readonly column: number
}

export interface ShownCellImage {
  readonly id: string
  readonly row: number
  readonly column: number
  readonly dataUrl?: string | undefined
}

/// The pictures a clear takes out of their cells: session embeds by their
/// current cell, file pictures by their file cell.
export interface CellImageClearTargets {
  readonly adds: readonly { readonly row: number; readonly column: number }[]
  readonly files: readonly string[]
}

function fileCellImageCell(
  journal: EditJournal,
  sheetId: string,
  image: { readonly row: number; readonly column: number },
): { row: number; column: number } | null {
  const ops = journal.structuralOps.get(sheetId) ?? []
  const row = fileToScreen(ops, 'row', image.row)
  const column = fileToScreen(ops, 'column', image.column)
  return row === null || column === null ? null : { row, column }
}

function fileCellImageKey(image: { readonly row: number; readonly column: number }): string {
  return `${image.row}:${image.column}`
}

/// The pictures a sheet shows in its cells, at their current cells: file
/// pictures that were not cleared, then live session embeds, which replace a
/// file picture in the same cell.
export function shownCellImages(
  journal: EditJournal,
  sheetId: string,
  fileImages: readonly FileCellImage[],
): ShownCellImage[] {
  const session = journal.cellImageAdds.filter(
    (entry) => entry.sheetId === sheetId && !entry.cleared,
  )
  const taken = new Set(session.map((entry) => `${entry.row}:${entry.column}`))
  const removed = journal.cellImageRemovals.get(sheetId)
  const shown: ShownCellImage[] = []
  for (const image of fileImages) {
    if (removed?.has(fileCellImageKey(image))) continue
    const cell = fileCellImageCell(journal, sheetId, image)
    if (!cell || taken.has(`${cell.row}:${cell.column}`)) continue
    shown.push({ id: image.id, row: cell.row, column: cell.column })
  }
  for (const entry of session) {
    shown.push({
      id: `session-${entry.row}-${entry.column}`,
      row: entry.row,
      column: entry.column,
      dataUrl: entry.dataUrl,
    })
  }
  return shown
}

/// The file picture showing in a cell, if any.
export function fileCellImageAt(
  journal: EditJournal,
  sheetId: string,
  fileImages: readonly FileCellImage[],
  row: number,
  column: number,
): FileCellImage | undefined {
  const removed = journal.cellImageRemovals.get(sheetId)
  return fileImages.find((image) => {
    if (removed?.has(fileCellImageKey(image))) return false
    const cell = fileCellImageCell(journal, sheetId, image)
    return cell?.row === row && cell.column === column
  })
}

/// Which pictures go when the cells `covers` names lose their content; null
/// when none of them holds one.
export function cellImageClearTargets(
  journal: EditJournal,
  sheetId: string,
  fileImages: readonly FileCellImage[],
  covers: (row: number, column: number) => boolean,
): CellImageClearTargets | null {
  const adds = journal.cellImageAdds
    .filter(
      (entry) => entry.sheetId === sheetId && !entry.cleared && covers(entry.row, entry.column),
    )
    .map(({ row, column }) => ({ row, column }))
  const removed = journal.cellImageRemovals.get(sheetId)
  const files: string[] = []
  for (const image of fileImages) {
    const key = fileCellImageKey(image)
    if (removed?.has(key)) continue
    const cell = fileCellImageCell(journal, sheetId, image)
    if (cell && covers(cell.row, cell.column)) files.push(key)
  }
  return adds.length === 0 && files.length === 0 ? null : { adds, files }
}

/// Clears the targeted pictures, or (cleared=false, the undo) puts them back.
export function setCellImagesCleared(
  journal: EditJournal,
  sheetId: string,
  targets: CellImageClearTargets,
  cleared: boolean,
): void {
  for (const cell of targets.adds) {
    const at = journal.cellImageAdds.findIndex(
      (entry) =>
        entry.sheetId === sheetId &&
        entry.row === cell.row &&
        entry.column === cell.column &&
        (entry.cleared === true) !== cleared,
    )
    const entry = journal.cellImageAdds[at]
    if (!entry) continue
    const { cleared: _cleared, ...live } = entry
    journal.cellImageAdds[at] = cleared ? { ...live, cleared: true } : live
  }
  if (targets.files.length === 0) return
  const removed = journal.cellImageRemovals.get(sheetId) ?? new Set<string>()
  for (const key of targets.files) {
    if (cleared) removed.add(key)
    else removed.delete(key)
  }
  if (removed.size > 0) journal.cellImageRemovals.set(sheetId, removed)
  else journal.cellImageRemovals.delete(sheetId)
}

/// Cleared file pictures in the save-request wire shape, at the cells they
/// occupy after this session's row/column operations. One whose row or
/// column was deleted is gone with it.
export function toSaveCellImageRemovals(journal: EditJournal): WorkbookCellImageRemoval[] {
  const removals: WorkbookCellImageRemoval[] = []
  for (const [sheetId, keys] of journal.cellImageRemovals) {
    if (isSheetRemoved(journal, sheetId)) continue
    for (const key of keys) {
      const [row, column] = key.split(':').map(Number)
      if (row === undefined || column === undefined) continue
      const cell = fileCellImageCell(journal, sheetId, { row, column })
      if (cell) removals.push({ sheetId, row: cell.row, column: cell.column })
    }
  }
  return removals
}

/// Records a picture put into a note; a second picture on the same note
/// replaces the earlier one (a note carries one picture).
export function recordNotePicture(journal: EditJournal, entry: NotePictureAdd): void {
  removeNotePicture(journal, entry.sheetId, entry.row, entry.column)
  journal.notePictures.push(entry)
}

export function removeNotePicture(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
): void {
  const at = journal.notePictures.findIndex(
    (entry) => entry.sheetId === sheetId && entry.row === row && entry.column === column,
  )
  if (at >= 0) journal.notePictures.splice(at, 1)
}

/**
 * The pictures one sheet's notes carry this session, keyed by "row:column".
 *
 * A `null` value is a picture taken away: the note keeps its text and loses
 * its picture. A note with no entry says nothing about its picture, and the
 * saver keeps the one the note was already carrying.
 */
export function notePicturesFor(
  journal: EditJournal,
  sheetId: string,
): Map<string, NotePictureAdd['picture']> {
  const pictures = new Map<string, NotePictureAdd['picture']>()
  for (const entry of journal.notePictures) {
    if (entry.sheetId === sheetId) pictures.set(`${entry.row}:${entry.column}`, entry.picture)
  }
  return pictures
}

/// Arrange-tab properties shared by file-visual edits and session visuals.
export interface VisualArrangeChanges {
  readonly rotation?: number
  readonly flipH?: boolean
  readonly flipV?: boolean
  readonly altText?: string
  readonly editAs?: 'twoCell' | 'oneCell' | 'absolute'
  /// Empty string removes the link.
  readonly hyperlink?: string
}

export interface VisualEditEntry extends VisualArrangeChanges {
  readonly sheetId: string
  readonly drawingPath: string
  readonly drawingIndex: number
  readonly remove?: true
  readonly anchor?: WorkbookVisualObject['anchor']
  /// New xfrm ext in EMU (a rotated shape resized through its AABB).
  readonly frameSize?: { readonly width: number; readonly height: number }
  /// `#rrggbb` or "none" — the shape's spPr paint.
  readonly fillColor?: string
  readonly lineColor?: string
  /// Target document position among the part's anchors (z-order).
  readonly zIndex?: number
}

export interface VisualEditChanges extends VisualArrangeChanges {
  readonly remove?: true
  readonly anchor?: WorkbookVisualObject['anchor']
  readonly frameSize?: { width: number; height: number }
  readonly fillColor?: string
  readonly lineColor?: string
  readonly zIndex?: number
}

const ARRANGE_KEYS = [
  'rotation',
  'flipH',
  'flipV',
  'altText',
  'editAs',
  'hyperlink',
] as const satisfies readonly (keyof VisualArrangeChanges)[]

function mergeArrange(
  previous: VisualArrangeChanges | undefined,
  changes: VisualArrangeChanges,
): VisualArrangeChanges {
  const merged: Record<string, unknown> = {}
  for (const key of ARRANGE_KEYS) {
    const value = changes[key] ?? previous?.[key]
    if (value !== undefined) merged[key] = value
  }
  return merged as VisualArrangeChanges
}

/// Records a move/resize, repaint, arrange property, or removal of a visual
/// that already lives in the file. False when the visual carries no drawing
/// locator (its part shape is one the sidecar could not pin down) — the
/// caller shows a message.
export function recordVisualEdit(
  journal: EditJournal,
  visual: WorkbookVisualObject,
  changes: VisualEditChanges,
): boolean {
  if (visual.drawingPath === undefined || visual.drawingIndex === undefined) return false
  const previous = journal.visualEdits.get(visual.id)
  // A removal wins over any earlier move; a later move revives nothing.
  const remove = changes.remove ?? previous?.remove
  const anchor = changes.anchor ?? previous?.anchor
  const frameSize = changes.frameSize ?? previous?.frameSize
  const fillColor = changes.fillColor ?? previous?.fillColor
  const lineColor = changes.lineColor ?? previous?.lineColor
  const zIndex = changes.zIndex ?? previous?.zIndex
  journal.visualEdits.set(visual.id, {
    sheetId: visual.sheetId,
    drawingPath: visual.drawingPath,
    drawingIndex: visual.drawingIndex,
    ...(remove ? { remove: true as const } : {}),
    ...(anchor ? { anchor } : {}),
    ...(frameSize ? { frameSize } : {}),
    ...(remove
      ? {}
      : {
          ...(fillColor ? { fillColor } : {}),
          ...(lineColor ? { lineColor } : {}),
          ...(zIndex === undefined ? {} : { zIndex }),
          ...mergeArrange(previous, changes),
        }),
  })
  return true
}

/// Drops a session visual outright (its object only exists in the journal).
export function removeVisualAdd(journal: EditJournal, visualId: string): boolean {
  const index = journal.visualAdds.findIndex((visual) => visual.id === visualId)
  if (index < 0) return false
  journal.visualAdds.splice(index, 1)
  return true
}

/// In-place edit (move/resize/retext) of a visual added this session; the
/// save writes the updated object, so no separate edit record is needed.
/// False when the id is not a session visual (file visuals are view-only).
export function updateVisualAdd(
  journal: EditJournal,
  visualId: string,
  changes: VisualArrangeChanges & {
    anchor?: WorkbookVisualObject['anchor']
    frameSize?: { width: number; height: number }
    text?: string
    fillColor?: string
    lineColor?: string
  },
): boolean {
  const index = journal.visualAdds.findIndex((visual) => visual.id === visualId)
  const current = journal.visualAdds[index]
  if (!current) return false
  const next: WorkbookVisualObject = {
    ...current,
    ...(changes.anchor === undefined ? {} : { anchor: changes.anchor }),
    ...(changes.frameSize === undefined
      ? {}
      : { frameWidth: changes.frameSize.width, frameHeight: changes.frameSize.height }),
    ...(changes.text === undefined ? {} : { text: changes.text }),
    ...(changes.fillColor === undefined ? {} : { fillColor: changes.fillColor }),
    ...(changes.lineColor === undefined ? {} : { lineColor: changes.lineColor }),
    ...(changes.rotation === undefined ? {} : { rotation: changes.rotation }),
    ...(changes.flipH === undefined ? {} : { flipH: changes.flipH }),
    ...(changes.flipV === undefined ? {} : { flipV: changes.flipV }),
    ...(changes.altText === undefined ? {} : { altText: changes.altText }),
    ...(changes.editAs === undefined ? {} : { editAs: changes.editAs }),
    ...(changes.hyperlink === undefined ? {} : { hyperlink: changes.hyperlink }),
  }
  journal.visualAdds[index] = next
  return true
}

/// Moves a session visual within the add list (session visuals render and
/// save after every file anchor, in list order).
export function reorderVisualAdd(journal: EditJournal, visualId: string, to: number): boolean {
  const from = journal.visualAdds.findIndex((visual) => visual.id === visualId)
  if (from < 0) return false
  const [visual] = journal.visualAdds.splice(from, 1)
  journal.visualAdds.splice(Math.max(0, Math.min(to, journal.visualAdds.length)), 0, visual!)
  return true
}

/// Session table adds for the save request; tables on removed sheets drop.
export function toSaveTableAdds(journal: EditJournal): WorkbookTableAdd[] {
  return journal.tableAdds.filter((table) => !isSheetRemoved(journal, table.sheetId))
}

/// File-visual edits for the save request; edits on removed sheets drop
/// (the sheet removal takes the whole drawing part with it).
export function toSaveVisualEdits(journal: EditJournal): WorkbookVisualEdit[] {
  const edits: WorkbookVisualEdit[] = []
  for (const entry of journal.visualEdits.values()) {
    if (isSheetRemoved(journal, entry.sheetId)) continue
    edits.push({
      drawingPath: entry.drawingPath,
      drawingIndex: entry.drawingIndex,
      ...(entry.remove ? { remove: true as const } : {}),
      ...(entry.anchor ? { anchor: entry.anchor } : {}),
      ...(entry.frameSize ? { frameSize: entry.frameSize } : {}),
      ...(entry.fillColor ? { fillColor: entry.fillColor } : {}),
      ...(entry.lineColor ? { lineColor: entry.lineColor } : {}),
      ...(entry.zIndex === undefined ? {} : { zIndex: entry.zIndex }),
      ...mergeArrange(undefined, entry),
    })
  }
  return edits
}

/// Session shape/picture properties for the save request wire shape.
function visualAddProperties(visual: WorkbookVisualObject): WorkbookVisualAddProperties {
  return {
    ...(visual.rotation ? { rotation: visual.rotation } : {}),
    ...(visual.flipH ? { flipH: true } : {}),
    ...(visual.flipV ? { flipV: true } : {}),
    ...(visual.rotation && visual.frameWidth && visual.frameHeight
      ? {
          frameSize: {
            width: Math.max(1, Math.round(visual.frameWidth)),
            height: Math.max(1, Math.round(visual.frameHeight)),
          },
        }
      : {}),
    ...(visual.altText ? { altText: clampWireText(visual.altText, 2_000) } : {}),
    ...(visual.hyperlink ? { hyperlink: clampWireText(visual.hyperlink, 2_048) } : {}),
    ...(visual.editAs && visual.editAs !== 'twoCell' ? { editAs: visual.editAs } : {}),
  }
}

type WorkbookVisualAddProperties = Pick<
  NonNullable<WorkbookVisualAdd['shape']>,
  'rotation' | 'flipH' | 'flipV' | 'frameSize' | 'altText' | 'hyperlink' | 'editAs'
>

/// Cell-derived text (chart caches, pivot captions) can exceed the wire
/// schema's string caps; the save emitters truncate instead of letting the
/// whole save fail schema validation.
function clampWireText(text: string, max: number): string {
  return text.length > max ? text.slice(0, max) : text
}

function clampCategories(categories: readonly string[]): string[] {
  return categories.map((label) => clampWireText(label, CHART_CATEGORY_WIRE_MAX))
}

/// Converts session pictures in cells to the save-request wire shape. Skips
/// entries on removed sheets and anything with no usable bytes.
export function toSaveCellImageAdds(journal: EditJournal): WorkbookCellImageAdd[] {
  const additions: WorkbookCellImageAdd[] = []
  for (const entry of journal.cellImageAdds) {
    if (entry.cleared || isSheetRemoved(journal, entry.sheetId)) continue
    const base64 = entry.dataUrl.split(',')[1]
    if (!base64) continue
    additions.push({
      sheetId: entry.sheetId,
      row: entry.row,
      column: entry.column,
      mediaType: entry.mediaType,
      base64,
    })
  }
  return additions
}

/// Converts session visuals to the save-request wire shape. Skips visuals on
/// removed sheets and anything that is not a supported chart or shape.
export function toSaveVisualAdds(journal: EditJournal): WorkbookVisualAdd[] {
  const additions: WorkbookVisualAdd[] = []
  for (const visual of journal.visualAdds) {
    if (isSheetRemoved(journal, visual.sheetId)) continue
    if (visual.kind === 'image') {
      const mediaType = (['image/png', 'image/jpeg', 'image/gif'] as const).find(
        (type) => type === visual.mediaType,
      )
      const base64 = visual.mediaDataUrl?.split(',')[1]
      if (!mediaType || !base64) continue
      additions.push({
        sheetId: visual.sheetId,
        anchor: visual.anchor,
        image: {
          mediaType,
          base64,
          ...(visual.opacity !== undefined && visual.opacity < 1
            ? { opacity: visual.opacity }
            : {}),
          ...(visual.crop ? { crop: visual.crop } : {}),
          ...visualAddProperties(visual),
        },
      })
      continue
    }
    if (visual.kind === 'shape') {
      const shapeType = ADDABLE_SHAPE_TYPES.find((type) => type === visual.shapeType)
      if (!shapeType) continue
      additions.push({
        sheetId: visual.sheetId,
        anchor: visual.anchor,
        shape: {
          shapeType,
          ...(visual.fillColor === undefined || visual.fillColor === 'none'
            ? {}
            : { fillColor: visual.fillColor }),
          ...(visual.lineColor === undefined ? {} : { lineColor: visual.lineColor }),
          ...(visual.text === undefined ? {} : { text: clampWireText(visual.text, 1_000) }),
          ...(visual.name === 'TextBox' ? { isTextBox: true } : {}),
          ...visualAddProperties(visual),
        },
      })
      continue
    }
    if (visual.kind !== 'chart' || !visual.chart) continue
    const chartType =
      visual.chart.chartTypes.includes('barChart') && visual.chart.chartTypes.includes('lineChart')
        ? 'combo'
        : visual.chart.chartTypes.includes('pieChart')
          ? 'pie'
          : visual.chart.chartTypes.includes('doughnutChart')
            ? 'doughnut'
            : visual.chart.chartTypes.includes('scatterChart')
              ? 'scatter'
              : visual.chart.chartTypes.includes('radarChart')
                ? 'radar'
                : visual.chart.chartTypes.includes('lineChart')
                  ? 'line'
                  : visual.chart.chartTypes.includes('areaChart')
                    ? 'area'
                    : visual.chart.chartTypes.includes('barChart')
                      ? visual.chart.barDirection === 'bar'
                        ? 'bar'
                        : 'column'
                      : null
    if (chartType === null) continue
    const axisTitles = {
      ...(typeof visual.chart.axisTitles?.category === 'string' && visual.chart.axisTitles.category
        ? { category: clampWireText(visual.chart.axisTitles.category, CHART_TEXT_WIRE_MAX) }
        : {}),
      ...(typeof visual.chart.axisTitles?.value === 'string' && visual.chart.axisTitles.value
        ? { value: clampWireText(visual.chart.axisTitles.value, CHART_TEXT_WIRE_MAX) }
        : {}),
    }
    const chartProperties = visualAddProperties(visual)
    additions.push({
      sheetId: visual.sheetId,
      anchor: visual.anchor,
      chart: {
        chartType,
        ...(chartProperties.altText ? { altText: chartProperties.altText } : {}),
        ...(chartProperties.editAs ? { editAs: chartProperties.editAs } : {}),
        title: clampWireText(visual.chart.title, CHART_TEXT_WIRE_MAX),
        series: visual.chart.series.map((series) => ({
          name: clampWireText(series.name, CHART_TEXT_WIRE_MAX),
          categories: clampCategories(series.categories),
          values: series.values,
          ...(series.valuesRef === undefined ? {} : { valuesRef: series.valuesRef }),
          ...(series.categoriesRef === undefined ? {} : { categoriesRef: series.categoriesRef }),
          ...(series.color === undefined ? {} : { color: series.color }),
          ...(series.pointColors === undefined || series.pointColors.length === 0
            ? {}
            : {
                pointColors: Object.fromEntries(
                  series.pointColors.map((point) => [String(point.index), point.color]),
                ),
              }),
          ...(series.explosionPct === undefined
            ? {}
            : { explosionPct: Math.round(series.explosionPct) }),
          ...(series.pointExplosions === undefined || series.pointExplosions.length === 0
            ? {}
            : {
                pointExplosions: Object.fromEntries(
                  series.pointExplosions.map((point) => [
                    String(point.index),
                    Math.round(point.pct),
                  ]),
                ),
              }),
          // Combo Select Data tags ride along; other families never reach a
          // 'combo' chartType above.
          ...(series.plot === 'barChart' || series.plot === 'lineChart'
            ? { plot: series.plot }
            : {}),
          ...(series.secondaryAxis === undefined ? {} : { secondaryAxis: series.secondaryAxis }),
        })),
        ...(visual.chart.legend === undefined ? {} : { legend: visual.chart.legend }),
        // The read-only combined mode narrows to the closest writable one.
        ...(visual.chart.dataLabels === undefined
          ? {}
          : {
              dataLabels:
                visual.chart.dataLabels === 'category-value-percent'
                  ? 'category-percent'
                  : visual.chart.dataLabels,
            }),
        ...(visual.chart.dataLabelPosition === undefined
          ? {}
          : { dataLabelPosition: visual.chart.dataLabelPosition }),
        ...(visual.chart.dataLabelFormat === undefined
          ? {}
          : { dataLabelFormat: visual.chart.dataLabelFormat }),
        ...(Object.keys(axisTitles).length === 0 ? {} : { axisTitles }),
        ...(visual.chart.grouping === undefined ? {} : { grouping: visual.chart.grouping }),
        ...(visual.chart.gridlines === undefined ? {} : { gridlines: visual.chart.gridlines }),
        ...(visual.chart.valueAxis === undefined ? {} : { valueAxis: visual.chart.valueAxis }),
        ...(visual.chart.gapWidthPct === undefined
          ? {}
          : { gapWidthPct: Math.round(visual.chart.gapWidthPct) }),
        ...(visual.chart.holeSizePct === undefined
          ? {}
          : { holeSizePct: Math.round(visual.chart.holeSizePct) }),
        // PivotChart marker rides along so the save writes c:pivotSource.
        ...(visual.chart.pivotTablePath === undefined
          ? {}
          : { pivotTablePath: visual.chart.pivotTablePath }),
      },
    })
  }
  return additions
}

export function toSaveChartEdits(journal: EditJournal): WorkbookChartEdit[] {
  return [...journal.chartEdits].map(([chartPath, edit]) => ({
    chartPath,
    ...edit,
    ...(edit.title === undefined ? {} : { title: clampWireText(edit.title, CHART_TEXT_WIRE_MAX) }),
    ...(edit.axisTitles === undefined
      ? {}
      : {
          axisTitles: {
            ...(edit.axisTitles.category === undefined
              ? {}
              : {
                  category:
                    edit.axisTitles.category === null
                      ? null
                      : clampWireText(edit.axisTitles.category, CHART_TEXT_WIRE_MAX),
                }),
            ...(edit.axisTitles.value === undefined
              ? {}
              : {
                  value:
                    edit.axisTitles.value === null
                      ? null
                      : clampWireText(edit.axisTitles.value, CHART_TEXT_WIRE_MAX),
                }),
          },
        }),
    ...(edit.series === undefined
      ? {}
      : {
          series: edit.series.map((entry) => ({
            ...entry,
            ...(entry.name === undefined
              ? {}
              : { name: clampWireText(entry.name, CHART_TEXT_WIRE_MAX) }),
            ...(entry.categories === undefined
              ? {}
              : { categories: clampCategories(entry.categories) }),
          })),
        }),
    ...(edit.seriesSet === undefined
      ? {}
      : {
          seriesSet: edit.seriesSet.map((entry) => ({
            ...entry,
            name: clampWireText(entry.name, CHART_TEXT_WIRE_MAX),
            ...(entry.categories === undefined
              ? {}
              : { categories: clampCategories(entry.categories) }),
          })),
        }),
  }))
}

interface RowColumnShift {
  readonly axis: 'row' | 'column'
  readonly removing: boolean
  readonly index: number
  readonly count: number
  /// Present for whole-row moves: the two adjacent blocks that swap places.
  readonly swap?: SwapSpans
}

interface SwapSpans {
  readonly first: { readonly start: number; readonly end: number }
  readonly second: { readonly start: number; readonly end: number }
}

/// A move as two adjacent index blocks swapping places (same model as the
/// gateway's save-side transform).
export function toSwapSpans(op: { index: number; count: number; before: number }): SwapSpans {
  return op.before > op.index
    ? {
        first: { start: op.index, end: op.index + op.count - 1 },
        second: { start: op.index + op.count, end: op.before - 1 },
      }
    : {
        first: { start: op.before, end: op.index - 1 },
        second: { start: op.index, end: op.index + op.count - 1 },
      }
}

export function swapPosition(position: number, swap: SwapSpans): number {
  if (position >= swap.first.start && position <= swap.first.end) {
    return position + (swap.second.end - swap.second.start + 1)
  }
  if (position >= swap.second.start && position <= swap.second.end) {
    return position - (swap.first.end - swap.first.start + 1)
  }
  return position
}

function toRowColumnShift(op: {
  kind: string
  index: number
  count: number
  before?: number
}): RowColumnShift {
  return {
    axis: op.kind === 'insert-cols' || op.kind === 'remove-cols' ? 'column' : 'row',
    removing: op.kind === 'remove-rows' || op.kind === 'remove-cols',
    index: op.index,
    count: op.count,
    ...(op.kind === 'move-rows' && op.before !== undefined
      ? { swap: toSwapSpans({ index: op.index, count: op.count, before: op.before }) }
      : {}),
  }
}

/// Same clamping the save-side drawing shift applies: marks inside a removed
/// span collapse onto its start (offset reset to 0).
function moveAnchorMark(
  position: number,
  shift: RowColumnShift,
): { position: number; clamped: boolean } {
  if (shift.removing) {
    if (position >= shift.index + shift.count) {
      return { position: position - shift.count, clamped: false }
    }
    if (position >= shift.index) return { position: shift.index, clamped: true }
    return { position, clamped: false }
  }
  return {
    position: position >= shift.index ? position + shift.count : position,
    clamped: false,
  }
}

function shiftVisualAnchor(
  anchor: WorkbookVisualObject['anchor'],
  shift: RowColumnShift,
): WorkbookVisualObject['anchor'] {
  if (shift.swap) {
    // Judged as a pair: only anchors fully inside one swapped block move;
    // anchors outside or spanning the blocks stay, straddles stay untouched
    // (the session visual just keeps its screen position).
    const fromRow = anchor.fromRow
    const toRow = anchor.toRow
    const { first, second } = shift.swap
    const inside = (span: { start: number; end: number }): boolean =>
      fromRow >= span.start && toRow <= span.end
    if (!inside(first) && !inside(second)) return anchor
    const mappedFrom = swapPosition(fromRow, shift.swap)
    return { ...anchor, fromRow: mappedFrom, toRow: mappedFrom + (toRow - fromRow) }
  }
  const from = moveAnchorMark(shift.axis === 'row' ? anchor.fromRow : anchor.fromColumn, shift)
  const to = moveAnchorMark(shift.axis === 'row' ? anchor.toRow : anchor.toColumn, shift)
  return shift.axis === 'row'
    ? {
        ...anchor,
        fromRow: from.position,
        toRow: to.position,
        fromRowOffset: from.clamped ? 0 : anchor.fromRowOffset,
        toRowOffset: to.clamped ? 0 : anchor.toRowOffset,
      }
    : {
        ...anchor,
        fromColumn: from.position,
        toColumn: to.position,
        fromColumnOffset: from.clamped ? 0 : anchor.fromColumnOffset,
        toColumnOffset: to.clamped ? 0 : anchor.toColumnOffset,
      }
}

/// Shifts a chart `c:f`-style reference on the edited sheet; null when the
/// whole referenced range was removed, the input when it cannot be parsed or
/// points at another sheet.
function shiftSeriesRef(ref: string, sheetName: string, shift: RowColumnShift): string | null {
  const split = splitSheetRef(ref)
  if (!split || split.sheetName !== sheetName) return ref
  let area
  try {
    area = parseRange(split.range)
  } catch {
    return ref
  }
  let start = shift.axis === 'row' ? area.startRow : area.startColumn
  let end = shift.axis === 'row' ? area.endRow : area.endColumn
  const { index, count } = shift
  if (shift.swap) {
    // Three-way like the save side: ranges inside one block move with it,
    // ranges outside or spanning stay; torn ranges keep their old text (the
    // save's own chart-reference pass decides whether that fails closed).
    const { first, second } = shift.swap
    const inside = (span: { start: number; end: number }): boolean =>
      start >= span.start && end <= span.end
    if (!inside(first) && !inside(second)) return ref
    const delta = swapPosition(start, shift.swap) - start
    start += delta
    end += delta
  } else if (shift.removing) {
    if (start >= index && end < index + count) return null
    start = start >= index + count ? start - count : start >= index ? index : start
    end = end >= index + count ? end - count : end >= index ? index - 1 : end
  } else if (end >= index) {
    // An insert above shifts the range, an insert inside extends it, but not
    // past the end of the sheet.
    const last = (shift.axis === 'row' ? MAX_GRID_ROWS : MAX_GRID_COLUMNS) - 1
    if (start >= index) start += count
    if (start > last) return null
    end = Math.min(end + count, last)
  }
  const moved =
    shift.axis === 'row'
      ? { ...area, startRow: start, endRow: end }
      : { ...area, startColumn: start, endColumn: end }
  const name = sheetName.replace(/'/g, "''")
  const cell = (row: number, column: number): string => `$${columnLabel(column)}$${row + 1}`
  const head = cell(moved.startRow, moved.startColumn)
  const tail = cell(moved.endRow, moved.endColumn)
  return `'${name}'!${head}${head === tail ? '' : `:${tail}`}`
}

/// A destroyed reference drops so the save falls back to literal values.
/// `places` are for `shiftOrRestore`.
function shiftSeriesEntry<
  T extends { valuesRef?: string | undefined; categoriesRef?: string | undefined },
>(
  entry: T,
  places: readonly string[],
  sheetName: string,
  op: RowColumnJournalOp,
  undone: StructuralJournalOp | null,
): T {
  const shift = toRowColumnShift(op)
  const moved = (field: 'valuesRef' | 'categoriesRef'): string | undefined =>
    shiftOrRestore(
      places.map((place) => `${place} ${field}`),
      entry[field],
      op,
      undone,
      (ref) => (ref === undefined ? ref : (shiftSeriesRef(ref, sheetName, shift) ?? undefined)),
    )
  const next = { ...entry }
  const valuesRef = moved('valuesRef')
  if (valuesRef === undefined) delete next.valuesRef
  else next.valuesRef = valuesRef
  const categoriesRef = moved('categoriesRef')
  if (categoriesRef === undefined) delete next.categoriesRef
  else next.categoriesRef = categoriesRef
  return next
}

/// Shifts one visual's anchor (own sheet) and chart references (matched by
/// sheet name) into the post-operation coordinate space. Also used on the
/// in-memory file visuals so the preview and live sync track the new space.
export function shiftVisualForStructuralOp(
  visual: WorkbookVisualObject,
  sheetId: string,
  sheetName: string | undefined,
  op: StructuralJournalOp,
  undone: StructuralJournalOp | null = null,
): WorkbookVisualObject {
  if (!('index' in op)) return visual
  const anchor =
    visual.sheetId === sheetId
      ? shiftOrRestore([`anchor ${visual.id}`], visual.anchor, op, undone, (item) =>
          shiftVisualAnchor(item, toRowColumnShift(op)),
        )
      : visual.anchor
  const place = `chart ${visual.chartPath ?? visual.id}`
  const chart =
    visual.chart === undefined || sheetName === undefined
      ? visual.chart
      : {
          ...visual.chart,
          series: visual.chart.series.map((series, at) =>
            shiftSeriesEntry(series, [`${place} ${at}`], sheetName, op, undone),
          ),
        }
  return { ...visual, anchor, ...(chart === undefined ? {} : { chart }) }
}

export type RowColumnJournalOp = Extract<StructuralJournalOp, { index: number }>

/// Inserts and removals of rows and columns, by the range object of their mutation. Univer
/// undoes each with the same object: that tells its undo from another op at the same place.
const opsByRange = new WeakMap<object, { journal: EditJournal; op: RowColumnJournalOp }>()

/// How to put back what a removal dropped.
const undoSteps = new WeakMap<StructuralJournalOp, (() => void)[]>()

/// `step` runs if `removal` is undone, once everything else has moved back.
export function whenUndone(removal: StructuralJournalOp, step: () => void): void {
  undoSteps.set(removal, [...(undoSteps.get(removal) ?? []), step])
}

export function restoreRemoved(removal: StructuralJournalOp): void {
  for (const step of undoSteps.get(removal) ?? []) step()
}

/// What a removal made of anchors and references, with the values from before.
const valuesBefore = new WeakMap<StructuralJournalOp, Map<string, unknown>>()

/// Shifts the anchor or reference at a place for `op`. A removal cuts it off, and an
/// insert can't reverse that. So the undo of a removal (`undone`) gives back the value
/// from before, if this is still the one that the removal has left. The first of the
/// `places` is its own, the others are those that it may have been copied from.
export function shiftOrRestore<T>(
  places: readonly string[],
  value: T,
  op: StructuralJournalOp,
  undone: StructuralJournalOp | null,
  shift: (value: T) => T,
): T {
  const [own, ...others] = places.map((place) => `${place} ${JSON.stringify(value)}`)
  const before = undone && valuesBefore.get(undone)
  const known = [own, ...(value === undefined ? [] : others)].find((key) => before?.has(key!))
  if (known !== undefined) return before!.get(known) as T
  const next = shift(value)
  if (op.kind.startsWith('remove')) {
    const values = valuesBefore.get(op) ?? new Map<string, unknown>()
    valuesBefore.set(op, values.set(`${places[0]} ${JSON.stringify(next)}`, value))
  }
  return next
}

/// Whether all of these cells are in the rows or columns of `op`.
export function cellsWithin(
  op: RowColumnJournalOp,
  cells: {
    readonly startRow: number
    readonly endRow: number
    readonly startColumn: number
    readonly endColumn: number
  } | null,
): boolean {
  if (cells === null) return false
  const rows = op.kind.endsWith('rows')
  return (
    (rows ? cells.startRow : cells.startColumn) >= op.index &&
    (rows ? cells.endRow : cells.endColumn) < op.index + op.count
  )
}

/// Sizes and merges recorded since an insert or a removal, for the lines as they are once
/// `op` has undone it. Null if other lines have been inserted, removed or moved since then.
function movedAlong(
  since: readonly StructuralJournalOp[],
  op: RowColumnJournalOp,
): StructuralJournalOp[] | null {
  if (since.some((entry) => 'index' in entry)) return null
  const { index, count } = op
  const rows = op.kind.endsWith('rows')
  const removing = op.kind.startsWith('remove')
  const move = (start: number, end: number): { start: number; end: number } =>
    removing
      ? {
          start: start < index ? start : Math.max(index, start - count),
          end: end < index ? end : Math.max(index - 1, end - count),
        }
      : { start: start < index ? start : start + count, end: end < index ? end : end + count }
  return since.flatMap((entry): StructuralJournalOp[] => {
    if ('range' in entry) {
      const { range } = entry
      const { start, end } = rows
        ? move(range.startRow, range.endRow)
        : move(range.startColumn, range.endColumn)
      const lines = rows ? { startRow: start, endRow: end } : { startColumn: start, endColumn: end }
      return start > end ? [] : [{ ...entry, range: { ...range, ...lines } }]
    }
    if (!('start' in entry) || !entry.kind.startsWith(rows ? 'set-row' : 'set-col')) return [entry]
    // Lines that come back in the middle keep their own size.
    const isSplit = !removing && entry.start < index && entry.end >= index
    return (isSplit ? [entry.start, index] : [entry.start])
      .map((start, at) => ({
        ...entry,
        ...move(start, isSplit && at === 0 ? index - 1 : entry.end),
      }))
      .filter(({ start, end }) => start <= end)
  })
}

/// Removes a previously recorded op by identity (undo of a ribbon-recorded
/// op, e.g. set-col-style). No-op if absent.
export function removeStructuralOp(
  journal: EditJournal,
  sheetId: string,
  op: StructuralJournalOp,
): void {
  const ops = journal.structuralOps.get(sheetId)
  if (!ops) return
  const index = ops.lastIndexOf(op)
  if (index === -1) return
  ops.splice(index, 1)
  if (ops.length === 0) journal.structuralOps.delete(sheetId)
}

/// Records a row/column insert/removal and shifts existing cell entries into
/// the new coordinate space (entries inside a removed range are dropped).
/// `sheetName` (the edited sheet's name) additionally shifts chart series
/// references held in the journal.
///
/// `range` is the range object of the mutation, see `opsByRange`. The undo of a removal
/// takes the removal out again: saved as an insert, it would leave empty lines for
/// everything that Univer doesn't bring back, like cells that weren't loaded.
/// Returns the op that `op` undoes, for `shiftOrRestore` and `restoreRemoved`, and
/// whether this puts back lines that the file still has. New ones it hasn't.
export function recordStructuralOp(
  journal: EditJournal,
  sheetId: string,
  op: StructuralJournalOp,
  sheetName?: string,
  range?: object,
): { undone: StructuralJournalOp | null; inFile: boolean } {
  const ops = journal.structuralOps.get(sheetId) ?? []
  const removing = op.kind === 'remove-rows' || op.kind === 'remove-cols'
  let undone: StructuralJournalOp | null = null
  let since: StructuralJournalOp[] | null = null
  if (range && 'index' in op) {
    const known = opsByRange.get(range)
    if (known?.journal === journal && known.op.kind !== op.kind) undone = known.op
    opsByRange.set(range, { journal, op })
    const at = undone === null ? -1 : ops.lastIndexOf(undone)
    if (at >= 0) since = movedAlong(ops.slice(at + 1), op)
    if (since !== null) ops.length = at
  }
  // Undo of a just-recorded insert arrives as its exact inverse remove: cancel the
  // pair instead of stacking two shifting ops. Otherwise a refused insert (e.g. the
  // structural-shift guard) could never be cleared from the journal and every later
  // save would keep hitting the same guard.
  const last = ops[ops.length - 1]
  const cancels =
    'index' in op &&
    last !== undefined &&
    'index' in last &&
    ((op.kind === 'remove-rows' || op.kind === 'remove-cols') &&
    last.kind === (op.kind === 'remove-rows' ? 'insert-rows' : 'insert-cols') &&
    last.index === op.index &&
    last.count === op.count
      ? true
      : // Undo of a move arrives as its exact inverse move.
        op.kind === 'move-rows' &&
        last.kind === 'move-rows' &&
        op.count === last.count &&
        op.index === (last.before > last.index ? last.before - last.count : last.before) &&
        op.before === (last.before > last.index ? last.index : last.index + last.count))
  if (since !== null) for (const entry of since) ops.push(entry)
  else if (cancels) ops.pop()
  else ops.push(op)
  if (ops.length === 0) journal.structuralOps.delete(sheetId)
  else journal.structuralOps.set(sheetId, ops)

  // Merges don't move cells; covered-cell clears arrive as value mutations.
  // (`in` narrowing: TS doesn't compose `||` checks on multi-literal kinds.)
  if (!('index' in op)) return { undone: null, inFile: false }
  const rowColumnOp = op
  const axis = op.kind === 'insert-cols' || op.kind === 'remove-cols' ? 'column' : 'row'
  const swap = rowColumnOp.kind === 'move-rows' ? toSwapSpans(rowColumnOp) : null
  const movePosition = (position: number): number | null => {
    const { index, count } = rowColumnOp
    if (swap) return swapPosition(position, swap)
    if (removing) {
      if (position >= index && position < index + count) return null
      return position >= index + count ? position - count : position
    }
    return position >= index ? position + count : position
  }
  const sheetEntries = journal.cells.get(sheetId)
  if (sheetEntries && sheetEntries.size > 0) {
    const shifted = new Map<string, JournalEntry>()
    const removed: JournalEntry[] = []
    for (const entry of sheetEntries.values()) {
      const moved = movePosition(axis === 'row' ? entry.row : entry.column)
      if (moved === null) {
        removed.push(entry)
        continue
      }
      const next = axis === 'row' ? { ...entry, row: moved } : { ...entry, column: moved }
      shifted.set(`${next.row}:${next.column}`, next)
    }
    journal.cells.set(sheetId, shifted)
    if (removed.length > 0) {
      whenUndone(op, () => {
        const entries = journal.cells.get(sheetId) ?? new Map<string, JournalEntry>()
        for (const entry of removed) entries.set(`${entry.row}:${entry.column}`, entry)
        journal.cells.set(sheetId, entries)
      })
    }
  }
  const fills = journal.bulkConstantFills.get(sheetId)
  if (fills && fills.length > 0) {
    const shiftedFills: JournalBulkConstantFill[] = []
    const removed: JournalBulkConstantFill[] = []
    for (const fill of fills) {
      const start = axis === 'row' ? fill.startRow : fill.startColumn
      const end = axis === 'row' ? fill.endRow : fill.endColumn
      const from = Math.max(start, op.index)
      const to = Math.min(end, op.index + op.count - 1)
      if (removing && from <= to) {
        removed.push(
          axis === 'row'
            ? { ...fill, startRow: from, endRow: to }
            : { ...fill, startColumn: from, endColumn: to },
        )
      }
      let segmentStart: number | null = null
      let segmentEnd: number | null = null
      const flush = () => {
        if (segmentStart === null || segmentEnd === null) return
        shiftedFills.push(
          axis === 'row'
            ? { ...fill, startRow: segmentStart, endRow: segmentEnd }
            : { ...fill, startColumn: segmentStart, endColumn: segmentEnd },
        )
        segmentStart = null
        segmentEnd = null
      }
      for (let position = start; position <= end; position += 1) {
        const moved = movePosition(position)
        if (moved === null) {
          flush()
          continue
        }
        if (segmentStart === null || segmentEnd === null) {
          segmentStart = moved
          segmentEnd = moved
        } else if (moved === segmentEnd + 1) {
          segmentEnd = moved
        } else {
          flush()
          segmentStart = moved
          segmentEnd = moved
        }
      }
      flush()
    }
    if (shiftedFills.length > 0) journal.bulkConstantFills.set(sheetId, shiftedFills)
    else journal.bulkConstantFills.delete(sheetId)
    if (removed.length > 0) {
      whenUndone(op, () => {
        const rest = journal.bulkConstantFills.get(sheetId) ?? []
        journal.bulkConstantFills.set(sheetId, [...rest, ...removed])
      })
    }
  }
  const links = journal.hyperlinks.get(sheetId)
  if (links && links.size > 0) {
    const shiftedLinks = new Map<string, string | null>()
    const removed: [string, string | null][] = []
    for (const [key, target] of links) {
      const [row, column] = key.split(':').map(Number)
      if (row === undefined || column === undefined) continue
      const moved = movePosition(axis === 'row' ? row : column)
      if (moved === null) {
        removed.push([key, target])
        continue
      }
      const next = axis === 'row' ? `${moved}:${column}` : `${row}:${moved}`
      shiftedLinks.set(next, target)
    }
    journal.hyperlinks.set(sheetId, shiftedLinks)
    if (removed.length > 0) {
      whenUndone(op, () => {
        const rest = journal.hyperlinks.get(sheetId) ?? []
        journal.hyperlinks.set(sheetId, new Map([...rest, ...removed]))
      })
    }
  }
  // Session print ranges already include earlier edits. Only the new operation
  // moves them. File-defined ranges are mapped separately at print/save time.
  const pageSetup = journal.pageSetup.get(sheetId)
  if (pageSetup?.printArea !== undefined) {
    recordPageSetup(journal, sheetId, {
      printArea: shiftOrRestore([`area ${sheetId}`], pageSetup.printArea, op, undone, (area) =>
        area ? (mapAreasToScreen([area], [op])[0] ?? null) : area,
      ),
    })
  }
  if (axis === 'row' && pageSetup?.printTitles !== undefined) {
    recordPageSetup(journal, sheetId, {
      printTitles: shiftOrRestore(
        [`titles ${sheetId}`],
        pageSetup.printTitles,
        op,
        undone,
        (rows) => (rows && /^\d+:\d+$/.test(rows) ? mapTitleRowsToScreen(rows, [op]) : rows),
      ),
    })
  }
  // A manual page break sitting on a deleted line disappears with it.
  const breaksKey = axis === 'row' ? 'rowBreaks' : 'colBreaks'
  const breaks = pageSetup?.[breaksKey]
  if (pageSetup && breaks !== undefined) {
    const moved = shiftOrRestore([`${breaksKey} ${sheetId}`], breaks, op, undone, (lines) =>
      [
        ...new Set(
          lines
            .map(movePosition)
            .filter((position): position is number => position !== null && position > 0),
        ),
      ].sort((a, b) => a - b),
    )
    recordPageSetup(journal, sheetId, { [breaksKey]: moved })
  }
  // Session visuals and pending chart edits follow the same shift: the save
  // appends/applies them after the file's own structural pass, so they must
  // already live in post-operation coordinates.
  const shift = toRowColumnShift(rowColumnOp)
  journal.visualAdds.forEach((visual, at) => {
    journal.visualAdds[at] = shiftVisualForStructuralOp(visual, sheetId, sheetName, op, undone)
  })
  for (let at = journal.cellImageAdds.length - 1; at >= 0; at -= 1) {
    const entry = journal.cellImageAdds[at]
    if (!entry || entry.sheetId !== sheetId) continue
    const moved = movePosition(axis === 'row' ? entry.row : entry.column)
    if (moved === null) {
      journal.cellImageAdds.splice(at, 1)
      whenUndone(op, () => journal.cellImageAdds.push(entry))
    } else if (axis === 'row') journal.cellImageAdds[at] = { ...entry, row: moved }
    else journal.cellImageAdds[at] = { ...entry, column: moved }
  }
  for (const [id, entry] of journal.visualEdits) {
    if (entry.sheetId !== sheetId || entry.anchor === undefined) continue
    const anchor = shiftOrRestore([`edited anchor ${id}`], entry.anchor, op, undone, (item) =>
      shiftVisualAnchor(item, shift),
    )
    journal.visualEdits.set(id, { ...entry, anchor })
  }
  if (sheetName !== undefined) {
    for (const [chartPath, edit] of journal.chartEdits) {
      if (edit.series === undefined && edit.seriesSet === undefined) continue
      // The live data sync records edits with references from the chart as it is now.
      const places = (at: number): string[] => [
        `set ${chartPath} ${at}`,
        `chart ${chartPath} ${at}`,
      ]
      journal.chartEdits.set(chartPath, {
        ...edit,
        ...(edit.series === undefined
          ? {}
          : {
              series: edit.series.map((entry) =>
                shiftSeriesEntry(
                  entry,
                  [`edit ${chartPath} ${entry.index}`, ...places(entry.index)],
                  sheetName,
                  op,
                  undone,
                ),
              ),
            }),
        ...(edit.seriesSet === undefined
          ? {}
          : {
              seriesSet: edit.seriesSet.map((entry, at) =>
                shiftSeriesEntry(entry, places(at), sheetName, op, undone),
              ),
            }),
      })
    }
  }
  return { undone, inFile: since !== null && !removing }
}

export function structuralOpCount(journal: EditJournal): number {
  let total = 0
  for (const ops of journal.structuralOps.values()) total += ops.length
  return total
}

type AxisValueOp = Extract<StructuralJournalOp, { size: number | null } | { hidden: boolean }>

const MAX_AXIS_SPAN = 100_000

function isAxisValueOp(op: StructuralJournalOp): op is AxisValueOp {
  return 'size' in op || 'hidden' in op
}

/// Last write wins per line, equal neighbours join into one span.
function compactAxisValueOps(ops: readonly AxisValueOp[]): AxisValueOp[] {
  if (ops.length < 2) return [...ops]
  const points = [...new Set(ops.flatMap((op) => [op.start, op.end + 1]))].sort((a, b) => a - b)
  const cellOf = new Map(points.map((point, index) => [point, index]))
  const winner: Array<AxisValueOp | undefined> = new Array(points.length - 1)
  const next = points.map((_, index) => index)
  const unpainted = (cell: number): number => {
    let at = cell
    while (next[at] !== at) at = next[at]!
    while (cell !== at) {
      const after = next[cell]!
      next[cell] = at
      cell = after
    }
    return at
  }
  for (let index = ops.length - 1; index >= 0; index -= 1) {
    const op = ops[index]!
    const stop = cellOf.get(op.end + 1)!
    for (let cell = unpainted(cellOf.get(op.start)!); cell < stop; cell = unpainted(cell)) {
      winner[cell] = op
      next[cell] = cell + 1
    }
  }
  const valueOf = (op: AxisValueOp): unknown => ('size' in op ? op.size : op.hidden)
  const out: AxisValueOp[] = []
  winner.forEach((op, cell) => {
    if (!op) return
    const start = points[cell]!
    const end = points[cell + 1]! - 1
    const last = out[out.length - 1]
    if (
      last &&
      last.end + 1 === start &&
      valueOf(last) === valueOf(op) &&
      end - last.start < MAX_AXIS_SPAN
    ) {
      out[out.length - 1] = { ...last, end }
    } else {
      out.push({ ...op, start, end })
    }
  })
  return out
}

/// Undo replays sizes one line at a time, so the journal can hold thousands
/// of ops for what is a handful of spans. Line numbers only mean the same
/// thing between two row/column shifts, so each stretch compacts on its own.
function compactStructuralOps(ops: readonly StructuralJournalOp[]): StructuralJournalOp[] {
  const out: StructuralJournalOp[] = []
  let pending = new Map<AxisValueOp['kind'], AxisValueOp[]>()
  const flush = (): void => {
    for (const group of pending.values()) out.push(...compactAxisValueOps(group))
    pending = new Map()
  }
  for (const op of ops) {
    if (isAxisValueOp(op)) {
      const group = pending.get(op.kind)
      if (group) group.push(op)
      else pending.set(op.kind, [op])
      continue
    }
    if ('index' in op) flush()
    out.push(op)
  }
  flush()
  return out
}

/// A row reset to auto height carries no size of its own; Excel still stores
/// the fitted height (ht without customHeight) and shows that on open. Only
/// rows past the last row shift are still at their live line numbers.
function withFittedRowHeights(
  ops: readonly StructuralJournalOp[],
  fittedHeight: (row: number) => number | undefined,
): StructuralJournalOp[] {
  let lastShift = -1
  ops.forEach((op, index) => {
    if (op.kind === 'insert-rows' || op.kind === 'remove-rows' || op.kind === 'move-rows') {
      lastShift = index
    }
  })
  return ops.flatMap((op, index) => {
    if (index <= lastShift || op.kind !== 'set-row-size' || op.size !== null) return [op]
    const runs: AxisValueOp[] = []
    for (let row = op.start; row <= op.end; row += 1) {
      const height = fittedHeight(row)
      const last = runs[runs.length - 1]
      const size = height === undefined ? null : height
      if (last && 'size' in last && last.size === size)
        runs[runs.length - 1] = { ...last, end: row }
      else if (size === null) runs.push({ kind: op.kind, start: row, end: row, size })
      else runs.push({ kind: op.kind, start: row, end: row, size, fitted: true })
    }
    return runs
  })
}

/// Each row size is a pass over the whole sheet for the gateway.
const MAX_SAVE_FITTED_SIZES = 1_000

export function toSaveStructuralOps(
  journal: EditJournal,
  /// Live auto-fit height of a row in points, when the grid has measured one.
  fittedRowHeight?: (sheetId: string, row: number) => number | undefined,
): WorkbookStructuralOp[] {
  const build = (fit: boolean): WorkbookStructuralOp[] => {
    const ops: WorkbookStructuralOp[] = []
    for (const [sheetId, sheetOps] of journal.structuralOps) {
      if (isSheetRemoved(journal, sheetId)) continue
      const compacted = compactStructuralOps(sheetOps)
      const resolved =
        fit && fittedRowHeight
          ? withFittedRowHeights(compacted, (row) => fittedRowHeight(sheetId, row))
          : compacted
      for (const op of resolved) ops.push({ sheetId, ...op })
    }
    return ops
  }
  if (!fittedRowHeight) return build(false)
  const fitted = build(true)
  // Many differently fitted rows must not cost the save: they fall back to
  // plain auto rows, which reopen at the default height.
  const heights = fitted.filter((op) => op.kind === 'set-row-size' && op.fitted).length
  return heights > MAX_SAVE_FITTED_SIZES ? build(false) : fitted
}

export interface BulkConstantFillRecord {
  readonly fill: JournalBulkConstantFill
  /// The value entries the fill superseded, as plain data: the fill's undo
  /// must put them back or undoing the fill would also revert the clear/copy
  /// that preceded it.
  readonly purgedCells: JournalEntry[]
}

export function recordBulkConstantFill(
  journal: EditJournal,
  fill: WorkbookBulkConstantFill,
): BulkConstantFillRecord {
  const entry: JournalBulkConstantFill =
    'journalId' in fill && typeof fill.journalId === 'number'
      ? (fill as JournalBulkConstantFill)
      : { ...fill, journalId: ++bulkConstantFillSequence }
  const fills = journal.bulkConstantFills.get(fill.sheetId) ?? []
  fills.push(entry)
  journal.bulkConstantFills.set(fill.sheetId, fills)
  // Earlier per-cell value entries under the fill (a clear_range that emptied
  // the column, a stale write) must not outlive it: reads give cell entries
  // priority and the save planner applies them after fills, so leaving them
  // in place silently reverts the filled cells. Drop their value part; keep
  // styling, which the fill does not touch.
  const purgedCells: JournalEntry[] = []
  const cells = journal.cells.get(fill.sheetId)
  if (cells) {
    for (const [key, cell] of cells) {
      if (
        !cell.hasValue ||
        cell.row < fill.startRow ||
        cell.row > fill.endRow ||
        cell.column < fill.startColumn ||
        cell.column > fill.endColumn
      )
        continue
      purgedCells.push(cell)
      if (cell.style !== undefined || cell.styleReset !== undefined || cell.followsHorizontal) {
        cells.set(key, {
          row: cell.row,
          column: cell.column,
          hasValue: false,
          value: null,
          ...(cell.style === undefined ? {} : { style: cell.style }),
          ...(cell.styleReset === undefined ? {} : { styleReset: cell.styleReset }),
          ...(cell.followsHorizontal ? { followsHorizontal: true } : {}),
        })
      } else {
        cells.delete(key)
      }
    }
  }
  return { fill: entry, purgedCells }
}

/// Reinstates entries a bulk fill purged, when that fill is undone.
export function restoreJournalCells(
  journal: EditJournal,
  sheetId: string,
  entries: readonly JournalEntry[],
): void {
  if (entries.length === 0) return
  let cells = journal.cells.get(sheetId)
  if (!cells) {
    cells = new Map()
    journal.cells.set(sheetId, cells)
  }
  for (const entry of entries) cells.set(`${entry.row}:${entry.column}`, entry)
}

export function removeBulkConstantFill(journal: EditJournal, fill: WorkbookBulkConstantFill): void {
  const fills = journal.bulkConstantFills.get(fill.sheetId)
  if (!fills) return
  const journalId =
    'journalId' in fill && typeof fill.journalId === 'number' ? fill.journalId : undefined
  if (journalId === undefined) {
    const at = fills.lastIndexOf(fill as JournalBulkConstantFill)
    if (at >= 0) fills.splice(at, 1)
  } else {
    for (let at = fills.length - 1; at >= 0; at -= 1) {
      if (fills[at]?.journalId === journalId) fills.splice(at, 1)
    }
  }
  if (fills.length === 0) journal.bulkConstantFills.delete(fill.sheetId)
}

export function toSaveBulkConstantFills(journal: EditJournal): WorkbookBulkConstantFill[] {
  const fills: WorkbookBulkConstantFill[] = []
  for (const [sheetId, entries] of journal.bulkConstantFills) {
    if (isSheetRemoved(journal, sheetId)) continue
    for (const { journalId: _journalId, ...fill } of entries) fills.push(fill)
  }
  return fills
}

/// Ordered range fills use last-write-wins semantics; an explicit per-cell
/// journal entry always wins because it represents a later/specific edit.
export function bulkConstantFillValueAt(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
): { found: true; value: WorkbookBulkConstantFill['value'] } | { found: false } {
  if (journal.cells.get(sheetId)?.get(`${row}:${column}`)?.hasValue) return { found: false }
  const fills = journal.bulkConstantFills.get(sheetId)
  if (!fills) return { found: false }
  for (let at = fills.length - 1; at >= 0; at -= 1) {
    const fill = fills[at]
    if (
      fill &&
      row >= fill.startRow &&
      row <= fill.endRow &&
      column >= fill.startColumn &&
      column <= fill.endColumn
    ) {
      return { found: true, value: fill.value }
    }
  }
  return { found: false }
}

export function journalCellContentAt(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
):
  | {
      found: true
      value: WorkbookBulkConstantFill['value']
      formula: string | null
    }
  | { found: false } {
  const entry = journal.cells.get(sheetId)?.get(`${row}:${column}`)
  if (entry?.hasValue) {
    return {
      found: true,
      value: entry.value,
      formula: entry.formula ?? null,
    }
  }
  const fill = bulkConstantFillValueAt(journal, sheetId, row, column)
  return fill.found ? { found: true, value: fill.value, formula: null } : fill
}

/// Ingests a `sheet.mutation.set-range-values` payload. Returns the entries
/// that were recorded. `resolveSharedFormula` materializes shared-formula
/// followers (`si` with no `f` — tiled paste / fill) into a concrete formula
/// string; without it such cells journal as plain values and the follow-up
/// recalc mutation can wipe them entirely.
export function recordSetRangeValues(
  journal: EditJournal,
  sheetId: string,
  cellValue: unknown,
  resolveSharedFormula?: SharedFormulaResolver,
): JournalEntry[] {
  if (typeof cellValue !== 'object' || cellValue === null) return []
  const recorded: JournalEntry[] = []
  for (const [rowKey, rowValue] of Object.entries(cellValue)) {
    const row = Number(rowKey)
    if (!Number.isInteger(row) || row < 0) continue
    if (typeof rowValue !== 'object' || rowValue === null) continue
    for (const [columnKey, cell] of Object.entries(rowValue as Record<string, unknown>)) {
      const column = Number(columnKey)
      if (!Number.isInteger(column) || column < 0) continue
      let ingest = cell
      if (resolveSharedFormula && typeof cell === 'object' && cell !== null) {
        const data = cell as { f?: unknown; si?: unknown }
        const hasFormula = typeof data.f === 'string' && data.f.length > 0
        if (!hasFormula && typeof data.si === 'string' && data.si.length > 0) {
          const materialized = resolveSharedFormula(row, column, data.si)
          if (materialized) ingest = { ...cell, f: materialized }
        }
      }
      const entry = mergeIntoJournal(journal, sheetId, row, column, ingest)
      if (entry) recorded.push(entry)
    }
  }
  return recorded
}

/// Ingests a `sheet.mutation.set.numfmt` payload
/// (`{refMap: {key: {pattern}}, values: {key: {ranges}}}`).
export function recordSetNumfmt(
  journal: EditJournal,
  sheetId: string,
  params: unknown,
): JournalEntry[] {
  if (typeof params !== 'object' || params === null) return []
  const { refMap, values } = params as { refMap?: unknown; values?: unknown }
  if (
    typeof refMap !== 'object' ||
    refMap === null ||
    typeof values !== 'object' ||
    values === null
  ) {
    return []
  }
  const recorded: JournalEntry[] = []
  for (const [key, group] of Object.entries(values as Record<string, unknown>)) {
    const pattern = (refMap as Record<string, { pattern?: unknown } | undefined>)[key]?.pattern
    if (typeof pattern !== 'string' || pattern.length === 0) continue
    const ranges = (group as { ranges?: unknown }).ranges
    if (!Array.isArray(ranges)) continue
    for (const range of ranges) {
      if (typeof range !== 'object' || range === null) continue
      const { startRow, endRow, startColumn, endColumn } = range as Record<string, unknown>
      if (![startRow, endRow, startColumn, endColumn].every(isBoundedIndex)) continue
      for (let row = startRow as number; row <= (endRow as number); row += 1) {
        for (let column = startColumn as number; column <= (endColumn as number); column += 1) {
          const entry = mergeIntoJournal(journal, sheetId, row, column, {
            s: { n: { pattern } },
          })
          if (entry) recorded.push(entry)
        }
      }
    }
  }
  return recorded
}

/// Ingests a `sheet.mutation.remove.numfmt` payload (`{ranges}`). Univer
/// clears a number format through this mutation — picking General in the
/// ribbon and Convert-to-number both route here — so an unjournaled removal
/// leaves the file's old format (text `@` included) to resurrect on save.
/// The gateway maps the General pattern to numFmtId 0.
export function recordRemoveNumfmt(
  journal: EditJournal,
  sheetId: string,
  params: unknown,
): JournalEntry[] {
  if (typeof params !== 'object' || params === null) return []
  const { ranges } = params as { ranges?: unknown }
  if (!Array.isArray(ranges)) return []
  const recorded: JournalEntry[] = []
  for (const range of ranges) {
    if (typeof range !== 'object' || range === null) continue
    const { startRow, endRow, startColumn, endColumn } = range as Record<string, unknown>
    if (![startRow, endRow, startColumn, endColumn].every(isBoundedIndex)) continue
    for (let row = startRow as number; row <= (endRow as number); row += 1) {
      for (let column = startColumn as number; column <= (endColumn as number); column += 1) {
        const entry = mergeIntoJournal(journal, sheetId, row, column, {
          s: { n: { pattern: 'General' } },
        })
        if (entry) recorded.push(entry)
      }
    }
  }
  return recorded
}

/// Guards the numfmt range expansion: a malformed huge range must not spin.
function isBoundedIndex(value: unknown): boolean {
  return typeof value === 'number' && Number.isInteger(value) && value >= 0 && value < 1_048_576
}

/// Journals a neutral style delta directly — for attributes Univer cannot
/// represent (cell protection). They save to the file but have no on-screen
/// rendering and no undo entry.
export function recordNeutralStyleEdit(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
  delta: WorkbookStyleEdit,
): void {
  let sheetEntries = journal.cells.get(sheetId)
  const previous = sheetEntries?.get(`${row}:${column}`)
  const entry: JournalEntry = previous
    ? { ...previous, style: { ...previous.style, ...delta } }
    : { row, column, hasValue: false, value: null, style: delta }
  if (!sheetEntries) {
    sheetEntries = new Map()
    journal.cells.set(sheetId, sheetEntries)
  }
  sheetEntries.set(`${row}:${column}`, entry)
}

function mergeIntoJournal(
  journal: EditJournal,
  sheetId: string,
  row: number,
  column: number,
  cell: unknown,
): JournalEntry | null {
  let sheetEntries = journal.cells.get(sheetId)
  const previous = sheetEntries?.get(`${row}:${column}`)
  const entry = mergeCellIntoEntry(previous, row, column, cell)
  if (!entry) return null
  if (!sheetEntries) {
    sheetEntries = new Map()
    journal.cells.set(sheetId, sheetEntries)
  }
  sheetEntries.set(`${row}:${column}`, entry)
  return entry
}

function mergeCellIntoEntry(
  previous: JournalEntry | undefined,
  row: number,
  column: number,
  cell: unknown,
): JournalEntry | null {
  // A null cell is a full delete: content cleared, style reset to default.
  if (cell === null || cell === undefined) {
    return { row, column, hasValue: true, value: null, styleReset: true, followsHorizontal: true }
  }
  if (typeof cell !== 'object') return null
  const data = cell as Record<string, unknown>

  const styleDelta =
    typeof data.s === 'object' && data.s !== null
      ? toNeutralStyle(data.s as Record<string, unknown>)
      : undefined
  let style = styleDelta ? { ...previous?.style, ...styleDelta } : previous?.style
  let styleReset = previous?.styleReset === true
  let followsHorizontal = previous?.followsHorizontal === true
  if (styleDelta?.horizontalAlignment !== undefined) followsHorizontal = false
  else if (typeof data.s === 'object' && data.s !== null && 'ht' in data.s && data.s.ht === null) {
    followsHorizontal = true
    if (style?.horizontalAlignment !== undefined) {
      const rest = { ...style }
      delete rest.horizontalAlignment
      style = Object.keys(rest).length === 0 ? undefined : rest
    }
  }
  // Clear Formats sends an explicit `s: null`: earlier deltas are pre-reset
  // and drop; later deltas stack on the default style.
  if ('s' in data && data.s === null) {
    styleReset = true
    style = undefined
    followsHorizontal = true
  }

  let hasValue = previous?.hasValue ?? false
  let value: JournalEntry['value'] = previous?.value ?? null
  let formula = previous?.formula
  const formulaText =
    typeof data.f === 'string' && data.f.length > 0
      ? data.f.startsWith('=')
        ? data.f
        : `=${data.f}`
      : undefined
  let rich = previous?.rich
  const richText = extractRichText(data.p)
  if (formulaText) {
    hasValue = true
    value = null
    formula = formulaText
    rich = undefined
  } else if (richText !== undefined) {
    hasValue = true
    value = richText.text
    formula = undefined
    rich = richText.runs
  } else if ('v' in data) {
    // The formula engine writes calculation results as bare `{v}` mutations;
    // only an explicit `f: null` (editor overwrite) clears a journaled
    // formula — otherwise the value is just the formula's cached result.
    const isCalculationResult = previous?.formula !== undefined && !('f' in data)
    const raw = plainCellValue(data.v, data.t)
    if (isCalculationResult) {
      // keep the journaled formula; the file stores <f> and Excel recalcs
    } else if (raw === null || raw === undefined) {
      hasValue = true
      value = null
      formula = undefined
      rich = undefined
    } else if (
      typeof raw === 'string' ||
      typeof raw === 'boolean' ||
      (typeof raw === 'number' && Number.isFinite(raw))
    ) {
      hasValue = true
      value = raw
      formula = undefined
      rich = undefined
    }
  }

  if (!hasValue && !style && !styleReset && !followsHorizontal) return null
  return {
    row,
    column,
    hasValue,
    value,
    ...(formula === undefined ? {} : { formula }),
    ...(style === undefined ? {} : { style }),
    ...(rich === undefined ? {} : { rich }),
    ...(styleReset ? { styleReset: true } : {}),
    ...(followsHorizontal ? { followsHorizontal: true } : {}),
  }
}

/// Univer keeps booleans as `{v: 0|1, t: BOOLEAN}` (set-range-values
/// normalizes a bare `true` the same way); the file model needs a real
/// boolean or the save writes a number where Excel had TRUE/FALSE.
export function plainCellValue(v: unknown, t: unknown): unknown {
  if (t !== CellValueType.BOOLEAN) return v
  if (typeof v === 'number') return v !== 0
  if (typeof v === 'string') return v === '1' || v.toUpperCase() === 'TRUE'
  return v
}

/// CSS <family-name>s can't start with a digit unless quoted or escaped, and
/// Univer's font-string builder only quotes names containing spaces — an
/// unescaped "12롯데마트행복Medium" invalidates the whole ctx.font assignment
/// and the text paints at the canvas default (10px serif). The renderer
/// escapes the leading digit before handing a family to Univer; the escape
/// must never leak back into the file model.
export function escapeCssLeadingDigit(family: string): string {
  return /^[0-9]/.test(family) ? `\\3${family[0]} ${family.slice(1)}` : family
}

export function unescapeCssLeadingDigit(family: string): string {
  return family.replace(/^\\3([0-9]) /, '$1')
}

function extractRichText(p: unknown): { text: string; runs?: WorkbookRichRun[] } | undefined {
  if (typeof p !== 'object' || p === null) return undefined
  const body = (p as Record<string, unknown>).body
  if (typeof body !== 'object' || body === null) return undefined
  const dataStream = (body as Record<string, unknown>).dataStream
  if (typeof dataStream !== 'string') return undefined
  // Univer streams paragraph breaks as \r; the file model (and xlsx) use \n.
  const text = dataStream
    .replace(/\r?\n$/, '')
    .replace(/\r$/, '')
    .replace(/\r/g, '\n')
  const runs = extractRichRuns(text, (body as Record<string, unknown>).textRuns)
  return runs === undefined ? { text } : { text, runs }
}

/// Univer text runs → neutral per-run styling covering the whole text
/// (gaps become unstyled runs). Undefined when nothing carries styling.
function extractRichRuns(text: string, textRuns: unknown): WorkbookRichRun[] | undefined {
  if (!Array.isArray(textRuns) || text.length === 0) return undefined
  const runs: WorkbookRichRun[] = []
  let cursor = 0
  let anyStyled = false
  const plain = (segment: string): WorkbookRichRun => ({
    text: segment,
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
  })
  for (const raw of textRuns) {
    if (typeof raw !== 'object' || raw === null) continue
    const { st, ed, ts } = raw as { st?: unknown; ed?: unknown; ts?: unknown }
    if (typeof st !== 'number' || typeof ed !== 'number' || st < cursor || ed <= st) continue
    const start = Math.min(st, text.length)
    const end = Math.min(ed, text.length)
    if (start > cursor) runs.push(plain(text.slice(cursor, start)))
    const style = (typeof ts === 'object' && ts !== null ? ts : {}) as Record<string, unknown>
    const color = (style.cl as { rgb?: unknown } | undefined)?.rgb
    const ul = style.ul as { s?: unknown; t?: unknown } | undefined
    const run: WorkbookRichRun = {
      text: text.slice(start, end),
      bold: style.bl === 1,
      italic: style.it === 1,
      underline: ul?.s === 1,
      // Univer TextDecoration.DOUBLE = 10; anything else saves as single.
      ...(ul?.s === 1 && ul.t === 10 ? { underlineStyle: 'double' as const } : {}),
      strikethrough: (style.st as { s?: unknown } | undefined)?.s === 1,
      ...(typeof color === 'string' ? { color } : {}),
      ...(typeof style.fs === 'number' ? { size: style.fs } : {}),
      ...(typeof style.ff === 'string' ? { family: unescapeCssLeadingDigit(style.ff) } : {}),
      // BaselineOffset: 2 = SUBSCRIPT, 3 = SUPERSCRIPT.
      ...(style.va === 2
        ? { vertAlign: 'subscript' as const }
        : style.va === 3
          ? { vertAlign: 'superscript' as const }
          : {}),
    }
    if (
      run.bold ||
      run.italic ||
      run.underline ||
      run.strikethrough ||
      run.color !== undefined ||
      run.size !== undefined ||
      run.family !== undefined ||
      run.vertAlign !== undefined
    ) {
      anyStyled = true
    }
    runs.push(run)
    cursor = end
  }
  if (!anyStyled) return undefined
  if (cursor < text.length) runs.push(plain(text.slice(cursor)))
  return runs.filter((run) => run.text.length > 0)
}

/// Univer BorderStyleTypes numeric values ↔ OOXML border style names.
const UNIVER_BORDER_TO_XLSX: Record<number, string> = {
  1: 'thin',
  2: 'hair',
  3: 'dotted',
  4: 'dashed',
  5: 'dashDot',
  6: 'dashDotDot',
  7: 'double',
  8: 'medium',
  9: 'mediumDashed',
  10: 'mediumDashDot',
  11: 'mediumDashDotDot',
  12: 'slantDashDot',
  13: 'thick',
}
const XLSX_BORDER_TO_UNIVER: Record<string, number> = Object.fromEntries(
  Object.entries(UNIVER_BORDER_TO_XLSX).map(([value, name]) => [name, Number(value)]),
)
const BORDER_EDGE_KEYS: readonly (readonly [
  't' | 'b' | 'l' | 'r',
  'borderTop' | 'borderBottom' | 'borderLeft' | 'borderRight',
])[] = [
  ['t', 'borderTop'],
  ['b', 'borderBottom'],
  ['l', 'borderLeft'],
  ['r', 'borderRight'],
]

type NeutralBorderEdge = NonNullable<WorkbookStyleEdit['borderTop']>

function univerBorderEdgeToNeutral(edge: unknown): NeutralBorderEdge | undefined {
  if (typeof edge !== 'object' || edge === null) return undefined
  const { s, cl } = edge as { s?: unknown; cl?: unknown }
  const style = typeof s === 'number' ? UNIVER_BORDER_TO_XLSX[s] : undefined
  if (style === undefined) return undefined
  const color = extractRgb(cl)
  return {
    style: style as NonNullable<NeutralBorderEdge>['style'],
    ...(color === undefined ? {} : { color }),
  }
}

const UNIVER_HORIZONTAL: Record<number, WorkbookStyleEdit['horizontalAlignment']> = {
  0: 'general',
  1: 'left',
  2: 'center',
  3: 'right',
  4: 'justify',
  6: 'distributed',
  [CENTER_ACROSS_ALIGN]: 'centerContinuous',
}
const UNIVER_VERTICAL: Record<number, WorkbookStyleEdit['verticalAlignment']> = {
  1: 'top',
  2: 'center',
  3: 'bottom',
}

/// "No fill" as a Univer bg value. Univer composes cell/row/column styles by
/// key, so a MISSING bg lets a <col style=> fill bleed through the cell —
/// and set-range-values strips `bg: null` (Tools.removeNull), so null cannot
/// pin it. An empty rgb is defined (blocks the compose fallthrough) yet falsy
/// for every painter that checks bg.rgb. Shared by the file installer, the
/// journal overlay replay, and the ribbon's No Fill.
export const NO_FILL_STYLE: { readonly rgb: '' } = { rgb: '' }

/// "No border" as a Univer bd value, the border twin of NO_FILL_STYLE: an
/// empty bd is dropped by the set-range-values sanitizer, so one NONE edge
/// keeps the key defined (blocks a <col style=> border at compose time) while
/// the renderer skips NONE edges and the save path has no xlsx name for it.
export const NO_BORDER_STYLE: {
  readonly t: { readonly s: BorderStyleTypes.NONE; readonly cl: { readonly rgb: '#000000' } }
} = { t: { s: BorderStyleTypes.NONE, cl: { rgb: '#000000' } } }

/// Converts a Univer IStyleData delta (from a set-range-values mutation) to
/// the renderer-neutral wire format. Unknown keys are ignored; `null` values
/// mean "remove the attribute" and map to explicit `false`.
export function toNeutralStyle(s: Record<string, unknown>): WorkbookStyleEdit | undefined {
  const style: Record<string, unknown> = {}
  if ('bl' in s) style.bold = s.bl === 1
  if ('it' in s) style.italic = s.it === 1
  if ('ul' in s) {
    style.underline = isLineOn(s.ul)
    // Univer TextDecoration.DOUBLE = 10; anything else saves as single.
    if (style.underline) {
      style.underlineStyle = (s.ul as Record<string, unknown>).t === 10 ? 'double' : 'single'
    }
  }
  if ('st' in s) style.strikethrough = isLineOn(s.st)
  if ('va' in s) {
    // BaselineOffset: 2 = SUBSCRIPT, 3 = SUPERSCRIPT; anything else is baseline.
    style.vertAlign = s.va === 2 ? 'subscript' : s.va === 3 ? 'superscript' : null
  }
  if (typeof s.ff === 'string' && s.ff.length > 0) {
    style.fontFamily = unescapeCssLeadingDigit(s.ff)
  }
  if (typeof s.fs === 'number' && Number.isFinite(s.fs) && s.fs > 0) style.fontSize = s.fs
  if ('cl' in s) {
    if (isColorClear(s.cl)) style.fontColor = null
    else {
      const fontColor = extractRgb(s.cl)
      if (fontColor) style.fontColor = fontColor
    }
  }
  if ('bg' in s) {
    if (isColorClear(s.bg)) style.fillColor = null
    else {
      const fillColor = extractRgb(s.bg)
      if (fillColor) style.fillColor = fillColor
    }
  }
  if (typeof s.ht === 'number' && UNIVER_HORIZONTAL[s.ht]) {
    style.horizontalAlignment = UNIVER_HORIZONTAL[s.ht]
  }
  if (typeof s.vt === 'number' && UNIVER_VERTICAL[s.vt]) {
    style.verticalAlignment = UNIVER_VERTICAL[s.vt]
  } else if (s.vt === 0) {
    // Univer's UNSPECIFIED, as horizontal 0 is 'general': the row's or
    // column's vertical alignment does not show through it.
    style.verticalAlignment = null
  }
  if ('tb' in s && typeof s.tb === 'number') style.wrapText = s.tb === 3
  if ('tr' in s) {
    // Univer angles are clockwise-positive; OOXML stores 0-90 up
    // (counterclockwise), 91-180 down (value-90), 255 stacked.
    const tr = s.tr as { a?: unknown; v?: unknown } | null
    if (tr === null) style.textRotation = 0
    else if (tr.v === 1) style.textRotation = 255
    else if (typeof tr.a === 'number' && Number.isFinite(tr.a)) {
      const angle = Math.max(-90, Math.min(90, Math.round(tr.a)))
      style.textRotation = angle > 0 ? 90 + angle : Math.abs(angle)
    }
  }
  if ('pd' in s) {
    // Indent renders as left padding (INDENT_STEP_PX per step); the journal
    // stores the OOXML step count. pd: null clears the indent.
    if (s.pd === null) style.indent = 0
    else if (typeof s.pd === 'object') {
      const left = (s.pd as Record<string, unknown>).l
      if (typeof left === 'number' && Number.isFinite(left)) {
        style.indent = Math.min(250, Math.max(0, Math.round(left / INDENT_STEP_PX)))
      }
    }
  }
  const pattern =
    typeof s.n === 'object' && s.n !== null ? (s.n as Record<string, unknown>).pattern : undefined
  if (typeof pattern === 'string' && pattern.length > 0 && pattern.length <= 255) {
    style.numberFormat = pattern
  }
  if ('bd' in s && typeof s.bd === 'object' && s.bd !== null) {
    const bd = s.bd as Record<string, unknown>
    for (const [univerKey, neutralKey] of BORDER_EDGE_KEYS) {
      if (!(univerKey in bd)) continue
      if (bd[univerKey] === null) {
        style[neutralKey] = null
        continue
      }
      const edge = univerBorderEdgeToNeutral(bd[univerKey])
      if (edge) style[neutralKey] = edge
    }
  }
  return Object.keys(style).length === 0 ? undefined : (style as WorkbookStyleEdit)
}

function isLineOn(value: unknown): boolean {
  return typeof value === 'object' && value !== null && (value as Record<string, unknown>).s === 1
}

function extractRgb(value: unknown): string | undefined {
  if (typeof value !== 'object' || value === null) return undefined
  const rgb = (value as Record<string, unknown>).rgb
  if (typeof rgb !== 'string') return undefined
  const match = /^#?([0-9a-fA-F]{6})$/.exec(rgb)
  return match?.[1] ? `#${match[1].toUpperCase()}` : undefined
}

/// The three shapes Univer uses for "no color": a bare `null` (Clear
/// Formats / setFontColor(null)), `{ rgb: null }` (the facade's
/// setBackground(null) and the reset-*-color commands — SetStyleCommand
/// always wraps the value in `{ rgb }`), and the empty-rgb sentinel the
/// installer writes for fill-less xfs (see toUniverStyle). Missing any of
/// them left "No Fill" out of the journal: the ribbon showed the fill gone,
/// Save stayed disabled, and the file kept the fill.
function isColorClear(value: unknown): boolean {
  if (value === null) return true
  if (typeof value !== 'object') return false
  const rgb = (value as Record<string, unknown>).rgb
  return rgb === null || rgb === ''
}

// General is the cell's own value (0), so a row's or column's alignment
// does not show through it.
const XLSX_HORIZONTAL_TO_UNIVER: Record<string, number> = {
  general: 0,
  left: 1,
  center: 2,
  right: 3,
  justify: 4,
  centerContinuous: CENTER_ACROSS_ALIGN,
  distributed: 6,
}
const XLSX_VERTICAL_TO_UNIVER: Record<string, number> = {
  top: 1,
  center: 2,
  bottom: 3,
}

/// Converts a neutral style delta back to a Univer IStyleData patch, used to
/// re-apply journaled style edits after a streamed viewport re-install.
/// What replaying a journaled cell patches onto its style; a cell that
/// follows its row or column gets its `ht` key taken away, not a value.
export function journalStylePatch(entry: JournalEntry): Record<string, unknown> | undefined {
  if (!entry.style && !entry.followsHorizontal) return undefined
  return {
    ...(entry.style ? fromNeutralStyle(entry.style) : {}),
    ...(entry.followsHorizontal ? { ht: null } : {}),
  }
}

export function fromNeutralStyle(style: WorkbookStyleEdit): Record<string, unknown> {
  const s: Record<string, unknown> = {}
  if (style.bold !== undefined) s.bl = style.bold ? 1 : null
  if (style.italic !== undefined) s.it = style.italic ? 1 : null
  if (style.underline !== undefined) {
    s.ul = style.underline
      ? { s: 1, ...(style.underlineStyle === 'double' ? { t: 10 } : {}) }
      : null
  }
  if (style.strikethrough !== undefined) s.st = style.strikethrough ? { s: 1 } : null
  if (style.vertAlign !== undefined) {
    s.va = style.vertAlign === null ? null : style.vertAlign === 'subscript' ? 2 : 3
  }
  if (style.fontFamily !== undefined) s.ff = escapeCssLeadingDigit(style.fontFamily)
  if (style.fontSize !== undefined) s.fs = style.fontSize
  if (style.fontColor !== undefined) {
    s.cl = style.fontColor === null ? null : { rgb: resolveStyleColor(style.fontColor) }
  }
  // Univer paints one rgb per cell: theme slots resolve through the default
  // palette, patterns and gradients show their foreground / first stop.
  const fill =
    style.fill !== undefined
      ? style.fill === null
        ? null
        : fillDisplayColor(style.fill)
      : style.fillColor
  if (fill !== undefined) {
    // Same empty-rgb sentinel as toUniverStyle: a bare bg: null is stripped
    // by the mutation's removeNull, after which a <col style=> fill composes
    // straight back through the cell the user just cleared.
    s.bg =
      fill === null || fill === undefined ? { ...NO_FILL_STYLE } : { rgb: resolveStyleColor(fill) }
  }
  if (style.horizontalAlignment !== undefined) {
    s.ht = XLSX_HORIZONTAL_TO_UNIVER[style.horizontalAlignment]
  }
  if (style.verticalAlignment !== undefined) {
    s.vt = style.verticalAlignment === null ? 0 : XLSX_VERTICAL_TO_UNIVER[style.verticalAlignment]
  }
  if (style.wrapText !== undefined) s.tb = style.wrapText ? 3 : null
  if (style.textRotation !== undefined) {
    s.tr = ooxmlTextRotationToUniver(style.textRotation)
  }
  if (style.numberFormat !== undefined) s.n = { pattern: style.numberFormat }
  if (style.indent !== undefined) {
    s.pd = style.indent === 0 ? null : { l: style.indent * INDENT_STEP_PX }
  }
  const bd: Record<string, unknown> = {}
  for (const [univerKey, neutralKey] of BORDER_EDGE_KEYS) {
    const edge = style[neutralKey]
    if (edge === undefined) continue
    bd[univerKey] =
      edge === null
        ? null
        : {
            s: XLSX_BORDER_TO_UNIVER[edge.style] ?? 1,
            cl: { rgb: edge.color ?? '#000000' },
          }
  }
  if (Object.keys(bd).length > 0) s.bd = bd
  return s
}

export function journalEntriesInRange(
  journal: EditJournal,
  sheetId: string,
  range: CellRange,
): JournalEntry[] {
  const sheetEntries = journal.cells.get(sheetId)
  if (!sheetEntries) return []
  const matches: JournalEntry[] = []
  for (const entry of sheetEntries.values()) {
    if (
      entry.row >= range.startRow &&
      entry.row <= range.endRow &&
      entry.column >= range.startColumn &&
      entry.column <= range.endColumn
    ) {
      matches.push(entry)
    }
  }
  return matches
}

export interface JournalCellSnapshot {
  readonly cells: ReadonlyMap<string, ReadonlyMap<string, JournalEntry>>
  readonly structuralOps: ReadonlyMap<string, number>
}

export function snapshotJournalCells(journal: EditJournal): JournalCellSnapshot {
  return {
    cells: new Map([...journal.cells].map(([sheetId, entries]) => [sheetId, new Map(entries)])),
    structuralOps: new Map(
      [...journal.structuralOps].map(([sheetId, ops]) => [sheetId, ops.length]),
    ),
  }
}

/// Copies into `into` every cell entry of `journal` that was recorded (or
/// merged) after `snapshot` was taken. Each merge allocates a new entry
/// object, so identity against the snapshot is the change test. A sheet
/// whose rows/columns shifted since the snapshot is skipped: its entries
/// were re-keyed to coordinates the unshifted reopened file does not have,
/// and the shift itself is not carried; sheets added this session have no
/// part in the reopened file either.
export function carryLateJournalCells(
  journal: EditJournal,
  snapshot: JournalCellSnapshot,
  into: EditJournal,
): number {
  let carried = 0
  for (const [sheetId, entries] of journal.cells) {
    if (journal.sheets.added.has(sheetId)) continue
    const opsBefore = snapshot.structuralOps.get(sheetId) ?? 0
    if ((journal.structuralOps.get(sheetId)?.length ?? 0) !== opsBefore) continue
    const before = snapshot.cells.get(sheetId)
    for (const [key, entry] of entries) {
      if (before?.get(key) === entry) continue
      let target = into.cells.get(sheetId)
      if (!target) {
        target = new Map()
        into.cells.set(sheetId, target)
      }
      target.set(key, entry)
      carried += 1
    }
  }
  return carried
}

/// What is still unsaved: 0 once a background save has written the journal
/// exactly as it stands (see JournalFlush), the write count otherwise.
export function journalSize(journal: EditJournal): number {
  const total = journalWriteCount(journal)
  if (total === 0) return undoneSinceFlush(journal) ? 1 : 0
  return journalMatchesFlush(journal, total) ? 0 : total
}

/// Whether every edit that a background save wrote is undone. The journal is empty
/// then, but the file still has the edits.
export function undoneSinceFlush(journal: EditJournal): boolean {
  return journal.flushed.inFile && journalWriteCount(journal) === 0
}

/// Whether the session changed the workbook at all, saved since or not.
export function journalHasEdits(journal: EditJournal): boolean {
  return journalWriteCount(journal) > 0
}

/// null when the journal holds anything but cell edits and fills.
export function captureJournalFlush(journal: EditJournal): JournalFlush | null {
  const size = journalWriteCount(journal)
  let cellWrites = 0
  for (const entries of journal.cells.values()) cellWrites += entries.size
  for (const fills of journal.bulkConstantFills.values()) cellWrites += fills.length
  if (cellWrites !== size) return null
  return {
    cells: new Map([...journal.cells].map(([sheetId, entries]) => [sheetId, new Map(entries)])),
    fills: new Map([...journal.bulkConstantFills].map(([sheetId, fills]) => [sheetId, [...fills]])),
    size,
  }
}

export function commitJournalFlush(journal: EditJournal, flush: JournalFlush): void {
  journal.flushed.mark = flush
  journal.flushed.inFile = flush.size > 0
}

function journalMatchesFlush(journal: EditJournal, size: number): boolean {
  const mark = journal.flushed.mark
  // A different count can come back (an edit, then its undo); a replaced
  // entry never does, so the mark is dropped for good.
  if (mark === null || mark.size !== size) return false
  const same =
    journal.cells.size === mark.cells.size &&
    journal.bulkConstantFills.size === mark.fills.size &&
    [...journal.cells].every(([sheetId, entries]) => {
      const flushed = mark.cells.get(sheetId)
      if (flushed?.size !== entries.size) return false
      for (const [key, entry] of entries) if (flushed.get(key) !== entry) return false
      return true
    }) &&
    [...journal.bulkConstantFills].every(([sheetId, fills]) => {
      const flushed = mark.fills.get(sheetId)
      return flushed?.length === fills.length && fills.every((fill, i) => flushed[i] === fill)
    })
  if (!same) journal.flushed.mark = null
  return same
}

/// Counts what a save would actually write, so entries on removed sheets
/// don't inflate the pending-edit badge.
function journalWriteCount(journal: EditJournal): number {
  let total = journal.chartEdits.size + sheetOpCount(journal)
  for (const visual of journal.visualAdds) {
    if (!isSheetRemoved(journal, visual.sheetId)) total += 1
  }
  for (const edit of journal.visualEdits.values()) {
    if (!isSheetRemoved(journal, edit.sheetId)) total += 1
  }
  for (const table of journal.tableAdds) {
    if (!isSheetRemoved(journal, table.sheetId)) total += 1
  }
  for (const edit of journal.tableEdits.values()) {
    if (!isSheetRemoved(journal, edit.sheetId)) total += 1
  }
  for (const pivot of journal.pivotAdds) {
    if (!isSheetRemoved(journal, pivot.sheetId) && !isSheetRemoved(journal, pivot.sourceSheetId)) {
      total += 1
    }
  }
  for (const sparkline of journal.sparklineAdds) {
    if (!isSheetRemoved(journal, sparkline.sheetId)) total += 1
  }
  for (const image of journal.cellImageAdds) {
    if (!image.cleared && !isSheetRemoved(journal, image.sheetId)) total += 1
  }
  for (const [sheetId, removed] of journal.cellImageRemovals) {
    if (!isSheetRemoved(journal, sheetId)) total += removed.size
  }
  for (const sheetId of journal.filterDirty) {
    if (!isSheetRemoved(journal, sheetId)) total += 1
  }
  for (const sheetId of journal.cfDirty) {
    if (!isSheetRemoved(journal, sheetId)) total += 1
  }
  for (const sheetId of journal.dvDirty) {
    if (!isSheetRemoved(journal, sheetId)) total += 1
  }
  for (const sheetId of journal.sheetProtection.keys()) {
    if (!isSheetRemoved(journal, sheetId)) total += 1
  }
  if (journal.definedNames.dirty) total += 1
  if (journal.workbookProtection.desired !== null) total += 1
  for (const sheetId of journal.protectedRangesDirty) {
    if (!isSheetRemoved(journal, sheetId)) total += 1
  }
  if (journal.theme.colors !== undefined) total += 1
  if (journal.theme.fonts !== undefined) total += 1
  for (const [sheetId, state] of journal.pageSetup) {
    if (!isSheetRemoved(journal, sheetId) && Object.keys(state).length > 0) total += 1
  }
  for (const sheetId of journal.noteDirty) {
    if (!isSheetRemoved(journal, sheetId)) total += 1
  }
  for (const picture of journal.notePictures) {
    if (!isSheetRemoved(journal, picture.sheetId)) total += 1
  }
  total += journal.pivotCacheRefresh.size
  for (const [sheetId, links] of journal.hyperlinks) {
    if (!isSheetRemoved(journal, sheetId)) total += links.size
  }
  for (const [sheetId, ops] of journal.structuralOps) {
    if (!isSheetRemoved(journal, sheetId)) total += ops.length
  }
  for (const [sheetId, sheetEntries] of journal.cells) {
    if (!isSheetRemoved(journal, sheetId)) total += sheetEntries.size
  }
  for (const [sheetId, fills] of journal.bulkConstantFills) {
    if (!isSheetRemoved(journal, sheetId)) total += fills.length
  }
  return total
}

/// User input for the recalc engine: formulas verbatim, booleans
/// as TRUE/FALSE, and text guarded against reinterpretation as a formula.
export function toRecalcUserInput(entry: JournalEntry): string {
  if (entry.formula) return entry.formula
  const { value } = entry
  if (value === null) return ''
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (typeof value === 'number') return String(value)
  return value.startsWith('=') || value.startsWith("'") ? `'${value}` : value
}

/// `shownHorizontal` is the grid's `ht` for a cell with none of its own (its
/// row's or column's): a cell in the file has its own format and inherits
/// nothing, so one that follows them is written as what it shows.
export function toSaveEdits(
  journal: EditJournal,
  shownHorizontal?: (sheetId: string, row: number, column: number) => unknown,
): WorkbookCellEdit[] {
  const edits: WorkbookCellEdit[] = []
  for (const [sheetId, sheetEntries] of journal.cells) {
    if (isSheetRemoved(journal, sheetId)) continue
    for (const entry of sheetEntries.values()) {
      const style = entry.followsHorizontal
        ? withShownHorizontal(entry, shownHorizontal?.(sheetId, entry.row, entry.column))
        : entry.style
      edits.push({
        sheetId,
        row: entry.row,
        column: entry.column,
        writeValue: entry.hasValue,
        value: entry.value,
        ...(entry.formula === undefined ? {} : { formula: entry.formula }),
        ...(style === undefined ? {} : { style }),
        ...(entry.rich === undefined ? {} : { rich: [...entry.rich] }),
        ...(entry.styleReset ? { styleReset: true } : {}),
      })
    }
  }
  return edits
}

function withShownHorizontal(entry: JournalEntry, shown: unknown): WorkbookStyleEdit | undefined {
  const horizontalAlignment =
    (typeof shown === 'number' ? UNIVER_HORIZONTAL[shown] : undefined) ?? 'general'
  // a reset cell starts from the default format, which is General already
  if (entry.styleReset && horizontalAlignment === 'general') return entry.style
  return { ...entry.style, horizontalAlignment }
}
