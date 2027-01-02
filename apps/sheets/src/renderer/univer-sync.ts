import { keepActiveSheet } from './sheet-focus'
import { resetStaleEditorContext } from './context-reset'
/**
 * Univer runtime synchronization helpers for the sheets renderer.
 *
 * Module-level functions that translate between the workbook file model
 * (snapshots, edit journal, lazy streaming state) and the live Univer
 * spreadsheet instance. Extracted from App.tsx; they hold no React state.
 */
import { ratioFromPercent } from './zoom-range'
import {
  BaselineOffset,
  BooleanNumber,
  BorderStyleTypes,
  CellValueType,
  CommandType,
  DataValidationRenderMode,
  HorizontalAlign,
  type ICellData,
  ICommandService,
  type IRange,
  type IStyleData,
  IUndoRedoService,
  IUniverInstanceService,
  LifecycleStages,
  type Nullable,
  RANGE_TYPE,
  VerticalAlign,
  WrapStrategy,
  type CustomData,
} from '@univerjs/core'
import { IFindReplaceService } from '@univerjs/preset-sheets-find-replace'
import type { IFilterColumn } from '@univerjs/preset-sheets-filter'
import { CustomFilterOperator, SheetsFilterService } from '@univerjs/sheets-filter'
import { FontCache, getFontStyleString, IRenderManagerService } from '@univerjs/engine-render'
import { SheetSkeletonManagerService } from '@univerjs/sheets-ui'
import { CFValueType, type IValueConfig } from '@univerjs/preset-sheets-conditional-formatting'

import { CENTER_ACROSS_ALIGN } from './center-across'
import { notifyCfStreamWindow } from './cf-formula-fold'
import {
  THRESHOLD_RANGE_CELL_CAP,
  clampColorScaleStops,
  dataBarNeedsLayout,
  dataBarNeedsValues,
  defaultThreshold,
  evaluateThresholdFormula,
  isSelfContainedFormula,
  layoutDataBar,
  type ThresholdReader,
} from './cf-thresholds'

import type {
  AddConditionalFormatOperation,
  CellFormatPatch,
  StyleColorInput,
  SetDataValidationOperation,
  SetHyperlinkOperation,
} from '@genoffice/xlsx-gateway/domain/workbook-dsl'
import {
  columnIndex,
  columnLabel,
  parseAddress,
  parseRange,
  rangeCellCount,
} from '@genoffice/xlsx-gateway/domain/cell-address'
import { splitSheetRef, type CellBounds } from '@genoffice/xlsx-gateway/domain/chart-visual'
import { InMemoryWorkbookAdapter } from '@genoffice/xlsx-gateway/domain/in-memory-workbook'
import { normalizeStyleColor, resolveStyleColor } from '@genoffice/xlsx-gateway/domain/style-color'
import { WORST_FIRST_ICON_SETS } from '@genoffice/xlsx-gateway/gateway/xlsx-cf'
import type {
  CellFormatState,
  CellScalar,
  CellState,
  WorkbookSnapshot,
} from '@genoffice/xlsx-gateway/domain/workbook.types'
import type {
  WorkbookCellStyle,
  WorkbookCfState,
  WorkbookChartEdit,
  WorkbookDvState,
  WorkbookFile,
  WorkbookFilterState,
  WorkbookFormulaCellsResult,
  WorkbookNoteState,
  WorkbookRangeRequest,
  WorkbookRangeResult,
  WorkbookRichRun,
  WorkbookVisualObject,
} from '../shared/desktop-api'
import {
  buildStreamedChartGrid,
  hasPendingFormulaCells,
  type ChartGridValue,
  type StreamedCellLike,
  type StreamedChartGrid,
} from './chart-sync-pending'
import {
  escapeCssLeadingDigit,
  journalStylePatch,
  bulkConstantFillValueAt,
  journalCellContentAt,
  isSheetRemoved,
  journalEntriesInRange,
  NO_BORDER_STYLE,
  NO_FILL_STYLE,
  notePicturesFor,
  ooxmlTextRotationToUniver,
  plainCellValue,
  recordHyperlinkEdit,
  recordSetRangeValues,
  shownCellImages,
  toRecalcUserInput,
  type EditJournal,
  type VisualEditEntry,
} from './edit-journal'
import { sharedFormulaResolverFor } from './shared-formula-journal'
import {
  containsUnresolvedNames,
  cellKey,
  closureFetchRanges,
  computeFormulaClosure,
  formulaDependencySheets,
  keyColumn,
  keyRow,
  recalcReadRanges,
  type ClosureSheetInput,
} from './formula-closure'
import { isPlainArithmeticFormula } from './formula-cached-fallback'
import { degradeQuadraticFormulaCells } from './formula-cost'
import { extractFunctionNames } from './formula-functions'
import { areasOnGrid } from '@genoffice/xlsx-gateway/shared/grid-bounds'
import { DEFAULT_SHORT_DATE, setSystemShortDate } from '@genoffice/xlsx-gateway/shared/short-date'
import { getWorkbookMdw, REORDER_JOURNAL_MAX_CELLS, setWorkbookMdw } from './app-constants'
import { excelRowPitchPx } from './autofit-line-pitch'
import { batchWrapRowHeights, createUniverWrapMeasurer } from './wrap-row-height-batch'
import {
  EXCEL_DIGIT_PER_PT,
  fontAvailable,
  formatForMeasure,
  SHRINK_TO_FIT_KEY,
} from './numfmt-fix'
import { withCanonicalNumbers } from './number-separators'
import { t } from './i18n/locale'
import { mapProtectedRanges } from './protected-ranges'
import { withLimitsInCells } from './rule-moves'
import {
  CELL_HIDDEN_KEY,
  CELL_LOCKED_KEY,
  effectiveSheetProtection,
  fileSheetProtection,
} from './sheet-protection'
import { INDENT_STEP_PX } from './selection-format'
import {
  fileRangeToScreenRange,
  fileRangeToScreenRanges,
  indexedThroughScreenRow,
  mapRangeResultToScreen,
  netAxisDelta,
  screenRangeToFileRange,
  screenToFile,
} from './view-transform'
import {
  buildCustomFilters,
  type AdvancedFilterColumn,
  type AdvancedFilterCondition,
} from './AdvancedFilterDialog'
import {
  installCellImages,
  installSparklines,
  installWorkbookVisuals,
  isChartEditorOpen,
  isVisualDragActive,
  type ChartEditData,
  type ChartVectorRead,
  type ShapeEditChanges,
  type SparklineGroupState,
} from './WorkbookVisuals'
import { installWorkbookView, type WorkbookView } from './save-view-carry'
import { viewPositionExtent } from './sheet-view-position'
import { VISUAL_UNDO_COMMAND_ID } from './undo-carry'
import { applyLargeFilter, isLargeFilterSheet } from './large-filter'
import { largeFilterHiddenRows, largeFilterOwnsSpan, largeFilterSheet } from './large-filter-state'
import {
  BORDER_COMMAND_TYPES,
  CLOSURE_MAX_CELLS,
  journalSuppression,
  lazySheetScreenExtent,
  loadAutoHeightSuppression,
  lazyFileSheetId,
  lazySheetMeta,
  type ActiveWorkbook,
  type LazyWorkbookState,
  type PinnedClosureCell,
  type UniverRuntime,
  type UniverWorksheet,
  type WrapMeasureCoverage,
} from './univer-state'
import type { SheetOutlineState } from './outline-model'
import { externalLinkOverlayCell } from './external-link-values'
import type { ExternalLinkCell } from '../shared/desktop-api'
import { isManualCalculation } from './calc-options'
import { workbookCellCounts } from './load-budget'
import {
  registerCellFontAliases,
  richRunFamilies,
  untilCellFontsLoaded,
} from './cell-font-fallback'
import { noteFormulaStreamChunk, requestFullRecalcAfterStream } from './formula-stream-hold'
import { SharedFormulaLookup, indexedFormulas } from './shared-formula-index'
import { threadStore } from './threaded-comments'
import {
  pinnedColumnBand,
  pinnedPanes,
  pinnedRowBand,
  pinnedStripLimit,
  unpinnedParts,
  windowLoadsBand,
  type Band,
  type PinnedPanes,
} from './pinned-panes'

export const MINIMUM_SHEET_ROW_COUNT = 1000

/// Univer keys undo/redo stacks by unitId and keeps them across disposeUnit.
/// Both loaders reuse deterministic unitIds (`file-<sha>`, 'new-workbook'), so
/// without this reset a reopened workbook inherits the previous session's undo
/// steps and ⌘Z replays stale mutations onto the fresh content.
function clearUnitUndoHistory(runtime: UniverRuntime, unitId: string): void {
  ;(runtime.univer as unknown as { __getInjector(): { get<T>(token: unknown): T } })
    .__getInjector()
    .get<{ clearUndoRedo(unitId: string): void }>(IUndoRedoService)
    .clearUndoRedo(unitId)
}
/**
 * createWorkbook does not focus what it created, and the disposeUnit above
 * reset the focused unit to null (its _tryResetFocusOnRemoval) when the
 * replaced workbook was the focused one — a workbook loaded into an
 * already-mounted view (the prewarmed spare) then sits with NO focused unit.
 * The stale FOCUSING_* context bits keep shortcut-gated keys (Enter, arrows)
 * alive, so the damage hides: the cell editor's character-key routing and
 * ILayoutService.focus() (which early-returns on a null focused unit) are
 * dead, and typing into the adopted view stops opening the editor until
 * something else happens to focus the unit (a canvas click does).
 */
function focusCreatedUnit(runtime: UniverRuntime, unitId: string): void {
  runtime.univer.__getInjector().get(IUniverInstanceService).focusUnit(unitId)
}

export const MINIMUM_SHEET_COLUMN_COUNT = 26

export function syncUniver(runtime: UniverRuntime | null, snapshot: WorkbookSnapshot): void {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return
  for (const sheet of snapshot.sheets) {
    const worksheet = workbook.getSheetBySheetId(sheet.id)
    if (!worksheet) continue
    worksheet.setName(sheet.name)
    for (const [address, cell] of Object.entries(sheet.cells)) {
      const range = worksheet.getRange(address)
      if (cell.formula) range.setFormula(cell.formula)
      else if (cell.value === null) range.clearContent()
      else range.setValue(cell.value)
    }
  }
}

export function loadSnapshotIntoUniver(
  runtime: UniverRuntime | null,
  snapshot: WorkbookSnapshot,
  workbookId: string,
  workbookName: string,
): void {
  if (!runtime) return
  // A rebuild is a load, not an edit: suppress undo entries so the fresh
  // demo workbook starts with an empty stack (same convention as file opens)
  // and the QAT undo falls through to the adapter's revision history.
  journalSuppression.active = true
  try {
    loadSnapshotIntoUniverInner(runtime, snapshot, workbookId, workbookName)
  } finally {
    journalSuppression.active = false
  }
}

function loadSnapshotIntoUniverInner(
  runtime: UniverRuntime,
  snapshot: WorkbookSnapshot,
  workbookId: string,
  workbookName: string,
): void {
  const activeWorkbook = runtime.univerAPI.getActiveWorkbook()
  if (activeWorkbook) {
    clearUnitUndoHistory(runtime, activeWorkbook.getId())
    runtime.univerAPI.disposeUnit(activeWorkbook.getId())
  }
  // Rebuilds reuse the same unitId ('new-workbook'): drop the previous grid's
  // undo steps so ⌘Z falls through to the adapter's revision history instead
  // of replaying stale mutations onto the rebuilt content.
  clearUnitUndoHistory(runtime, workbookId)

  runtime.univerAPI.createWorkbook({
    id: workbookId,
    name: workbookName,
    sheetOrder: snapshot.sheets.map((sheet) => sheet.id),
    sheets: Object.fromEntries(
      snapshot.sheets.map((sheet) => {
        const cellData: Record<
          number,
          Record<number, { v?: string | number | boolean; f?: string }>
        > = {}
        let maximumRow = 0
        let maximumColumn = 0
        for (const [address, cell] of Object.entries(sheet.cells)) {
          const coordinates = parseAddress(address)
          maximumRow = Math.max(maximumRow, coordinates.row)
          maximumColumn = Math.max(maximumColumn, coordinates.column)
          const rowData = cellData[coordinates.row] ?? {}
          rowData[coordinates.column] = cell.formula
            ? { f: cell.formula }
            : cell.value === null
              ? {}
              : { v: cell.value }
          cellData[coordinates.row] = rowData
        }
        return [
          sheet.id,
          {
            id: sheet.id,
            name: sheet.name,
            rowCount: Math.max(MINIMUM_SHEET_ROW_COUNT, maximumRow + 100, sheet.gridRows ?? 0),
            columnCount: Math.max(
              MINIMUM_SHEET_COLUMN_COUNT,
              maximumColumn + 10,
              sheet.gridColumns ?? 0,
            ),
            // 100% at the platform's base, as an opened file gets (zoom-range.ts)
            zoomRatio: ratioFromPercent(100),
            cellData,
          },
        ]
      }),
    ),
  })
  focusCreatedUnit(runtime, workbookId)
  resetStaleEditorContext(runtime)

  // Replay demo-mode formatting and layout after the rebuild (snapshot is
  // the source of truth; cellData above carries only values/formulas).
  const workbook = runtime.univerAPI.getActiveWorkbook()
  for (const sheet of snapshot.sheets) {
    const worksheet = workbook?.getSheetBySheetId(sheet.id)
    if (!worksheet) continue
    for (const [address, style] of Object.entries(sheet.styles ?? {})) {
      applyFormatPatchToRange(worksheet.getRange(address), style)
    }
    for (const merge of sheet.merges ?? []) {
      worksheet.getRange(merge).merge()
    }
    for (const [row, heightPoints] of Object.entries(sheet.rowHeights ?? {})) {
      worksheet.setRowHeights(Number(row) - 1, 1, Math.round((heightPoints * 96) / 72))
    }
    for (const [column, widthPx] of Object.entries(sheet.colWidths ?? {})) {
      worksheet.setColumnWidths(columnIndex(column), 1, Math.round(widthPx))
    }
  }
}

/// Excel's data-field caption prefixes for the baked pivot header row.
export const AGG_CAPTIONS: Record<'sum' | 'count' | 'average' | 'max' | 'min', string> = {
  sum: 'Sum',
  count: 'Count',
  average: 'Average',
  max: 'Max',
  min: 'Min',
}

/// Default session pivot names, mirroring nextSessionTableName.
export function nextSessionPivotName(journal: EditJournal): string {
  const taken = new Set(journal.pivotAdds.map((pivot) => pivot.name.toLowerCase()))
  let index = journal.pivotAdds.length + 1
  while (taken.has(`pivot${index}`)) index += 1
  return `Pivot${index}`
}

/// Default session table names: Table1, Table2, … skipping names the session
/// already used and any `reserved` names (file tables).
export function nextSessionTableName(
  journal: EditJournal,
  reserved: Iterable<string> = [],
): string {
  const taken = new Set(journal.tableAdds.map((table) => table.name.toLowerCase()))
  for (const name of reserved) taken.add(name.toLowerCase())
  let index = journal.tableAdds.length + 1
  while (taken.has(`table${index}`)) index += 1
  return `Table${index}`
}

/// Shared by demo replay and lazy Apply: pushes one format patch through the
/// same facade setters the ribbon uses. null (or a missing field in demo
/// CellFormatState) clears back to the default.
export function applyFormatPatchToRange(
  range: ReturnType<UniverWorksheet['getRange']>,
  format: CellFormatPatch | CellFormatState,
): void {
  const patch = format as CellFormatPatch
  if (patch.bold !== undefined) range.setFontWeight(patch.bold ? 'bold' : null)
  if (patch.italic !== undefined) range.setFontStyle(patch.italic ? 'italic' : null)
  if (patch.underline !== undefined) range.setFontLine(patch.underline ? 'underline' : null)
  if (patch.strikethrough !== undefined) {
    // setFontLine would overwrite the underline key; patch st directly.
    range.setValue({
      s: { st: patch.strikethrough ? { s: BooleanNumber.TRUE } : null },
    } as unknown as ICellData)
  }
  if (patch.fontFamily !== undefined) {
    if (patch.fontFamily === null) range.setValue({ s: { ff: null } } as unknown as ICellData)
    else range.setFontFamily(patch.fontFamily)
  }
  if (patch.fontSize !== undefined) {
    if (patch.fontSize === null) range.setValue({ s: { fs: null } } as unknown as ICellData)
    else range.setFontSize(patch.fontSize)
  }
  if (patch.fontColor !== undefined) range.setFontColor(displayColor(patch.fontColor))
  if (patch.fill !== undefined) {
    const display =
      patch.fill === null
        ? null
        : 'gradient' in patch.fill
          ? (patch.fill.gradient.stops[0]?.color ?? null)
          : patch.fill.fg
    range.setBackground(displayColor(display) as unknown as string)
  } else if (patch.fillColor !== undefined) {
    range.setBackground(displayColor(patch.fillColor) as unknown as string)
  }
  if (patch.numberFormat !== undefined) range.setNumberFormat(patch.numberFormat ?? 'General')
  if (patch.horizontalAlign !== undefined) {
    // The facade helper only accepts 'left' | 'center' | 'normal' — and
    // 'normal' (confusingly) maps to RIGHT — so a raw 'right' hits its
    // throwing default branch; translate it first (same as the ribbon's align
    // command). null is General, as the cell's own value: a removed key
    // would show the row's or column's alignment instead.
    if (patch.horizontalAlign === null) {
      range.setValue({ s: { ht: HorizontalAlign.UNSPECIFIED } } as unknown as ICellData)
    } else
      range.setHorizontalAlignment(
        patch.horizontalAlign === 'right' ? 'normal' : patch.horizontalAlign,
      )
  }
  if (patch.verticalAlign !== undefined) {
    if (patch.verticalAlign === null) range.setValue({ s: { vt: null } } as unknown as ICellData)
    else
      range.setVerticalAlignment(patch.verticalAlign === 'center' ? 'middle' : patch.verticalAlign)
  }
  if (patch.wrapText !== undefined) {
    if (patch.wrapText === null) range.setValue({ s: { tb: null } } as unknown as ICellData)
    else range.setWrap(patch.wrapText)
  }
  if (patch.textRotation !== undefined) {
    const rotation =
      patch.textRotation === null
        ? null
        : patch.textRotation === 'vertical'
          ? { v: BooleanNumber.TRUE }
          : // the patch counts counterclockwise, Univer clockwise
            { a: 0 - patch.textRotation }
    range.setValue({ s: { tr: rotation } } as unknown as ICellData)
  }
  if (patch.indent !== undefined) {
    // Indent renders as left padding (INDENT_STEP_PX per step); the journal
    // converts the padding back to OOXML indent steps on save.
    range.setValue({
      s: { pd: patch.indent ? { l: patch.indent * INDENT_STEP_PX } : null },
    } as unknown as ICellData)
  }
  if (patch.border !== undefined && patch.border !== null) {
    const type = BORDER_COMMAND_TYPES[patch.border.type]
    if (type) {
      range.setBorder(type, BorderStyleTypes.THIN, displayColor(patch.border.color ?? '#000000')!)
    }
  }
}

/** Univer paints rgb only; theme slots resolve through the default palette here */
function displayColor(color: StyleColorInput | null): string | null {
  return color === null ? null : resolveStyleColor(normalizeStyleColor(color))
}

// Univer's "nothing frozen on this axis" is -1, as the in-app freeze commands
// send; a 0 start renders the same but makes its popup-clipping math NaN.
export function toUniverFreeze(freeze: { frozenRows: number; frozenColumns: number } | null): {
  freeze?: { xSplit: number; ySplit: number; startRow: number; startColumn: number }
} {
  if (freeze === null) return {}
  return {
    freeze: {
      xSplit: freeze.frozenColumns,
      ySplit: freeze.frozenRows,
      startRow: freeze.frozenRows === 0 ? -1 : freeze.frozenRows,
      startColumn: freeze.frozenColumns === 0 ? -1 : freeze.frozenColumns,
    },
  }
}

export function loadWorkbookSkeleton(
  runtime: UniverRuntime | null,
  file: WorkbookFile,
  view?: WorkbookView | null,
): void {
  if (!runtime) return
  const activeWorkbook = runtime.univerAPI.getActiveWorkbook()
  if (activeWorkbook) {
    clearUnitUndoHistory(runtime, activeWorkbook.getId())
    runtime.univerAPI.disposeUnit(activeWorkbook.getId())
  }
  // A load starts from a clean history even when the unitId was used before
  // (reopening the same unchanged file reuses `file-<sha>`).
  clearUnitUndoHistory(runtime, `file-${file.sha256}`)
  setWorkbookMdw(measureNormalFontMdw(file))
  setSystemShortDate(file.shortDateFormat ?? DEFAULT_SHORT_DATE)
  const normal = file.styles?.[0]
  const created = runtime.univerAPI.createWorkbook({
    id: `file-${file.sha256}`,
    name: file.name,
    sheetOrder: file.sheets.map((sheet) => sheet.id),
    sheets: Object.fromEntries(
      file.sheets.map((sheet) => {
        const visuals = file.visuals.filter((visual) => visual.sheetId === sheet.id)
        const visualRowCount = visuals.reduce(
          (maximum, visual) => Math.max(maximum, visual.anchor.toRow + 1),
          0,
        )
        const visualColumnCount = visuals.reduce(
          (maximum, visual) => Math.max(maximum, visual.anchor.toColumn + 1),
          0,
        )
        const leftAt = viewPositionExtent(sheet)
        const columnCount = Math.max(
          MINIMUM_SHEET_COLUMN_COUNT,
          sheet.columnCount,
          visualColumnCount,
          leftAt.columns,
        )
        return [
          sheet.id,
          {
            id: sheet.id,
            name: sheet.name,
            rowCount: Math.max(
              MINIMUM_SHEET_ROW_COUNT,
              sheet.rowCount,
              visualRowCount,
              leftAt.rows,
            ),
            columnCount,
            // Empty cells without their own xf are absent from the stream. Inherit
            // the Normal font until a row, column or cell supplies its own.
            defaultStyle: {
              ...(normal?.fontFamily ? { ff: escapeCssLeadingDigit(normal.fontFamily) } : {}),
              ...(normal?.fontSize ? { fs: normal.fontSize } : {}),
            },
            hidden: sheet.hidden ? BooleanNumber.TRUE : BooleanNumber.FALSE,
            showGridlines: sheet.showGridLines ? BooleanNumber.TRUE : BooleanNumber.FALSE,
            ...(sheet.rightToLeft ? { rightToLeft: BooleanNumber.TRUE } : {}),
            ...(sheet.showRowColHeaders === false
              ? {
                  rowHeader: { width: 46, hidden: BooleanNumber.TRUE },
                  columnHeader: { height: 20, hidden: BooleanNumber.TRUE },
                }
              : {}),
            ...(sheet.tabColor === null ? {} : { tabColor: sheet.tabColor }),
            defaultRowHeight: (resolveDefaultRowHeightPt(file, sheet) * 96) / 72,
            // No defaultColWidth in the file ≠ Univer's 88px default: Excel
            // derives its built-in width from baseColWidth (default 8) plus
            // cell padding, snapped to 1/256 chars (~69px at MDW 8, live
            // Excel shows 8.0 chars). The narrower column matters: General
            // numbers switch to scientific when the digits stop fitting.
            defaultColumnWidth: characterWidthToPixels(
              sheet.defaultColumnWidth ?? paddedBaseColumnWidth(sheet.baseColumnWidth),
            ),
            ...toUniverFreeze(sheet.freeze),
            // Excel restores the saved normal-view zoom on open; without it
            // a sheet authored at 70% opens cropped to the 100% viewport. The
            // percent is Excel's: Univer draws it at the platform's base
            // (zoom-range.ts), 100% included
            zoomRatio: ratioFromPercent(sheet.zoomScale ?? 100),
            columnData: createColumnData(sheet, file.styles, columnCount),
            cellData: {},
          },
        ]
      }),
    ),
  })
  focusCreatedUnit(runtime, `file-${file.sha256}`)
  resetStaleEditorContext(runtime)
  if (created && view) {
    try {
      installWorkbookView(runtime, `file-${file.sha256}`, view, (sheetId) => {
        const sheet = created.getSheetBySheetId(sheetId)
        return sheet ? { rows: sheet.getMaxRows(), columns: sheet.getMaxColumns() } : null
      })
    } catch {
      // the workbook still opens, at its own tab and A1
    }
  }
  // Excel opens on workbookView/@activeTab; Univer defaults to the first
  // visible sheet. Skip hidden targets (stale activeTab in the file). A save's
  // reopen stays on the sheet the reader was on.
  const activeMeta = [
    file.sheets.find((sheet) => sheet.id === view?.activeSheetId),
    file.sheets[file.activeTab],
    ...file.sheets,
  ].find((sheet) => sheet && !sheet.hidden)
  if (created && activeMeta) {
    const sheet = created.getSheetBySheetId(activeMeta.id)
    if (sheet) created.setActiveSheet(sheet)
  }
}

/// Mac Excel (the fidelity reference) lays columns out in whole points with
/// the MDW in points and no 5px cell padding: a 1.56-char Calibri column
/// prints 9pt (12px), not 17px. Calibrated on calib/narrow-col-width
/// (23 widths 0.25..20, Calibri 11/12 and Meiryo 11) — every edge matches
/// trunc((256w + trunc(128/MDWpt)) / 256 * MDWpt) exactly, zero intercept.
export function characterWidthToPixels(width: number): number {
  if (width === 0) return 0
  const mdwPt = getWorkbookMdw() * 0.75
  return (Math.trunc(((256 * width + Math.trunc(128 / mdwPt)) / 256) * mdwPt) * 4) / 3
}

/// Excel's built-in default column width when sheetFormatPr carries no
/// defaultColWidth: baseColWidth (default 8) plus cell padding, snapped to
/// the format's 1/256-char granularity (ECMA-376 §18.3.1.81).
export function paddedBaseColumnWidth(base: number | null | undefined): number {
  const chars = base ?? 8
  const mdw = getWorkbookMdw()
  return Math.trunc(((chars * mdw + 5) / mdw) * 256) / 256
}

const CJK_FAMILY_NAME =
  /[\u1100-\u11ff\u3000-\u303f\u3040-\u30ff\u3130-\u318f\u3400-\u4dbf\u4e00-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef]/

const clampMdw = (mdw: number): number => Math.max(4, Math.min(30, mdw))

/// The face Excel derives the column-width MDW from. For scheme fonts the
/// sidecar substitutes the theme latin face into styles[0], but Excel lays
/// CJK workbooks out per the Normal font's author-locale resolution — the
/// literal cached <name val> (e.g. MS PGothic under theme latin Calibri) —
/// with the theme's minor <a:ea> face as the fallback when no name is
/// cached. Only trust a differing literal that names a face we know.
export function resolveNormalMdwFamily(file: WorkbookFile): string {
  const normal = file.styles?.[0]
  const themeResolved = normal?.fontFamily ?? 'Calibri'
  // ja vertical-text names prefix the base face with '@'.
  let literal = (file.normalFontName ?? '').replace(/^@/, '')
  if (literal === '' && normal?.fontScheme === 'minor') {
    literal = file.themeFonts?.minorEa ?? ''
  }
  if (literal === '' || literal === themeResolved) return themeResolved
  if (
    EXCEL_DIGIT_PER_PT[literal] !== undefined ||
    CJK_FAMILY_NAME.test(literal) ||
    fontAvailable(literal)
  ) {
    return literal
  }
  return themeResolved
}

/// Excel keeps a sheet's default row height in sync with the Normal font
/// unless sheetFormatPr/@customHeight fixes it: the stored value is a cache
/// that other writers leave stale (Excel Online 21.6 over Calibri 11) or
/// omit, and rows without ht then open at the font's own single-line pitch
/// (Univer's 24px is a UI default, not an Excel value). A stored default
/// below that pitch is kept: in every calibrated file it matched rows fitted
/// to smaller cell fonts, which Excel honors too. Normal faces without a
/// pitch table entry keep the stored value (or Excel's factory 15pt).
export function resolveDefaultRowHeightPt(
  file: WorkbookFile,
  sheet: Pick<WorkbookFile['sheets'][number], 'defaultRowHeight' | 'defaultRowHeightFixed'>,
): number {
  const declared = sheet.defaultRowHeight
  if (sheet.defaultRowHeightFixed && declared !== null) return declared
  const size = file.styles?.[0]?.fontSize ?? 11
  const pitchPx = excelRowPitchPx(resolveNormalMdwFamily(file), size, {
    fontBoundingBoxAscent: 0,
    fontBoundingBoxDescent: 0,
  })
  if (pitchPx === 0) return declared ?? 15
  const pitch = (pitchPx * 72) / 96
  // A stored default within one device pixel of the pitch is Excel's own
  // value for that font (13.5pt over MS PGothic 11); only stale, taller
  // caches are replaced.
  if (declared === null) return pitch
  return declared <= pitch + 0.75 ? declared : pitch
}

/// Excel's column-width unit is the Normal font's max digit width (MDW).
/// The hardcoded 7 only holds for Calibri 11; e.g. Verdana 10 workbooks use
/// MDW 8, and trusting 7 renders every column ~11% narrower than Excel,
/// wrapping text a line early. Known GDI digit widths win over canvas
/// measurement: alias-substituted faces (Aptos Narrow → Carlito, CJK names →
/// macOS faces) measure the substitute's digits, which is wrong in either
/// direction.
const MAC_EXCEL_MDW_8_AT_11 = new Set(['Calibri', 'Malgun Gothic', '맑은 고딕'])

export function measureNormalFontMdw(file: WorkbookFile): number {
  const size = file.styles?.[0]?.fontSize ?? 11
  const family = resolveNormalMdwFamily(file)
  // Mac Excel (the fidelity reference) lays Calibri 11 out at MDW 8, not the
  // Windows GDI 7: live probes and ref print geometry both fit
  // floor((w+16/256)*8) within 1pt across corpora (50.86ch→305pt,
  // 32.44ch→195pt, 13.71ch→82pt) while MDW 7
  // misses by 12%+, wrapping borderline text a line early. Malgun Gothic 11
  // (Korean Excel's default) prints the same way: a reference grid at
  // scale 64 gives 112/89/137/101/113 px for 14/11.25/17.125/12.625/14.125
  // ch — floor((w+16/256)*8) exactly, MDW 7 short by 12%.
  if (MAC_EXCEL_MDW_8_AT_11.has(family) && size === 11) return 8
  const perPt = EXCEL_DIGIT_PER_PT[family]
  if (perPt !== undefined) return clampMdw(Math.round(perPt * size))
  // CJK faces without a table entry: canvas would measure a macOS
  // substitute; every grounded legacy CJK face is em/2 → 8px at 11pt.
  if (CJK_FAMILY_NAME.test(family)) return clampMdw(Math.round((8 / 11) * size))
  if (typeof document === 'undefined') return 7
  try {
    const context = document.createElement('canvas').getContext('2d')
    if (!context) return 7
    // Quote the family: an unquoted leading digit or '@' silently no-ops
    // the whole ctx.font assignment and measures the 10px canvas default.
    context.font = `${(size * 96) / 72}px "${family.replace(/["\\]/g, '')}"`
    const width = context.measureText('0').width
    // Round with a 0.4 threshold: Arial 10 measures 7.42px and prints at
    // MDW 8 (plain round loses 12% of every column), while Arial 11 (8.16)
    // and Century Gothic 11 (8.13) print at 8 (ceil overshoots them 12% the
    // other way). Any threshold in [0.58, 0.84) fits all calibrated refs.
    return width > 0 ? clampMdw(Math.floor(width + 0.6)) : 7
  } catch {
    return 7
  }
}

/// Normalizes dialog input into the wire target format: '#Sheet!A1' for
/// internal anchors, a full URL otherwise. Bare domains get https://.
export function normalizeLinkTarget(input: string): string | null {
  const trimmed = input.trim()
  if (trimmed.length === 0 || trimmed.length > 2083) return null
  if (/^(https?:\/\/|mailto:)/i.test(trimmed)) return trimmed
  if (/^#?'?[^'!]+'?!\$?[A-Za-z]{1,3}\$?[0-9]+$/.test(trimmed)) {
    return trimmed.startsWith('#') ? trimmed : `#${trimmed}`
  }
  if (/^[\w-]+(\.[\w-]+)+(\/\S*)?$/.test(trimmed)) return `https://${trimmed}`
  return null
}

/// Effective workbook structure lock: the session's desired state when
/// toggled, else the file's. Gates sheet add/remove/rename/reorder/hide.
export function workbookStructureLocked(state: LazyWorkbookState | null): boolean {
  if (!state) return false
  return (
    state.editJournal.workbookProtection.desired ??
    state.file.workbookProtection?.lockStructure ??
    false
  )
}

/// Shared by propose (fail early) and apply (fail closed) for protect_sheet.
/// The password itself is checked at apply time (async hash).
export function protectSheetGuard(
  state: LazyWorkbookState,
  sheetId: string,
  nextProtected: boolean,
  hasPasswordInput: boolean,
): string | null {
  if (isSheetRemoved(state.editJournal, sheetId)) return `Unknown sheet: ${sheetId}`
  const current = effectiveSheetProtection(state, sheetId)
  if (!current) return t('appProtectionNeedsIndexed')
  if (!nextProtected && current.hasPassword && !hasPasswordInput) {
    return t('appProtectedWithPassword')
  }
  return null
}

/// Same journal write + link styling as the Insert Link menu action.
export function applyAiHyperlink(
  state: LazyWorkbookState,
  worksheet: UniverWorksheet,
  op: SetHyperlinkOperation,
): void {
  const sheetId = worksheet.getSheetId()
  const { row, column } = parseAddress(op.address)
  if (op.target === null) {
    recordHyperlinkEdit(state.editJournal, sheetId, row, column, null)
    state.hyperlinkTargets.get(sheetId)?.delete(`${row}:${column}`)
    worksheet.getRange(op.address).setValue({ s: { ul: null, cl: null } } as unknown as ICellData)
    return
  }
  const target = normalizeLinkTarget(op.target)
  if (target === null) {
    throw new Error(
      'set_hyperlink target must be a URL (https://…) or a sheet reference like Sheet1!A1.',
    )
  }
  recordHyperlinkEdit(state.editJournal, sheetId, row, column, target)
  worksheet.getRange(op.address).setValue({
    s: { cl: { rgb: '#0563C1' }, ul: { s: BooleanNumber.TRUE } },
  } as unknown as ICellData)
}

export function applyAiConditionalFormat(
  worksheet: UniverWorksheet,
  op: AddConditionalFormatOperation,
): void {
  const bounds = parseRange(op.range)
  const ranges: IRange[] = [
    {
      startRow: bounds.startRow,
      startColumn: bounds.startColumn,
      endRow: bounds.endRow,
      endColumn: bounds.endColumn,
    },
  ]
  const builder = worksheet.newConditionalFormattingRule()
  const rule = op.rule
  if (rule.kind === 'colorScale') {
    const stops = [
      rule.minColor,
      ...(rule.midColor === undefined ? [] : [rule.midColor]),
      rule.maxColor,
    ]
    const config = stops.map((color, index) => ({
      index,
      color,
      value:
        index === 0
          ? { type: CFValueType.min }
          : index === stops.length - 1
            ? { type: CFValueType.max }
            : { type: CFValueType.percentile, value: 50 },
    }))
    worksheet.addConditionalFormattingRule(
      builder
        .setColorScale(config as Parameters<typeof builder.setColorScale>[0])
        .setRanges(ranges)
        .build(),
    )
    return
  }
  if (rule.kind === 'dataBar') {
    worksheet.addConditionalFormattingRule(
      builder
        .setDataBar({
          min: { type: CFValueType.min },
          max: { type: CFValueType.max },
          positiveColor: rule.color ?? '#638EC6',
          nativeColor: '#FF555A',
          isShowValue: true,
        } as Parameters<typeof builder.setDataBar>[0])
        .setRanges(ranges)
        .build(),
    )
    return
  }
  let styled = buildAiHighlight(builder, rule)
  if (rule.format.fillColor !== undefined) styled = styled.setBackground(rule.format.fillColor)
  if (rule.format.fontColor !== undefined) styled = styled.setFontColor(rule.format.fontColor)
  if (rule.format.bold) styled = styled.setBold(true)
  if (rule.format.italic) styled = styled.setItalic(true)
  worksheet.addConditionalFormattingRule(styled.setRanges(ranges).build())
}

function buildAiHighlight(
  builder: ReturnType<UniverWorksheet['newConditionalFormattingRule']>,
  rule: Exclude<
    AddConditionalFormatOperation['rule'],
    { kind: 'colorScale' } | { kind: 'dataBar' }
  >,
): CfHighlightBuilder {
  switch (rule.kind) {
    case 'number':
      switch (rule.operator) {
        case 'greaterThan':
          return builder.whenNumberGreaterThan(rule.value)
        case 'greaterThanOrEqual':
          return builder.whenNumberGreaterThanOrEqualTo(rule.value)
        case 'lessThan':
          return builder.whenNumberLessThan(rule.value)
        case 'lessThanOrEqual':
          return builder.whenNumberLessThanOrEqualTo(rule.value)
        case 'equal':
          return builder.whenNumberEqualTo(rule.value)
        case 'notEqual':
          return builder.whenNumberNotEqualTo(rule.value)
        case 'between':
          return builder.whenNumberBetween(rule.value, rule.value2 ?? rule.value)
        case 'notBetween':
          return builder.whenNumberNotBetween(rule.value, rule.value2 ?? rule.value)
      }
      break
    case 'text':
      switch (rule.operator) {
        case 'contains':
          return builder.whenTextContains(rule.text)
        case 'notContains':
          return builder.whenTextDoesNotContain(rule.text)
        case 'beginsWith':
          return builder.whenTextStartsWith(rule.text)
        case 'endsWith':
          return builder.whenTextEndsWith(rule.text)
      }
      break
    case 'blank':
      return rule.blank ? builder.whenCellEmpty() : builder.whenCellNotEmpty()
    case 'duplicate':
      return rule.unique ? builder.setUniqueValues() : builder.setDuplicateValues()
    case 'top10':
      return builder.setRank({
        isBottom: rule.bottom === true,
        isPercent: rule.percent === true,
        value: rule.rank,
      })
    case 'formula':
      return builder.whenFormulaSatisfied(rule.formula)
  }
  throw new Error('Unsupported conditional-format rule.')
}

export function applyAiDataValidation(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  op: SetDataValidationOperation,
): void {
  const range = worksheet.getRange(op.range)
  if (op.validation === null) {
    range.setDataValidation(null)
    return
  }
  const rule = op.validation
  const builder = runtime.univerAPI.newDataValidation()
  const built =
    rule.kind === 'list'
      ? builder.requireValueInList([...rule.values], false, true)
      : rule.kind === 'listRef'
        ? builder.requireValueInRange(worksheet.getRange(rule.range), false, true)
        : rule.kind === 'numberBetween'
          ? builder.requireNumberBetween(rule.min, rule.max)
          : rule.kind === 'dateBetween'
            ? builder.requireDateBetween(new Date(rule.start), new Date(rule.end))
            : rule.kind === 'checkbox'
              ? builder.requireCheckbox()
              : builder.requireFormulaSatisfied(rule.formula)
  range.setDataValidation(built.build())
}

/// Jumps to an internal link target like `Sheet1!A1` or `'My Sheet'!B2`.
/**
 * scrollToCell computes its frozen-pane offset from DEFAULT row sizes, so
 * custom-height frozen rows hide the revealed cell underneath the pane
 * (search/Go To landed the match behind the frozen header). Iteratively
 * correct: if the viewport starts past the target after
 * the scroll, re-scroll by the measured overshoot — converges immediately
 * for uniform-height regions and stops as soon as the target is visible.
 */
/** newest reveal wins: rapid Find Next/Previous must not let an older
 *  correction loop keep scrolling after a newer one started */
let revealGeneration = 0

function isRtlFacadeSheet(sheet: {
  getSheet?(): { getConfig(): { rightToLeft?: BooleanNumber } }
}): boolean {
  try {
    return sheet.getSheet?.().getConfig().rightToLeft === BooleanNumber.TRUE
  } catch {
    return false
  }
}

export async function revealCellBelowFreeze(
  sheet: {
    scrollToCell(row: number, column: number): unknown
    getVisibleRange(): IRange | null
    getSheet?(): { getConfig(): { rightToLeft?: BooleanNumber } }
  },
  row: number,
  column: number,
): Promise<void> {
  // aim one row above the target: the offset error is fractional rows, so a
  // position converged exactly on the target can still leave it half-sliced
  // under the pane — with the predecessor as the boundary row the target is
  // whole. Every scrollToCell call re-applies the same broken offset, so the
  // compensation folds into one running aim; the scroll and its viewport
  // update settle asynchronously, hence the waits between measurements.
  const generation = ++revealGeneration
  if (isRtlFacadeSheet(sheet)) {
    // On an RTL sheet scrollToCell parks the target at the viewport's
    // visually-left (max-column) edge — a full jump, not a reveal. Univer's
    // own minimal reveal (rtl-grid-mirror) has usually just made the target
    // visible; once that scroll has rendered, keep its position.
    await new Promise((resolve) => setTimeout(resolve, 60))
    if (generation !== revealGeneration) return
    let visible: IRange | null
    try {
      visible = sheet.getVisibleRange()
    } catch {
      return
    }
    if (
      visible &&
      row >= visible.startRow &&
      row <= visible.endRow &&
      column >= visible.startColumn &&
      column <= visible.endColumn
    )
      return
  }
  // Already fully visible → nothing to reveal. getVisibleRange starts below
  // the frozen pane, so a target hidden under it reads as out of range and
  // still gets the corrective scroll. Without this short-circuit every
  // re-emission of an unchanged match (find research after streamed patches)
  // re-scrolls the viewport.
  try {
    const visible = sheet.getVisibleRange()
    if (
      visible &&
      row >= visible.startRow &&
      row <= visible.endRow &&
      column >= visible.startColumn &&
      column <= visible.endColumn
    ) {
      return
    }
  } catch {
    // no scroll render controller yet — proceed with the reveal
  }
  const aimRow = Math.max(0, row - 1)
  let scrollRow = aimRow
  let scrollColumn = column
  let lastStartRow = -1
  let lastStartColumn = -1
  sheet.scrollToCell(scrollRow, scrollColumn)
  for (let attempt = 0; attempt < 4; attempt += 1) {
    await new Promise((resolve) => setTimeout(resolve, 60))
    if (generation !== revealGeneration) return // superseded by a newer reveal
    let visible: IRange | null
    try {
      visible = sheet.getVisibleRange()
    } catch {
      return
    }
    if (!visible) return
    // over*: the viewport starts past the aim (target hidden under the pane).
    // under*: a correction clamped at 0 left the target below/right of the
    // viewport — the aim being visible is not enough, the target must be too.
    // The two cannot both be positive: overRows > 0 puts the whole viewport
    // at or past the target row.
    const overRows = Math.max(0, visible.startRow - aimRow)
    const underRows = Math.max(0, row - visible.endRow)
    const overColumns = Math.max(0, visible.startColumn - column)
    const underColumns = Math.max(0, column - visible.endColumn)
    if (overRows === 0 && overColumns === 0 && underRows === 0 && underColumns === 0) return
    // an aim inside the frozen pane (target on the first scrollable row) can
    // never be reached — the viewport clamps at the pane edge with the target
    // visible right below it, so a correction that moved nothing is done
    if (visible.startRow === lastStartRow && visible.startColumn === lastStartColumn) return
    lastStartRow = visible.startRow
    lastStartColumn = visible.startColumn
    scrollRow = Math.max(0, scrollRow - overRows + underRows)
    scrollColumn = Math.max(0, scrollColumn - overColumns + underColumns)
    sheet.scrollToCell(scrollRow, scrollColumn)
  }
}

/** The find bar's own reveal shares the broken freeze offset: re-reveal each
 *  navigated-to match (r135). The match position comes from the find service —
 *  the find bar highlights matches WITHOUT moving the active range. */
/**
 * redi's injector tracks resolution depth in a bare counter with no
 * try/finally: a construction that throws leaks one increment, and a retry
 * loop whose construction keeps throwing (each swallowed by a caller's
 * catch) walks the counter to MAX_RESOLUTIONS_QUEUED (300) — after which
 * EVERY facade call throws CircularDependencyError and the app is bricked
 * until reload (seen after add_table_column followed by a row delete).
 * Wrap the public entry points so an unwound exception restores the depth.
 */
export function installInjectorResolutionGuard(runtime: UniverRuntime): void {
  const injector = runtime.univer.__getInjector() as unknown as Record<string, unknown> & {
    resolutionOngoing?: number
  }
  for (const method of ['createInstance', 'get', 'invoke']) {
    const original = injector[method] as (...args: unknown[]) => unknown
    if (typeof original !== 'function') continue
    injector[method] = function guarded(this: unknown, ...args: unknown[]) {
      const depth = injector.resolutionOngoing ?? 0
      try {
        return original.apply(this, args)
      } catch (error) {
        if (typeof injector.resolutionOngoing === 'number') {
          injector.resolutionOngoing = depth
        }
        throw error
      }
    }
  }
}

export function installFindRevealFix(runtime: UniverRuntime): () => void {
  const injector = (
    runtime.univer as unknown as { __getInjector(): { get<T>(token: unknown): T } }
  ).__getInjector()
  let service: {
    currentMatch$: { subscribe(next: (match: unknown) => void): { unsubscribe(): void } }
  } | null
  try {
    service = injector.get(IFindReplaceService)
  } catch {
    return () => {} // find-replace not installed in this runtime
  }
  // currentMatch$ re-emits on every research pass — streamed grid patches
  // re-run the search every throttle window, so an unchanged match would be
  // re-revealed forever and the viewport could never leave it.
  // Reveal only when the match moves; explicit find navigation clears the
  // memo so Enter on a wrapped-around single match still jumps back.
  let lastRevealed: string | null = null
  const NAV_OPERATIONS = new Set([
    'ui.operation.go-to-next-match',
    'ui.operation.go-to-previous-match',
    'ui.operation.open-find-dialog',
    'ui.operation.open-replace-dialog',
    'ui.operation.focus-selection',
  ])
  // Clear BEFORE the operation runs: the next/previous handler emits
  // currentMatch$ synchronously, so an after-execution listener would clear
  // the memo too late and a wrap-around Enter onto the same match would be
  // skipped.
  const navListener = runtime.univerAPI.onBeforeCommandExecute((command: { id: string }) => {
    if (NAV_OPERATIONS.has(command.id)) lastRevealed = null
  })
  const subscription = service?.currentMatch$?.subscribe((match) => {
    const typed = match as {
      unitId?: string
      range?: { subUnitId?: string; range?: IRange }
    } | null
    const range = typed?.range?.range
    if (!range) return
    const key = `${typed?.unitId}:${typed?.range?.subUnitId}:${range.startRow}:${range.startColumn}`
    if (key === lastRevealed) return
    lastRevealed = key
    // after the plugin's own (mis-offset) scroll settles
    window.setTimeout(() => {
      const sheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
      if (!sheet) return
      void revealCellBelowFreeze(sheet, range.startRow, range.startColumn)
    }, 0)
  })
  return () => {
    navListener.dispose()
    subscription?.unsubscribe()
  }
}

export function navigateToAnchor(
  runtime: UniverRuntime,
  location: string,
  setMessage: (message: string) => void,
): void {
  const match = /^'?([^'!]+)'?!(\$?[A-Z]+\$?[0-9]+)/.exec(location)
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!match?.[1] || !match[2] || !workbook) {
    setMessage(t('appLinkInternal', { location }))
    return
  }
  const sheet = workbook.getSheets().find((candidate) => candidate.getSheetName() === match[1])
  if (!sheet) {
    setMessage(t('appLinkSheetNotFound', { name: match[1] }))
    return
  }
  try {
    workbook.setActiveSheet(sheet)
    const coordinates = parseAddress(match[2].replace(/\$/g, ''))
    void revealCellBelowFreeze(sheet, coordinates.row, coordinates.column)
  } catch {
    setMessage(t('appLinkJumpFailed', { location }))
  }
}

/// Installs the file's defined names into Univer with their scope. Names the
/// engine rejects go to `uninstalledDefinedNames`, which the declarative save
/// preserves verbatim. Installing must not mark the journal dirty.
export function applyDefinedNames(
  runtime: UniverRuntime | null,
  file: WorkbookFile,
  state: LazyWorkbookState,
): void {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return
  // Excel allows one definition per (name, scope) and resolves sheet-scope
  // first, workbook-scope second. Univer's name table is keyed by name alone
  // (first insert wins), so a #REF! sheet-scoped residue — Excel leaves those
  // behind when a sheet is deleted — appearing before the live workbook-level
  // definition used to shadow it for the whole book. Load each name's
  // live workbook-level definition first and push #REF! residues last. This
  // is a stopgap until the engine models (name, scope) pairs.
  const groups = new Map<string, typeof file.definedNames>()
  for (const defined of file.definedNames) {
    const list = groups.get(defined.name) ?? []
    list.push(defined)
    groups.set(defined.name, list)
  }
  const rank = (defined: (typeof file.definedNames)[number]): number =>
    defined.formula.includes('#REF!') ? 2 : defined.sheetIndex === undefined ? 0 : 1
  const ordered = [...groups.values()].flatMap((list) =>
    [...list].sort((a, b) => rank(a) - rank(b)),
  )
  journalSuppression.active = true
  try {
    for (const defined of ordered) {
      try {
        const localSheetId =
          defined.sheetIndex === undefined ? undefined : file.sheets[defined.sheetIndex]?.id
        if (defined.sheetIndex !== undefined && localSheetId === undefined) {
          throw new Error('Scope index out of range.')
        }
        const wb = workbook as unknown as {
          newDefinedNameBuilder(): {
            load(param: Record<string, unknown>): { build(): unknown }
          }
          insertDefinedNameBuilder(param: unknown): void
        }
        wb.insertDefinedNameBuilder(
          wb
            .newDefinedNameBuilder()
            .load({
              name: defined.name,
              formulaOrRefString: defined.formula,
              // Univer's workbook-scope sentinel; sheet scope carries the sheet id.
              localSheetId: localSheetId ?? 'AllDefaultWorkbook',
            })
            .build(),
        )
      } catch {
        // Names the engine can't model stay file-only; the save keeps them.
        state.uninstalledDefinedNames.add(defined)
      }
    }
  } finally {
    journalSuppression.active = false
  }
}

/// An author-less comment carries no marker, so the marker is recognised by
/// provenance, not shape (see collectNoteStates).
function encodeNoteText(author: string, text: string): string {
  return author ? `${author}:\n${text}` : text
}

export function applyWorkbookNotes(runtime: UniverRuntime | null, file: WorkbookFile): void {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return
  // Installing the file's own notes must not mark their sheets note-dirty.
  journalSuppression.active = true
  try {
    applyWorkbookNotesInner(workbook, file)
  } finally {
    journalSuppression.active = false
  }
}

function applyWorkbookNotesInner(
  workbook: NonNullable<ReturnType<UniverRuntime['univerAPI']['getActiveWorkbook']>>,
  file: WorkbookFile,
): void {
  for (const sheet of file.sheets) {
    if (sheet.comments.length === 0) continue
    const worksheet = workbook.getSheetBySheetId(sheet.id)
    if (!worksheet) continue
    for (const comment of sheet.comments) {
      // Threads are the thread store's (purple marker, task pane), not notes.
      if (comment.thread) continue
      try {
        worksheet.getRange(comment.row, comment.column).createOrUpdateNote({
          id: `note-${sheet.id}-${comment.row}-${comment.column}`,
          row: comment.row,
          col: comment.column,
          width: 220,
          height: 90,
          note: encodeNoteText(comment.author, comment.text),
        })
      } catch {
        // Notes are best-effort decoration.
      }
    }
  }
}

function createColumnData(
  sheet: WorkbookFile['sheets'][number],
  styles: WorkbookFile['styles'],
  // The snapshot grid is padded past the used range (MINIMUM_SHEET_COLUMN_COUNT);
  // a workbook-wide <col min="1" max="16384"> must keep painting the padding.
  columnCount: number,
): Record<number, { w?: number; hd?: BooleanNumber; s?: IStyleData; custom?: CustomData }> {
  const data: Record<
    number,
    { w?: number; hd?: BooleanNumber; s?: IStyleData; custom?: CustomData }
  > = {}
  for (const columnWidth of sheet.columnWidths) {
    const endColumn = Math.min(columnWidth.endColumn, columnCount - 1)
    // Outline-only <col> entries carry no width; leave the default width.
    const width = columnWidth.width
    const pixelWidth = width === undefined ? undefined : characterWidthToPixels(width)
    // <col style=>: the default style for cells without one of their own.
    // Cell beats row beats column (OOXML order) — row-over-column needs the
    // isRowStylePrecedeColumnStyle preset flag set in App.tsx.
    const style = columnWidth.styleIndex === undefined ? undefined : styles[columnWidth.styleIndex]
    for (let column = columnWidth.startColumn; column <= endColumn; column += 1) {
      // Merge overlapping <col> spans: a later width-only span must not erase
      // an earlier span's style (and vice versa).
      data[column] = {
        ...data[column],
        ...(pixelWidth !== undefined && ((width ?? 0) > 0 || !columnWidth.hidden)
          ? { w: pixelWidth }
          : {}),
        ...(columnWidth.hidden ? { hd: BooleanNumber.TRUE } : {}),
        // A later styled span replaces the earlier lock flag as well.
        ...(style
          ? { s: toUniverStyle(style), custom: protectionCustom(style).custom ?? null }
          : {}),
      }
    }
  }
  return data
}

/**
 * The viewport's scroll anchor as scrollToCell arguments: the scroll state's
 * sheetViewStartRow/Column plus the freeze split round-trips exactly, and on
 * RTL sheets it is the only correct source — getVisibleRange().startColumn is
 * the logically LOWEST visible column there, while scrollToCell (and the lazy
 * streaming anchor) interpret the start column as the viewport's visually-left
 * (highest) logical index.
 */
export function getScrollAnchor(
  workbook: {
    getScrollStateBySheetId(
      sheetId: string,
    ): { sheetViewStartRow?: number; sheetViewStartColumn?: number } | null | undefined | void
  },
  sheet: {
    getSheetId(): string
    getSheet(): { getFreeze(): { xSplit: number; ySplit: number } }
  },
): { row: number; column: number } | null {
  try {
    const scroll = workbook.getScrollStateBySheetId(sheet.getSheetId())
    if (scroll?.sheetViewStartRow == null || scroll.sheetViewStartColumn == null) return null
    const freeze = sheet.getSheet().getFreeze()
    return {
      row: scroll.sheetViewStartRow + freeze.ySplit,
      column: scroll.sheetViewStartColumn + freeze.xSplit,
    }
  } catch {
    // No scroll render controller yet (still booting).
    return null
  }
}

export async function loadVisibleRange(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  setMessage: (message: string) => void,
  viewportStart?: { row: number; column: number },
  waitForFirstRange = false,
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state) return
  const sheetId = worksheet.getSheetId()
  const sheet = lazySheetMeta(state, sheetId)
  if (!sheet) return
  // Data bounds are screen-space: structural operations shift the extent.
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  const screenRowCount = sheet.rowCount + netAxisDelta(ops, 'row')
  const screenColumnCount = sheet.columnCount + netAxisDelta(ops, 'column')
  if (screenRowCount <= 0 || screenColumnCount <= 0) return
  let visible: IRange | null = null
  try {
    visible = worksheet.getVisibleRange()
  } catch {
    // Univer can briefly have no scroll render controller while a workbook is
    // being replaced. The initial file range must still load.
  }
  // getVisibleRange lags the scroll by one render frame; a large jump
  // (name-box goto, hyperlink) produces a single Scroll event whose computed
  // range is the OLD spot — already loaded, so nothing loads and no later
  // event corrects it. Re-anchor at the actual scroll position.
  if (viewportStart) {
    const columnSpan = visible ? visible.endColumn - visible.startColumn : 15
    // On an RTL sheet the scroll state's start column is the viewport's
    // visually-left column — the HIGHEST visible logical index.
    const startColumn = sheet.rightToLeft
      ? Math.max(0, viewportStart.column - columnSpan)
      : viewportStart.column
    visible = {
      startRow: viewportStart.row,
      endRow: viewportStart.row + (visible ? Math.min(visible.endRow - visible.startRow, 240) : 79),
      startColumn,
      endColumn: startColumn + columnSpan,
    }
  }
  if (visible && largeFilterHiddenRows(state, sheetId)?.size) {
    visible = { ...visible, endRow: Math.min(visible.endRow, visible.startRow + 240) }
  }
  const range = createBufferedRange(
    normalizeVisibleRange(visible, screenRowCount, screenColumnCount),
    screenRowCount,
    screenColumnCount,
  )
  const generation = bumpViewportGeneration(state, sheetId)
  const filtered = largeFilterHiddenRows(state, sheetId)
  if (filtered?.size) {
    try {
      await loadFilteredViewport(
        runtime,
        lazyWorkbookRef,
        worksheet,
        state,
        sheet,
        range,
        viewportStart?.row ?? visible?.startRow ?? range.startRow,
        screenRowCount,
        filtered,
        generation,
      )
      if (viewportGenerationIs(state, sheetId, generation)) {
        await loadFrozenRowStrip(lazyWorkbookRef, worksheet, sheet, range)
      }
    } catch (error: unknown) {
      if (lazyWorkbookRef.current === state && viewportGenerationIs(state, sheetId, generation)) {
        setMessage(String(error))
      }
    }
    return
  }
  evictFilteredViewport(worksheet, state, sheet)
  await loadRange(runtime, lazyWorkbookRef, worksheet, range, setMessage, false, waitForFirstRange)
  await loadFrozenColumnStrip(lazyWorkbookRef, worksheet, sheet, range)
  await loadFrozenRowStrip(lazyWorkbookRef, worksheet, sheet, range)
  await extendWindowPastHiddenRows(
    runtime,
    lazyWorkbookRef,
    worksheet,
    range,
    setMessage,
    screenRowCount,
    generation,
  )
}

const filteredViewports = new WeakMap<LazyWorkbookState, Map<string, IRange[]>>()

export function filteredViewportRows(
  anchor: number,
  rowCount: number,
  limit: number,
  hidden: ReadonlySet<number>,
  rawVisible: (row: number) => boolean,
): number[] {
  const rows: number[] = []
  for (let row = Math.max(0, anchor); row < rowCount && rows.length < limit; row += 1) {
    if (!hidden.has(row) && rawVisible(row)) rows.push(row)
  }
  return rows
}

function evictFilteredViewport(
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheet: WorkbookFile['sheets'][number],
  keep: readonly IRange[] = [],
): void {
  const sheetId = worksheet.getSheetId()
  const viewports = filteredViewports.get(state)
  const previous = viewports?.get(sheetId)
  if (!previous?.length) return
  viewports?.delete(sheetId)
  const normal = state.loadedRanges.get(sheetId)
  const pinned = state.closure.pinned.get(sheetId)
  const pinnedKeys = pinned?.size ? new Set(pinned.keys()) : undefined
  const suppressed = journalSuppression.active
  journalSuppression.active = true
  try {
    keepActiveSheet(worksheet, () => {
      for (const band of previous) {
        // The ordinary viewport keeps its own residency record. Never clear
        // a cell it still considers loaded.
        const residents = normal ? [normal, ...keep] : keep
        let parts = [band]
        for (const resident of residents) {
          parts = parts.flatMap((part) => {
            const startRow = Math.max(part.startRow, resident.startRow)
            const endRow = Math.min(part.endRow, resident.endRow)
            const startColumn = Math.max(part.startColumn, resident.startColumn)
            const endColumn = Math.min(part.endColumn, resident.endColumn)
            if (startRow > endRow || startColumn > endColumn) return [part]
            return [
              ...rowsOutside(part, { ...part, startRow, endRow }),
              { ...part, startRow, endRow, endColumn: startColumn - 1 },
              { ...part, startRow, endRow, startColumn: endColumn + 1 },
            ].filter((range) => range.startColumn <= range.endColumn)
          })
        }
        for (const part of parts)
          evictWorksheetCells(worksheet, part, pinnedPanes(state, sheetId, sheet), pinnedKeys)
      }
    })
  } finally {
    journalSuppression.active = suppressed
  }
}

/// A viewport can comprise rows hundreds of thousands of physical lines
/// apart. Read only the chunks containing those rows, and install their
/// values at their original coordinates so selection, edits and save agree.
async function loadFilteredViewport(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheet: WorkbookFile['sheets'][number],
  viewport: IRange,
  anchor: number,
  screenRowCount: number,
  hidden: ReadonlySet<number>,
  generation: number,
): Promise<void> {
  const sheetId = worksheet.getSheetId()
  const current = () =>
    lazyWorkbookRef.current === state &&
    viewportGenerationIs(state, sheetId, generation) &&
    largeFilterHiddenRows(state, sheetId) === hidden
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  const bands = [viewport]
  const pinnedColumns = pinnedColumnBand(pinnedPanes(state, sheetId, sheet))
  if (pinnedColumns && !windowLoadsBand(pinnedColumns, viewport.startColumn, viewport.endColumn)) {
    bands.push({ ...viewport, startColumn: pinnedColumns[0], endColumn: pinnedColumns[1] })
  }
  const width = bands.reduce((sum, band) => sum + band.endColumn - band.startColumn + 1, 0)
  const rows = filteredViewportRows(
    anchor - 24,
    screenRowCount,
    Math.min(240, Math.max(1, Math.floor(60_000 / width))),
    hidden,
    (row) => worksheet.getSheet().getRowRawVisible(row),
  )
  const runs = groupRowRuns(rows, 0)
  const next = bands.flatMap((band) =>
    runs.map(([startRow, endRow]) => ({ ...band, startRow, endRow })),
  )
  const previous = filteredViewports.get(state)?.get(sheetId)
  if (
    previous?.length === next.length &&
    next.every((range, index) => {
      const old = previous[index]!
      return containsRange(old, range) && containsRange(range, old)
    })
  )
    return
  const fileRows = [
    ...new Set(
      rows.flatMap((row) => {
        const file = screenToFile(ops, 'row', row)
        return file !== null && file < sheet.rowCount ? [file] : []
      }),
    ),
  ].sort((a, b) => a - b)
  const reads = await Promise.all(
    bands.map(async (band) => {
      const mapped = screenRangeToFileRange(ops, {
        ...band,
        startRow: rows[0] ?? 0,
        endRow: rows.at(-1) ?? 0,
      })
      if (!mapped || !fileRows.length || mapped.startColumn >= sheet.columnCount) return undefined
      const endColumn = Math.min(mapped.endColumn, sheet.columnCount - 1)
      const batchSize = Math.max(
        1,
        Math.floor(SIDECAR_READ_BATCH_CELLS / (endColumn - mapped.startColumn + 1)),
      )
      const screen = { cells: [], rows: [], merges: [], hyperlinks: [] } as Pick<
        WorkbookRangeResult,
        'cells' | 'rows' | 'merges' | 'hyperlinks'
      >
      for (let i = 0; i < fileRows.length && current(); i += batchSize) {
        const requested = fileRows.slice(i, i + batchSize)
        const result = await windowDesktopRange(
          state,
          sheetId,
          mapped.startColumn,
          endColumn,
          requested,
        )
        if (!current()) return undefined
        storeFormulaText(state, sheetId, result.cells)
        recordCachedFormulaValues(state, sheetId, result.cells)
        const data = ops.length ? mapRangeResultToScreen(ops, result) : result
        screen.cells.push(...data.cells)
        screen.rows.push(...data.rows)
        screen.merges.push(...data.merges)
        screen.hyperlinks.push(...data.hyperlinks)
      }
      return screen
    }),
  )
  if (!current()) return
  const richFamilies = richRunFamilies(reads.flatMap((read) => read?.cells ?? []))
  if (richFamilies.size) await untilCellFontsLoaded(registerCellFontAliases(richFamilies))
  if (!current()) return
  evictFilteredViewport(worksheet, state, sheet, next)
  for (const [index, band] of bands.entries()) {
    const data = reads[index]
    if (data) {
      recordRowStyleKeys(state, sheetId, data.rows)
      recordHyperlinks(state, sheetId, data.hyperlinks)
      keepActiveSheet(worksheet, () => {
        applyMerges(worksheet, state, sheetId, data.merges)
        applyRowProperties(runtime, worksheet, state, sheetId, data.rows)
      })
    }
    const cellsByRow = new Map<number, WorkbookRangeResult['cells']>()
    for (const cell of data?.cells ?? []) {
      if (cell.column < band.startColumn || cell.column > band.endColumn) continue
      let cells = cellsByRow.get(cell.row)
      if (!cells) cellsByRow.set(cell.row, (cells = []))
      cells.push(cell)
    }
    const inherited = inheritedWrapLookup(state.file.styles, data?.rows ?? [], sheet.columnWidths)
    for (const [startRow, endRow] of runs) {
      const cells: WorkbookRangeResult['cells'] = []
      for (let row = startRow; row <= endRow; row += 1) cells.push(...(cellsByRow.get(row) ?? []))
      patchWorksheetRange(
        worksheet,
        undefined,
        { ...band, startRow, endRow },
        state.formulaMode ? degradeCostlyFormulas(state, sheet.name, cells) : cells,
        state.file.styles,
        data?.hyperlinks ?? [],
        sheet.tables,
        sheet.pivotTables,
        pinnedPanes(state, sheetId, sheet),
        state.formulaMode,
        state.editJournal,
        state.closure.pinned.get(sheetId),
        state.recalc.overlay.get(sheetId),
        undefined,
        sheetRowColStyleKeys(state, sheetId),
        inherited,
        hiddenRowsInfo(state, sheetId),
        false,
      )
    }
  }
  let viewports = filteredViewports.get(state)
  if (!viewports) filteredViewports.set(state, (viewports = new Map()))
  viewports.set(sheetId, next)
}

function windowDesktopRange(
  state: LazyWorkbookState,
  sheetId: string,
  startColumn: number,
  endColumn: number,
  rows: number[],
): Promise<WorkbookRangeResult> {
  return window.desktopApi.readWorkbookRange({
    sessionId: state.file.sessionId,
    sheetId: lazyFileSheetId(state, sheetId),
    mode: 'viewport',
    rows,
    range: { startRow: rows[0]!, endRow: rows.at(-1)!, startColumn, endColumn },
  })
}

/// Every viewport load supersedes the previous one for its sheet: a scroll
/// burst must not leave several hidden-row extensions racing, each seeing the
/// others' loadedRanges as "not mine" and doubling to the cap.
const viewportGenerations = new WeakMap<LazyWorkbookState, Map<string, number>>()

function bumpViewportGeneration(state: LazyWorkbookState, sheetId: string): number {
  let perSheet = viewportGenerations.get(state)
  if (!perSheet) {
    perSheet = new Map()
    viewportGenerations.set(state, perSheet)
  }
  const next = (perSheet.get(sheetId) ?? 0) + 1
  perSheet.set(sheetId, next)
  return next
}

function viewportGenerationIs(
  state: LazyWorkbookState,
  sheetId: string,
  generation: number,
): boolean {
  return viewportGenerations.get(state)?.get(sheetId) === generation
}

/// Doubling steps install the whole window into Univer, so the cap is a
/// residency budget, not a read budget: 300k cells (~100 MB) covers a
/// 12-column sheet hiding 99% of 25k rows.
const HIDDEN_ROW_EXTEND_CELL_CAP = 300_000

export interface HiddenRowWindowInput {
  readonly window: IRange
  readonly hidden: ReadonlySet<number>
  readonly loaded: IRange | undefined
  readonly targetVisibleRows: number
  readonly screenRowCount: number
  readonly cellCap: number
}

/// The next (doubled) window to load, or null when the current one already
/// shows enough visible rows, hit the sheet end or the cap, or when the
/// loaded range no longer starts at this window (another load took over —
/// counting against it would understate visible rows forever).
export function nextHiddenRowWindow(input: HiddenRowWindowInput): IRange | null {
  const { window, hidden, loaded, targetVisibleRows, screenRowCount, cellCap } = input
  if (window.endRow >= screenRowCount - 1) return null
  if (!loaded || loaded.startRow > window.startRow || loaded.endRow < window.startRow) return null
  const knownEnd = Math.min(window.endRow, loaded.endRow)
  let visibleRows = 0
  for (let row = window.startRow; row <= knownEnd; row += 1) {
    if (!hidden.has(row)) visibleRows += 1
  }
  if (visibleRows >= targetVisibleRows) return null
  const columnSpan = window.endColumn - window.startColumn + 1
  const maxEndRow = Math.min(
    screenRowCount - 1,
    window.startRow + Math.floor(cellCap / columnSpan) - 1,
  )
  const nextEnd = Math.min(maxEndRow, window.endRow + (window.endRow - window.startRow + 1))
  if (nextEnd <= window.endRow) return null
  return { ...window, endRow: nextEnd }
}

/// A filtered sheet can hide nearly every physical row, so a physical-row
/// buffer covers almost no visible rows — and collapsing them fires no scroll
/// event, leaving the next visible rows as unloaded blanks (prod: autofilter
/// with 12 visible rows out of 11k). Grow the window geometrically until it
/// holds a viewport's worth of visible rows.
async function extendWindowPastHiddenRows(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  range: IRange,
  setMessage: (message: string) => void,
  screenRowCount: number,
  generation: number,
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state) return
  const sheetId = worksheet.getSheetId()
  const sheet = lazySheetMeta(state, sheetId)
  if (!sheet) return
  const current = () =>
    lazyWorkbookRef.current === state && viewportGenerationIs(state, sheetId, generation)
  // Row properties stream in with indexing: right after open the hidden set
  // can still be empty even though the sheet is full of hidden rows.
  for (let attempt = 0; attempt < 20; attempt += 1) {
    if (!current()) return
    if (largeFilterOwnsSpan(state, sheetId)) break
    if ((state.hiddenFileRows.get(sheetId)?.size ?? 0) > 0) break
    if (!state.decorationsPendingSheets.has(sheetId)) return
    await new Promise((resolve) => setTimeout(resolve, 250))
  }
  const targetVisibleRows = range.endRow - range.startRow + 1
  let window = range
  while (current()) {
    const hidden = largeFilterHiddenRows(state, sheetId) ?? state.hiddenFileRows.get(sheetId)
    if (!hidden || hidden.size === 0) return
    const next = nextHiddenRowWindow({
      window,
      hidden,
      loaded: state.loadedRanges.get(sheetId),
      targetVisibleRows,
      screenRowCount,
      cellCap: HIDDEN_ROW_EXTEND_CELL_CAP,
    })
    if (!next) return
    window = next
    await loadRange(runtime, lazyWorkbookRef, worksheet, window, setMessage)
    if (!current()) return
    await loadFrozenColumnStrip(lazyWorkbookRef, worksheet, sheet, window)
    await loadFrozenRowStrip(lazyWorkbookRef, worksheet, sheet, window)
  }
}

/// Over-budget file formulas never reach the engine (a foreign xlsx with a
/// distinct-count COUNTIF over 40k rows would freeze on open); the cell keeps
/// the file's cached value, like cache-only defined-name cells.
function degradeCostlyFormulas(
  state: LazyWorkbookState,
  sheetName: string,
  cells: WorkbookRangeResult['cells'],
): WorkbookRangeResult['cells'] {
  return degradeQuadraticFormulaCells(
    cells,
    sheetName,
    state.file.sheets.map((sheet) => ({
      name: sheet.name,
      rows: sheet.rowCount,
      columns: sheet.columnCount,
    })),
  )
}

export function formulaClosureStatus(
  state: LazyWorkbookState,
  sheetId: string | undefined,
): LazyWorkbookState['closure']['status'] {
  const bySheet = state.closure.bySheet
  return bySheet
    ? sheetId === undefined
      ? 'idle'
      : (bySheet.get(sheetId) ?? 'idle')
    : state.closure.status
}

/// A progressive closure starts at the visible sheet and expands only to
/// formula precedents. Non-progressive workbooks still have a whole-book closure.
export async function activateFormulaClosure(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  setMessage: (message: string) => void,
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state || state.formulaMode) return
  const progressive = state.file.sheets.some((sheet) => sheet.progressive)
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return
  const activeId = progressive ? workbook.getActiveSheet()?.getSheetId() : undefined
  const root = state.file.sheets.find((sheet) => sheet.id === activeId)
  if (progressive && !root) return
  const bySheet = root ? (state.closure.bySheet ??= new Map()) : undefined
  if (formulaClosureStatus(state, activeId) !== 'idle') return
  if (bySheet && root) bySheet.set(root.id, 'pending')
  else state.closure.status = 'pending'

  const sessionId = state.file.sessionId
  const current = () =>
    lazyWorkbookRef.current === state &&
    !state.formulaMode &&
    state.file.sessionId === sessionId &&
    (!root || isActiveSheet(runtime, root.id))
  const compatible = () =>
    state.editJournal.structuralOps.size === 0 &&
    (!root || (!state.editJournal.sheets?.renamed.size && !state.editJournal.sheets?.removed.size))
  const giveUp = (): void => {
    if (!current()) return
    if (bySheet && root) bySheet.set(root.id, 'unavailable')
    else state.closure.status = 'unavailable'
    // The file's cached values can already be stale at open.
    queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
  }

  try {
    const inputs: ClosureSheetInput[] = []
    let indexedCount = 0
    const sheets = new Set(root ? [root] : state.file.sheets)
    const sheetsByName = new Map(
      state.file.sheets.map((sheet) => [sheet.name.toLowerCase(), sheet]),
    )
    for (const sheet of sheets) {
      const deadline = Date.now() + 180_000
      let background = false
      for (;;) {
        if (!current()) return
        if (root && !compatible()) return giveUp()
        const result = await window.desktopApi.readWorkbookFormulas({
          sessionId,
          sheetId: sheet.id,
          // The first read demands this Tier 1/2 sheet. Subsequent reads
          // only observe it, so we never wait on a parked Tier 3 worker.
          ...(background ? { background: true } : {}),
        })
        if (!current()) return
        if (result.truncated) {
          recordCachedFormulaValues(state, sheet.id, result.cells)
          if (truncatedIndexRetiresEngine(state)) state.recalc.formulaIndexRetired = true
          return giveUp()
        }
        if (result.indexingComplete) {
          storeFormulaText(state, sheet.id, result.cells)
          const shared = storeSharedFormulaGroups(state, sheet.id, result.sharedGroups)
          recordCachedFormulaValues(state, sheet.id, result.cells)
          indexedCount += result.cells.length + shared.followerCount
          if (indexedCount > CLOSURE_MAX_CELLS) {
            if (root) return giveUp()
            // The non-progressive pass still harvests text for the formula bar.
            break
          }
          const formulas = indexedFormulas(result.cells, shared)
          if (root) {
            const dependencies = formulaDependencySheets(formulas, sheetsByName)
            if (!dependencies) return giveUp()
            for (const dependency of dependencies) sheets.add(dependency)
          }
          inputs.push({
            id: sheet.id,
            name: sheet.name,
            rowCount: sheet.rowCount,
            columnCount: sheet.columnCount,
            formulas,
          })
          break
        }
        if (!root && Date.now() > deadline) return giveUp()
        background = progressive
        await new Promise((resolve) => setTimeout(resolve, 400))
      }
    }
    if (indexedCount > CLOSURE_MAX_CELLS || !compatible()) return giveUp()
    if (!root && inputs.every((sheet) => sheet.formulas.length === 0)) return giveUp()
    const closure = computeFormulaClosure(inputs, CLOSURE_MAX_CELLS)
    if (!closure.ok) return giveUp()
    const fitsRemainingBudget = () => {
      let total = 0
      for (const pinned of state.closure.pinned.values()) total += pinned.size
      for (const [sheetId, cells] of closure.cellsBySheet) {
        const pinned = state.closure.pinned.get(sheetId)
        for (const key of cells) {
          if (!pinned?.has(`${keyRow(key)}:${keyColumn(key)}`)) total += 1
        }
      }
      return total <= CLOSURE_MAX_CELLS
    }
    if (root && !fitsRemainingBudget()) return giveUp()

    // Stage the cell reads before installing any formulas. An abandoned
    // scan must leave both previously activated closures and the grid intact.
    const ranges: {
      worksheet: UniverWorksheet
      sheet: WorkbookFile['sheets'][number]
      range: IRange
      cells: WorkbookRangeResult['cells']
      rows: WorkbookRangeResult['rows']
    }[] = []
    for (const [sheetId, cells] of closure.cellsBySheet) {
      const worksheet = workbook.getSheetBySheetId(sheetId)
      const sheet = state.file.sheets.find((candidate) => candidate.id === sheetId)
      if (!worksheet || !sheet) return giveUp()
      for (const range of closureFetchRanges(cells)) {
        const result = await window.desktopApi.readWorkbookRange({ sessionId, sheetId, range })
        if (!current()) return
        if (!compatible() || (root && !result.indexingComplete)) return giveUp()
        const picked = result.cells.filter((cell) => cells.has(cellKey(cell.row, cell.column)))
        ranges.push({ worksheet, sheet, range, cells: picked, rows: result.rows })
      }
    }
    // An edit may have pinned its own precedents during the reads.
    if (root && !fitsRemainingBudget()) return giveUp()

    for (const { worksheet, sheet, range, cells, rows } of ranges) {
      const sheetId = sheet.id
      let pinned = state.closure.pinned.get(sheetId)
      if (!pinned) state.closure.pinned.set(sheetId, (pinned = new Map()))
      recordCachedFormulaValues(state, sheetId, cells)
      const wanted = degradeCostlyFormulas(state, sheet.name, cells).filter(
        (cell) => bySheet?.get(sheetId) !== 'active' || !pinned.has(`${cell.row}:${cell.column}`),
      )
      recordRowStyleKeys(state, sheetId, rows)
      recordHiddenFileRows(state, sheetId, rows, range)
      patchWorksheetRange(
        worksheet,
        undefined,
        range,
        wanted,
        state.file.styles,
        [],
        sheet.tables,
        sheet.pivotTables,
        pinnedPanes(state, sheetId, sheet),
        true,
        state.editJournal,
        undefined,
        undefined,
        undefined,
        sheetRowColStyleKeys(state, sheetId),
        inheritedWrapLookup(state.file.styles, rows, sheet.columnWidths),
        hiddenRowsInfo(state, sheetId),
        false,
      )
      for (const cell of wanted) {
        pinned.set(
          `${cell.row}:${cell.column}`,
          cell.formula && !formulaCellKeepsCache(cell)
            ? { f: cell.formula, v: cell.value }
            : { v: cell.value },
        )
      }
    }
    if (bySheet) {
      for (const { id } of inputs) {
        bySheet.set(id, 'active')
        // Eviction reapplies cached recalc overlays, so discard any old
        // fallback overlay for a sheet whose formulas now run live.
        state.recalc.overlay.delete(id)
        state.recalc.incompleteRuns.delete(id)
      }
    } else {
      state.closure.status = 'active'
    }
    if (closure.formulaCount > 0) {
      setMessage(t('appClosureActive', { count: closure.formulaCount.toLocaleString() }))
    }
  } catch {
    giveUp()
  } finally {
    if (state.file.sessionId === sessionId) {
      if (root && bySheet?.get(root.id) === 'pending') bySheet.delete(root.id)
    }
  }
}

/// On-demand precedent pinning for formulas written onto a streamed
/// workbook: the referenced file-sheet cells are fetched (screen-mapped
/// through journaled structural ops), installed into the engine as cached
/// values, and added to the closure pinned map so viewport eviction
/// re-applies them — the new formula then computes correctly and STAYS
/// correct, exactly like closure-mode formulas. The session cell budget was
/// already checked at propose time (streamedPinBudgetError); returns false
/// when a sidecar read fails so the caller can abort before writing a
/// formula that would evaluate against partial data.
/// One source cell for a direct (grid-bypassing) copy read.
export interface RawCopyCell {
  v: string | number | boolean | null
  t: number | null
  s: Record<string, unknown> | null
  /// model-equivalent formula (a session edit); carried verbatim like grid f
  f: string | null
  /// the FILE's formula text for a value-only install (streamed mode) — the
  /// caller decides whether it can be carried (#1123 budget/pinning)
  fileFormula: string | null
}

/**
 * Streamed unfiltered copy_range source reader: consumes the sidecar's
 * mapped payload plus the journal overlay directly instead of installing
 * every source chunk into the Univer grid and reading it back — the install
 * plus triple facade read dominated bulk-copy time and transient renderer
 * memory. Value/type mapping mirrors patchWorksheetRangeInner ('' stays an
 * empty STRING, rich cells collapse to their full text, numbers/booleans
 * stay bare); a cell's own xf resolves through toUniverStyle exactly like
 * the copy's style-pool handling. Returns null when indexing does not catch
 * up in time — the caller falls back to the grid path.
 */
export async function readCopySourceDirect(
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  sheetId: string,
  bounds: IRange,
  setMessage: (message: string) => void,
): Promise<RawCopyCell[][] | null> {
  const state = lazyWorkbookRef.current
  if (!state) return null
  const sheetMeta = lazySheetMeta(state, sheetId)
  if (!sheetMeta) return null
  const journal = state.editJournal
  const journalCells = journal.cells.get(sheetId)
  // File formula text is file-space; structural edits shift coordinates, so
  // carrying it would offset the wrong references (same refusal as
  // indexedFormulaText — the copy degrades to values, like the grid path).
  const fileFormulasReliable = (journal.structuralOps.get(sheetId)?.length ?? 0) === 0
  const width = bounds.endColumn - bounds.startColumn + 1
  const rows = bounds.endRow - bounds.startRow + 1
  const out: RawCopyCell[][] = Array.from({ length: rows }, () =>
    Array.from({ length: width }, () => ({
      v: null,
      t: null,
      s: null,
      f: null,
      fileFormula: null,
    })),
  )
  const chunkRows = Math.max(1, Math.floor(SIDECAR_RANGE_CELL_LIMIT / width))
  for (let startRow = bounds.startRow; startRow <= bounds.endRow; startRow += chunkRows) {
    if (lazyWorkbookRef.current !== state) return null
    const chunk: IRange = {
      startRow,
      endRow: Math.min(bounds.endRow, startRow + chunkRows - 1),
      startColumn: bounds.startColumn,
      endColumn: bounds.endColumn,
    }
    if (rows > chunkRows) {
      setMessage(
        t('appStreamingRows', {
          name: state.file.name,
          rows: `${(startRow - bounds.startRow).toLocaleString()} / ${rows.toLocaleString()}`,
        }),
      )
    }
    // Background indexing may not have reached these rows yet — poll like
    // the precedent pinner; on the deadline the caller falls back.
    const deadline = Date.now() + 120_000
    let mapped: MappedRangeRead | null
    for (;;) {
      try {
        mapped = await readSheetRangeMapped(state, sheetId, chunk, sheetMeta)
      } catch {
        return null
      }
      if (lazyWorkbookRef.current !== state) return null
      if (
        mapped === null ||
        mapped.raw.indexingComplete ||
        (mapped.raw.indexedThroughRow !== null && mapped.raw.indexedThroughRow >= mapped.fileEndRow)
      ) {
        break
      }
      if (Date.now() > deadline) return null
      await new Promise((resolve) => setTimeout(resolve, 400))
    }
    // mapped === null: the chunk is entirely journal-owned (inserted this
    // session) — the journal overlay below is the whole content.
    for (const cell of mapped?.screen.cells ?? []) {
      if (
        cell.row < chunk.startRow ||
        cell.row > chunk.endRow ||
        cell.column < chunk.startColumn ||
        cell.column > chunk.endColumn
      ) {
        continue
      }
      const target = out[cell.row - bounds.startRow]?.[cell.column - bounds.startColumn]
      if (!target) continue
      const style = cell.styleIndex === undefined ? undefined : state.file.styles[cell.styleIndex]
      if (style) target.s = toUniverStyle(style) as unknown as Record<string, unknown>
      if (cell.formula && fileFormulasReliable) target.fileFormula = cell.formula
      const value = cell.value
      if (typeof value === 'string') {
        target.v = value
        target.t = CellValueType.STRING
      } else if (value !== null && value !== undefined) {
        target.v = value
      }
    }
  }
  // The journal overlay wins over file content, exactly like the grid's
  // applyJournalOverlay: session values/formulas replace the record, and a
  // journaled style patches on top of the file style.
  if (journalCells || journal.bulkConstantFills.get(sheetId)?.length) {
    for (let row = bounds.startRow; row <= bounds.endRow; row += 1) {
      for (let column = bounds.startColumn; column <= bounds.endColumn; column += 1) {
        const entry = journalCells?.get(`${row}:${column}`)
        const target = out[row - bounds.startRow]?.[column - bounds.startColumn]
        if (!target) continue
        if (entry?.styleReset) target.s = null
        const patch = entry ? journalStylePatch(entry) : undefined
        if (patch) {
          target.s = { ...(target.s ?? {}), ...patch }
          if (entry?.followsHorizontal) delete target.s.ht
        }
        const content = journalCellContentAt(journal, sheetId, row, column)
        if (!content.found) continue
        target.fileFormula = null
        if (content.formula) {
          target.f = content.formula
          target.v = null
          target.t = null
        } else {
          target.f = null
          const value = content.value
          if (typeof value === 'string') {
            target.v = value
            target.t = CellValueType.STRING
          } else {
            target.v = value ?? null
            target.t = null
          }
        }
      }
    }
  }
  return out
}

export async function pinStreamedPrecedents(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  needs: ReadonlyMap<string, ReadonlySet<number>>,
): Promise<boolean> {
  const state = lazyWorkbookRef.current
  if (!state || state.formulaMode) return true
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return false
  for (const [sheetId, keys] of needs) {
    const worksheet = workbook.getSheetBySheetId(sheetId)
    const sheetMeta = state.file.sheets.find((candidate) => candidate.id === sheetId)
    if (!worksheet || !sheetMeta || keys.size === 0) continue
    let pinned = state.closure.pinned.get(sheetId)
    if (!pinned) {
      pinned = new Map()
      state.closure.pinned.set(sheetId, pinned)
    }
    const missing = new Set<number>()
    for (const key of keys) {
      if (!pinned.has(`${keyRow(key)}:${keyColumn(key)}`)) missing.add(key)
    }
    if (missing.size === 0) continue
    for (const range of closureFetchRanges(missing)) {
      // Background indexing may not have reached these rows yet — pinning a
      // partial read would make the formula present a truncated result as
      // success, the exact failure this pinning exists to prevent. Poll
      // until the sidecar has indexed past the requested rows; fail closed
      // on the deadline (the caller aborts before writing the formula).
      const deadline = Date.now() + 60_000
      let mapped: MappedRangeRead | null
      for (;;) {
        try {
          mapped = await readSheetRangeMapped(state, sheetId, range, sheetMeta)
        } catch {
          return false
        }
        if (lazyWorkbookRef.current !== state) return false
        if (
          mapped === null ||
          mapped.raw.indexingComplete ||
          (mapped.raw.indexedThroughRow !== null &&
            mapped.raw.indexedThroughRow >= mapped.fileEndRow)
        ) {
          break
        }
        if (Date.now() > deadline) return false
        await new Promise((resolve) => setTimeout(resolve, 400))
      }
      // Entirely journal-owned region (inserted this session): the grid
      // already holds its cells — nothing streams in, nothing to pin.
      if (!mapped) continue
      recordRowStyleKeys(state, sheetId, mapped.screen.rows)
      recordHiddenFileRows(state, sheetId, mapped.screen.rows, range)
      // Cached values only (useFormulas=false), like every streamed install:
      // a precedent formula cell keeps its Excel-cached value — making it
      // live would require pinning ITS precedents transitively.
      patchWorksheetRange(
        worksheet,
        undefined,
        range,
        mapped.screen.cells,
        state.file.styles,
        mapped.screen.hyperlinks,
        sheetMeta.tables,
        sheetMeta.pivotTables,
        pinnedPanes(state, sheetId, sheetMeta),
        false,
        state.editJournal,
        pinned,
        state.recalc.overlay.get(sheetId),
        undefined,
        sheetRowColStyleKeys(state, sheetId),
        inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheetMeta.columnWidths),
        hiddenRowsInfo(state, sheetId),
      )
      for (const cell of mapped.screen.cells) {
        const key = cellKey(cell.row, cell.column)
        if (!missing.has(key)) continue
        pinned.set(`${cell.row}:${cell.column}`, { v: cell.value ?? null })
      }
    }
  }
  return true
}

export interface MappedRangeRead {
  /// Result arrays translated into screen coordinates.
  readonly screen: Pick<WorkbookRangeResult, 'cells' | 'rows' | 'merges' | 'hyperlinks'>
  readonly raw: WorkbookRangeResult
  readonly indexedThroughScreen: number | null
  /// File-space end row actually requested; the indexing poll compares the
  /// raw cutoff against this.
  readonly fileEndRow: number
}

/// Per-request cell budget for sidecar range reads; row batches are sized to
/// stay under it (just below MAX_RANGE_CELLS in shared/desktop-api.ts).
const SIDECAR_READ_BATCH_CELLS = 90_000

/// A crashed sidecar is replaced with a process that has never heard of the
/// session ids the renderer is holding, so every read from then on fails and
/// the grid can never load data again. Recovery is driven by the main
/// process's explicit crash notification (see onSidecarCrashed), NOT by an
/// error message: sheets-main and the Rust sidecar both reject an unknown
/// session with the identical "Unknown workbook session." text that the Save
/// swap and closeWorkbook produce on purpose, so a message match fires on
/// ordinary saves.
let sidecarCrashNotified = false

/// Called when the main process reports the sidecar process died. Every
/// session id this renderer holds is now unknown to the replacement process,
/// so the next read re-opens the workbook and adopts a live one.
export function noteSidecarCrash(): void {
  sidecarCrashNotified = true
}

/// One recovery at a time: a crash fails every in-flight read at once, and
/// each would otherwise re-open the file separately.
let sessionRecoveryInFlight: Promise<boolean> | null = null
/// Workbooks already given one automatic recovery. A second loss in the same
/// open workbook is a real failure, not the same crash seen twice — re-opening
/// in a loop would leave the user with a pile of dead sessions.
const sessionRecoveryAttempted = new WeakSet<object>()

/// Re-opens the workbook to get a live sidecar session and adopts its id, so
/// reads resume instead of failing forever against a process that has never
/// seen our session. Unsaved edits are untouched: they live in the edit
/// journal, which is keyed by sheet rather than by session. Only the streaming
/// memos are dropped — the new session streams the file from scratch, and
/// leaving them would claim the windows are already loaded and keep the grid
/// blank.
export async function recoverSidecarSession(state: LazyWorkbookState): Promise<boolean> {
  // The signal is consumed by the read that acts on it, so a crash noticed
  // while no read is in flight still recovers on the next one.
  sidecarCrashNotified = false
  if (sessionRecoveryInFlight) return sessionRecoveryInFlight
  if (sessionRecoveryAttempted.has(state)) return false
  sessionRecoveryInFlight = (async () => {
    const path = state.file.path
    // Nothing on disk to re-open (a new or imported workbook): leave the
    // status message, only a manual open can recover these.
    if (!path) return false
    // The normal open path, not the merge-source one: a crash re-open is
    // re-opening the workbook itself, so it must adopt the file as a normal
    // session (with the usual csv/xls import handling) rather than opening a
    // second merge input that nothing would ever close.
    const reopened = await window.desktopApi.reopenWorkbook(path)
    if (!reopened) return false
    // Only a recovery that produced a session counts: a cancelled prompt or a
    // transient open failure leaves the next crash signal free to retry.
    sessionRecoveryAttempted.add(state)
    state.file = { ...state.file, sessionId: reopened.sessionId }
    if (state.closure.status === 'pending') state.closure.status = 'idle'
    for (const [sheetId, status] of state.closure.bySheet ?? []) {
      if (status !== 'active') state.closure.bySheet?.delete(sheetId)
    }
    for (const timer of state.retryTimers.values()) clearTimeout(timer)
    state.retryTimers.clear()
    state.loadedRanges.clear()
    state.loadingKeys.clear()
    state.frozenStripKeys.clear()
    state.frozenRowStripKeys.clear()
    return true
  })()
  try {
    return await sessionRecoveryInFlight
  } catch {
    // A failed re-open is reported by the read that triggered it; do not let
    // the attempt block later ones.
    return false
  } finally {
    sessionRecoveryInFlight = null
  }
}

/// Reads a screen-space range, translating through the sheet's journaled
/// structural operations. Returns null when the range is entirely
/// journal-owned (inserted this session — nothing streams into it). A
/// request spanning deleted file rows — or simply a large one, like the
/// buffered viewport at far zoom-out — can exceed the sidecar's per-read
/// cell budget, so reads are split into row batches.
export async function readSheetRangeMapped(
  state: LazyWorkbookState,
  sheetId: string,
  screenRange: IRange,
  sheet: WorkbookFile['sheets'][number],
  mode?: WorkbookRangeRequest['mode'],
  foreground = false,
): Promise<MappedRangeRead | null> {
  try {
    return await readSheetRangeMappedOnce(state, sheetId, screenRange, sheet, mode, foreground)
  } catch (error: unknown) {
    // Every range read in the app funnels through here, so this is the one
    // place a crashed sidecar can be noticed. The gate is the main process's
    // crash notification, NOT the rejection's text: a read that raced the Save
    // swap or a closeWorkbook is rejected with the very same "Unknown workbook
    // session." and is NOT a crash, so it must surface as an ordinary error
    // instead of re-opening the file and orphaning a session.
    if (!sidecarCrashNotified || !(await recoverSidecarSession(state))) throw error
    return await readSheetRangeMappedOnce(state, sheetId, screenRange, sheet, mode, foreground)
  }
}

async function readSheetRangeMappedOnce(
  state: LazyWorkbookState,
  sheetId: string,
  screenRange: IRange,
  sheet: WorkbookFile['sheets'][number],
  mode: WorkbookRangeRequest['mode'],
  foreground: boolean,
): Promise<MappedRangeRead | null> {
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  const fileSheetId = lazyFileSheetId(state, sheetId)
  if (ops.length === 0) {
    const width = screenRange.endColumn - screenRange.startColumn + 1
    const batchRows = Math.max(1, Math.floor(SIDECAR_READ_BATCH_CELLS / width))
    const cells: WorkbookRangeResult['cells'] = []
    const rows: WorkbookRangeResult['rows'] = []
    const merges: WorkbookRangeResult['merges'] = []
    const hyperlinks: WorkbookRangeResult['hyperlinks'] = []
    let raw: WorkbookRangeResult | null = null
    for (
      let startRow = screenRange.startRow;
      startRow <= screenRange.endRow;
      startRow += batchRows
    ) {
      const endRow = Math.min(startRow + batchRows - 1, screenRange.endRow)
      const batch = await window.desktopApi.readWorkbookRange({
        sessionId: state.file.sessionId,
        sheetId: fileSheetId,
        ...(mode ? { mode } : {}),
        ...(foreground && startRow === screenRange.startRow ? { foreground: true } : {}),
        range: { ...screenRange, startRow, endRow },
      })
      cells.push(...batch.cells)
      rows.push(...batch.rows)
      merges.push(...batch.merges)
      hyperlinks.push(...batch.hyperlinks)
      raw = batch
      // Later batches cannot have data before indexing reaches them; the
      // regular retry poll picks the rest up.
      if (batch.indexedThroughRow === null || batch.indexedThroughRow < endRow) break
    }
    if (!raw) {
      // Degenerate empty range (endRow < startRow): let the sidecar answer,
      // preserving the pre-batching behavior for out-of-contract input.
      raw = await window.desktopApi.readWorkbookRange({
        sessionId: state.file.sessionId,
        sheetId: fileSheetId,
        ...(mode ? { mode } : {}),
        ...(foreground ? { foreground: true } : {}),
        range: screenRange,
      })
    }
    return {
      screen: { ...raw, cells, rows, merges, hyperlinks },
      raw,
      indexedThroughScreen: raw.indexedThroughRow,
      fileEndRow: screenRange.endRow,
    }
  }
  const mappedRange = screenRangeToFileRange(ops, screenRange)
  if (
    !mappedRange ||
    mappedRange.startRow >= sheet.rowCount ||
    mappedRange.startColumn >= sheet.columnCount
  ) {
    return null
  }
  const fileRange: IRange = {
    startRow: mappedRange.startRow,
    endRow: Math.min(mappedRange.endRow, sheet.rowCount - 1),
    startColumn: mappedRange.startColumn,
    endColumn: Math.min(mappedRange.endColumn, sheet.columnCount - 1),
  }
  const width = fileRange.endColumn - fileRange.startColumn + 1
  const batchRows = Math.max(1, Math.floor(SIDECAR_READ_BATCH_CELLS / width))
  const cells: WorkbookRangeResult['cells'] = []
  const rows: WorkbookRangeResult['rows'] = []
  const merges: WorkbookRangeResult['merges'] = []
  const hyperlinks: WorkbookRangeResult['hyperlinks'] = []
  let raw: WorkbookRangeResult | null = null
  for (let startRow = fileRange.startRow; startRow <= fileRange.endRow; startRow += batchRows) {
    const endRow = Math.min(startRow + batchRows - 1, fileRange.endRow)
    const batch = await window.desktopApi.readWorkbookRange({
      sessionId: state.file.sessionId,
      sheetId: fileSheetId,
      ...(mode ? { mode } : {}),
      ...(foreground && startRow === fileRange.startRow ? { foreground: true } : {}),
      range: { ...fileRange, startRow, endRow },
    })
    cells.push(...batch.cells)
    rows.push(...batch.rows)
    merges.push(...batch.merges)
    hyperlinks.push(...batch.hyperlinks)
    raw = batch
    // Later batches cannot have data before indexing reaches them; the
    // regular retry poll picks the rest up.
    if (batch.indexedThroughRow === null || batch.indexedThroughRow < endRow) break
  }
  if (!raw) return null
  return {
    screen: mapRangeResultToScreen(ops, { ...raw, cells, rows, merges, hyperlinks }),
    raw,
    indexedThroughScreen: indexedThroughScreenRow(ops, raw.indexedThroughRow),
    fileEndRow: fileRange.endRow,
  }
}

/// Reads a single-row/column vector for chart data-range edits. In lazy mode
/// the range may lie outside the loaded window, so values come from the file
/// (screen-mapped, journal edits overlaid) instead of the Univer model.
interface VisualUndoStep {
  undo(): void
  redo(): void
}

// The command id lives in undo-carry.ts: cross-save carrying must truncate
// at these steps (their params are registry tokens resolving to closures
// over the pre-save session state).
const visualUndoRegistry = new Map<number, VisualUndoStep>()
let visualUndoSequence = 0
const visualUndoRuntimes = new WeakSet<object>()

/// How many visual-edit steps stay resolvable, evicted least-recently-used
/// first. A token only matters while its undo entry is still on the stack, and
/// a user can only step back a bounded number of times — Excel's own undo depth
/// is 100 — so a token deeper than that can never be run again. Past the bound
/// the evicted step's ⌘Z goes inert (the command handler returns false); it does
/// not corrupt the stack or the redo side. Without a bound the registry grew for
/// the life of the renderer process, retaining every chart/shape edit's closure
/// pair for the whole session.
export const VISUAL_UNDO_REGISTRY_CAP = 100

/// Registers a step and returns the token its mutation pair carries. Evicts
/// least-recently-used entries past VISUAL_UNDO_REGISTRY_CAP; `Map` iterates in
/// insertion order, so the first key is the coldest entry. Callers re-insert on
/// use (see the command handler) to keep an actively-stepped-through step warm.
function registerVisualUndoStep(step: VisualUndoStep): number {
  const token = ++visualUndoSequence
  visualUndoRegistry.set(token, step)
  while (visualUndoRegistry.size > VISUAL_UNDO_REGISTRY_CAP) {
    const coldest = visualUndoRegistry.keys().next()
    if (coldest.done) break
    visualUndoRegistry.delete(coldest.value)
  }
  return token
}

/// Appends a registry step to the undo entry a Univer command just pushed, so
/// ONE ⌘Z reverts the whole user action (cells + shadow journal op) instead of
/// needing a second, visually-inert undo press — and no extra undo-carry
/// truncation point is created. Falls back to a
/// standalone entry when the stack is empty.
/// The current top undo element (opaque identity token): callers snapshot it
/// BEFORE running a Univer command, so attachVisualUndoToLastStep can tell a
/// freshly pushed entry from a stale one (a no-op command pushes nothing, and
/// attaching to whatever was already on top would bind the step to an
/// unrelated edit).
export function topUndoElement(runtime: UniverRuntime): unknown {
  try {
    const injector = (
      runtime.univer as unknown as {
        __getInjector(): { get<T>(token: unknown): T }
      }
    ).__getInjector()
    return injector.get<{ pitchTopUndoElement(): unknown }>(IUndoRedoService).pitchTopUndoElement()
  } catch {
    return null
  }
}

export function attachVisualUndoToLastStep(
  runtime: UniverRuntime,
  step: VisualUndoStep,
  /// topUndoElement() snapshot taken before the command this step shadows;
  /// when the top is unchanged the step gets its own standalone entry instead
  notThisElement?: unknown,
): void {
  const unitId = runtime.univerAPI.getActiveWorkbook()?.getId()
  if (!unitId) return
  const injector = (
    runtime.univer as unknown as {
      __getInjector(): { get<T>(token: unknown): T }
    }
  ).__getInjector()
  ensureVisualUndoCommand(injector, runtime)
  const token = registerVisualUndoStep(step)
  const mutation = (direction: 'undo' | 'redo') => ({
    id: VISUAL_UNDO_COMMAND_ID,
    params: { token, direction },
  })
  const service = injector.get<{
    pitchTopUndoElement(): {
      unitID: string
      undoMutations: { id: string; params: unknown }[]
      redoMutations: { id: string; params: unknown }[]
    } | null
    pushUndoRedo(item: {
      unitID: string
      undoMutations: { id: string; params: unknown }[]
      redoMutations: { id: string; params: unknown }[]
    }): void
  }>(IUndoRedoService)
  const top = service.pitchTopUndoElement()
  if (top && top.unitID === unitId && top !== notThisElement) {
    top.undoMutations.push(mutation('undo'))
    top.redoMutations.push(mutation('redo'))
    return
  }
  service.pushUndoRedo({
    unitID: unitId,
    undoMutations: [mutation('undo')],
    redoMutations: [mutation('redo')],
  })
}

/// Interactive visual ops (chart edits, moves, deletes, inserts) enter
/// Univer's own undo stack as a custom mutation pair, so ⌘Z interleaves
/// them correctly with cell edits.
function ensureVisualUndoCommand(
  injector: { get<T>(token: unknown): T },
  runtime: UniverRuntime,
): void {
  if (visualUndoRuntimes.has(runtime)) return
  visualUndoRuntimes.add(runtime)
  injector
    .get<{
      registerCommand(command: {
        id: string
        type: unknown
        handler: (
          accessor: unknown,
          params?: { token: number; direction: 'undo' | 'redo' },
        ) => boolean
      }): unknown
    }>(ICommandService)
    .registerCommand({
      id: VISUAL_UNDO_COMMAND_ID,
      type: CommandType.MUTATION,
      handler: (_accessor, params) => {
        const entry = params ? visualUndoRegistry.get(params.token) : undefined
        if (!entry || !params) return false
        // Refresh recency so a step the user is stepping through is never the
        // one evicted ahead of untouched entries.
        visualUndoRegistry.delete(params.token)
        visualUndoRegistry.set(params.token, entry)
        if (params.direction === 'undo') entry.undo()
        else entry.redo()
        return true
      },
    })
}

export function pushVisualUndo(runtime: UniverRuntime, step: VisualUndoStep): void {
  const unitId = runtime.univerAPI.getActiveWorkbook()?.getId()
  if (!unitId) return
  const injector = (
    runtime.univer as unknown as {
      __getInjector(): { get<T>(token: unknown): T }
    }
  ).__getInjector()
  ensureVisualUndoCommand(injector, runtime)
  const token = registerVisualUndoStep(step)
  injector
    .get<{
      pushUndoRedo(item: {
        unitID: string
        undoMutations: { id: string; params: { token: number; direction: 'undo' | 'redo' } }[]
        redoMutations: { id: string; params: { token: number; direction: 'undo' | 'redo' } }[]
      }): void
    }>(IUndoRedoService)
    .pushUndoRedo({
      unitID: unitId,
      undoMutations: [{ id: VISUAL_UNDO_COMMAND_ID, params: { token, direction: 'undo' } }],
      redoMutations: [{ id: VISUAL_UNDO_COMMAND_ID, params: { token, direction: 'redo' } }],
    })
}

/// Bounding box of a set-range-values `cellValue` payload ({row: {col: …}}).
export function cellValueBounds(cellValue: unknown): CellBounds | null {
  if (typeof cellValue !== 'object' || cellValue === null) return null
  let bounds: CellBounds | null = null
  for (const [rowKey, rowValue] of Object.entries(cellValue)) {
    const row = Number(rowKey)
    if (!Number.isInteger(row) || row < 0) continue
    if (typeof rowValue !== 'object' || rowValue === null) continue
    for (const columnKey of Object.keys(rowValue as Record<string, unknown>)) {
      const column = Number(columnKey)
      if (!Number.isInteger(column) || column < 0) continue
      bounds =
        bounds === null
          ? { startRow: row, endRow: row, startColumn: column, endColumn: column }
          : {
              startRow: Math.min(bounds.startRow, row),
              endRow: Math.max(bounds.endRow, row),
              startColumn: Math.min(bounds.startColumn, column),
              endColumn: Math.max(bounds.endColumn, column),
            }
    }
  }
  return bounds
}

/// Demo counterpart of readChartRangeVector: the demo grid is fully loaded
/// in Univer, so the range reads straight off the worksheet.
export async function readDemoChartRangeVector(
  runtime: UniverRuntime,
  adapter: InMemoryWorkbookAdapter,
  visualId: string,
  rangeText: string,
): Promise<ChartVectorRead> {
  const visual = adapter.findVisual(visualId)
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const split = splitSheetRef(rangeText)
  const target = split
    ? workbook
        ?.getSheets()
        .find(
          (candidate) => candidate.getSheetName().toLowerCase() === split.sheetName.toLowerCase(),
        )
    : visual
      ? workbook?.getSheetBySheetId(visual.sheetId)
      : null
  if (!target) throw new Error('Unknown sheet for the chart data.')
  const range = (split?.range ?? rangeText).toUpperCase().replace(/\$/g, '')
  const bounds = parseRange(range)
  if (bounds.startRow !== bounds.endRow && bounds.startColumn !== bounds.endColumn) {
    throw new Error(t('appRangeMustBeVector', { range }))
  }
  if (rangeCellCount(bounds) > 1000)
    throw new Error(t('appRangeTooManyCells', { range, max: 1000 }))
  const vector = (
    target.getRange(range).getRawValues() as (string | number | boolean | null | undefined)[][]
  ).flat()
  return { vector, ref: absRangeRef(target.getSheetName(), range) }
}

/// File visuals with their pending edits applied: deleted ones disappear,
/// moved ones render at their journaled anchor, arranged ones carry their
/// new rotation/flip/alt text, and z-order follows the journaled zIndex
/// within each drawing part (document order is z-order).
export function projectVisualEdits(
  visuals: readonly WorkbookVisualObject[],
  visualEdits: ReadonlyMap<string, VisualEditEntry>,
): WorkbookVisualObject[] {
  const projected = visuals
    .filter((visual) => !visualEdits.get(visual.id)?.remove)
    .map((visual) => {
      const edit = visualEdits.get(visual.id)
      if (!edit) return visual
      return {
        ...visual,
        ...(edit.anchor ? { anchor: edit.anchor } : {}),
        // A solid repaint replaces a style gradient or picture fill.
        ...(edit.fillColor
          ? { fillColor: edit.fillColor, fillGradient: undefined, fillMediaPath: undefined }
          : {}),
        ...(edit.lineColor ? { lineColor: edit.lineColor } : {}),
        // A resized rotated shape carries its new true frame; the
        // install's AABB re-anchoring must not rebuild the old one.
        ...(edit.frameSize
          ? { frameWidth: edit.frameSize.width, frameHeight: edit.frameSize.height }
          : {}),
        ...(edit.rotation === undefined ? {} : { rotation: edit.rotation || undefined }),
        ...(edit.flipH === undefined ? {} : { flipH: edit.flipH }),
        ...(edit.flipV === undefined ? {} : { flipV: edit.flipV }),
        ...(edit.altText === undefined ? {} : { altText: edit.altText }),
        ...(edit.editAs === undefined ? {} : { editAs: edit.editAs }),
        ...(edit.hyperlink === undefined ? {} : { hyperlink: edit.hyperlink }),
      }
    })
  // Same rule as the gateway: visuals carrying a zIndex permute among their
  // own slots within a drawing part; everything else stays where it is.
  const key = (visual: WorkbookVisualObject): number | undefined =>
    visualEdits.get(visual.id)?.zIndex
  const byPart = new Map<string, number[]>()
  projected.forEach((visual, at) => {
    if (key(visual) === undefined) return
    const part = visual.drawingPath ?? visual.sheetId
    byPart.set(part, [...(byPart.get(part) ?? []), at])
  })
  if (byPart.size === 0) return projected
  const result = [...projected]
  for (const slots of byPart.values()) {
    const sorted = slots
      .map((at) => projected[at]!)
      .sort(
        (left, right) =>
          key(left)! - key(right)! || (left.drawingIndex ?? 0) - (right.drawingIndex ?? 0),
      )
    slots.forEach((at, index) => {
      result[at] = sorted[index]!
    })
  }
  return result
}

/// Journal snapshot/restore for one visual, backing the undo closures.
interface VisualJournalSnapshot {
  readonly add: WorkbookVisualObject | undefined
  readonly edit: VisualEditEntry | undefined
  readonly chartEdit: Omit<WorkbookChartEdit, 'chartPath'> | undefined
}

export function captureVisualJournal(
  state: LazyWorkbookState,
  visualId: string,
  chartPath: string | undefined,
): VisualJournalSnapshot {
  return {
    add: state.editJournal.visualAdds.find((candidate) => candidate.id === visualId),
    edit: state.editJournal.visualEdits.get(visualId),
    chartEdit: chartPath === undefined ? undefined : state.editJournal.chartEdits.get(chartPath),
  }
}

export function restoreVisualJournal(
  state: LazyWorkbookState,
  visualId: string,
  chartPath: string | undefined,
  snapshot: VisualJournalSnapshot,
): void {
  const adds = state.editJournal.visualAdds
  const index = adds.findIndex((candidate) => candidate.id === visualId)
  if (snapshot.add === undefined) {
    if (index >= 0) adds.splice(index, 1)
  } else if (index >= 0) {
    adds[index] = snapshot.add
  } else {
    adds.push(snapshot.add)
  }
  if (snapshot.edit === undefined) state.editJournal.visualEdits.delete(visualId)
  else state.editJournal.visualEdits.set(visualId, snapshot.edit)
  if (chartPath !== undefined) {
    if (snapshot.chartEdit === undefined) state.editJournal.chartEdits.delete(chartPath)
    else state.editJournal.chartEdits.set(chartPath, snapshot.chartEdit)
  }
}

/// Values for a chart data range, robust to streaming: journal edits win,
/// then sidecar-mapped screen values; the Univer grid only when the workbook
/// is fully loaded (streamed-out cells read as empty there).
export async function readChartGridValues(
  state: LazyWorkbookState,
  runtime: UniverRuntime,
  sheetId: string,
  rangeText: string,
): Promise<ChartGridValue[][]> {
  return (await readChartGrid(state, runtime, sheetId, rangeText)).values
}

/// Also reports formula cells with no value to read, so the chart sync can
/// keep the series cache rather than bake them as 0.
export async function readChartGrid(
  state: LazyWorkbookState,
  runtime: UniverRuntime,
  sheetId: string,
  rangeText: string,
): Promise<StreamedChartGrid> {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const target = workbook?.getSheetBySheetId(sheetId)
  if (!target) throw new Error(`Unknown sheet: ${sheetId}`)
  const range = rangeText.toUpperCase().replace(/\$/g, '')
  const bounds = parseRange(range)
  if (rangeCellCount(bounds) > 2000)
    throw new Error(t('appRangeTooManyCells', { range, max: 2000 }))
  if (state.formulaMode) {
    // Raw model values: getValues() reads the view model, where numfmt and
    // formula-view interceptors have replaced numbers with display strings
    // ("12.5%", "=B5*C5"), which chartDataFromValues rejects.
    const fRange = target.getRange(range)
    return {
      values: fRange.getRawValues() as ChartGridValue[][],
      pendingFormula: hasPendingFormulaCells(fRange.getCellDatas().flat()),
    }
  }
  let screenCells: StreamedCellLike[] = []
  const sheetMeta = state.file.sheets.find((candidate) => candidate.id === sheetId)
  if (sheetMeta) {
    const mapped = await readSheetRangeMapped(state, sheetId, { ...bounds }, sheetMeta)
    if (
      mapped &&
      !mapped.raw.indexingComplete &&
      (mapped.indexedThroughScreen === null || mapped.indexedThroughScreen < bounds.endRow)
    ) {
      throw new Error(t('appSheetStillIndexing'))
    }
    screenCells = mapped?.screen.cells ?? []
  }
  return buildStreamedChartGrid(
    bounds,
    screenCells,
    journalEntriesInRange(state.editJournal, sheetId, bounds),
    (row, column) => bulkConstantFillValueAt(state.editJournal, sheetId, row, column),
  )
}

export async function readChartRangeVector(
  state: LazyWorkbookState,
  runtime: UniverRuntime,
  chartPath: string,
  rangeText: string,
): Promise<ChartVectorRead> {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  // Chart `c:f` refs carry a sheet qualifier ("Data!$B$2:$B$5"); honor it,
  // falling back to the chart's own sheet for bare ranges.
  const split = splitSheetRef(rangeText)
  let sheetId: string | undefined
  if (split) {
    sheetId = state.file.sheets.find(
      (candidate) => candidate.name.toLowerCase() === split.sheetName.toLowerCase(),
    )?.id
  } else {
    sheetId = [...state.file.visuals, ...state.editJournal.visualAdds].find(
      (candidate) => candidate.chartPath === chartPath || candidate.id === chartPath,
    )?.sheetId
  }
  const target = sheetId === undefined ? null : workbook?.getSheetBySheetId(sheetId)
  if (sheetId === undefined || !target) throw new Error('Unknown sheet for the chart data.')
  const range = (split?.range ?? rangeText).toUpperCase().replace(/\$/g, '')
  const bounds = parseRange(range)
  if (bounds.startRow !== bounds.endRow && bounds.startColumn !== bounds.endColumn) {
    throw new Error(t('appRangeMustBeVector', { range }))
  }
  if (rangeCellCount(bounds) > 1000)
    throw new Error(t('appRangeTooManyCells', { range, max: 1000 }))
  const ref = absRangeRef(target.getSheetName(), range)
  if (state.formulaMode) {
    // Raw values: the view model may hold interceptor display strings.
    const fRange = target.getRange(range)
    const vector = (
      fRange.getRawValues() as (string | number | boolean | null | undefined)[][]
    ).flat()
    return { vector, ref, pendingFormula: hasPendingFormulaCells(fRange.getCellDatas().flat()) }
  }
  const cells = new Map<string, string | number | boolean | null | undefined>()
  const sheetMeta = state.file.sheets.find((candidate) => candidate.id === sheetId)
  if (sheetMeta) {
    const mapped = await readSheetRangeMapped(state, sheetId, { ...bounds }, sheetMeta)
    if (
      mapped &&
      !mapped.raw.indexingComplete &&
      (mapped.indexedThroughScreen === null || mapped.indexedThroughScreen < bounds.endRow)
    ) {
      throw new Error(t('appSheetStillIndexing'))
    }
    for (const cell of mapped?.screen.cells ?? []) {
      cells.set(`${cell.row}:${cell.column}`, cell.value)
    }
  }
  for (const entry of journalEntriesInRange(state.editJournal, sheetId, bounds)) {
    if (entry.hasValue) cells.set(`${entry.row}:${entry.column}`, entry.value)
  }
  for (let row = bounds.startRow; row <= bounds.endRow; row += 1) {
    for (let column = bounds.startColumn; column <= bounds.endColumn; column += 1) {
      const fill = bulkConstantFillValueAt(state.editJournal, sheetId, row, column)
      if (fill.found) cells.set(`${row}:${column}`, fill.value)
    }
  }
  const vector: (string | number | boolean | null | undefined)[] = []
  for (let row = bounds.startRow; row <= bounds.endRow; row += 1) {
    for (let column = bounds.startColumn; column <= bounds.endColumn; column += 1) {
      vector.push(cells.get(`${row}:${column}`))
    }
  }
  return { vector, ref }
}

const RECALC_DEBOUNCE_MS = 600
/// a busy rejection re-queues after the in-flight import has had a chance
/// to move on; rejections are cheap, so a modest cadence is fine
const RECALC_BUSY_RETRY_MS = 5000
const RECALC_READ_BUDGET = 20_000
const RECALC_MAX_EDITS = 10_000
/// transient sidecar hiccups retry on the next edit; repeated rejection of
/// this workbook disables the fallback for the session
export const RECALC_MAX_FAILURES = 3
/// The fallback cold-imports the whole file into IronCalc at ~460 bytes per
/// grid cell of transient RSS (a 31MB / 8.7M-cell pure-data upload burned
/// ~4GB for minutes at open) — and the formula-count gate never fires on
/// such files. Cap by grid cell count (the dominant cost) and by compressed
/// size (catches string-heavy files with small grids): past either, cached
/// values stand while the file is over budget, as with a truncated
/// formula index. 2M cells ≈ 1GB import.
export const RECALC_MAX_FILE_BYTES = 64 * 1024 * 1024
export const RECALC_MAX_GRID_CELLS = 2_000_000

export function recalcOverBudgetAtOpen(
  fileBytes: number | undefined,
  gridCellCount: number,
): boolean {
  return (fileBytes ?? 0) > RECALC_MAX_FILE_BYTES || gridCellCount > RECALC_MAX_GRID_CELLS
}

/// IronCalc fallback: when closure mode gave up on a streamed workbook, the
/// pending edits still recalculate — in the sidecar, against the on-disk
/// file — and the formula cells' engine values overlay the viewport.
export function queueFormulaRecalc(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  setMessage: (message: string) => void,
): void {
  const state = lazyWorkbookRef.current
  if (!state || state.formulaMode) return
  const activeId = state.closure.bySheet
    ? runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    : undefined
  if (formulaClosureStatus(state, activeId) !== 'unavailable') return
  // minimal states (tests, partial teardown) may carry no recalc slot
  if (!state.recalc || state.recalc.failures >= RECALC_MAX_FAILURES) return
  if (state.recalc.engineOverBudget || state.recalc.formulaIndexRetired) return
  // The engine loads the file from disk; session structural edits would
  // desync every coordinate — fail soft to cached values.
  if ([...state.editJournal.structuralOps.values()].some((ops) => ops.length > 0)) return
  if (state.recalc.timer) clearTimeout(state.recalc.timer)
  state.recalc.timer = setTimeout(() => {
    state.recalc.timer = null
    if (lazyWorkbookRef.current !== state) return
    void runFormulaRecalc(runtime, lazyWorkbookRef, state, setMessage)
  }, RECALC_DEBOUNCE_MS)
}

/// A truncated formula index (>100k formulas on one sheet) normally retires
/// the engine for the session: the cold import of that file class grinds for
/// minutes, and the cached values already on screen are Excel's own results.
/// A file whose formula cells carry no cached value at all (a generator that
/// never calculated; Excel recomputes on open via fullCalcOnLoad) shows
/// nothing instead, so there the recalc stays the only source of values.
export function truncatedIndexRetiresEngine(state: {
  readonly cachedFormulaValues: ReadonlyMap<string, ReadonlyMap<string, unknown>>
}): boolean {
  for (const cached of state.cachedFormulaValues.values()) if (cached.size > 0) return true
  return false
}

/// Formula-cell keys for one sheet, fetched once. A truncated list (>100k
/// formulas) caches as empty — unknown coverage would recalc the wrong set;
/// an incomplete index returns null so the next edit retries.
async function recalcFormulaCellKeys(
  state: LazyWorkbookState,
  sheetId: string,
): Promise<ReadonlySet<number> | null> {
  const cached = state.recalc.formulaCells.get(sheetId)
  if (cached) return cached
  const result = await window.desktopApi.readWorkbookFormulas({
    sessionId: state.file.sessionId,
    sheetId,
  })
  if (result.truncated) {
    state.recalc.formulaCells.set(sheetId, new Set())
    recordCachedFormulaValues(state, sheetId, result.cells)
    if (truncatedIndexRetiresEngine(state)) state.recalc.formulaIndexRetired = true
    return null
  }
  if (!result.indexingComplete) return null
  storeFormulaText(state, sheetId, result.cells)
  const shared = storeSharedFormulaGroups(state, sheetId, result.sharedGroups)
  // The masters' file-cached results, for the overlay verdict and the
  // display fallback; followers' values are recorded as their chunks load.
  recordCachedFormulaValues(state, sheetId, result.cells)
  const keys = new Set<number>()
  for (const cell of result.cells) keys.add(cellKey(cell.row, cell.column))
  shared.forEachFollower((row, column) => keys.add(cellKey(row, column)))
  state.recalc.formulaCells.set(sheetId, keys)
  return keys
}

function storeSharedFormulaGroups(
  state: LazyWorkbookState,
  sheetId: string,
  groups: WorkbookFormulaCellsResult['sharedGroups'],
): SharedFormulaLookup {
  const lookup = new SharedFormulaLookup(groups)
  state.sharedFormulaGroups.set(sheetId, lookup)
  return lookup
}

/// Keep the formula text around for the formula bar — the closure may
/// still give up, and the recalc overlay only carries values.
function storeFormulaText(
  state: LazyWorkbookState,
  sheetId: string,
  cells: readonly { row: number; column: number; formula?: string | undefined }[],
): void {
  let bySheet = state.formulaText.get(sheetId)
  if (!bySheet) {
    bySheet = new Map()
    state.formulaText.set(sheetId, bySheet)
  }
  // Viewport harvesting on a million-formula sheet would grow without bound;
  // dropping the store only costs formula-bar text for long-unseen cells.
  if (bySheet.size > 200_000) {
    bySheet.clear()
    state.formulaTextTruncated.add(sheetId)
  }
  for (const cell of cells) {
    if (cell.formula) bySheet.set(`${cell.row}:${cell.column}`, cell.formula)
  }
}

async function runFormulaRecalc(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  state: LazyWorkbookState,
  setMessage: (message: string) => void,
): Promise<void> {
  const current = () =>
    lazyWorkbookRef.current === state &&
    !state.formulaMode &&
    !state.recalc.engineOverBudget &&
    !state.recalc.formulaIndexRetired
  if (!current()) return
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  if (!workbook || !worksheet) return
  const sheetId = worksheet.getSheetId()
  if (formulaClosureStatus(state, sheetId) !== 'unavailable') return
  if (state.editJournal.sheets.added.has(sheetId)) return
  const edits: { sheetId: string; row: number; column: number; input: string }[] = []
  for (const [editSheetId, entries] of state.editJournal.cells) {
    if (isSheetRemoved(state.editJournal, editSheetId)) continue
    // A sheet added this session has no file part; formulas may reference
    // it, so the file-backed engine cannot represent this workbook.
    if (state.editJournal.sheets.added.has(editSheetId)) return
    for (const entry of entries.values()) {
      if (!entry.hasValue && !entry.formula) continue
      if (edits.length >= RECALC_MAX_EDITS) return
      edits.push({
        sheetId: editSheetId,
        row: entry.row,
        column: entry.column,
        input: toRecalcUserInput(entry),
      })
    }
  }
  const generation = ++state.recalc.generation
  state.recalc.running = true
  state.recalc.lastRunAt = Date.now()
  try {
    const keys = await recalcFormulaCellKeys(state, sheetId)
    if (!current() || formulaClosureStatus(state, sheetId) !== 'unavailable') return
    if (!keys || keys.size === 0) {
      // nothing to recalculate on this sheet: mark it followed so the
      // finished-run chain below doesn't loop on it forever
      if (keys) state.recalc.follow.set(sheetId, { anchorRow: 0, complete: true })
      return
    }
    const viewportStartRow = state.loadedRanges.get(sheetId)?.startRow ?? 0
    const reads = recalcReadRanges(keys, viewportStartRow, RECALC_READ_BUDGET)
    if (reads.length === 0) {
      state.recalc.follow.set(sheetId, { anchorRow: viewportStartRow, complete: true })
      return
    }
    const windowComplete = reads.length === closureFetchRanges(keys).length
    const result = await window.desktopApi.recalcWorkbook({
      sessionId: state.file.sessionId,
      edits,
      reads: reads.map((range) => ({ sheetId, range })),
    })
    // A newer run superseded this one while the sidecar was evaluating.
    if (
      !current() ||
      state.recalc.generation !== generation ||
      formulaClosureStatus(state, sheetId) !== 'unavailable'
    )
      return
    const overlay = new Map<string, PinnedClosureCell>()
    let unsupported = 0
    const journalCells = state.editJournal.cells.get(sheetId)
    const formulaTextBySheet = state.formulaText.get(sheetId)
    const sharedBySheet = state.sharedFormulaGroups.get(sheetId)
    const cachedBySheet = state.cachedFormulaValues.get(sheetId)
    const candidates: { key: string; cell: PinnedClosureCell; cached: CachedFormulaValue }[] = []
    for (const cell of result.cells) {
      if (cell.sheetId !== sheetId || !cell.isFormula) continue
      // The user's own journaled edits stay authoritative on screen.
      if (journalCells?.has(`${cell.row}:${cell.column}`)) continue
      const key = `${cell.row}:${cell.column}`
      const formulaText =
        formulaTextBySheet?.get(key) ?? sharedBySheet?.textAt(cell.row, cell.column)
      const cached = cachedBySheet?.get(key)
      if (recalcResultKeepsCache(cell.formatted, formulaText, cached, edits.length > 0)) {
        unsupported += 1
        continue
      }
      candidates.push({
        key,
        cell: {
          v: cell.number ?? cell.formatted,
          ...(cell.isError ? { isError: true } : {}),
        },
        cached,
      })
    }
    // A run that had to keep any cache evaluated an incomplete model: an
    // unsupported precedent is #NAME? inside the engine, and a dependent
    // that wraps it (IFERROR(x,0)) comes back as a clean wrong value no
    // per-cell check can flag. Before any session edit the file's cached
    // results are Excel's own, so a differing value over a usable cache is
    // noise from the gap, not news — the cache stays.
    const incompleteRun = unsupported > 0
    for (const candidate of candidates) {
      if (
        incompleteRun &&
        edits.length === 0 &&
        overlayBetraysCache(candidate.cell.v, candidate.cached)
      ) {
        unsupported += 1
        continue
      }
      overlay.set(candidate.key, candidate.cell)
    }
    if (incompleteRun) state.recalc.incompleteRuns.add(sheetId)
    else state.recalc.incompleteRuns.delete(sheetId)
    state.recalc.overlay.set(sheetId, overlay)
    state.recalc.follow.set(sheetId, { anchorRow: viewportStartRow, complete: windowComplete })
    const loaded = state.loadedRanges.get(sheetId)
    if (loaded && overlay.size > 0) {
      journalSuppression.active = true
      loadAutoHeightSuppression.active = true
      try {
        applyPinnedOverlay(worksheet, overlay, undefined, loaded)
      } finally {
        journalSuppression.active = false
        loadAutoHeightSuppression.active = false
      }
    }
    state.recalc.failures = 0
    if (isActiveSheet(runtime, sheetId)) {
      setMessage(
        unsupported > 0
          ? t('appRecalcPartial', { count: unsupported })
          : t('appRecalcDone', { count: overlay.size }),
      )
    }
  } catch (error: unknown) {
    // Fail soft: cached values stay on screen and the save still asks Excel
    // to recalculate on open. Repeated failures disable the fallback — but
    // only the current run may count (mirrors the success path's guard):
    // a superseded run failing after a newer success must not stack stale
    // failures toward the kill switch. "Busy" is not a failure — another
    // recalculation holds the worker and this one simply retries later.
    if (!current() || state.recalc.generation !== generation) return
    const busy = error instanceof Error && error.message.includes('busy with another recalculation')
    if (!busy) state.recalc.failures += 1
    // The in-flight import that rejected this run may itself be superseded
    // (its success is discarded under the generation guard), so a busy pass
    // must re-queue or the workbook keeps cached values after the edit.
    if (busy) {
      setTimeout(() => {
        if (lazyWorkbookRef.current !== state) return
        queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
      }, RECALC_BUSY_RETRY_MS)
    }
  } finally {
    if (state.recalc.generation === generation) {
      state.recalc.running = false
      // A sheet switched to while this run was in flight got its first-follow
      // queue attempt swallowed by the running/cooldown guards, and nothing
      // rechecks a fully loaded viewport — chain one run for it. STRICTLY a
      // different sheet: chaining on the run's own sheet would turn failures
      // and incomplete indexes into an immediate retry loop that burns the
      // RECALC_MAX_FAILURES budget before any edit.
      try {
        const activeId = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
        if (
          activeId &&
          activeId !== sheetId &&
          lazyWorkbookRef.current === state &&
          formulaClosureStatus(state, activeId) === 'unavailable' &&
          state.recalc.failures < RECALC_MAX_FAILURES &&
          !state.recalc.follow.has(activeId)
        ) {
          queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
        }
      } catch {
        /* workbook mid-teardown */
      }
    }
  }
}

/// After horizontal scrolling the viewport range no longer covers frozen
/// columns (or a split's left pane); fetch that strip separately (patched
/// without eviction).
async function loadFrozenColumnStrip(
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  sheet: WorkbookFile['sheets'][number],
  viewportRange: IRange,
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state) return
  const sheetId = worksheet.getSheetId()
  const panes = pinnedPanes(state, sheetId, sheet)
  const band = pinnedColumnBand(panes)
  if (!band || band[1] - band[0] + 1 > pinnedStripLimit(panes)) return
  if (windowLoadsBand(band, viewportRange.startColumn, viewportRange.endColumn)) return
  const stripRange: IRange = {
    startRow: viewportRange.startRow,
    endRow: viewportRange.endRow,
    startColumn: band[0],
    endColumn: band[1],
  }
  const stripKey = `${sheetId}:${stripRange.startRow}:${stripRange.endRow}:${band[0]}:${band[1]}`
  if (state.frozenStripKeys.get(sheetId) === stripKey) return
  state.frozenStripKeys.set(sheetId, stripKey)
  try {
    const mapped = await readSheetRangeMapped(state, sheetId, stripRange, sheet)
    if (lazyWorkbookRef.current !== state || !mapped) {
      state.frozenStripKeys.delete(sheetId)
      return
    }
    const availableEndRow =
      mapped.indexedThroughScreen === null
        ? null
        : Math.min(mapped.indexedThroughScreen, stripRange.endRow)
    if (availableEndRow === null || availableEndRow < stripRange.startRow) {
      // Not indexed that far yet: without the rollback this strip would be
      // marked done and the frozen columns would stay blank forever.
      state.frozenStripKeys.delete(sheetId)
      return
    }
    if (state.formulaMode) recordCachedFormulaValues(state, sheetId, mapped.screen.cells)
    const stripPatchRange = { ...stripRange, endRow: availableEndRow }
    recordRowStyleKeys(state, sheetId, mapped.screen.rows)
    recordHiddenFileRows(state, sheetId, mapped.screen.rows, stripPatchRange)
    patchWorksheetRange(
      worksheet,
      undefined,
      stripPatchRange,
      state.formulaMode
        ? degradeCostlyFormulas(state, sheet.name, mapped.screen.cells)
        : mapped.screen.cells,
      state.file.styles,
      mapped.screen.hyperlinks,
      sheet.tables,
      sheet.pivotTables,
      pinnedPanes(state, sheetId, sheet),
      state.formulaMode,
      state.editJournal,
      state.closure.pinned.get(sheetId),
      state.recalc.overlay.get(sheetId),
      undefined,
      sheetRowColStyleKeys(state, sheetId),
      inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheet.columnWidths),
      hiddenRowsInfo(state, sheetId),
    )
    const stripQualifying = wrapAutoFitRows(
      mapped.screen.cells,
      state.file.styles,
      mapped.screen.rows,
      sheet.columnWidths,
      sheet.defaultRowHeightFixed,
      resolveDefaultRowHeightPt(state.file, sheet),
      stripPatchRange,
      mapped.screen.merges,
    )
    measureWrapRowsFromCells(worksheet, stripQualifying, {
      cells: mapped.screen.cells,
      styles: state.file.styles,
      merges: mapped.screen.merges,
      inheritedWrap: inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheet.columnWidths),
      defaultRowHeightPx: defaultRowHeightPx(state, sheetId),
    })
    trackPreIndexMeasuredRows(`file-${state.file.sha256}:${sheetId}`, stripQualifying)
  } catch {
    state.frozenStripKeys.delete(sheetId)
  }
}

/// Vertical twin of loadFrozenColumnStrip: once the viewport scrolls below
/// the frozen rows, their resident cells survive (the window patcher never
/// evicts them) but two gaps stay blank without a separate fetch — columns the
/// viewport brings in that no earlier window installed for those rows, and a
/// freeze set in-session after the top of the sheet was already evicted
/// (a frozen top row that unfroze after scrolling a streamed workbook). A
/// split's top pane is fetched the same way: its rows can
/// sit anywhere, and scrolling the pane brings rows no window loaded. With
/// pinned columns too, the corner both share is fetched alongside, since
/// neither strip's window covers it.
export async function loadFrozenRowStrip(
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  sheet: WorkbookFile['sheets'][number],
  viewportRange: IRange,
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state) return
  const sheetId = worksheet.getSheetId()
  const panes = pinnedPanes(state, sheetId, sheet)
  const band = pinnedRowBand(panes)
  if (!band || band[1] - band[0] + 1 > pinnedStripLimit(panes)) return
  if (windowLoadsBand(band, viewportRange.startRow, viewportRange.endRow)) return
  const columnBands: Band[] = [[viewportRange.startColumn, viewportRange.endColumn]]
  const corner = pinnedColumnBand(panes)
  if (
    panes?.split &&
    corner &&
    corner[1] - corner[0] + 1 <= pinnedStripLimit(panes) &&
    (corner[1] < viewportRange.startColumn || corner[0] > viewportRange.endColumn)
  ) {
    columnBands.push(corner)
  }
  const stripKey = `${sheetId}:${band[0]}:${band[1]}:${columnBands.map((b) => b.join('-')).join(':')}`
  if (state.frozenRowStripKeys.get(sheetId) === stripKey) return
  state.frozenRowStripKeys.set(sheetId, stripKey)
  try {
    for (const [startColumn, endColumn] of columnBands) {
      const stripRange: IRange = { startRow: band[0], endRow: band[1], startColumn, endColumn }
      if (!(await loadPinnedRowBand(lazyWorkbookRef, worksheet, sheet, state, stripRange))) {
        state.frozenRowStripKeys.delete(sheetId)
        return
      }
    }
  } catch {
    state.frozenRowStripKeys.delete(sheetId)
  }
}

/// One read-and-patch of loadFrozenRowStrip; false when it must be retried.
async function loadPinnedRowBand(
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  sheet: WorkbookFile['sheets'][number],
  state: LazyWorkbookState,
  stripRange: IRange,
): Promise<boolean> {
  const sheetId = worksheet.getSheetId()
  const mapped = await readSheetRangeMapped(state, sheetId, stripRange, sheet)
  if (lazyWorkbookRef.current !== state || !mapped) return false
  const availableEndRow =
    mapped.indexedThroughScreen === null
      ? null
      : Math.min(mapped.indexedThroughScreen, stripRange.endRow)
  if (availableEndRow === null || availableEndRow < stripRange.startRow) {
    // Not indexed that far yet: without the rollback this strip would be
    // marked done and the frozen rows would stay blank forever.
    return false
  }
  if (state.formulaMode) recordCachedFormulaValues(state, sheetId, mapped.screen.cells)
  const stripPatchRange = { ...stripRange, endRow: availableEndRow }
  recordRowStyleKeys(state, sheetId, mapped.screen.rows)
  recordHiddenFileRows(state, sheetId, mapped.screen.rows, stripPatchRange)
  patchWorksheetRange(
    worksheet,
    undefined,
    stripPatchRange,
    state.formulaMode
      ? degradeCostlyFormulas(state, sheet.name, mapped.screen.cells)
      : mapped.screen.cells,
    state.file.styles,
    mapped.screen.hyperlinks,
    sheet.tables,
    sheet.pivotTables,
    pinnedPanes(state, sheetId, sheet),
    state.formulaMode,
    state.editJournal,
    state.closure.pinned.get(sheetId),
    state.recalc.overlay.get(sheetId),
    undefined,
    sheetRowColStyleKeys(state, sheetId),
    inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheet.columnWidths),
    hiddenRowsInfo(state, sheetId),
    false,
  )
  const stripQualifying = wrapAutoFitRows(
    mapped.screen.cells,
    state.file.styles,
    mapped.screen.rows,
    sheet.columnWidths,
    sheet.defaultRowHeightFixed,
    resolveDefaultRowHeightPt(state.file, sheet),
    stripPatchRange,
    mapped.screen.merges,
  )
  measureWrapRowsFromCells(worksheet, stripQualifying, {
    cells: mapped.screen.cells,
    styles: state.file.styles,
    merges: mapped.screen.merges,
    inheritedWrap: inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheet.columnWidths),
    defaultRowHeightPx: defaultRowHeightPx(state, sheetId),
  })
  trackPreIndexMeasuredRows(`file-${state.file.sha256}:${sheetId}`, stripQualifying)
  return true
}

/// Upper bound on the cells one across-sheet re-measure may request; past it
/// (a sheet whose dimension runs to XFD) the window measure stands.
const WRAP_REMEASURE_CELL_CAP = 200_000

/// Excel fits an auto row over every cell in it, but a streamed window only
/// installs its own columns, so on a wide sheet a row whose tallest wrap cell
/// sits past the window is fit short — a frozen header whose wrapped labels
/// start at column Q stays at the height of the labels near column A. Once
/// indexing is complete, fetch the columns outside the resident window for
/// the window's wrap rows, measure with them installed, and evict them again:
/// the height survives eviction. Frozen rows keep the cells (the window
/// patcher never evicts them either), so a scrolled header is no longer
/// blank there.
async function remeasureWrapRowsAcrossSheet(
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheet: WorkbookFile['sheets'][number],
  window: IRange,
  qualifying: readonly number[],
  owner: string | undefined,
): Promise<void> {
  if (state.flags.preloadRunning || state.flags.preloadComplete) return
  const sheetId = worksheet.getSheetId()
  if (!wrapMeasureGate.ready) {
    // Deferred past the Rendered gate: by then the load that asked has
    // finished, so ownership means "no load in flight".
    wrapMeasureGate.deferred.push(() => {
      void remeasureWrapRowsAcrossSheet(
        lazyWorkbookRef,
        worksheet,
        state,
        sheet,
        window,
        qualifying,
        undefined,
      )
    })
    return
  }
  const lastColumn = sheet.columnCount - 1
  const coverage = wrapCoverage(state, sheetId)
  const rows = qualifying.filter((row) => coverageGaps(coverage.get(row), 0, lastColumn).length > 0)
  if (rows.length === 0) return
  // Everything resident sits inside the loaded range (plus frozen strips and
  // pinned cells, which the eviction below skips); only its complement may be
  // installed and wiped.
  const loaded = state.loadedRanges.get(sheetId)
  const resident = loaded
    ? {
        startColumn: Math.min(window.startColumn, loaded.startColumn),
        endColumn: Math.max(window.endColumn, loaded.endColumn),
      }
    : window
  const panes = pinnedPanes(state, sheetId, sheet)
  const pinnedRows = pinnedRowBand(panes)
  const pinnedColumns = pinnedColumnBand(panes)
  // Frozen columns are the strip loader's (resident, with session edits
  // applied) whenever the window starts past them: never re-install those.
  const bands = coverageGaps(
    [
      [resident.startColumn, resident.endColumn],
      ...(pinnedColumns ? [[pinnedColumns[0], pinnedColumns[1]] as [number, number]] : []),
    ],
    0,
    lastColumn,
  )
  if (bands.length === 0) {
    coverWrapRows(coverage, rows, 0, lastColumn)
    return
  }
  const bandWidth = bands.reduce((sum, [from, to]) => sum + to - from + 1, 0)
  const requested = (runs: Array<[number, number]>): number =>
    runs.reduce((sum, [from, to]) => sum + (to - from + 1) * bandWidth, 0)
  let runs = groupRowRuns(rows, 40)
  if (requested(runs) > WRAP_REMEASURE_CELL_CAP) runs = groupRowRuns(rows, 0)
  // Over budget: leave the rows uncovered so a later window that brings
  // their columns still measures them.
  if (requested(runs) > WRAP_REMEASURE_CELL_CAP) return
  const reads: Array<{ range: IRange; mapped: MappedRangeRead }> = []
  for (const [startRow, endRow] of runs) {
    for (const [startColumn, endColumn] of bands) {
      const range = { startRow, endRow, startColumn, endColumn }
      const mapped = await readSheetRangeMapped(state, sheetId, range, sheet)
      // A newer load owns the sheet now: its own indexing-complete pass
      // repeats this, and evicting around a moved window would blank live
      // cells.
      if (
        lazyWorkbookRef.current !== state ||
        state.loadingKeys.get(sheetId) !== owner ||
        state.loadedRanges.get(sheetId) !== loaded
      ) {
        return
      }
      if (mapped) reads.push({ range, mapped })
    }
  }
  if (reads.length === 0) return
  const pinned = state.closure.pinned.get(sheetId)
  const pinnedKeys = pinned?.size ? new Set(pinned.keys()) : undefined
  const suppressed = (run: () => void): void => {
    journalSuppression.active = true
    loadAutoHeightSuppression.active = true
    try {
      keepActiveSheet(worksheet, run)
    } finally {
      journalSuppression.active = false
      loadAutoHeightSuppression.active = false
    }
  }
  // Merges first: Univer's measure skips merged cells only once it knows
  // them, and a merged label measured at its anchor column's width would
  // invent a multi-line height this row then keeps.
  keepActiveSheet(worksheet, () => {
    for (const { mapped } of reads) applyMerges(worksheet, state, sheetId, mapped.screen.merges)
  })
  suppressed(() => {
    for (const { range, mapped } of reads) {
      patchWorksheetRangeInner(
        worksheet,
        undefined,
        range,
        state.formulaMode
          ? degradeCostlyFormulas(state, sheet.name, mapped.screen.cells)
          : mapped.screen.cells,
        state.file.styles,
        sheet.tables,
        sheet.pivotTables,
        pinnedPanes(state, sheetId, sheet),
        state.formulaMode,
        undefined,
        sheetRowColStyleKeys(state, sheetId),
        inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheet.columnWidths),
        pinnedKeys,
        hiddenRowsInfo(state, sheetId),
      )
    }
  })
  measureWrapAutoFitRows(worksheet, rows)
  suppressed(() => {
    for (const { range } of reads) {
      for (const part of unpinnedParts(range, panes)) {
        const clearRows = part.endRow - part.startRow + 1
        const clearColumns = part.endColumn - part.startColumn + 1
        const wipe: ICellData[][] = Array.from({ length: clearRows }, (_unused, rowOffset) =>
          Array.from({ length: clearColumns }, (_unusedColumn, columnOffset) =>
            pinnedKeys?.has(`${part.startRow + rowOffset}:${part.startColumn + columnOffset}`)
              ? {}
              : { v: null, f: null, si: null, p: null, s: null, t: null, custom: null },
          ),
        )
        worksheet.getRange(part.startRow, part.startColumn, clearRows, clearColumns).setValues(wipe)
      }
      const keptStart = pinnedRows ? Math.max(range.startRow, pinnedRows[0]) : 0
      const keptEnd = pinnedRows ? Math.min(range.endRow, pinnedRows[1]) : -1
      if (keptStart <= keptEnd) {
        // Kept resident like any installed window: session edits win.
        const kept = { ...range, startRow: keptStart, endRow: keptEnd }
        const overlay = state.recalc.overlay.get(sheetId)
        if (overlay?.size) applyPinnedOverlay(worksheet, overlay, undefined, kept)
        applyJournalOverlay(worksheet, state.editJournal, kept)
      }
    }
  })
  coverWrapRows(coverage, rows, 0, lastColumn)
}

/// Sorted rows -> inclusive runs, bridging gaps of at most `maxGap` rows so a
/// sparse set costs a few reads instead of one per row.
export function groupRowRuns(rows: readonly number[], maxGap: number): Array<[number, number]> {
  const runs: Array<[number, number]> = []
  for (const row of rows) {
    const last = runs[runs.length - 1]
    if (last && row - last[1] <= maxGap + 1) last[1] = row
    else runs.push([row, row])
  }
  return runs
}

/// How many consecutive no-progress polls (250ms apart) a blocking AI load
/// tolerates before giving up. Progress resets the counter: a load keeps
/// waiting as long as background indexing is still advancing toward the
/// requested rows, however long that takes — only a stalled stream fails.
const INDEX_WAIT_STALL_LIMIT = 40

/// Pure wait policy for blocking loads on a still-indexing workbook: returns
/// the next stall count, or null to give up. Any forward movement of the
/// indexer resets the count; only consecutive stalls accumulate.
export function nextIndexWaitStall(
  stalls: number,
  lastIndexedRow: number | null,
  indexedThroughRow: number | null,
): number | null {
  const progressed =
    indexedThroughRow !== null && (lastIndexedRow === null || indexedThroughRow > lastIndexedRow)
  const next = progressed ? 0 : stalls + 1
  return next >= INDEX_WAIT_STALL_LIMIT ? null : next
}

async function loadRange(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  range: IRange,
  setMessage: (message: string) => void,
  isRetry = false,
  waitForRequestedRange = false,
  waitStalls = 0,
  lastIndexedRow: number | null = null,
  bulk = false,
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state) return
  const sheetId = worksheet.getSheetId()
  const loaded = state.loadedRanges.get(sheetId)
  // A range loaded before the sidecar finished indexing came without the
  // sheet's decorations (conditional formats, filters, validations) — those
  // only exist post-indexing. Keep reading until a post-indexing result
  // lands, or the decorations starve forever behind this early return.
  if (
    !isRetry &&
    loaded &&
    containsRange(loaded, range) &&
    !state.decorationsPendingSheets.has(sheetId)
  ) {
    return
  }
  const requestKey = `${range.startRow}:${range.endRow}:${range.startColumn}:${range.endColumn}`
  if (!isRetry && state.loadingKeys.get(sheetId) === requestKey) return
  const previousTimer = state.retryTimers.get(sheetId)
  if (previousTimer) clearTimeout(previousTimer)
  state.retryTimers.delete(sheetId)
  state.loadingKeys.set(sheetId, requestKey)

  try {
    const sheetMeta = lazySheetMeta(state, sheetId)
    if (!sheetMeta) return
    const foreground =
      isActiveSheet(runtime, sheetId) && state.file.sheets.some((sheet) => sheet.progressive)
    const isCurrent = () =>
      lazyWorkbookRef.current === state && state.loadingKeys.get(sheetId) === requestKey
    const scheduleViewportRetry = (delay: number): void => {
      const timer = setTimeout(() => {
        state.retryTimers.delete(sheetId)
        // Rust keeps indexing. Revisit the window when the user returns to
        // this sheet, so background progress does not trigger grid work.
        if (lazyWorkbookRef.current !== state || !isActiveSheet(runtime, sheetId)) return
        void loadRange(runtime, lazyWorkbookRef, worksheet, range, setMessage, true).then(() =>
          loadFrozenColumnStrip(lazyWorkbookRef, worksheet, sheetMeta, range),
        )
      }, delay)
      state.retryTimers.set(sheetId, timer)
    }
    if (!waitForRequestedRange && loaded && containsRange(loaded, range)) {
      // Poll metadata and cell indexing independently without decoding
      // the same cells while neither just became ready.
      const anchor = {
        startRow: range.startRow,
        endRow: range.startRow,
        startColumn: range.startColumn,
        endColumn: range.startColumn,
      }
      const status = await readSheetRangeMapped(
        state,
        sheetId,
        anchor,
        sheetMeta,
        'status',
        foreground,
      )
      if (!isCurrent()) return
      if (status) recordMetadataScanFailure(state, sheetId, status.raw)
      if (
        status &&
        !status.raw.indexingComplete &&
        !(state.decorationsPendingSheets.has(sheetId) && status.raw.metadataReady)
      ) {
        scheduleViewportRetry(250)
        return
      }
    }
    const mapped = await readSheetRangeMapped(
      state,
      sheetId,
      range,
      sheetMeta,
      waitForRequestedRange ? undefined : 'viewport',
      foreground && isActiveSheet(runtime, sheetId),
    )
    if (!isCurrent()) return
    if (mapped) recordMetadataScanFailure(state, sheetId, mapped.raw)
    const richFamilies = mapped ? richRunFamilies(mapped.screen.cells) : null
    if (richFamilies?.size) {
      await untilCellFontsLoaded(registerCellFontAliases(richFamilies))
      if (lazyWorkbookRef.current !== state || state.loadingKeys.get(sheetId) !== requestKey) {
        return
      }
    }
    if (!mapped) {
      // The whole range is journal-owned (inserted this session): nothing
      // streams into it, but cells written there may have been evicted by an
      // earlier window move — replay them from the journal, or reads see
      // ghosts of empty cells where this session's edits live. Route this
      // through the normal window patcher so the previous chunk is evicted:
      // otherwise a whole-column fill leaves every visited 20k-row strip
      // resident in Univer and can grow the renderer past 2 GiB.
      patchWorksheetRange(
        worksheet,
        // A running full preload owns residency: evicting here would wipe
        // rows it already installed (and its final full-sheet loadedRanges
        // must not be shrunk back to a viewport window).
        state.flags.preloadRunning ? undefined : loaded,
        range,
        [],
        state.file.styles,
        [],
        sheetMeta.tables,
        sheetMeta.pivotTables,
        pinnedPanes(state, sheetId, sheetMeta),
        state.formulaMode,
        state.editJournal,
        state.formulaMode ? undefined : state.closure.pinned.get(sheetId),
        state.formulaMode ? undefined : state.recalc.overlay.get(sheetId),
        undefined,
        undefined,
        undefined,
        hiddenRowsInfo(state, sheetId),
      )
      if (!state.flags.preloadRunning) setViewportLoadedRange(state, sheetId, range)
      return
    }
    const availableEndRow =
      mapped.indexedThroughScreen === null
        ? null
        : Math.min(mapped.indexedThroughScreen, range.endRow)
    const result = mapped.raw
    const metadataReady = result.metadataReady ?? result.indexingComplete
    // Merges before cells: shrinkToFit measures its budget from Univer's
    // merge data, so a merged label patched first would shrink to its
    // anchor column.
    keepActiveSheet(worksheet, () => applyMerges(worksheet, state, sheetId, mapped.screen.merges))
    const hasStructuralOps = (state.editJournal.structuralOps.get(sheetId)?.length ?? 0) > 0
    let patchedRange: IRange | undefined
    if (availableEndRow !== null && availableEndRow >= range.startRow) {
      const availableRange = { ...range, endRow: availableEndRow }
      const alreadyLoaded = state.loadedRanges.get(sheetId)
      if (
        !alreadyLoaded ||
        !containsRange(alreadyLoaded, availableRange) ||
        (metadataReady &&
          state.decorationsPendingSheets.has(sheetId) &&
          mapped.screen.merges.length > 0)
      ) {
        if (state.formulaMode) recordCachedFormulaValues(state, sheetId, mapped.screen.cells)
        recordRowStyleKeys(state, sheetId, mapped.screen.rows)
        recordHiddenFileRows(state, sheetId, mapped.screen.rows, availableRange)
        patchWorksheetRange(
          worksheet,
          // See above: never evict while a full preload is installing rows.
          state.flags.preloadRunning ? undefined : alreadyLoaded,
          availableRange,
          state.formulaMode
            ? degradeCostlyFormulas(state, sheetMeta.name, mapped.screen.cells)
            : mapped.screen.cells,
          state.file.styles,
          mapped.screen.hyperlinks,
          sheetMeta.tables,
          sheetMeta.pivotTables,
          pinnedPanes(state, sheetId, sheetMeta),
          state.formulaMode,
          state.editJournal,
          state.formulaMode ? undefined : state.closure.pinned.get(sheetId),
          state.formulaMode ? undefined : state.recalc.overlay.get(sheetId),
          undefined,
          sheetRowColStyleKeys(state, sheetId),
          inheritedWrapLookup(state.file.styles, mapped.screen.rows, sheetMeta.columnWidths),
          hiddenRowsInfo(state, sheetId),
          true,
          !waitForRequestedRange && !hasStructuralOps && mapped.screen.merges.length === 0,
        )
        if (!state.flags.preloadRunning) setViewportLoadedRange(state, sheetId, availableRange)
        patchedRange = availableRange
        // Partial recalc windows follow the user: far outside the anchored
        // window the grid would show raw (possibly poisoned) file cache —
        // re-run the sidecar recalc around the new viewport (r141 reopen).
        const recalc = state.recalc
        const follow = recalc.follow.get(sheetId)
        if (
          !state.formulaMode &&
          formulaClosureStatus(state, sheetId) === 'unavailable' &&
          !recalc.running &&
          // a pending debounce counts as in flight: re-queuing would RESET
          // the timer and starve the open-time recalc while streaming keeps
          // patching every ~250ms
          recalc.timer === null &&
          Date.now() - recalc.lastRunAt > 3000 &&
          (!follow ||
            (!follow.complete && Math.abs(availableRange.startRow - follow.anchorRow) > 200))
        ) {
          queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
        }
      }
    }
    // Every mode needs formulaText for the formula bar: formulaMode for
    // cache-only (defined-name) cells, value mode because streamed cells
    // carry no `f` in the grid at all — without the harvest a formula cell
    // shows only its cached value. Harvest from screen.cells — raw holds
    // only the last batch of an over-cap read — except under structural
    // ops, where the store must stay in file coordinates.
    storeFormulaText(state, sheetId, hasStructuralOps ? result.cells : mapped.screen.cells)
    // Shared-formula followers are absent from the formula index, so their
    // file-cached results are only known once their chunk streams in.
    if (!hasStructuralOps) recordCachedFormulaValues(state, sheetId, mapped.screen.cells)
    recordHyperlinks(state, sheetId, mapped.screen.hyperlinks)
    keepActiveSheet(worksheet, () =>
      applyRowProperties(runtime, worksheet, state, sheetId, mapped.screen.rows),
    )
    // After merges (merged-only rows never auto-fit) and stored heights.
    // Bulk AI reads skip it: the measure is a real canvas text layout over
    // every wrap row × the full sheet width, and only non-final chunks load
    // as bulk — their windows are evicted by the next chunk anyway.
    // The stale-height reset must not hide behind the patch gate: the
    // post-indexing retry that finally carries the sheet's merges usually
    // finds its range already loaded and skips the patch entirely.
    const wrapWindow = patchedRange ?? (metadataReady ? range : undefined)
    if (wrapWindow && !bulk) {
      const qualifyingCells = wrapAutoFitCells(
        mapped.screen.cells,
        state.file.styles,
        mapped.screen.rows,
        sheetMeta.columnWidths,
        sheetMeta.defaultRowHeightFixed,
        resolveDefaultRowHeightPt(state.file, sheetMeta),
        wrapWindow,
        mapped.screen.merges,
      )
      const qualifying = [...qualifyingCells.keys()].sort((a, b) => a - b)
      // Measure each row once per column span: streamed windows re-patch the
      // same rows constantly (indexing growth, evict/reload) and re-measuring
      // an unchanged row still emits row-height mutations. Find-replace
      // re-runs its search on every mutation and re-scrolls to the current
      // match, so an unmemoized measure turns Ctrl+F during streaming into an
      // endless scroll/patch/measure loop — the grid visibly shakes until the
      // stream ends. Heights survive eviction; a reload needs no
      // re-measure. Only a window whose wrap cells sit in columns the row's
      // earlier measures never saw (a horizontal scroll on a wide sheet)
      // measures the row again, keeping the taller result. User edits re-fit
      // through Univer's own auto-height path.
      const coverage = wrapCoverage(state, sheetId)
      const freshRows = patchedRange ? wrapRowsOutsideCoverage(coverage, qualifyingCells) : []
      const inheritedWrap = inheritedWrapLookup(
        state.file.styles,
        mapped.screen.rows,
        sheetMeta.columnWidths,
      )
      if (freshRows.length > 0) {
        measureWrapRowsFromCells(worksheet, freshRows, {
          cells: mapped.screen.cells,
          styles: state.file.styles,
          merges: mapped.screen.merges,
          inheritedWrap: inheritedWrap,
          defaultRowHeightPx: defaultRowHeightPx(state, sheetId),
        })
        coverWrapRows(coverage, freshRows, wrapWindow.startColumn, wrapWindow.endColumn)
      }
      const sheetKey = `file-${state.file.sha256}:${sheetId}`
      if (metadataReady) {
        const qualifyingWithoutMerges = wrapAutoFitRows(
          mapped.screen.cells,
          state.file.styles,
          mapped.screen.rows,
          sheetMeta.columnWidths,
          sheetMeta.defaultRowHeightFixed,
          resolveDefaultRowHeightPt(state.file, sheetMeta),
          wrapWindow,
        )
        const stale = takeContaminatedRows(
          sheetKey,
          qualifyingWithoutMerges,
          qualifying,
          mapped.screen.merges,
        )
        resetStaleWrapAutoHeights(
          runtime,
          `file-${state.file.sha256}`,
          worksheet,
          stale.reset,
          mapped.screen.rows,
          resolveDefaultRowHeightPt(state.file, sheetMeta),
        )
        measureWrapRowsFromCells(
          worksheet,
          stale.remeasure,
          {
            cells: mapped.screen.cells,
            styles: state.file.styles,
            merges: mapped.screen.merges,
            inheritedWrap: inheritedWrap,
            defaultRowHeightPx: defaultRowHeightPx(state, sheetId),
          },
          false,
        )
        await remeasureWrapRowsAcrossSheet(
          lazyWorkbookRef,
          worksheet,
          state,
          sheetMeta,
          wrapWindow,
          qualifying,
          requestKey,
        )
      } else if (patchedRange) {
        // Only rows actually measured this pass are contamination candidates —
        // the memoized skip keeps earlier passes' rows tracked from their own
        // measure.
        trackPreIndexMeasuredRows(sheetKey, freshRows)
      }
    }
    // Conditional formatting, filters, and validations install once with
    // file-space ranges; Univer shifts the installed models itself on later
    // structural edits, but a fresh install after a shift would be stale —
    // skip it (rare: the sheet was being edited before it first rendered).
    if (!hasStructuralOps) {
      await applyConditionalRules(worksheet, state, sheetId, result.conditionalRules)
      if (metadataReady) {
        applySheetFilter(
          runtime,
          worksheet,
          state,
          sheetId,
          result.autoFilter,
          result.autoFilterColumns,
        )
        applyDataValidations(runtime, state, sheetId, result.dataValidations)
        if (
          result.indexingComplete &&
          result.autoFilterColumns.length &&
          state.restoredFilterSpans.has(sheetId) &&
          isLargeFilterSheet(state, sheetId) &&
          !largeFilterOwnsSpan(state, sheetId) &&
          !largeFilterSheet(state, sheetId).pending
        ) {
          const current = () => lazyWorkbookRef.current === state
          void applyLargeFilter(runtime, state, worksheet, { record: false, current })
            .then(() => {
              if (current() && isActiveSheet(runtime, sheetId)) {
                return loadVisibleRange(runtime, lazyWorkbookRef, worksheet, setMessage)
              }
            })
            .catch((error: unknown) => {
              if (current()) setMessage(String(error))
            })
        }
        state.decorationsPendingSheets.delete(sheetId)
      } else {
        state.decorationsPendingSheets.add(sheetId)
      }
    } else {
      // Structurally-edited sheets never install decorations (see above), so
      // a pending entry would only force pointless sidecar re-reads.
      state.decorationsPendingSheets.delete(sheetId)
    }
    if (metadataReady) captureSheetFileState(state, sheetId, result)
    const sheet = sheetMeta
    if (!result.indexingComplete) {
      // Keep polling until the workbook's metadata and cell cache settle.
      const indexedRows = (result.indexedThroughRow ?? -1) + 1
      if (
        isActiveSheet(runtime, sheetId) &&
        (result.indexedThroughRow === null || result.indexedThroughRow < mapped.fileEndRow)
      ) {
        setMessage(
          t('appIndexing', { name: sheet?.name ?? sheetId, rows: indexedRows.toLocaleString() }),
        )
      }
      const nextStalls =
        waitForRequestedRange && (availableEndRow === null || availableEndRow < range.endRow)
          ? nextIndexWaitStall(waitStalls, lastIndexedRow, result.indexedThroughRow)
          : null
      if (waitForRequestedRange && nextStalls !== null) {
        await new Promise((resolve) => setTimeout(resolve, 250))
        if (lazyWorkbookRef.current === state) {
          state.loadingKeys.delete(sheetId)
          await loadRange(
            runtime,
            lazyWorkbookRef,
            worksheet,
            range,
            setMessage,
            true,
            true,
            nextStalls,
            result.indexedThroughRow,
            bulk,
          )
        }
      } else {
        // The first chunk usually arrives in a few milliseconds. Retry it
        // promptly while keeping far jumps and EOF polling off that cadence.
        scheduleViewportRetry(result.indexedThroughRow === null && range.startRow === 0 ? 40 : 250)
      }
    } else if (isActiveSheet(runtime, sheetId)) {
      // every row is available: the streaming notice clears instead of
      // lingering after the load with the session's internal file name (genoffice#2841)
      setMessage('')
    }
  } catch (error: unknown) {
    if (lazyWorkbookRef.current === state && isActiveSheet(runtime, sheetId)) {
      setMessage(error instanceof Error ? error.message : t('appLoadRangeFailed'))
    }
  } finally {
    if (state.loadingKeys.get(sheetId) === requestKey) {
      state.loadingKeys.delete(sheetId)
    }
  }
}

/// Loads an AI-requested range before its cells are read from Univer. Normal
/// viewport loading is intentionally fire-and-retry; AI reads instead wait
/// until the requested rows are indexed so unloaded cells cannot masquerade
/// as empty data.
export async function ensureLazyRangeLoaded(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  range: IRange,
  setMessage: (message: string) => void,
  bulk = false,
): Promise<boolean> {
  const initialState = lazyWorkbookRef.current
  if (!initialState) return false
  const extent = lazySheetScreenExtent(initialState, worksheet.getSheetId())
  if (
    !extent ||
    range.startRow < 0 ||
    range.startColumn < 0 ||
    range.endRow >= extent.rows ||
    range.endColumn >= extent.columns
  ) {
    return false
  }
  await loadRange(
    runtime,
    lazyWorkbookRef,
    worksheet,
    range,
    setMessage,
    false,
    true,
    0,
    null,
    bulk,
  )
  const state = lazyWorkbookRef.current
  const loaded = state?.loadedRanges.get(worksheet.getSheetId())
  return state === initialState && loaded !== undefined && containsRange(loaded, range)
}

/// readWorkbookRange's protocol cap (MAX_RANGE_CELLS in desktop-api.ts):
/// bigger chunks mean fewer sidecar round-trips and evict/reinstall cycles
/// for bulk ops; 100k keeps a chunk's JSON payload around 5MB.
const SIDECAR_RANGE_CELL_LIMIT = 100_000

/**
 * Applies a bulk edit (fill / large clear) over a possibly-unloaded range of
 * a streamed workbook in sidecar-request-sized chunks: each chunk is loaded
 * into the grid first — so the edit lands on real cells, goes through the
 * normal undoable commands, and the edit journal records it — then edited.
 * Loading a chunk evicts the previous window, but the already-written chunks
 * live in the journal and re-apply whenever their region streams back in.
 * Fully-preloaded workbooks take a single unchunked pass.
 *
 * `neighborColumns` widens each chunk load to the sheet's full width so
 * written formulas with row-local references (=B2*2 in column A) compute
 * against real neighbor values. Value-only edits (constant fills, clears,
 * text replaces) must pass false: loading only the target columns keeps the
 * chunk count minimal, and a target inside rows/columns inserted this
 * session becomes entirely journal-owned — loaded instantly with no sidecar
 * read, independent of how far background indexing has gotten.
 */
export async function applyRangeInLoadedChunks(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  worksheet: UniverWorksheet,
  bounds: IRange,
  applyChunk: (chunk: IRange) => void,
  setMessage: (message: string) => void,
  options?: { neighborColumns?: boolean },
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state) throw new Error('No workbook is open.')
  const sheetId = worksheet.getSheetId()
  // Extents are screen-space: chunk coordinates already sit in the current
  // session's shifted space, so the clamp must too (a file-space clamp would
  // cut off / overshoot the last rows and columns after insert/delete ops).
  const extent = lazySheetScreenExtent(state, sheetId)
  const width = bounds.endColumn - bounds.startColumn + 1
  // Degenerate ultra-wide sheets fall back to the target columns even when
  // neighbors were requested, to keep the chunk count bounded.
  const fullWidth = (options?.neighborColumns ?? true) && extent !== null && extent.columns <= 200
  const loadStartColumn = fullWidth ? 0 : bounds.startColumn
  const loadEndColumn = fullWidth && extent !== null ? extent.columns - 1 : bounds.endColumn
  const loadWidth = Math.max(width, loadEndColumn - loadStartColumn + 1)
  const chunkRows = state.flags.preloadComplete
    ? bounds.endRow - bounds.startRow + 1
    : Math.max(1, Math.floor(SIDECAR_RANGE_CELL_LIMIT / loadWidth))
  const totalRows = bounds.endRow - bounds.startRow + 1
  // The final chunk's window stays resident after the loop (the viewport
  // refetch below early-returns when that window already contains the view),
  // so only non-final chunks may skip the wrap auto-fit measure.
  const lastLoadRow = extent ? Math.min(bounds.endRow, extent.rows - 1) : bounds.endRow
  try {
    for (let startRow = bounds.startRow; startRow <= bounds.endRow; startRow += chunkRows) {
      const chunk: IRange = {
        startRow,
        endRow: Math.min(bounds.endRow, startRow + chunkRows - 1),
        startColumn: bounds.startColumn,
        endColumn: bounds.endColumn,
      }
      if (totalRows > chunkRows && isActiveSheet(runtime, sheetId)) {
        setMessage(
          t('appStreamingRows', {
            name: state.file.name,
            rows: `${(startRow - bounds.startRow).toLocaleString()} / ${totalRows.toLocaleString()}`,
          }),
        )
      }
      if (!state.flags.preloadComplete && extent) {
        // Clamp the load to the data extent — rows/columns beyond it have
        // nothing to stream in and ensureLazyRangeLoaded would reject them.
        const load: IRange = {
          startRow: chunk.startRow,
          endRow: Math.min(chunk.endRow, extent.rows - 1),
          startColumn: loadStartColumn,
          endColumn: Math.min(loadEndColumn, extent.columns - 1),
        }
        const inExtent = load.startRow <= load.endRow && load.startColumn <= load.endColumn
        const loaded = state.loadedRanges.get(sheetId)
        if (inExtent && (!loaded || !containsRange(loaded, load))) {
          const ok = await ensureLazyRangeLoaded(
            runtime,
            lazyWorkbookRef,
            worksheet,
            load,
            setMessage,
            load.endRow < lastLoadRow,
          )
          if (!ok) {
            throw new Error(
              'Part of the target range could not be loaded — retry after the workbook finishes indexing.',
            )
          }
        }
      }
      applyChunk(chunk)
    }
  } finally {
    // The chunked loads walked the streaming window strip by strip and left
    // it wherever the last chunk (or the failure) happened to be — the cells
    // the user is looking at were evicted along the way. Refetch the
    // viewport so the grid does not sit blank after a bulk edit. The window
    // record must survive: eviction keys off it, so dropping it would leave
    // the final strip resident and untracked. A mid-loop failure can leave
    // an unmeasured bulk window here — stale wrap heights until it scrolls
    // out, accepted over the leak.
    if (!state.flags.preloadComplete && lazyWorkbookRef.current === state) {
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
      if (active?.getSheetId() === sheetId) {
        void loadVisibleRange(runtime, lazyWorkbookRef, active, setMessage)
      }
    }
  }
}

/// One text line at the sheet's default font — the smallest height an Excel
/// auto-fit can produce; stored heights below it are deliberate spacers.
/// Rounded to px like row heights are, so a row at exactly the default
/// compares equal.
function defaultRowHeightPx(state: LazyWorkbookState, sheetId: string): number {
  const sheet = lazySheetMeta(state, sheetId)
  const points = sheet ? resolveDefaultRowHeightPt(state.file, sheet) : 15
  return Math.round((points * 96) / 72)
}

/// Union of IStyleData keys the sheet's row/column default styles define.
/// Univer composes row/col styles into every cell per-property, but an OOXML
/// cell xf is complete — Excel never lets a row/column default show through a
/// cell that has its own xf — so styled cells override these keys explicitly.
export function sheetRowColStyleKeys(state: LazyWorkbookState, sheetId: string): Set<string> {
  let keys = state.rowColStyleKeys.get(sheetId)
  if (!keys) {
    keys = new Set()
    const sheet = lazySheetMeta(state, sheetId)
    for (const columnWidth of sheet?.columnWidths ?? []) {
      if (columnWidth.styleIndex === undefined) continue
      const style = state.file.styles[columnWidth.styleIndex]
      if (style) for (const key of Object.keys(toUniverStyle(style))) keys.add(key)
    }
    state.rowColStyleKeys.set(sheetId, keys)
  }
  return keys
}

/// Hidden-row knowledge for visible-order consumers: the set alone is not
/// enough — a row absent from it is only proven visible up to coveredThrough.
export interface HiddenRowsInfo {
  readonly rows: ReadonlySet<number>
  readonly coveredThrough: number
}

export function hiddenRowsInfo(
  state: LazyWorkbookState,
  sheetId: string,
): HiddenRowsInfo | undefined {
  const rows = state.hiddenFileRows.get(sheetId)
  if (!rows?.size) return undefined
  return { rows, coveredThrough: state.hiddenRowsCoveredThrough.get(sheetId) ?? -1 }
}

/// Must run before the range patch that covers these rows: filtered-table
/// stripe ranking needs the hidden set at banding time, but applyRowProperties
/// only lands after the patch. `range` is the row span this read covered —
/// coverage extends contiguously from row 0 (a batch with no row properties
/// still proves its rows visible; a gap-jumping read must not).
export function recordHiddenFileRows(
  state: LazyWorkbookState,
  sheetId: string,
  rows: WorkbookRangeResult['rows'],
  range: IRange,
): void {
  let hiddenSet = state.hiddenFileRows.get(sheetId)
  for (const row of rows) {
    if (!row.hidden) continue
    if (!hiddenSet) {
      hiddenSet = new Set()
      state.hiddenFileRows.set(sheetId, hiddenSet)
    }
    hiddenSet.add(row.row)
  }
  const covered = state.hiddenRowsCoveredThrough.get(sheetId) ?? -1
  if (range.startRow <= covered + 1 && range.endRow > covered) {
    state.hiddenRowsCoveredThrough.set(sheetId, range.endRow)
  }
}

/// Must run before the range patch that covers these rows: the patch bakes
/// the overrides into cell styles at apply time.
export function recordRowStyleKeys(
  state: LazyWorkbookState,
  sheetId: string,
  rows: WorkbookRangeResult['rows'],
): void {
  for (const row of rows) {
    if (row.styleIndex === undefined) continue
    const style = state.file.styles[row.styleIndex]
    if (!style) continue
    const keys = sheetRowColStyleKeys(state, sheetId)
    for (const key of Object.keys(toUniverStyle(style))) keys.add(key)
  }
}

/// Concrete "absent property" values per bleed key. Explicit nulls would be
/// the natural block, but Univer's set-range-values merge strips them
/// (Tools.removeNull), so the override must be a real value that renders
/// exactly like the missing property. pd has no such value and its (rare)
/// bleed is left alone. Document data: hardcoded colors stay
/// theme-independent by design.
function bleedOverrideValue(key: string, normal: WorkbookCellStyle | undefined): unknown {
  switch (key) {
    case 'cl':
      return { rgb: '#000000' } // automatic font color
    case 'bg':
      return { rgb: '#FFFFFF' } // fillId 0 on the white page surface
    case 'bd':
      return { t: { ...NO_BORDER_STYLE.t } }
    case 'ul':
    case 'st':
      return { s: BooleanNumber.FALSE }
    case 'ht':
      return HorizontalAlign.UNSPECIFIED
    case 'vt':
      return VerticalAlign.UNSPECIFIED
    case 'tr':
      return { a: 0 }
    case 'n':
      return { pattern: 'General' }
    case 'ff':
      return normal?.fontFamily === undefined ? 'Calibri' : escapeCssLeadingDigit(normal.fontFamily)
    case 'fs':
      return normal?.fontSize ?? 11
    default:
      return undefined
  }
}

/// Explicit stand-ins for every bleed key the cell xf leaves unset — an OOXML
/// cell xf is complete, so a row/column default must never show through it.
export function withRowColOverrides(
  style: IStyleData,
  bleedKeys: ReadonlySet<string> | undefined,
  normal: WorkbookCellStyle | undefined,
): IStyleData {
  if (bleedKeys?.size) {
    const record = style as Record<string, unknown>
    for (const key of bleedKeys) {
      if (record[key] !== undefined) continue
      const override = bleedOverrideValue(key, normal)
      if (override !== undefined) record[key] = override
    }
  }
  return style
}

export function applyRowProperties(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheetId: string,
  rows: WorkbookRangeResult['rows'],
): void {
  if (rows.length === 0) return
  noteFormulaStreamChunk()
  recordRowStyleKeys(state, sheetId, rows)
  let applied = state.appliedRowKeys.get(sheetId)
  if (!applied) {
    applied = new Set()
    state.appliedRowKeys.set(sheetId, applied)
  }
  journalSuppression.active = true
  loadAutoHeightSuppression.active = true
  try {
    // Each of these commands runs the full Univer command pipeline. Exports
    // that stamp ht/customHeight on every row (common in ERP/BI files) would
    // otherwise cost one synchronous command per row — tens of thousands per
    // streamed chunk — so collect the rows and flush contiguous runs as
    // single ranged commands instead.
    const heights: { row: number; px: number }[] = []
    const autoRows: number[] = []
    const hiddenRows: number[] = []
    // hidden="1" rows inside a restored filter's data span belong to the
    // filter model, not the row model (see restoreFilterCriteria).
    const claimedFilterRows: number[] = []
    for (const row of rows) {
      if (row.outlineLevel !== undefined || row.collapsed) {
        const outline = sheetOutline(state, sheetId)
        // Each file row seeds once; session edits own the entry afterwards.
        if (!outline.seededRows.has(row.row)) {
          outline.seededRows.add(row.row)
          if (!outline.rows.has(row.row)) {
            outline.rows.set(row.row, {
              level: row.outlineLevel ?? 0,
              collapsed: row.collapsed ?? false,
              fileHidden: row.hidden,
            })
            outline.version += 1
          }
        }
      }
      const key = `${row.row}:${row.height ?? ''}:${row.customHeight ?? false}:${row.hidden}:${row.styleIndex ?? ''}`
      if (applied.has(key)) continue
      applied.add(key)
      if (row.styleIndex !== undefined) {
        // <row s= customFormat>: the default style for cells in the row that
        // carry none of their own. Model-level write; the patch that follows
        // each chunk repaints the range. A row xf is complete like a cell's:
        // a column's alignment must not show through a row that has none.
        const style = state.file.styles[row.styleIndex]
        if (style) {
          worksheet
            .getSheet()
            .setRowStyle(
              row.row,
              withRowColOverrides(
                toUniverStyle(style),
                sheetRowColStyleKeys(state, sheetId),
                state.file.styles[0],
              ),
            )
          const custom = protectionCustom(style).custom
          if (custom) worksheet.getSheet().getRowManager().getRowOrCreate(row.row).custom = custom
        }
      }
      if (row.height !== undefined) {
        const px = Math.round((row.height * 96) / 72)
        // Paint the stored ht first; the open-time wrap measure
        // (wrapAutoFitRows) re-fits auto-mode wrap rows afterwards, matching
        // Excel's own open-time re-measure of cached heights.
        heights.push({ row: row.row, px })
        if (!row.customHeight && px >= defaultRowHeightPx(state, sheetId)) {
          // Without customHeight the row is still in Excel's auto mode: a
          // later USER edit in the row must re-fit it. setRowHeightsForced
          // locked ia=0; flip it back — the suppression flag raised above
          // keeps the command from measuring (and ballooning) the row now.
          // Sub-default heights stay locked: they are deliberate spacer rows
          // an auto-fit would balloon to a full text line.
          autoRows.push(row.row)
        }
      }
      if (row.hidden) {
        const span = state.restoredFilterSpans.get(sheetId)
        if (span && row.row >= span.startRow && row.row <= span.endRow) {
          // An evaluated large filter owns the span: its hidden set already
          // decided these rows, so the file flag must not re-hide them.
          if (!largeFilterOwnsSpan(state, sheetId)) claimedFilterRows.push(row.row)
        } else {
          hiddenRows.push(row.row)
        }
      }
    }
    if (hiddenRows.length > 0) {
      let hiddenSet = state.hiddenFileRows.get(sheetId)
      if (!hiddenSet) {
        hiddenSet = new Set()
        state.hiddenFileRows.set(sheetId, hiddenSet)
      }
      for (const row of hiddenRows) hiddenSet.add(row)
    }
    heights.sort((a, b) => a.row - b.row)
    let run: { start: number; count: number; px: number } | null = null
    for (const h of heights) {
      if (run && h.row === run.start + run.count && h.px === run.px) {
        run.count += 1
      } else {
        if (run) worksheet.setRowHeightsForced(run.start, run.count, run.px)
        run = { start: h.row, count: 1, px: h.px }
      }
    }
    if (run) worksheet.setRowHeightsForced(run.start, run.count, run.px)
    // One command per contiguous run still rebuilt the skeleton (and the
    // header unhide arrows for every hidden run so far) each time: a filtered
    // sheet with 1,257 hidden runs spent 16 s in that quadratic churn. Send
    // every run in a single command / mutation instead.
    const unitId = worksheet.getSheet().getUnitId()
    const subUnitId = worksheet.getSheetId()
    const rowRanges = (list: number[]) => {
      const ranges: IRange[] = []
      forEachRowRun(list, (start, count) => {
        ranges.push({
          startRow: start,
          endRow: start + count - 1,
          startColumn: 0,
          endColumn: worksheet.getSheet().getColumnCount() - 1,
        })
      })
      return ranges
    }
    if (autoRows.length > 0) {
      runtime.univerAPI.syncExecuteCommand('sheet.command.set-row-is-auto-height', {
        unitId,
        subUnitId,
        ranges: rowRanges(autoRows),
      })
    }
    if (hiddenRows.length > 0) {
      // The command variant also rewrites the selection to the hidden ranges;
      // a file load must not move the selection, so apply the mutation.
      runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-row-hidden', {
        unitId,
        subUnitId,
        ranges: rowRanges(hiddenRows).map((range) => ({ ...range, rangeType: RANGE_TYPE.ROW })),
      })
    }
    if (claimedFilterRows.length > 0) {
      const filterModel = runtime.univer
        .__getInjector()
        .get(SheetsFilterService)
        .getFilterModel(unitId, subUnitId)
      if (filterModel) {
        const merged = new Set(filterModel.filteredOutRows)
        for (const row of claimedFilterRows) merged.add(row)
        filterModel.filteredOutRows = merged
      } else {
        // The filter is gone (removed since the restore) — plain hides again.
        runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-row-hidden', {
          unitId,
          subUnitId,
          ranges: rowRanges(claimedFilterRows).map((range) => ({
            ...range,
            rangeType: RANGE_TYPE.ROW,
          })),
        })
      }
    }
  } finally {
    journalSuppression.active = false
    loadAutoHeightSuppression.active = false
  }
}

function forEachRowRun(rows: number[], apply: (start: number, count: number) => void): void {
  rows.sort((a, b) => a - b)
  let start = -1
  let count = 0
  for (const row of rows) {
    if (count > 0 && row === start + count) {
      count += 1
    } else {
      if (count > 0) apply(start, count)
      start = row
      count = 1
    }
  }
  if (count > 0) apply(start, count)
}

export function sheetOutline(state: LazyWorkbookState, sheetId: string): SheetOutlineState {
  let outline = state.outline.get(sheetId)
  if (!outline) {
    const meta = lazySheetMeta(state, sheetId)
    outline = {
      rows: new Map(),
      cols: new Map(),
      summaryBelow: meta?.outlineSummaryBelow !== false,
      summaryRight: meta?.outlineSummaryRight !== false,
      version: 0,
      seededRows: new Set(),
    }
    state.outline.set(sheetId, outline)
  }
  return outline
}

function applyMerges(
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheetId: string,
  merges: WorkbookRangeResult['merges'],
): void {
  if (merges.length === 0) return
  let applied = state.appliedMerges.get(sheetId)
  if (!applied) {
    applied = new Set()
    state.appliedMerges.set(sheetId, applied)
  }
  journalSuppression.active = true
  // .merge() re-selects each merged range (AddMergeRedoSelectionsOperation),
  // so a file load would leave a phantom selection highlight on whichever
  // merge happened to apply last. Remember the real selection and put it back.
  let activeBefore: string | null
  try {
    activeBefore = worksheet.getSelection()?.getActiveRange()?.getA1Notation() ?? null
  } catch {
    activeBefore = null
  }
  let appliedAny = false
  try {
    for (const merge of merges) {
      if (merge.endRow <= merge.startRow && merge.endColumn <= merge.startColumn) continue
      const key = `${merge.startRow}:${merge.startColumn}:${merge.endRow}:${merge.endColumn}`
      if (applied.has(key)) continue
      applied.add(key)
      try {
        worksheet
          .getRange(
            merge.startRow,
            merge.startColumn,
            merge.endRow - merge.startRow + 1,
            merge.endColumn - merge.startColumn + 1,
          )
          .merge()
        appliedAny = true
      } catch {
        // An overlapping merge from a previous partial pass is not fatal.
      }
    }
  } finally {
    journalSuppression.active = false
  }
  if (appliedAny && activeBefore) {
    try {
      worksheet.getRange(activeBefore).activate()
    } catch {
      // Selection restore is cosmetic; never fail the load over it.
    }
  }
}

function isActiveSheet(runtime: UniverRuntime, sheetId: string): boolean {
  return runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId() === sheetId
}

export function normalizeVisibleRange(
  visible: IRange | null | undefined,
  rowCount: number,
  columnCount: number,
): IRange {
  const fallback = {
    startRow: 0,
    endRow: Math.min(79, Math.max(0, rowCount - 1)),
    startColumn: 0,
    endColumn: Math.min(25, Math.max(0, columnCount - 1)),
  }
  if (
    !visible ||
    !Number.isFinite(visible.startRow) ||
    !Number.isFinite(visible.endRow) ||
    !Number.isFinite(visible.startColumn) ||
    !Number.isFinite(visible.endColumn) ||
    visible.startRow > visible.endRow ||
    visible.startColumn > visible.endColumn ||
    visible.startRow >= rowCount ||
    visible.startColumn >= columnCount
  ) {
    return fallback
  }
  return {
    startRow: Math.max(0, Math.trunc(visible.startRow)),
    endRow: Math.min(rowCount - 1, Math.max(0, Math.trunc(visible.endRow))),
    startColumn: Math.max(0, Math.trunc(visible.startColumn)),
    endColumn: Math.min(columnCount - 1, Math.max(0, Math.trunc(visible.endColumn))),
  }
}

function createBufferedRange(visible: IRange, rowCount: number, columnCount: number): IRange {
  const rowBuffer = 80
  const columnBuffer = 8
  // Frozen panes are protected from eviction in patchWorksheetRange rather
  // than folded into this range — startRow=0 at deep scroll would blow the
  // sidecar's 20k-cell request limit.
  return {
    startRow: Math.max(0, visible.startRow - rowBuffer),
    endRow: Math.min(rowCount - 1, visible.endRow + rowBuffer),
    startColumn: Math.max(0, visible.startColumn - columnBuffer),
    endColumn: Math.min(columnCount - 1, visible.endColumn + columnBuffer),
  }
}

function containsRange(container: IRange, requested: IRange): boolean {
  return (
    container.startRow <= requested.startRow &&
    container.endRow >= requested.endRow &&
    container.startColumn <= requested.startColumn &&
    container.endColumn >= requested.endColumn
  )
}

/// Viewport harvesting on a million-formula sheet would otherwise grow
/// without bound; past this the display fallback simply knows fewer cells.
const CACHED_FORMULA_VALUES_MAX = 200_000

/// Remembers each formula cell's file-cached value before the engine gets a
/// chance to recalculate it, so the display fallback can restore Excel's
/// result when that recalculation errors. Only needed where formulas are
/// handed to the engine (useFormulas paths).
function recordCachedFormulaValues(
  state: LazyWorkbookState,
  sheetId: string,
  cells: WorkbookRangeResult['cells'],
): void {
  let cached = state.cachedFormulaValues.get(sheetId)
  for (const cell of cells) {
    if (!cell.formula || cell.value === null || cell.value === undefined) continue
    if (cached && cached.size >= CACHED_FORMULA_VALUES_MAX) return
    if (!cached) {
      cached = new Map()
      state.cachedFormulaValues.set(sheetId, cached)
    }
    cached.set(`${cell.row}:${cell.column}`, cell.value)
  }
}

function patchWorksheetRange(
  worksheet: UniverWorksheet,
  previousRange: IRange | undefined,
  range: IRange,
  cells: WorkbookRangeResult['cells'],
  styles: readonly WorkbookCellStyle[],
  hyperlinks: WorkbookRangeResult['hyperlinks'],
  tables: WorkbookFile['sheets'][number]['tables'],
  pivotTables: WorkbookFile['sheets'][number]['pivotTables'],
  freeze: PinnedPanes | null,
  useFormulas = false,
  journal?: EditJournal,
  pinned?: ReadonlyMap<string, PinnedClosureCell>,
  recalcOverlay?: ReadonlyMap<string, PinnedClosureCell>,
  arrayFollowers?: ReadonlySet<string>,
  rowColStyleKeys?: ReadonlySet<string>,
  inheritedWrap?: (row: number, column: number) => boolean,
  hiddenRows?: HiddenRowsInfo,
  isViewportWindow = true,
  reuseRows = false,
): void {
  noteFormulaStreamChunk()
  // Windowed CF formula registrations follow the loaded row window; report
  // it before the patch so rules installed right after see it. Best-effort:
  // without a sheet id (unit-test worksheet doubles) windowing simply stays
  // off and CF registrations keep their full folded ranges. A frozen header
  // band is not the window: reporting it would re-register windowed rules
  // against the header rows instead of the visible ones.
  const streamSheetId = (worksheet as { getSheet?: () => { getSheetId?: () => string } })
    .getSheet?.()
    ?.getSheetId?.()
  if (streamSheetId && isViewportWindow)
    notifyCfStreamWindow(streamSheetId, range.startRow, range.endRow)
  journalSuppression.active = true
  // Installing file content must keep every row at its stored height — Excel
  // does not re-measure on open — while leaving rows in auto mode for edits.
  loadAutoHeightSuppression.active = true
  try {
    keepActiveSheet(worksheet, () => {
      // With the same column span, unchanged rows keep their complete style
      // and text context. Preserve them while replacing the entering and
      // leaving rows of a simple streamed sheet.
      const reuse =
        reuseRows &&
        previousRange &&
        !useFormulas &&
        !arrayFollowers?.size &&
        !pinned?.size &&
        !recalcOverlay?.size &&
        tables.length === 0 &&
        pivotTables.length === 0 &&
        previousRange.startColumn === range.startColumn &&
        previousRange.endColumn === range.endColumn &&
        previousRange.startRow <= range.endRow &&
        range.startRow <= previousRange.endRow
      const rowsToInstall = reuse ? rowsOutside(range, previousRange) : [range]
      if (reuse) {
        for (const evicted of rowsOutside(previousRange, range)) {
          evictWorksheetCells(worksheet, evicted, freeze)
        }
      }
      for (const installRange of rowsToInstall) {
        patchWorksheetRangeInner(
          worksheet,
          reuse ? undefined : previousRange,
          installRange,
          cells,
          styles,
          tables,
          pivotTables,
          freeze,
          useFormulas,
          arrayFollowers,
          rowColStyleKeys,
          inheritedWrap,
          pinned?.size ? new Set(pinned.keys()) : undefined,
          hiddenRows,
        )
      }
      // Closure cells are engine-owned: streaming skips them entirely (see
      // pinnedKeys in the inner patcher) instead of evict-and-re-pin — every
      // rewrite re-dirtied the whole dependency web, so each scroll chunk
      // re-ran thousands of formulas and painted mid-cascade values (an
      // incremental date chain recomputed from an emptied anchor shows year
      // 1900). The journal overlay still runs after so
      // user edits always win.
      if (recalcOverlay?.size) applyPinnedOverlay(worksheet, recalcOverlay, previousRange, range)
      if (journal) applyJournalOverlay(worksheet, journal, range)
    })
  } finally {
    journalSuppression.active = false
    loadAutoHeightSuppression.active = false
  }
}

function rowsOutside(range: IRange, retained: IRange): IRange[] {
  const bands: IRange[] = []
  if (range.startRow < retained.startRow) {
    bands.push({ ...range, endRow: retained.startRow - 1 })
  }
  if (retained.endRow < range.endRow) {
    bands.push({ ...range, startRow: retained.endRow + 1 })
  }
  return bands
}

/// One write for the whole overlay: Univer re-reads every cell of the
/// workbook after each content write, so a write per cell made a recalculated
/// column cost its length times the workbook.
export function applyPinnedOverlay(
  worksheet: UniverWorksheet,
  pinned: ReadonlyMap<string, PinnedClosureCell>,
  previousRange: IRange | undefined,
  range: IRange,
): void {
  const covers = (candidate: IRange, row: number, column: number): boolean =>
    row >= candidate.startRow &&
    row <= candidate.endRow &&
    column >= candidate.startColumn &&
    column <= candidate.endColumn
  const cells: Record<number, Record<number, ICellData>> = {}
  const bounds = { startRow: Infinity, endRow: -1, startColumn: Infinity, endColumn: -1 }
  for (const [key, cell] of pinned) {
    const [rowText, columnText] = key.split(':')
    const row = Number(rowText)
    const column = Number(columnText)
    if (!covers(range, row, column) && !(previousRange && covers(previousRange, row, column))) {
      continue
    }
    ;(cells[row] ??= {})[column] =
      cell.f !== undefined
        ? cachedFormulaCellData(cell.f, cell.v)
        : typeof cell.v === 'string' && cell.v !== ''
          ? { v: cell.v, t: CellValueType.STRING }
          : { v: cell.v ?? null }
    bounds.startRow = Math.min(bounds.startRow, row)
    bounds.endRow = Math.max(bounds.endRow, row)
    bounds.startColumn = Math.min(bounds.startColumn, column)
    bounds.endColumn = Math.max(bounds.endColumn, column)
  }
  if (bounds.endRow < 0) return
  worksheet
    .getRange(
      bounds.startRow,
      bounds.startColumn,
      bounds.endRow - bounds.startRow + 1,
      bounds.endColumn - bounds.startColumn + 1,
    )
    .setValues(cells)
}

export function applyJournalOverlay(
  worksheet: UniverWorksheet,
  journal: EditJournal,
  range: IRange,
): void {
  const sheetId = worksheet.getSheetId()
  const fills = journal.bulkConstantFills?.get(sheetId) ?? []
  for (const fill of fills) {
    const startRow = Math.max(range.startRow, fill.startRow)
    const endRow = Math.min(range.endRow, fill.endRow)
    const startColumn = Math.max(range.startColumn, fill.startColumn)
    const endColumn = Math.min(range.endColumn, fill.endColumn)
    if (startRow > endRow || startColumn > endColumn) continue
    const rows = endRow - startRow + 1
    const columns = endColumn - startColumn + 1
    const matrix = Array.from({ length: rows }, (_unused, rowOffset) =>
      Array.from({ length: columns }, (_unusedColumn, columnOffset) => {
        const result = bulkConstantFillValueAt(
          journal,
          sheetId,
          startRow + rowOffset,
          startColumn + columnOffset,
        )
        return result.found ? { v: result.value } : {}
      }),
    )
    worksheet.getRange(startRow, startColumn, rows, columns).setValues(matrix)
  }
  for (const entry of journalEntriesInRange(journal, sheetId, range)) {
    const cellRange = worksheet.getRange(entry.row, entry.column, 1, 1)
    if (entry.hasValue) {
      // Replayed rich/multiline docs need the same cell-font base as the
      // load path; the cell's composed style is already installed here.
      const baseFont = (): IStyleData =>
        fontTextStyleOf(worksheet.getSheet().getComposedCellStyle(entry.row, entry.column))
      if (entry.formula) cellRange.setValues([[{ f: entry.formula }]])
      else if (entry.value === null) cellRange.clearContent()
      else if (entry.rich && typeof entry.value === 'string') {
        cellRange.setValues([[{ p: toRichTextDocument(entry.value, [...entry.rich], baseFont()) }]])
      } else if (typeof entry.value === 'string' && entry.value.includes('\n')) {
        cellRange.setValues([[{ p: toRichTextDocument(entry.value, [], baseFont()) }]])
      } else cellRange.setValues([[{ v: entry.value }]])
    }
    // The set-range-values mutation merges style patches, so re-applying the
    // delta over the just-installed original reproduces the edited look.
    if (entry.styleReset) {
      cellRange.setValues([[{ s: null } as unknown as ICellData]])
    }
    const patch = journalStylePatch(entry)
    if (patch) cellRange.setValues([[{ s: patch as IStyleData }]])
    if (entry.style) {
      const flags = {
        ...(entry.style.protectionLocked === undefined
          ? {}
          : { [CELL_LOCKED_KEY]: entry.style.protectionLocked }),
        ...(entry.style.protectionHidden === undefined
          ? {}
          : { [CELL_HIDDEN_KEY]: entry.style.protectionHidden }),
      }
      if (Object.keys(flags).length > 0) {
        const existing = worksheet.getSheet().getCellRaw(entry.row, entry.column)?.custom
        cellRange.setValues([[{ custom: { ...existing, ...flags } }]])
      }
    }
  }
}

/// Formulas that use defined names (or external refs) recalculate as #NAME?
/// or blank while the engine races the name installation on open — Excel
/// shows the cached value instantly. Keep such cells cache-only (the formula
/// text still reaches the formula bar via formulaText).
/// #ERROR! is not Excel's: it is IronCalc's parse/evaluation failure, and a
/// file that carries it was polluted by an earlier save of that failure.
export const EXCEL_ERROR_LITERALS = new Set([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#SPILL!',
  '#CALC!',
  '#ERROR!',
])

/// Sidecar results that must not displace the file's cached value. #NAME?
/// flags a function IronCalc lacks. #ERROR! is IronCalc's own failure to
/// parse or evaluate — external-workbook references (`[1]Sheet1!A1`) are the
/// common source — and it cascades through every dependent, where Excel
/// keeps showing the last cached values (public issue 235). Locale-dependent
/// results the engine's en locale can never reproduce stay cached too.
export function engineResultKeepsCache(
  formatted: string,
  formulaText: string | undefined,
): boolean {
  if (formatted === '#NAME?' || formatted === '#ERROR!') return true
  return formulaText !== undefined && usesLocaleDependentFunction(formulaText)
}

/// The recalc overlay's verdict per cell. Before any edit, the file's cached
/// value is Excel's own result, so a blank or error result over a usable
/// cache is a capability gap, not news: IFERROR around a function the engine
/// lacks yields the fallback literal, and array-context idioms
/// (AGGREGATE/ROW division) collapse the same way. Once the user has edited,
/// a blank or error may be the true result of the new inputs.
export function recalcResultKeepsCache(
  formatted: string,
  formulaText: string | undefined,
  cached: string | number | boolean | null | undefined,
  hasEdits: boolean,
): boolean {
  if (engineResultKeepsCache(formatted, formulaText)) return true
  if (hasEdits) return false
  return (formatted === '' || EXCEL_ERROR_LITERALS.has(formatted)) && hasUsableCachedValue(cached)
}

type CachedFormulaValue = string | number | boolean | undefined

/// True when an engine value would replace a usable file-cached result with
/// something different. Only consulted on an incomplete-model run with no
/// session edits, where the cached value is Excel's own result: a clean
/// number equal to the cache confirms it, a differing one is a laundered
/// artifact of the gap (IFERROR over an unsupported precedent).
export function overlayBetraysCache(
  value: string | number | boolean | null | undefined,
  cached: CachedFormulaValue,
): boolean {
  if (!hasUsableCachedValue(cached)) return false
  if (value === null || value === undefined) return true
  return String(value) !== String(cached)
}

/// A cached formula value installed as bare `{ f, v }` lets Univer coerce
/// numeric-looking text ("1") into a number, which then picks up the cell's
/// numeric format — a [h]:mm cell rendered 24:00 where Excel shows 1.
export function cachedFormulaCellData(
  formula: string,
  value: string | number | boolean | null | undefined,
): { f: string; v?: string | number | boolean; t?: CellValueType } {
  if (value === null || value === undefined) return { f: formula }
  return typeof value === 'string'
    ? { f: formula, v: value, t: CellValueType.STRING }
    : { f: formula, v: value }
}

/// Functions whose result is minted in the author's locale — NUMBERSTRING's
/// numeral script (ko/ja files cache hangul/kanji numerals, the engine emits
/// zh), DOLLAR's currency symbol (₩/¥ vs the engine's $). Re-evaluation is
/// always wrong for a file authored elsewhere, so the cached value stays.
const LOCALE_DEPENDENT_FUNCTION = /(?:^|[^A-Z0-9_.])(?:NUMBERSTRING|DOLLAR)\s*\(/
export function usesLocaleDependentFunction(formula: string): boolean {
  const segments = formula.split('"')
  for (let index = 0; index < segments.length; index += 2) {
    if (LOCALE_DEPENDENT_FUNCTION.test((segments[index] ?? '').toUpperCase())) return true
  }
  return false
}

/// Whether a formula's cached <v> must be kept instead of recalculated:
/// Google-only, locale-dependent or unsupported functions, defined names and
/// table references. The verdict only applies when the cell has a cache — with
/// nothing to keep, the engine's attempt beats a blank cell (genoffice#2125).
const keepsCacheMemo = new Map<string, boolean>()

/// Window onto the running formula engine's function registry. Installed
/// once the Univer instance exists; without one every function counts as
/// supported, so the decision below degrades to its pre-probe behaviour.
export interface SupportedFunctionProbe {
  /// False until the engine has registered its builtins — the registry says
  /// nothing about support before that, so no verdict is memoised.
  readonly ready: () => boolean
  /// Whether the engine implements a function, by canonical name
  /// (uppercase, storage markers stripped).
  readonly supports: (name: string) => boolean
}

let supportedFunctionProbe: SupportedFunctionProbe | null = null

export function setSupportedFunctionProbe(probe: SupportedFunctionProbe | null): void {
  supportedFunctionProbe = probe
  // Verdicts memoised under the previous registry are stale.
  keepsCacheMemo.clear()
}

/// True when the formula calls a function the engine lacks. Recalculating
/// such a formula yields #NAME? — or, when the author wrapped the call in
/// IFERROR/ISERROR/IFNA/IFS/CHOOSE, the fallback literal (0, "") in place of
/// the true value. The file's cached <v> is Excel's own result: keep it.
function callsUnsupportedFunction(formula: string, probe: SupportedFunctionProbe): boolean {
  return extractFunctionNames(formula).some((name) => !probe.supports(name))
}

export function formulaKeepsCache(formula: string, hasCachedValue = true): boolean {
  let verdict = keepsCacheMemo.get(formula)
  if (verdict === undefined) {
    if (keepsCacheMemo.size > 20_000) keepsCacheMemo.clear()
    // Google Sheets exports unevaluable functions as
    // IFERROR(__xludf.DUMMYFUNCTION("..."), <literal>); recalculating turns
    // the float-repr literal (46235.0) into a string that numfmt skips.
    // The cached <v> IS the computed value — keep it, like Excel does.
    const probe = supportedFunctionProbe
    const registryReady = probe === null || probe.ready()
    verdict =
      formula.includes('__xludf.') ||
      usesLocaleDependentFunction(formula) ||
      containsUnresolvedNames(formula) ||
      (probe !== null && registryReady && callsUnsupportedFunction(formula, probe))
    // A verdict taken before the builtins landed would pin "supported" on
    // every function for the rest of the session.
    if (registryReady) keepsCacheMemo.set(formula, verdict)
  }
  return hasCachedValue && verdict
}

/// Per-cell verdict shared by the cell installer and collectArrayFollowers,
/// so a master and its followers never disagree. An array master (legacy CSE
/// or dynamic array) with a usable cache always keeps it, like Excel showing
/// the cached spill on open: the engine's array-context evaluation is
/// unreliable (AGGREGATE/ROW-division idioms collapse to the IFERROR
/// fallback), and a master re-spilling while a viewport install left its
/// followers holding cached values reports #SPILL!.
export function formulaCellKeepsCache(cell: {
  readonly formula?: string | undefined
  readonly arrayRef?: string | undefined
  readonly value?: string | number | boolean | null | undefined
}): boolean {
  if (!cell.formula) return false
  const usable = hasUsableCachedValue(cell.value)
  if (cell.arrayRef && usable) return true
  return formulaKeepsCache(cell.formula, usable)
}

/// A cached value worth keeping: present and not an error literal. An
/// error cache means the last writer could not evaluate the formula either
/// (LibreOffice caches #NAME? for functions it lacks) — nothing to preserve.
export function hasUsableCachedValue(value: string | number | boolean | null | undefined): boolean {
  if (value === null || value === undefined) return false
  return !(typeof value === 'string' && EXCEL_ERROR_LITERALS.has(value))
}

/// Excel never wraps non-text values: a too-wide number/date renders as a
/// one-line hash fill (####), so a wrap style on a numeric cell must not
/// change the line count or the row height. CLIP approximates that (the hash
/// fill itself is a separate numeric-overflow render feature). Formula cells
/// qualify on their cached numeric value: the engine could in principle
/// recompute one into text (which would then clip a line), but a wrapped
/// two-line number is the common, always-wrong case (prod ¥ amounts).
export function numericWrapOverride(value: unknown, wrapText: boolean | undefined): boolean {
  return typeof value === 'number' && wrapText === true
}

/// Excel ignores shrinkToFit once the cell wraps (the dialog greys it out),
/// and a formula's text is unknown in formula mode until the engine runs.
export function shrinkToFitApplies(
  style: WorkbookCellStyle | undefined,
  text: string,
  formulaPending: boolean,
): style is WorkbookCellStyle {
  return style?.shrinkToFit === true && !style.wrapText && text !== '' && !formulaPending
}

/// Excel renders a manual line break (Alt+Enter) as nothing when the cell
/// does not wrap: the lines join on one display line.
export function joinManualBreaks(value: string): string {
  return value.replace(/\r\n?|\n/g, '')
}

/// Effective wrapText for a cell without its own xf. A customFormat row xf is
/// the COMPLETE default xf for its unstyled cells — the column xf is not
/// consulted (same OOXML semantics the sidecar's row styleIndex guard
/// encodes) — otherwise the column xf applies.
export function inheritedWrapLookup(
  styles: readonly WorkbookCellStyle[],
  rows: WorkbookRangeResult['rows'],
  columnWidths: WorkbookFile['sheets'][number]['columnWidths'],
): (row: number, column: number) => boolean {
  const rowWrap = new Map<number, boolean>()
  for (const row of rows) {
    if (row.styleIndex === undefined) continue
    rowWrap.set(row.row, styles[row.styleIndex]?.wrapText === true)
  }
  const columnSpans = columnWidths
    .filter((span) => span.styleIndex !== undefined)
    .map((span) => ({
      start: span.startColumn,
      end: span.endColumn,
      wrap: styles[span.styleIndex as number]?.wrapText === true,
    }))
  return (row, column) => {
    const fromRow = rowWrap.get(row)
    if (fromRow !== undefined) return fromRow
    // Match createColumnData: overlapping <col> spans apply in file order, so
    // the last styled span covering the column decides.
    let wrap = false
    for (const span of columnSpans) {
      if (column >= span.start && column <= span.end) wrap = span.wrap
    }
    return wrap
  }
}

/// Rows Excel DOES auto-fit when opening a file: the row is in auto mode
/// (no customHeight — a cached ht alone does not opt out: Excel live-probes
/// re-fit ht="30" rows to 16pt on open), the sheet
/// default is not user-fixed (sheetFormatPr customHeight), the cached ht is
/// not a sub-default spacer, and at least one loaded cell wraps real text.
/// User-fixed heights keep their stored value verbatim (#884); numeric wrap
/// cells and no-wrap manual breaks never change the line count, so neither
/// counts.
export function wrapAutoFitRows(
  cells: WorkbookRangeResult['cells'],
  styles: readonly WorkbookCellStyle[],
  rows: WorkbookRangeResult['rows'],
  columnWidths: WorkbookFile['sheets'][number]['columnWidths'],
  defaultRowHeightFixed: boolean | undefined,
  defaultRowHeight: number | null | undefined,
  range: IRange,
  merges?: WorkbookRangeResult['merges'],
): number[] {
  return [
    ...wrapAutoFitCells(
      cells,
      styles,
      rows,
      columnWidths,
      defaultRowHeightFixed,
      defaultRowHeight,
      range,
      merges,
    ).keys(),
  ].sort((a, b) => a - b)
}

/// Same rule per cell: row -> columns of the wrap cells that qualify it.
export function wrapAutoFitCells(
  cells: WorkbookRangeResult['cells'],
  styles: readonly WorkbookCellStyle[],
  rows: WorkbookRangeResult['rows'],
  columnWidths: WorkbookFile['sheets'][number]['columnWidths'],
  defaultRowHeightFixed: boolean | undefined,
  defaultRowHeight: number | null | undefined,
  range: IRange,
  merges?: WorkbookRangeResult['merges'],
): Map<number, number[]> {
  const qualifying = new Map<number, number[]>()
  if (defaultRowHeightFixed) return qualifying
  const inheritedWrap = inheritedWrapLookup(styles, rows, columnWidths)
  // Excel never grows a row for a merged wrap cell, and measuring one at its
  // anchor column's width invents multi-line heights (a label anchored in a
  // hair-width column measures one character per line). Merge-covered cells
  // must not qualify their row.
  const mergedIntervals = new Map<number, Array<readonly [number, number]>>()
  for (const merge of merges ?? []) {
    for (let row = merge.startRow; row <= merge.endRow; row += 1) {
      if (row < range.startRow || row > range.endRow) continue
      let intervals = mergedIntervals.get(row)
      if (!intervals) {
        intervals = []
        mergedIntervals.set(row, intervals)
      }
      intervals.push([merge.startColumn, merge.endColumn])
    }
  }
  const inMerge = (row: number, column: number): boolean => {
    const intervals = mergedIntervals.get(row)
    if (!intervals) return false
    return intervals.some(([start, end]) => column >= start && column <= end)
  }
  const lockedHeights = new Set<number>()
  const defaultPt = defaultRowHeight ?? 15
  for (const row of rows) {
    if (row.customHeight || (row.height !== undefined && row.height < defaultPt)) {
      lockedHeights.add(row.row)
    }
  }
  for (const cell of cells) {
    if (cell.row < range.startRow || cell.row > range.endRow) continue
    if (cell.column < range.startColumn || cell.column > range.endColumn) continue
    if (lockedHeights.has(cell.row)) continue
    if (inMerge(cell.row, cell.column)) continue
    const style = cell.styleIndex === undefined ? undefined : styles[cell.styleIndex]
    const wraps = style ? style.wrapText === true : inheritedWrap(cell.row, cell.column)
    if (!wraps) continue
    const value = cell.value ?? ''
    if (typeof value !== 'string' || value === '') continue
    let columns = qualifying.get(cell.row)
    if (!columns) qualifying.set(cell.row, (columns = []))
    columns.push(cell.column)
  }
  return qualifying
}

/// Sub-intervals of [start, end] no interval in `covered` reaches.
export function coverageGaps(
  covered: WrapMeasureCoverage | undefined,
  start: number,
  end: number,
): Array<[number, number]> {
  const gaps: Array<[number, number]> = []
  let cursor = start
  for (const [from, to] of [...(covered ?? [])].sort((a, b) => a[0] - b[0])) {
    if (to < cursor) continue
    if (from > end) break
    if (from > cursor) gaps.push([cursor, from - 1])
    cursor = Math.max(cursor, to + 1)
    if (cursor > end) break
  }
  if (cursor <= end) gaps.push([cursor, end])
  return gaps
}

/// Rows whose qualifying wrap cells include a column no earlier measure of
/// that row has seen — a later column window bringing its own wrapped
/// labels into an already-fit row, never the same window re-patched.
export function wrapRowsOutsideCoverage(
  coverage: ReadonlyMap<number, WrapMeasureCoverage>,
  qualifyingCells: ReadonlyMap<number, readonly number[]>,
): number[] {
  const rows: number[] = []
  for (const [row, columns] of qualifyingCells) {
    const covered = coverage.get(row)
    const seen = (column: number): boolean =>
      covered !== undefined && covered.some(([from, to]) => column >= from && column <= to)
    if (!columns.every(seen)) rows.push(row)
  }
  return rows.sort((a, b) => a - b)
}

export function coverWrapRows(
  coverage: Map<number, WrapMeasureCoverage>,
  rows: readonly number[],
  startColumn: number,
  endColumn: number,
): void {
  for (const row of rows) {
    const covered = coverage.get(row) ?? []
    covered.push([startColumn, endColumn])
    coverage.set(row, covered)
  }
}

function wrapCoverage(state: LazyWorkbookState, sheetId: string): Map<number, WrapMeasureCoverage> {
  let coverage = state.measuredWrapRows.get(sheetId)
  if (!coverage) state.measuredWrapRows.set(sheetId, (coverage = new Map()))
  return coverage
}

/// Univer's AutoHeightController registers the auto-height interceptor only
/// when the lifecycle reaches Rendered; a measure dispatched before that
/// silently yields nothing. Loads race that stage on open, so early measures
/// queue here and flush when the stage arrives.
export interface WrapMeasureFromCells {
  cells: WorkbookRangeResult['cells']
  styles: readonly WorkbookCellStyle[]
  merges: WorkbookRangeResult['merges'] | undefined
  inheritedWrap: (row: number, column: number) => boolean
  defaultRowHeightPx: number
}

export interface PendingWrapMeasure {
  worksheet: UniverWorksheet
  rows: readonly number[]
  keepTaller: boolean
  /// Set when the rows fit from a chunk payload (measureWrapRowsFromCells).
  fromCells?: WrapMeasureFromCells
}

export const wrapMeasureGate: {
  ready: boolean
  runtime: UniverRuntime | null
  pending: PendingWrapMeasure[]
  deferred: Array<() => void>
} = { ready: false, runtime: null, pending: [], deferred: [] }

export function installWrapMeasureLifecycle(runtime: UniverRuntime): { dispose(): void } {
  wrapMeasureGate.ready = false
  wrapMeasureGate.runtime = runtime
  wrapMeasureGate.pending.length = 0
  wrapMeasureGate.deferred.length = 0
  preIndexMeasuredRows.clear()
  return runtime.univerAPI.addEvent(runtime.univerAPI.Event.LifeCycleChanged, (params) => {
    const { stage } = params as { stage: LifecycleStages }
    if (stage < LifecycleStages.Rendered || wrapMeasureGate.ready) return
    wrapMeasureGate.ready = true
    // Let the other lifecycle subscribers (the plugin hooks that create
    // AutoHeightController) run before the queued measures.
    setTimeout(() => {
      for (const item of wrapMeasureGate.pending.splice(0)) {
        if (item.fromCells) {
          measureWrapRowsFromCells(item.worksheet, item.rows, item.fromCells, item.keepTaller)
        } else {
          measureWrapAutoFitRows(item.worksheet, item.rows, item.keepTaller)
        }
      }
      for (const run of wrapMeasureGate.deferred.splice(0)) run()
    }, 0)
  })
}

/// Rows measured while the sidecar was still indexing (merges incomplete),
/// keyed `unitId:sheetId`. Only these are reset candidates once indexing
/// completes — clearing any other non-qualifying row would wipe legitimate
/// heights (a user autofit, or wrap cells outside the window's columns).
const preIndexMeasuredRows = new Map<string, Set<number>>()

export function trackPreIndexMeasuredRows(key: string, rows: readonly number[]): void {
  if (rows.length === 0) return
  let tracked = preIndexMeasuredRows.get(key)
  if (!tracked) {
    tracked = new Set()
    preIndexMeasuredRows.set(key, tracked)
  }
  for (const row of rows) tracked.add(row)
}

/// Consumes the tracked rows visible in this window. Rows that qualified only
/// without merge knowledge come back in `reset`. Rows that still qualify but
/// share a row with a merge come back in `remeasure`: their pre-index measure
/// ran before Univer knew the merge, so a multi-line merged cell was counted
/// at its anchor column's width — the row must be measured again now that the
/// merge skip applies. Rows untouched by merges were measured correctly and
/// drop out.
export function takeContaminatedRows(
  key: string,
  qualifyingWithoutMerges: readonly number[],
  qualifying: readonly number[],
  merges: WorkbookRangeResult['merges'] = [],
): { reset: number[]; remeasure: number[] } {
  const reset: number[] = []
  const remeasure: number[] = []
  const tracked = preIndexMeasuredRows.get(key)
  if (!tracked || tracked.size === 0) return { reset, remeasure }
  const stillQualified = new Set(qualifying)
  const inMergedRow = (row: number): boolean =>
    merges.some((merge) => row >= merge.startRow && row <= merge.endRow)
  for (const row of qualifyingWithoutMerges) {
    if (!tracked.delete(row)) continue
    if (!stillQualified.has(row)) reset.push(row)
    else if (inMergedRow(row)) remeasure.push(row)
  }
  return { reset, remeasure }
}

/// A wrap measure can run before the sheet's merges are known — the sidecar
/// publishes merges only when the whole part finishes parsing, while windowed
/// reads return as soon as their rows are indexed. Rows contaminated by such
/// a measure keep their absurd auto height forever: once the merges install,
/// the re-measure skips merged cells and yields nothing, so nothing corrects
/// the stored value. Once indexing is complete (merges final), clear the auto
/// height of every row in the window that no longer qualifies.
export function resetStaleWrapAutoHeights(
  runtime: UniverRuntime,
  unitId: string,
  worksheet: UniverWorksheet,
  candidates: readonly number[],
  rows: WorkbookRangeResult['rows'],
  defaultRowHeight: number | null | undefined,
): void {
  if (candidates.length === 0) return
  // Mirrors the lockedHeights rule in wrapAutoFitRows: a cached ht without
  // customHeight is still auto mode — such a row can carry a poisoned
  // measure too, and resets back to its stored file height. customHeight and
  // sub-default spacer heights stay verbatim.
  const defaultPt = defaultRowHeight ?? 15
  const locked = new Set<number>()
  for (const row of rows) {
    if (row.customHeight || (row.height !== undefined && row.height < defaultPt)) {
      locked.add(row.row)
    }
  }
  const resetRows = candidates.filter((row) => !locked.has(row))
  if (resetRows.length === 0) return
  // Purge these rows from measures still queued behind the Rendered gate:
  // the lifecycle flush would re-run the merge-less list and re-poison them.
  const sheetId = worksheet.getSheetId()
  const resetSet = new Set(resetRows)
  for (const [index, item] of wrapMeasureGate.pending.entries()) {
    if (item.worksheet.getSheetId() !== sheetId) continue
    wrapMeasureGate.pending[index] = {
      ...item,
      rows: item.rows.filter((row) => !resetSet.has(row)),
    }
  }
  const snapshot = worksheet.getSheet().getSnapshot()
  const rowData = snapshot.rowData as
    Record<number, { ah?: number; h?: number } | undefined> | undefined
  if (!rowData) return
  const stale: Array<{ row: number; autoHeight: undefined }> = []
  for (const row of resetRows) {
    if (rowData[row]?.ah === undefined) continue
    stale.push({ row, autoHeight: undefined })
  }
  if (stale.length === 0) return
  journalSuppression.active = true
  try {
    runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-worksheet-row-auto-height', {
      unitId,
      subUnitId: worksheet.getSheetId(),
      rowsAutoHeightInfo: stale,
    })
  } finally {
    journalSuppression.active = false
  }
}

/// Runs the user-autofit measurement channel over the qualifying rows. The
/// load gate must be DOWN (this is the one load-time measure Excel really
/// does); the undo/journal suppression stays up so opening a file neither
/// pollutes undo nor dirties the document. Univer's measure never shrinks a
/// row below the sheet default, so single-line wrap rows are untouched.
/// Excel fits a row over every cell in it, while Univer sees only the cells
/// resident at the time: `keepTaller` keeps a height an earlier window
/// measured when the current one (its cells since evicted) comes out
/// shorter. Only a measure that must correct a too-tall row turns it off.
export function measureWrapAutoFitRows(
  worksheet: UniverWorksheet,
  rowsToMeasure: readonly number[],
  keepTaller = true,
): void {
  if (rowsToMeasure.length === 0) return
  if (!wrapMeasureGate.ready) {
    wrapMeasureGate.pending.push({ worksheet, rows: rowsToMeasure, keepTaller })
    return
  }
  const before = keepTaller ? readAutoHeights(worksheet, rowsToMeasure) : new Map<number, number>()
  journalSuppression.active = true
  try {
    let start = rowsToMeasure[0] as number
    let previous = start
    for (const row of rowsToMeasure.slice(1)) {
      if (row === previous + 1) {
        previous = row
        continue
      }
      worksheet.setRowAutoHeight(start, previous - start + 1)
      start = row
      previous = row
    }
    worksheet.setRowAutoHeight(start, previous - start + 1)
  } finally {
    journalSuppression.active = false
  }
  if (before.size > 0) restoreTallerAutoHeights(worksheet, before)
}

/// Fits the rows from the chunk payload itself (wrap-row-height-batch) and
/// writes every height in one mutation; rows the measurer declines (rich
/// text, rotation) go through `measureWrapAutoFitRows`.
export function measureWrapRowsFromCells(
  worksheet: UniverWorksheet,
  rows: readonly number[],
  fromCells: WrapMeasureFromCells,
  keepTaller = true,
): void {
  if (rows.length === 0) return
  const runtime = wrapMeasureGate.runtime
  if (!wrapMeasureGate.ready || !runtime) {
    // Queued like the per-row measures so a stale-height reset can purge rows.
    wrapMeasureGate.pending.push({ worksheet, rows, keepTaller, fromCells })
    return
  }
  const fallbackRows = fitRowsFromCells(runtime, worksheet, rows, fromCells, keepTaller)
  measureWrapAutoFitRows(worksheet, fallbackRows, keepTaller)
}

/// The payload fit itself: measures with the font cache and writes the
/// heights through the row auto-height mutation, neither of which needs the
/// auto-height interceptor. Returns the rows it declined.
function fitRowsFromCells(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  rows: readonly number[],
  fromCells: WrapMeasureFromCells,
  keepTaller: boolean,
): readonly number[] {
  const sheet = worksheet.getSheet()
  const current = readAutoHeights(worksheet, rows)
  const { heights, fallbackRows } = batchWrapRowHeights(
    {
      ...fromCells,
      rows,
      columnWidthPx: (column) => sheet.getColumnWidth(column),
      currentAutoHeight: (row) => current.get(row),
      keepTaller,
    },
    createUniverWrapMeasurer(toUniverStyle),
  )
  if (heights.length > 0) {
    journalSuppression.active = true
    try {
      runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-worksheet-row-auto-height', {
        unitId: sheet.getUnitId(),
        subUnitId: worksheet.getSheetId(),
        rowsAutoHeightInfo: heights,
      })
    } finally {
      journalSuppression.active = false
    }
  }
  return fallbackRows
}

/// Print lays rows out at their stored heights, and a renderer that never
/// reaches Rendered (the hidden headless-export window never draws its first
/// frame) keeps every load-time wrap measure queued: the rows of wrapped text
/// print one line high and the text is cut. Runs the measures fitted from
/// chunk payloads now; the rows they decline, which need the interceptor,
/// stay queued for the stage. A no-op once the gate is open.
export function runPayloadWrapMeasuresNow(): void {
  const runtime = wrapMeasureGate.runtime
  if (wrapMeasureGate.ready || !runtime) return
  const waiting: PendingWrapMeasure[] = []
  for (const item of wrapMeasureGate.pending.splice(0)) {
    if (!item.fromCells) {
      waiting.push(item)
      continue
    }
    const declined = fitRowsFromCells(
      runtime,
      item.worksheet,
      item.rows,
      item.fromCells,
      item.keepTaller,
    )
    if (declined.length > 0) {
      waiting.push({ worksheet: item.worksheet, rows: declined, keepTaller: item.keepTaller })
    }
  }
  wrapMeasureGate.pending.push(...waiting)
}

function readAutoHeights(worksheet: UniverWorksheet, rows: readonly number[]): Map<number, number> {
  const heights = new Map<number, number>()
  // Optional chaining for unit-test worksheet doubles without a model.
  const rowData = (
    worksheet as {
      getSheet?: () => { getSnapshot?: () => { rowData?: Record<number, { ah?: number }> } }
    }
  )
    .getSheet?.()
    ?.getSnapshot?.()?.rowData
  if (!rowData) return heights
  for (const row of rows) {
    const ah = rowData[row]?.ah
    if (ah !== undefined) heights.set(row, ah)
  }
  return heights
}

function restoreTallerAutoHeights(worksheet: UniverWorksheet, before: Map<number, number>): void {
  const runtime = wrapMeasureGate.runtime
  if (!runtime) return
  const after = readAutoHeights(worksheet, [...before.keys()])
  const taller: Array<{ row: number; autoHeight: number }> = []
  for (const [row, autoHeight] of before) {
    if ((after.get(row) ?? 0) < autoHeight) taller.push({ row, autoHeight })
  }
  if (taller.length === 0) return
  journalSuppression.active = true
  try {
    runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-worksheet-row-auto-height', {
      unitId: worksheet.getSheet().getUnitId(),
      subUnitId: worksheet.getSheetId(),
      rowsAutoHeightInfo: taller,
    })
  } finally {
    journalSuppression.active = false
  }
}

function evictWorksheetCells(
  worksheet: UniverWorksheet,
  previousRange: IRange,
  freeze: PinnedPanes | null,
  pinnedKeys?: ReadonlySet<string>,
): void {
  // Frozen rows/columns stay visible while scrolling, so never evict them —
  // later viewport patches don't include them and they'd go blank. A split's
  // top and left panes are kept the same way, wherever their rows start.
  for (const part of unpinnedParts(previousRange, freeze)) {
    // Evict with a raw null-cell write, never clearContent()/clearFormat():
    // those facade calls run ClearSelectionContent/Format COMMANDS, whose
    // plugin interceptors apply user-level semantics to the CURRENT
    // SELECTION — conditional formatting strips the selected cells from
    // every rule, a rule-range rectangle decomposition that costs seconds
    // per eviction on wide rules and permanently fragments the rule
    // (genoffice#158). Eviction is internal bookkeeping; only cells move.
    // Engine-owned closure cells must survive the eviction ({} is a merge
    // no-op, so pinned cells stay untouched — clearing and re-installing a
    // formula re-dirties its whole dependency web).
    const clearRows = part.endRow - part.startRow + 1
    const clearColumns = part.endColumn - part.startColumn + 1
    const wipe: ICellData[][] = Array.from({ length: clearRows }, (_unused, rowOffset) =>
      Array.from({ length: clearColumns }, (_unusedColumn, columnOffset) =>
        pinnedKeys?.has(`${part.startRow + rowOffset}:${part.startColumn + columnOffset}`)
          ? {}
          : { v: null, f: null, si: null, p: null, s: null, t: null, custom: null },
      ),
    )
    worksheet.getRange(part.startRow, part.startColumn, clearRows, clearColumns).setValues(wipe)
  }
}

export function patchWorksheetRangeInner(
  worksheet: UniverWorksheet,
  previousRange: IRange | undefined,
  range: IRange,
  cells: WorkbookRangeResult['cells'],
  styles: readonly WorkbookCellStyle[],
  tables: WorkbookFile['sheets'][number]['tables'],
  pivotTables: WorkbookFile['sheets'][number]['pivotTables'],
  freeze: PinnedPanes | null,
  useFormulas: boolean,
  arrayFollowers?: ReadonlySet<string>,
  rowColStyleKeys?: ReadonlySet<string>,
  inheritedWrap?: (row: number, column: number) => boolean,
  pinnedKeys?: ReadonlySet<string>,
  hiddenRows?: HiddenRowsInfo,
): void {
  if (previousRange) evictWorksheetCells(worksheet, previousRange, freeze, pinnedKeys)
  const rows = range.endRow - range.startRow + 1
  const columns = range.endColumn - range.startColumn + 1
  const matrix: ICellData[][] = Array.from({ length: rows }, () =>
    Array.from({ length: columns }, () => ({})),
  )
  const overrideCells: Array<[number, number]> = []
  const centerAcrossEnds = centerContinuousRunEnds(cells, range, styles)
  for (const cell of cells) {
    if (
      cell.row < range.startRow ||
      cell.row > range.endRow ||
      cell.column < range.startColumn ||
      cell.column > range.endColumn
    ) {
      continue
    }
    // Engine-owned closure cell: leave the {} merge no-op in the matrix —
    // rewriting the formula would re-dirty its dependency web (r141).
    if (pinnedKeys?.has(`${cell.row}:${cell.column}`)) continue
    const keepsCache = useFormulas && formulaCellKeepsCache(cell)
    // A formula cell with no cached value must show blank — falling back to
    // the formula string would print it as literal text (r141 reopen: cache
    // mode painted "=A750+1" walls). The formula-string fallback survives
    // only for engine-installed cells, where displayValue is never painted.
    const displayValue =
      cell.value ?? (cell.formula ? (useFormulas && !keepsCache ? cell.formula : '') : '') ?? ''
    const row = matrix[cell.row - range.startRow]
    const style = cell.styleIndex === undefined ? undefined : styles[cell.styleIndex]
    // CSE array follower: its dead cached value would block the master's
    // spill with #SPILL!; keep the style, let the engine fill the content.
    // Clear explicitly — an earlier viewport install may have put the
    // cached value there, and a bare style patch would leave it.
    if (useFormulas && arrayFollowers?.has(`${cell.row}:${cell.column}`)) {
      if (row) {
        row[cell.column - range.startColumn] = {
          v: null,
          f: null,
          si: null,
          p: null,
          t: null,
          s: style ? toUniverStyle(style) : null,
          ...(style ? protectionCustom(style) : {}),
        }
        if (style && rowColStyleKeys?.size) {
          overrideCells.push([cell.row - range.startRow, cell.column - range.startColumn])
        }
      }
      continue
    }
    const multiline = typeof displayValue === 'string' && displayValue.includes('\n')
    // Excel honors manual line breaks only when the cell wraps; with wrap off
    // it renders the lines joined on a single line at the stored row height.
    // A cell xf is complete, so it alone decides; only xf-less cells inherit
    // wrap from the row/column default.
    const wrapsEffective = style
      ? style.wrapText === true
      : (inheritedWrap?.(cell.row, cell.column) ?? false)
    const joinLines = multiline && !wrapsEffective
    // Wrap inherited from a row/column default counts too: Excel never
    // wraps numbers regardless of where the wrap flag comes from.
    const numericNoWrap = numericWrapOverride(displayValue, wrapsEffective)
    // shrinkToFit: bake the reduced size into the cell style so both the
    // plain and rich render paths see it. Numbers shrink on their formatted
    // text like Excel (#### is only for cells without shrink). Formula cells
    // are skipped in formula mode — their display text isn't known until
    // the engine evaluates.
    const shrinkText =
      typeof displayValue === 'string'
        ? displayValue
        : typeof displayValue === 'number' &&
            style?.shrinkToFit &&
            !style.wrapText &&
            !(useFormulas && cell.formula)
          ? formatForMeasure(style.numberFormat, displayValue)
          : ''
    const shrinks = shrinkToFitApplies(style, shrinkText, Boolean(useFormulas && cell.formula))
    const shrinkScale = shrinks
      ? shrinkScaleFor(
          worksheet,
          cell.row,
          cell.column,
          // Joined manual breaks display as one line, so fit that line —
          // the widest fragment alone would under-shrink.
          joinLines ? joinManualBreaks(shrinkText) : shrinkText,
          style,
          cell.rich,
          centerAcrossEnds.get(cell.row)?.get(cell.column),
        )
      : 1
    const effectiveStyle =
      shrinkScale >= 1 || !style
        ? style
        : { ...style, fontSize: scaledFontSize(style.fontSize ?? 11, shrinkScale) }
    if (row) {
      row[cell.column - range.startColumn] = {
        // Explicit string typing: bare `v` lets Univer coerce numeric-looking
        // text ("007", phone numbers) into numbers.
        ...(cell.rich && typeof displayValue === 'string'
          ? {
              p: toRichTextDocument(
                joinLines ? joinManualBreaks(displayValue) : displayValue,
                joinLines
                  ? cell.rich.map((run) => ({ ...run, text: joinManualBreaks(run.text) }))
                  : cell.rich,
                cellFontTextStyle(effectiveStyle),
                shrinkScale,
              ),
              // Excel joins manual breaks only visually — CHAR(10) stays in
              // the stored value; keep v raw so formulas and copies see it.
              ...(joinLines ? { v: displayValue, t: CellValueType.STRING } : {}),
            }
          : useFormulas && cell.formula && !keepsCache
            ? // No cached value: leave v unset so the engine computes instead
              // of showing the formula text as a literal. An error-literal
              // cache means the last writer could not evaluate the formula
              // (LibreOffice caches #NAME? for functions it lacks) — drop it
              // too, so the engine recomputes like Excel does on open.
              // Plain-arithmetic formulas also recompute: the engine handles
              // them at full parity, and Excel's own recalc-on-open shows
              // #VALUE! where a stale cache still holds a number (comma-
              // decimal text summed before the cells went text). Array
              // masters with a usable cache never reach here (keepsCache).
              cell.value === null ||
              cell.value === undefined ||
              (typeof cell.value === 'string' && EXCEL_ERROR_LITERALS.has(cell.value)) ||
              isPlainArithmeticFormula(cell.formula)
              ? { f: cell.formula }
              : cachedFormulaCellData(cell.formula, cell.value)
            : typeof displayValue === 'string' && joinLines
              ? // Excel joins manual breaks only visually — CHAR(10) stays in
                // the stored value. Render the joined line through the doc
                // model and keep v raw for formulas, edits, and copies.
                {
                  v: displayValue,
                  t: CellValueType.STRING,
                  p: toRichTextDocument(
                    joinManualBreaks(displayValue),
                    [],
                    cellFontTextStyle(effectiveStyle),
                  ),
                }
              : typeof displayValue === 'string' && multiline
                ? // Bare `v` renders only the first line; the doc model keeps all.
                  { p: toRichTextDocument(displayValue, [], cellFontTextStyle(effectiveStyle)) }
                : typeof displayValue === 'string' && displayValue !== ''
                  ? { v: displayValue, t: CellValueType.STRING }
                  : displayValue === ''
                    ? cell.value === ''
                      ? // A real empty-string value (shared string / inlineStr
                        // ''): keep it a STRING so copies and saves carry it —
                        // Excel keeps such cells non-blank (=ref returns '',
                        // =ref+1 is #VALUE!, COUNTA counts it).
                        { v: '', t: CellValueType.STRING }
                      : // Style-only cells (`<c r="B3" s="170"/>`, value null):
                        // `v: ''` would make them empty STRINGS, and a formula
                        // referencing one then returns '' where Excel returns 0
                        // (a serial-0 date shows 1900/1/0, a plain 0 shows 0 —
                        // not blank). `v: null` clears any earlier value and
                        // keeps them value-less.
                        { v: null }
                    : { v: displayValue }),
        ...(effectiveStyle || numericNoWrap
          ? {
              s: {
                // Hyperlinked cells keep the file's own font: Excel styles a
                // link via the cell xf, so injecting blue/underline here
                // overrode plain-styled links.
                ...(effectiveStyle ? toUniverStyle(effectiveStyle) : {}),
                ...(numericNoWrap ? { tb: WrapStrategy.CLIP } : {}),
              },
            }
          : {}),
        ...installCustom(shrinks && typeof displayValue === 'number', effectiveStyle),
      }
      // Only cells with their own xf override row/col defaults.
      if (effectiveStyle && rowColStyleKeys?.size) {
        overrideCells.push([cell.row - range.startRow, cell.column - range.startColumn])
      }
    }
  }
  applyTableBanding(matrix, range, tables, hiddenRows)
  applyPivotStyling(matrix, range, pivotTables)
  // Bake the row/col-default overrides only after banding: the table/pivot
  // stripes treat any present bg/cl as the cell's own and must see the raw
  // xf, and a stripe fill they add counts as explicit (never overridden).
  for (const [rowIndex, columnIndex] of overrideCells) {
    const s = matrix[rowIndex]?.[columnIndex]?.s
    if (s && typeof s === 'object') {
      withRowColOverrides(s as IStyleData, rowColStyleKeys, styles[0])
    }
  }
  // No blanket auto-height sweep here: rows with a stored ht (or a fixed
  // sheet default) render verbatim like Excel; the caller raises
  // loadAutoHeightSuppression so the SetRangeValues interceptor stays quiet.
  // The one measure Excel really performs on open — auto rows with wrapped
  // text — runs afterwards via measureWrapAutoFitRows.
  worksheet.getRange(range.startRow, range.startColumn, rows, columns).setValues(matrix)
}

/// True only for a real fill: unfilled xfs carry the bg empty-rgb sentinel
/// (see toUniverStyle), which must not read as "baked fill".
function styleHasFill(style: IStyleData): boolean {
  return Boolean((style.bg as { rgb?: string } | null | undefined)?.rgb)
}

/// Approximates Excel table styles (header band + row stripes) for cells that
/// carry no explicit fill of their own.
export function applyTableBanding(
  matrix: ICellData[][],
  range: IRange,
  tables: WorkbookFile['sheets'][number]['tables'],
  hiddenRows?: HiddenRowsInfo,
): void {
  for (const table of tables) {
    const rowStart = Math.max(range.startRow, table.range.startRow)
    const rowEnd = Math.min(range.endRow, table.range.endRow)
    const columnStart = Math.max(range.startColumn, table.range.startColumn)
    const columnEnd = Math.min(range.endColumn, table.range.endColumn)
    if (rowStart > rowEnd || columnStart > columnEnd) continue
    // A name-less tableStyleInfo is Excel's style "None": paint nothing.
    if (!table.styleName && !table.headerFill && !table.headerFontColor && !table.stripeFill) {
      continue
    }
    // Colors are resolved sidecar-side from the workbook's real theme accents
    // (Light/Medium/Dark variant rules) or the file's custom <tableStyle>
    // dxfs; the literals are a last-resort fallback.
    const headerFill = table.headerFill
    const headerFont = table.headerFontColor ?? '#FFFFFF'
    // No stripe color means the style genuinely has none (custom styles
    // without band dxfs, Light 8-14) — a fallback would invent banding.
    const stripeFill = table.stripeFill
    const dataStartRow = table.range.startRow + table.headerRowCount
    const totalsStartRow = table.range.endRow - (table.totalsRowCount ?? 0) + 1
    // A live autoFilter makes Excel re-rank the stripes by VISIBLE row order
    // (a filtered Light19 ref alternates across the hidden gaps); manually
    // hidden rows keep the physical banding, so only filtered tables re-rank.
    // The scan needs full hidden knowledge from the table's top: past the
    // streamed coverage an absent row is merely unknown, not visible.
    let visibleParity: Map<number, number> | undefined
    const scanEnd = Math.min(rowEnd, totalsStartRow - 1)
    if (
      table.filterActive &&
      table.showRowStripes &&
      hiddenRows &&
      hiddenRows.rows.size > 0 &&
      scanEnd <= hiddenRows.coveredThrough
    ) {
      visibleParity = new Map()
      let ordinal = 0
      for (let row = dataStartRow; row <= scanEnd; row += 1) {
        if (hiddenRows.rows.has(row)) continue
        if (row >= rowStart) visibleParity.set(row, ordinal % 2)
        ordinal += 1
      }
    }
    for (let row = rowStart; row <= rowEnd; row += 1) {
      const isHeader = row < dataStartRow
      const isTotals = !isHeader && row >= totalsStartRow
      // Excel's firstRowStripe covers the FIRST data row (ref: Medium9 shades
      // data row 1 with #B8CCE4), then alternates with secondRowStripe.
      const rowParity = visibleParity?.get(row) ?? (row - dataStartRow) % 2
      const isStripe = !isHeader && !isTotals && table.showRowStripes && rowParity === 0
      const secondStripeFill =
        !isHeader && !isTotals && table.showRowStripes && rowParity === 1
          ? table.secondRowStripeFill
          : undefined
      for (let column = columnStart; column <= columnEnd; column += 1) {
        const cell = matrix[row - range.startRow]?.[column - range.startColumn]
        if (!cell) continue
        let style = (cell.s ?? {}) as IStyleData
        const hasCustomBorders =
          table.wholeTableBorderColor !== undefined ||
          table.innerHorizontalBorderColor !== undefined ||
          table.innerVerticalBorderColor !== undefined ||
          table.headerBottomBorderColor !== undefined
        if (table.borderColor || hasCustomBorders || (isTotals && table.totalRowBorderColor)) {
          const edges: IStyleData['bd'] = {}
          if (table.borderColor) {
            if (row === table.range.startRow) {
              edges.t = { s: BorderStyleTypes.MEDIUM, cl: { rgb: table.borderColor } }
            }
            if (isHeader && row === dataStartRow - 1) {
              edges.b = { s: BorderStyleTypes.THIN, cl: { rgb: table.borderColor } }
            }
            if (row === table.range.endRow) {
              edges.b = { s: BorderStyleTypes.MEDIUM, cl: { rgb: table.borderColor } }
            }
          }
          // Custom wholeTable dxf borders: inner grid first, the header rule
          // over it, the outline last — later edges win shared boundaries.
          if (table.innerHorizontalBorderColor && row < table.range.endRow) {
            edges.b = {
              s: mapBorderStyle(table.innerHorizontalBorderStyle ?? 'thin'),
              cl: { rgb: table.innerHorizontalBorderColor },
            }
          }
          if (table.innerVerticalBorderColor && column < table.range.endColumn) {
            edges.r = {
              s: mapBorderStyle(table.innerVerticalBorderStyle ?? 'thin'),
              cl: { rgb: table.innerVerticalBorderColor },
            }
          }
          if (table.headerBottomBorderColor && isHeader && row === dataStartRow - 1) {
            edges.b = {
              s: mapBorderStyle(table.headerBottomBorderStyle ?? 'thin'),
              cl: { rgb: table.headerBottomBorderColor },
            }
          }
          if (table.wholeTableBorderColor) {
            const outline = {
              s: mapBorderStyle(table.wholeTableBorderStyle ?? 'thin'),
              cl: { rgb: table.wholeTableBorderColor },
            }
            if (row === table.range.startRow) edges.t = outline
            if (row === table.range.endRow) edges.b = outline
            if (column === table.range.startColumn) edges.l = outline
            if (column === table.range.endColumn) edges.r = outline
          }
          if (isTotals && row === totalsStartRow && table.totalRowBorderColor) {
            edges.t = {
              s: mapBorderStyle(table.totalRowBorderStyle ?? 'thin'),
              cl: { rgb: table.totalRowBorderColor },
            }
          }
          if (edges.t || edges.b || edges.l || edges.r) {
            cell.s = { ...style, bd: { ...(style.bd ?? {}), ...edges } }
            style = cell.s as IStyleData
          }
        }
        if (isHeader) {
          const fontColor =
            column === table.range.startColumn && table.firstHeaderCellFontColor
              ? table.firstHeaderCellFontColor
              : headerFill
                ? headerFont
                : (table.headerFontColor ?? '#333333')
          if (styleHasFill(style)) {
            // Baked header fill: keep it, but a default-black font still takes
            // the style's header font (Excel lets table-style text win over
            // the automatic color).
            const cellFont = (style.cl as { rgb?: string } | undefined)?.rgb
            if (headerFill && (!cellFont || cellFont === '#000000')) {
              cell.s = { ...style, cl: { rgb: fontColor }, bl: BooleanNumber.TRUE }
            }
            continue
          }
          // An explicit non-automatic cell font color survives the table
          // style (Book1_custom's red "Names" header).
          const explicitFont = (style.cl as { rgb?: string } | undefined)?.rgb
          cell.s = {
            ...style,
            ...(headerFill ? { bg: { rgb: headerFill } } : {}),
            ...(explicitFont && explicitFont !== '#000000' ? {} : { cl: { rgb: fontColor } }),
            bl: BooleanNumber.TRUE,
          }
          continue
        }
        if (styleHasFill(style)) continue
        if (isTotals) {
          cell.s = {
            ...style,
            ...(table.totalRowFill ? { bg: { rgb: table.totalRowFill } } : {}),
            ...(table.totalRowFontColor ? { cl: { rgb: table.totalRowFontColor } } : {}),
            bl: BooleanNumber.TRUE,
          }
          continue
        }
        // Band precedence below header/totals: first/last column emphasis,
        // then row stripes, then column stripes, then the whole-table fill.
        const isFirstColumn = column === table.range.startColumn && table.firstColumnFill
        const isLastColumn = column === table.range.endColumn && table.lastColumnFill
        const columnStripeFill = table.showColumnStripes
          ? (column - table.range.startColumn) % 2 === 0
            ? table.columnStripeFill
            : table.secondColumnStripeFill
          : undefined
        const fill = isFirstColumn
          ? table.firstColumnFill
          : isLastColumn
            ? table.lastColumnFill
            : ((isStripe ? stripeFill : undefined) ??
              secondStripeFill ??
              columnStripeFill ??
              table.wholeTableFill)
        if (fill) {
          // Dark families set a body text color; a default-black font yields
          // to it (explicit cell colors survive, mirroring the header rule).
          const cellFont = (style.cl as { rgb?: string } | undefined)?.rgb
          const fontPatch =
            table.bodyFontColor && (!cellFont || cellFont === '#000000')
              ? { cl: { rgb: table.bodyFontColor } }
              : {}
          cell.s = { ...style, bg: { rgb: fill }, ...fontPatch }
        }
      }
    }
  }
}

/// One pivot style band: an absent value inherits the band below it.
interface PivotBand {
  fill?: string | undefined
  fontColor?: string | undefined
  bold?: boolean | undefined
}

/// Excel keeps pivot styling out of cell xfs entirely; paint the style bands
/// resolved sidecar-side from pivotTableStyleInfo (calibrated against Excel
/// for Mac: genoffice-sample/sheets/calib/pivot-style-truths.json).
///
/// Precedence, lowest first: wholeTable, row stripe, column stripe,
/// firstColumn (row-label columns), subheading / subtotal, header (+ the
/// first header cell), grand-total row. Row stripes count from firstDataRow
/// over every body row (subheadings and subtotals included; a band with its
/// own fill covers them); column stripes count from firstDataCol and skip
/// the header rows. Row kinds come from the sidecar's `rowKinds`; without
/// them the rows are plain data with the last one the grand total.
/// Whether a block overlaps a table or pivot output range, whose banding
/// paints blank cells and so needs the dense install even without cells.
/// The install writes a dense matrix over its range, so a preload block is
/// installed only over the box its cells, hyperlinks, merges and table
/// banding span: a column of styled blanks below the data costs one column
/// per block, not the whole block, and an empty block installs nothing.
/// Merges count whole so the write never cuts through one.
export function preloadInstallRange(
  block: IRange,
  cells: ReadonlyArray<{ readonly row: number; readonly column: number }>,
  hyperlinks: ReadonlyArray<{ readonly row: number; readonly column: number }>,
  merges: readonly IRange[],
  tables: WorkbookFile['sheets'][number]['tables'],
  pivotTables: WorkbookFile['sheets'][number]['pivotTables'],
): IRange | null {
  let box: IRange | null = null
  const extend = (startRow: number, endRow: number, startColumn: number, endColumn: number) => {
    const sr = Math.max(startRow, block.startRow)
    const er = Math.min(endRow, block.endRow)
    const sc = Math.max(startColumn, block.startColumn)
    const ec = Math.min(endColumn, block.endColumn)
    if (sr > er || sc > ec) return
    box = box
      ? {
          startRow: Math.min(box.startRow, sr),
          endRow: Math.max(box.endRow, er),
          startColumn: Math.min(box.startColumn, sc),
          endColumn: Math.max(box.endColumn, ec),
        }
      : { startRow: sr, endRow: er, startColumn: sc, endColumn: ec }
  }
  for (const cell of cells) extend(cell.row, cell.row, cell.column, cell.column)
  for (const link of hyperlinks) extend(link.row, link.row, link.column, link.column)
  for (const merge of merges) {
    extend(merge.startRow, merge.endRow, merge.startColumn, merge.endColumn)
  }
  for (const table of tables) {
    extend(table.range.startRow, table.range.endRow, table.range.startColumn, table.range.endColumn)
  }
  for (const pivot of pivotTables) {
    try {
      const area = parseRange(pivot.outputRef)
      extend(area.startRow, area.endRow, area.startColumn, area.endColumn)
    } catch {
      // unparsable output ref: nothing to band
    }
  }
  return box
}

export function applyPivotStyling(
  matrix: ICellData[][],
  range: IRange,
  pivotTables: WorkbookFile['sheets'][number]['pivotTables'],
): void {
  for (const pivot of pivotTables) {
    // Fills imply a named style; the extra checks keep stale sidecars working.
    if (!pivot.styled && !pivot.headerFill && !pivot.wholeTableFill && !pivot.stripeFill) continue
    let bounds: ReturnType<typeof parseRange>
    try {
      bounds = parseRange(pivot.outputRef)
    } catch {
      continue
    }
    const headerEndRow = bounds.startRow + (pivot.firstDataRow ?? 1) - 1
    const firstDataColumn = bounds.startColumn + (pivot.firstDataCol ?? 1)
    const rowGrandTotals = pivot.rowGrandTotals ?? true
    const rowKinds = pivot.rowKinds ?? ''
    const rowStart = Math.max(range.startRow, bounds.startRow)
    const rowEnd = Math.min(range.endRow, bounds.endRow)
    const columnStart = Math.max(range.startColumn, bounds.startColumn)
    const columnEnd = Math.min(range.endColumn, bounds.endColumn)
    // An absent bold flag inherits (the calibrated palettes spell out every
    // band that is bold); only a style the sidecar could not resolve (custom
    // name, stale binary) falls back to bold header and grand-total rows.
    const resolved =
      pivot.headerBold !== undefined ||
      pivot.totalRowBold !== undefined ||
      pivot.headerFill !== undefined ||
      pivot.wholeTableFill !== undefined
    const fallbackBold = resolved ? undefined : true
    const wholeTable: PivotBand = {
      fill: pivot.wholeTableFill,
      fontColor: pivot.wholeTableFontColor,
    }
    const firstColumn: PivotBand = { fill: pivot.firstColumnFill, bold: pivot.firstColumnBold }
    const header: PivotBand = {
      fill: pivot.headerFill,
      fontColor: pivot.headerFontColor,
      bold: pivot.headerBold ?? fallbackBold,
    }
    const firstHeaderCell: PivotBand = {
      fontColor: pivot.firstHeaderCellFontColor,
      bold: pivot.firstHeaderCellBold,
    }
    const rowBands: Record<string, PivotBand | undefined> = {
      s: {
        fill: pivot.subheadingFill,
        fontColor: pivot.subheadingFontColor,
        bold: pivot.subheadingBold,
      },
      S: {
        fill: pivot.subheading2Fill,
        fontColor: pivot.subheading2FontColor,
        bold: pivot.subheading2Bold,
      },
      t: {
        fill: pivot.subtotalFill,
        fontColor: pivot.subtotalFontColor,
        bold: pivot.subtotalBold,
      },
      g: {
        fill: pivot.totalRowFill,
        fontColor: pivot.totalRowFontColor,
        bold: pivot.totalRowBold ?? fallbackBold,
      },
    }
    for (let row = rowStart; row <= rowEnd; row += 1) {
      const isHeader = row <= headerEndRow
      const rowOffset = row - headerEndRow - 1
      const kind = isHeader
        ? 'h'
        : (rowKinds[rowOffset] ?? (rowGrandTotals && row === bounds.endRow ? 'g' : 'd'))
      const rowStripe = isHeader
        ? undefined
        : rowOffset % 2 === 0
          ? pivot.stripeFill
          : pivot.secondRowStripeFill
      const rowBand = rowBands[kind]
      for (let column = columnStart; column <= columnEnd; column += 1) {
        const cell = matrix[row - range.startRow]?.[column - range.startColumn]
        if (!cell) continue
        const isFirstColumn = column < firstDataColumn
        const columnStripe =
          isHeader || isFirstColumn
            ? undefined
            : (column - firstDataColumn) % 2 === 0
              ? pivot.columnStripeFill
              : pivot.secondColumnStripeFill
        const layers: (PivotBand | undefined)[] = [
          wholeTable,
          { fill: rowStripe },
          { fill: columnStripe },
          isFirstColumn ? firstColumn : undefined,
          rowBand,
          isHeader ? header : undefined,
          isHeader && row === bounds.startRow && column === bounds.startColumn
            ? firstHeaderCell
            : undefined,
        ]
        let fill: string | undefined
        let fontColor: string | undefined
        let bold = false
        for (const layer of layers) {
          if (!layer) continue
          if (layer.fill !== undefined) fill = layer.fill
          if (layer.fontColor !== undefined) fontColor = layer.fontColor
          if (layer.bold !== undefined) bold = layer.bold
        }
        if (!fill && !fontColor && !bold) continue
        const style = (cell.s ?? {}) as IStyleData
        // Explicit cell fills and non-black font colors survive the band.
        const cellFont = (style.cl as { rgb?: string } | undefined)?.rgb
        const paintFill = fill && !styleHasFill(style)
        const paintFont = fontColor && (!cellFont || cellFont === '#000000')
        if (!paintFill && !paintFont && !bold) continue
        cell.s = {
          ...style,
          ...(paintFill ? { bg: { rgb: fill } } : {}),
          ...(paintFont ? { cl: { rgb: fontColor } } : {}),
          ...(bold ? { bl: BooleanNumber.TRUE } : {}),
        }
      }
    }
  }
}

/// The cell xf's font as a text style — the base a rich-text document
/// inherits. Univer applies a cell's `s` font only to plain `v` cells; a `p`
/// document renders purely from its textRuns, so runs without explicit
/// formatting must carry the cell font themselves (Excel semantics: a run
/// without rPr uses the cell font).
export function cellFontTextStyle(style: WorkbookCellStyle | undefined): IStyleData {
  if (!style) return {}
  return {
    ...(style.fontFamily ? { ff: escapeCssLeadingDigit(style.fontFamily) } : {}),
    ...(style.fontSize ? { fs: style.fontSize } : {}),
    ...(style.bold ? { bl: BooleanNumber.TRUE } : {}),
    ...(style.italic ? { it: BooleanNumber.TRUE } : {}),
    ...(style.underline
      ? {
          ul: {
            s: BooleanNumber.TRUE,
            ...(style.underlineStyle === 'double' || style.underlineStyle === 'doubleAccounting'
              ? { t: 10 }
              : {}),
          },
        }
      : {}),
    ...(style.strikethrough ? { st: { s: BooleanNumber.TRUE } } : {}),
    ...(style.vertAlign ? { va: baselineOffsetOf(style.vertAlign) } : {}),
    ...(style.fontColor ? { cl: { rgb: style.fontColor } } : {}),
  }
}

export function baselineOffsetOf(vertAlign: 'superscript' | 'subscript'): BaselineOffset {
  return vertAlign === 'subscript' ? BaselineOffset.SUBSCRIPT : BaselineOffset.SUPERSCRIPT
}

/// The font subset of an already-composed Univer style — the rich-document
/// base for journal-replayed cells, whose family is already CSS-escaped.
export function fontTextStyleOf(s: IStyleData | null | undefined): IStyleData {
  if (!s) return {}
  return {
    ...(s.ff ? { ff: s.ff } : {}),
    ...(s.fs ? { fs: s.fs } : {}),
    ...(s.bl ? { bl: s.bl } : {}),
    ...(s.it ? { it: s.it } : {}),
    ...(s.ul?.s
      ? { ul: { s: BooleanNumber.TRUE, ...(s.ul.t !== undefined ? { t: s.ul.t } : {}) } }
      : {}),
    ...(s.st?.s ? { st: { s: BooleanNumber.TRUE } } : {}),
    ...(s.va ? { va: s.va } : {}),
    ...(s.cl?.rgb ? { cl: { rgb: s.cl.rgb } } : {}),
  }
}

/// Guards the float underflow in size * (shrunk / measured): 9 * (6/9)
/// is 5.999…, which must floor to 6, not 5.
function scaledFontSize(size: number, scale: number): number {
  return Math.max(1, Math.floor(size * scale + 1e-6))
}

/// Excel shrink-to-fit: scale the font down until the widest line fits the
/// column (never wraps, never enlarges). Integer result — Univer ceils
/// fractional font sizes, which would overflow again. Excel keeps shrinking
/// as far as needed; clamp at 1pt to stay renderable.
export function shrinkToFitFontSize(
  text: string,
  fontSize: number,
  availablePx: number,
  measure: (line: string) => number,
): number | null {
  if (!(availablePx > 0)) return null
  let widest = 0
  for (const line of text.split(/\r\n|[\r\n]/)) widest = Math.max(widest, measure(line))
  if (!(widest > availablePx)) return null
  return Math.max(1, Math.floor((fontSize * availablePx) / widest))
}

/// centerContinuous anchors (content cells) → last column of their run: the
/// trailing BLANK cells sharing the alignment, up to the next content cell
/// or differently-aligned cell; single-cell runs are omitted. Only the
/// open-time shrink-to-fit budget reads it: the painter finds the run itself.
export function centerContinuousRunEnds(
  cells: WorkbookRangeResult['cells'],
  range: IRange,
  styles: readonly WorkbookCellStyle[],
): Map<number, Map<number, number>> {
  const content = new Map<number, Map<number, boolean>>()
  for (const cell of cells) {
    if (
      cell.row < range.startRow ||
      cell.row > range.endRow ||
      cell.column < range.startColumn ||
      cell.column > range.endColumn
    ) {
      continue
    }
    const style = cell.styleIndex === undefined ? undefined : styles[cell.styleIndex]
    if (style?.horizontalAlignment !== 'centerContinuous') continue
    let rowRuns = content.get(cell.row)
    if (!rowRuns) content.set(cell.row, (rowRuns = new Map()))
    rowRuns.set(cell.column, (cell.value != null && cell.value !== '') || Boolean(cell.formula))
  }
  const ends = new Map<number, Map<number, number>>()
  for (const [row, rowRuns] of content) {
    for (const [column, hasContent] of rowRuns) {
      if (!hasContent) continue
      let end = column
      while (rowRuns.get(end + 1) === false) end += 1
      if (end === column) continue
      let rowEnds = ends.get(row)
      if (!rowEnds) ends.set(row, (rowEnds = new Map()))
      rowEnds.set(column, end)
    }
  }
  return ends
}

/// Shrink factor (≤1) for a shrinkToFit cell; 1 when the text already fits.
/// Rich runs are approximated with the cell font at the largest size in play
/// — per-run measurement isn't worth it for a fit heuristic.
function shrinkScaleFor(
  worksheet: UniverWorksheet,
  row: number,
  column: number,
  text: string,
  style: WorkbookCellStyle,
  runs?: readonly WorkbookRichRun[],
  centerAcrossEnd?: number,
): number {
  const sheet = worksheet.getSheet()
  // The budget is the merge span's total width, or the centerContinuous run
  // the text centers across; only the anchor carries the text (covered
  // cells have nothing to shrink).
  const merge = sheet.getMergedCell(row, column)
  if (merge && (row !== merge.startRow || column !== merge.startColumn)) return 1
  let cellWidth = 0
  const endColumn = merge?.endColumn ?? centerAcrossEnd ?? column
  for (let c = merge?.startColumn ?? column; c <= endColumn; c += 1) {
    cellWidth += sheet.getColumnWidth(c)
  }
  const measureSize = Math.max(style.fontSize ?? 11, ...(runs ?? []).map((run) => run.size ?? 0))
  const { fontString } = getFontStyleString({ ...cellFontTextStyle(style), fs: measureSize })
  // 2+2 cell padding plus 1px blur offset (matches the #### rule), plus the
  // indent's left padding.
  const available = cellWidth - 5 - (style.indent ? style.indent * INDENT_STEP_PX : 0)
  const shrunk = shrinkToFitFontSize(text, measureSize, available, (line) =>
    line === '' ? 0 : FontCache.getMeasureText(line, fontString).width,
  )
  return shrunk === null ? 1 : shrunk / measureSize
}

/// A run with any explicit formatting came from an rPr, which is
/// authoritative for its boolean flags; a bare run inherits the cell font.
function runHasFormatting(run: WorkbookRichRun): boolean {
  return (
    run.bold ||
    run.italic ||
    run.underline ||
    run.underlineStyle !== undefined ||
    run.strikethrough ||
    run.color !== undefined ||
    run.size !== undefined ||
    run.family !== undefined ||
    run.vertAlign !== undefined
  )
}

export function toRichTextDocument(
  text: string,
  runs: readonly WorkbookRichRun[] = [],
  // The cell font (cellFontTextStyle / fontTextStyleOf) — Univer applies a
  // cell's `s` font only to plain `v` cells, so a rich document's runs must
  // carry it themselves.
  base: IStyleData = {},
  // shrinkToFit factor (≤1): run-level sizes must scale along with the cell
  // font, or an rPr-sized run would keep overflowing the shrunken cell.
  fontScale = 1,
): ICellData['p'] {
  // Excel stores hard line breaks as CRLF (or bare \n); Univer's paragraph
  // break is a single \r — an unnormalized \r\n would leave a phantom empty
  // paragraph behind every break.
  const normalize = (value: string): string => value.replace(/\r\n?/g, '\n')
  const normalized = normalize(text)
  const hasBase = Object.keys(base).length > 0
  const textRuns = []
  let cursor = 0
  for (const run of runs) {
    const end = cursor + normalize(run.text).length
    textRuns.push({
      st: cursor,
      ed: end,
      ts: runHasFormatting(run)
        ? {
            ...base,
            ...(run.family ? { ff: escapeCssLeadingDigit(run.family) } : {}),
            ...(run.size ? { fs: scaledFontSize(run.size, fontScale) } : {}),
            bl: run.bold ? BooleanNumber.TRUE : BooleanNumber.FALSE,
            it: run.italic ? BooleanNumber.TRUE : BooleanNumber.FALSE,
            // Univer TextDecoration.DOUBLE = 10; the accounting variants read
            // double too (Excel draws them double over a wider line span).
            ul: {
              s: run.underline ? BooleanNumber.TRUE : BooleanNumber.FALSE,
              ...(run.underline &&
              (run.underlineStyle === 'double' || run.underlineStyle === 'doubleAccounting')
                ? { t: 10 }
                : {}),
            },
            st: { s: run.strikethrough ? BooleanNumber.TRUE : BooleanNumber.FALSE },
            ...(run.color ? { cl: { rgb: run.color } } : {}),
            ...(run.vertAlign
              ? {
                  va:
                    run.vertAlign === 'subscript'
                      ? BaselineOffset.SUBSCRIPT
                      : BaselineOffset.SUPERSCRIPT,
                }
              : {}),
          }
        : base,
    })
    cursor = end
  }
  if (hasBase && cursor < normalized.length) {
    textRuns.push({ st: cursor, ed: normalized.length, ts: base })
  }
  // Univer document streams use \r as paragraph break and \n as section
  // break; a raw \n would split the cell into sections and drop later lines.
  // 1:1 replacement, so textRun offsets stay valid.
  const dataStream = `${normalized.replace(/\n/g, '\r')}\r\n`
  const paragraphs: Array<{ startIndex: number }> = []
  for (let i = 0; i < dataStream.length; i += 1) {
    if (dataStream[i] === '\r') paragraphs.push({ startIndex: i })
  }
  return {
    id: 'rich-cell',
    body: {
      dataStream,
      textRuns,
      paragraphs,
      sectionBreaks: [{ startIndex: dataStream.length - 1 }],
    },
    documentStyle: {},
  }
}

/// Formula mode: pull every sheet block by block and patch cells with their
/// Record the follower cells of legacy CSE array formulas: every cell
/// a master's `<f t="array" ref>` covers except the master itself. Masters
/// sit at the range's top-left, so ascending row-block order sees each master
/// before its followers. Coordinates are screen-space (mapped through `ops`).
export function collectArrayFollowers(
  followers: Set<string>,
  cells: WorkbookRangeResult['cells'],
  ops: Parameters<typeof fileRangeToScreenRange>[0],
): void {
  for (const cell of cells) {
    if (!cell.arrayRef || !cell.formula) continue
    // A master installed as its cached value (usable cache, unsupported
    // function, Google DUMMYFUNCTION, unresolved name) never spills again —
    // blanking its followers would empty the range.
    if (formulaCellKeepsCache(cell)) continue
    let bounds: IRange
    try {
      bounds = parseRange(cell.arrayRef)
    } catch {
      continue
    }
    if (rangeCellCount(bounds) > 100_000) continue
    // Exact rectangles, not the envelope: a follower marking blanks the cell,
    // so unrelated lines moved or left between the survivors must stay out.
    const rects = ops.length > 0 ? fileRangeToScreenRanges(ops, bounds) : [bounds]
    for (const rect of rects) {
      for (let row = rect.startRow; row <= rect.endRow; row += 1) {
        for (let column = rect.startColumn; column <= rect.endColumn; column += 1) {
          if (row === cell.row && column === cell.column) continue
          followers.add(`${row}:${column}`)
        }
      }
    }
  }
}

/// formulas so Univer's engine recalculates the whole workbook locally.
export async function preloadEntireWorkbook(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  setMessage: (message: string) => void,
  /// Load this sheet alone and leave the workbook streamed.
  only?: string,
): Promise<void> {
  const state = lazyWorkbookRef.current
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!state || !workbook) return
  state.flags.preloadRunning = true
  try {
    await preloadEntireWorkbookInner(runtime, state, workbook, lazyWorkbookRef, setMessage, only)
  } finally {
    state.flags.preloadRunning = false
  }
}

/// Sheets a preload installed in full, per workbook.
const preloadedSheets = new WeakMap<LazyWorkbookState, Set<string>>()
/// The sheet a running preload should take next, and who waits for which.
const preloadNext = new WeakMap<LazyWorkbookState, string>()
const preloadWaiters = new WeakMap<LazyWorkbookState, Map<string, Array<() => void>>>()

/// Whether every cell of the sheet is in the model: the whole workbook was
/// loaded, or a preload installed this sheet and nothing has dropped its
/// loaded range since (a structural edit or a theme change does).
export function sheetFullyLoaded(state: LazyWorkbookState, sheetId: string): boolean {
  if (state.flags.preloadComplete) return true
  const sheet = state.file.sheets.find((candidate) => candidate.id === sheetId)
  // a sheet added this session lives in the model alone, unless it is a
  // copy that still streams its source's cells
  if (!sheet) return !state.streamAliases.has(sheetId)
  if (!preloadedSheets.get(state)?.has(sheetId)) return false
  const loaded = state.loadedRanges.get(sheetId)
  if (!loaded) return false
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  return (
    loaded.startRow === 0 &&
    loaded.startColumn === 0 &&
    loaded.endRow >= sheet.rowCount - 1 + netAxisDelta(ops, 'row') &&
    loaded.endColumn >= sheet.columnCount - 1 + netAxisDelta(ops, 'column')
  )
}

/// Asks the running preload to take this sheet next; resolves once it is
/// installed. The caller races it against the preload itself, which may stop.
export function preloadSheetNext(state: LazyWorkbookState, sheetId: string): Promise<void> {
  if (sheetFullyLoaded(state, sheetId)) return Promise.resolve()
  preloadNext.set(state, sheetId)
  return new Promise((resolve) => {
    let waiters = preloadWaiters.get(state)
    if (!waiters) preloadWaiters.set(state, (waiters = new Map()))
    waiters.set(sheetId, [...(waiters.get(sheetId) ?? []), resolve])
  })
}

/// A viewport load records its window. Coming from the sheet's full range,
/// its patch evicted everything outside the window, so the sheet is no
/// longer held in full. Coming from a dropped range (theme change,
/// structural edit) it evicted nothing: the preloaded cells stay in the
/// model and the sheet keeps counting.
function setViewportLoadedRange(state: LazyWorkbookState, sheetId: string, range: IRange): void {
  const wasFull = sheetFullyLoaded(state, sheetId)
  state.loadedRanges.set(sheetId, range)
  if (wasFull && !sheetFullyLoaded(state, sheetId)) preloadedSheets.get(state)?.delete(sheetId)
}

/// The sheets a preload installed whose cells no viewport load has been
/// seen to evict, for the budget of one more.
export function fullyLoadedSheetIds(state: LazyWorkbookState): string[] {
  return [...(preloadedSheets.get(state) ?? [])]
}

export function markSheetPreloaded(state: LazyWorkbookState, sheetId: string): void {
  let done = preloadedSheets.get(state)
  if (!done) preloadedSheets.set(state, (done = new Set()))
  done.add(sheetId)
  const waiters = preloadWaiters.get(state)
  for (const resolve of waiters?.get(sheetId) ?? []) resolve()
  waiters?.delete(sheetId)
}

/// File order, except that a sheet asked for meanwhile comes next.
export function* sheetsToPreload(
  state: LazyWorkbookState,
  only: string | undefined,
): Iterable<WorkbookFile['sheets'][number]> {
  if (only !== undefined) {
    const sheet = state.file.sheets.find((candidate) => candidate.id === only)
    if (sheet) yield sheet
    return
  }
  const pending = [...state.file.sheets]
  while (pending.length > 0) {
    const wanted = preloadNext.get(state)
    preloadNext.delete(state)
    const at = wanted === undefined ? -1 : pending.findIndex((sheet) => sheet.id === wanted)
    yield pending.splice(Math.max(at, 0), 1)[0] as WorkbookFile['sheets'][number]
  }
}

// The 100k-cell IPC ceiling is too large for a single synchronous grid
// mutation. Split on row boundaries, keeping the sidecar's sparse spans.
export function* preloadBatches(ranges: Iterable<IRange>): Iterable<IRange> {
  const maxCells = 16_384
  for (const range of ranges) {
    const width = range.endColumn - range.startColumn + 1
    const rows = Math.max(1, Math.floor(maxCells / width))
    for (let startRow = range.startRow; startRow <= range.endRow; startRow += rows) {
      yield { ...range, startRow, endRow: Math.min(startRow + rows - 1, range.endRow) }
    }
  }
}

function* preloadGridRanges(rowCount: number, columnCount: number): Iterable<IRange> {
  const rowsPerRead = Math.max(1, Math.floor(SIDECAR_RANGE_CELL_LIMIT / columnCount))
  for (let startRow = 0; startRow < rowCount; startRow += rowsPerRead) {
    yield {
      startRow,
      endRow: Math.min(rowCount - 1, startRow + rowsPerRead - 1),
      startColumn: 0,
      endColumn: columnCount - 1,
    }
  }
}

async function readPreloadPlan(
  state: LazyWorkbookState,
  sheetId: string,
  lazyWorkbookRef: { readonly current: LazyWorkbookState | null },
): Promise<IRange[] | undefined | null> {
  // The plan needs the whole sheet indexed, so only a stalled index gives up.
  let indexedThroughRow: number | null = null
  let stalled = 0
  while (stalled < 400 && lazyWorkbookRef.current === state) {
    const result = await window.desktopApi.readWorkbookRange({
      sessionId: state.file.sessionId,
      sheetId,
      range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
      mode: 'status',
      preloadPlan: true,
    })
    // Older sidecars treat this request as a regular status read.
    if (result.preloadRanges === undefined || result.indexingComplete) return result.preloadRanges
    stalled = result.indexedThroughRow === indexedThroughRow ? stalled + 1 : 0
    indexedThroughRow = result.indexedThroughRow
    await new Promise((resolve) => setTimeout(resolve, 150))
  }
  return null
}

async function preloadEntireWorkbookInner(
  runtime: UniverRuntime,
  state: LazyWorkbookState,
  workbook: NonNullable<ReturnType<UniverRuntime['univerAPI']['getActiveWorkbook']>>,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  setMessage: (message: string) => void,
  only: string | undefined,
): Promise<void> {
  const usePlan = state.file.sheets.some((sheet) => sheet.progressive)
  for (const sheet of sheetsToPreload(state, only)) {
    const worksheet = workbook.getSheetBySheetId(sheet.id)
    if (!worksheet) continue
    const sheetId = sheet.id
    let plan: IRange[] | undefined | null
    try {
      plan = usePlan ? await readPreloadPlan(state, sheetId, lazyWorkbookRef) : undefined
    } catch {
      return
    }
    if (plan === null) return
    const arrayFollowers = new Set<string>()
    const ranges = plan ?? preloadGridRanges(sheet.rowCount, sheet.columnCount)
    for (const range of state.formulaMode ? ranges : preloadBatches(ranges)) {
      if (lazyWorkbookRef.current !== state) return
      let result
      try {
        result = await window.desktopApi.readWorkbookRange({
          sessionId: state.file.sessionId,
          sheetId,
          range,
        })
        let guard = 0
        while (
          !result.indexingComplete &&
          (result.indexedThroughRow === null || result.indexedThroughRow < range.endRow) &&
          guard < 400
        ) {
          await new Promise((resolve) => setTimeout(resolve, 150))
          guard += 1
          result = await window.desktopApi.readWorkbookRange({
            sessionId: state.file.sessionId,
            sheetId,
            range,
          })
        }
      } catch {
        return
      }
      if (lazyWorkbookRef.current !== state) return
      // Structural edits made while the preload runs shift screen positions;
      // install each block through the current mapping.
      const ops = state.editJournal.structuralOps.get(sheetId) ?? []
      const screenRange = ops.length === 0 ? range : fileRangeToScreenRange(ops, range)
      if (screenRange === null) continue
      const screen = ops.length === 0 ? result : mapRangeResultToScreen(ops, result)
      if (state.formulaMode) recordCachedFormulaValues(state, sheetId, screen.cells)
      // Value mode installs cached results (like loadRange): live formulas
      // belong to the sidecar there, and a formula install would detach them
      // and storm Univer's engine.
      const installable = state.formulaMode
        ? degradeCostlyFormulas(state, sheet.name, screen.cells)
        : screen.cells
      if (state.formulaMode) collectArrayFollowers(arrayFollowers, installable, ops)
      recordRowStyleKeys(state, sheetId, screen.rows)
      const coveredThrough = state.hiddenRowsCoveredThrough.get(sheetId) ?? -1
      if (plan && coveredThrough < screenRange.startRow - 1) {
        // The plan covers every indexed row property, including hidden rows.
        state.hiddenRowsCoveredThrough.set(sheetId, screenRange.startRow - 1)
      }
      recordHiddenFileRows(state, sheetId, screen.rows, screenRange)
      const installRange = preloadInstallRange(
        screenRange,
        installable,
        screen.hyperlinks,
        screen.merges,
        sheet.tables,
        sheet.pivotTables,
      )
      // Merges before cells (see loadRange): shrinkToFit budgets read them.
      keepActiveSheet(worksheet, () => applyMerges(worksheet, state, sheetId, screen.merges))
      if (installRange) {
        patchWorksheetRange(
          worksheet,
          undefined,
          installRange,
          installable,
          state.file.styles,
          screen.hyperlinks,
          sheet.tables,
          sheet.pivotTables,
          pinnedPanes(state, sheetId, sheet),
          state.formulaMode,
          state.editJournal,
          state.formulaMode ? undefined : state.closure.pinned.get(sheetId),
          state.formulaMode ? undefined : state.recalc.overlay.get(sheetId),
          state.formulaMode ? arrayFollowers : undefined,
          sheetRowColStyleKeys(state, sheetId),
          inheritedWrapLookup(state.file.styles, screen.rows, sheet.columnWidths),
          hiddenRowsInfo(state, sheetId),
        )
      }
      // Every mode needs formulaText for the formula bar (see loadRange):
      // value-mode cells install cached results with no `f` in the grid, and
      // after the preload declares full loadedRanges no later viewport load
      // will harvest it. File coordinates, like loadRange under ops (screen
      // equals result here when no ops exist).
      storeFormulaText(state, sheetId, result.cells)
      recordHyperlinks(state, sheetId, screen.hyperlinks)
      keepActiveSheet(worksheet, () =>
        applyRowProperties(runtime, worksheet, state, sheetId, screen.rows),
      )
      const qualifying = wrapAutoFitRows(
        screen.cells,
        state.file.styles,
        screen.rows,
        sheet.columnWidths,
        sheet.defaultRowHeightFixed,
        resolveDefaultRowHeightPt(state.file, sheet),
        screenRange,
        screen.merges,
      )
      const inheritedWrap = inheritedWrapLookup(state.file.styles, screen.rows, sheet.columnWidths)
      measureWrapRowsFromCells(worksheet, qualifying, {
        cells: screen.cells,
        styles: state.file.styles,
        merges: screen.merges,
        inheritedWrap: inheritedWrap,
        defaultRowHeightPx: defaultRowHeightPx(state, sheetId),
      })
      const sheetKey = `file-${state.file.sha256}:${sheetId}`
      if (result.indexingComplete) {
        const qualifyingWithoutMerges = wrapAutoFitRows(
          screen.cells,
          state.file.styles,
          screen.rows,
          sheet.columnWidths,
          sheet.defaultRowHeightFixed,
          resolveDefaultRowHeightPt(state.file, sheet),
          screenRange,
        )
        const stale = takeContaminatedRows(
          sheetKey,
          qualifyingWithoutMerges,
          qualifying,
          screen.merges,
        )
        resetStaleWrapAutoHeights(
          runtime,
          `file-${state.file.sha256}`,
          worksheet,
          stale.reset,
          screen.rows,
          resolveDefaultRowHeightPt(state.file, sheet),
        )
        measureWrapRowsFromCells(
          worksheet,
          stale.remeasure,
          {
            cells: screen.cells,
            styles: state.file.styles,
            merges: screen.merges,
            inheritedWrap: inheritedWrap,
            defaultRowHeightPx: defaultRowHeightPx(state, sheetId),
          },
          false,
        )
      } else {
        trackPreIndexMeasuredRows(sheetKey, qualifying)
      }
      if (ops.length === 0) {
        if (result.indexingComplete) {
          await applyConditionalRules(worksheet, state, sheetId, result.conditionalRules)
          applySheetFilter(
            runtime,
            worksheet,
            state,
            sheetId,
            result.autoFilter,
            result.autoFilterColumns,
          )
          applyDataValidations(runtime, state, sheetId, result.dataValidations)
          state.decorationsPendingSheets.delete(sheetId)
        } else {
          state.decorationsPendingSheets.add(sheetId)
        }
      } else {
        state.decorationsPendingSheets.delete(sheetId)
      }
      if (result.metadataReady ?? result.indexingComplete) {
        captureSheetFileState(state, sheetId, result)
      }
    }
    const finalOps = state.editJournal.structuralOps.get(sheet.id) ?? []
    state.loadedRanges.set(sheetId, {
      startRow: 0,
      endRow: sheet.rowCount - 1 + netAxisDelta(finalOps, 'row'),
      startColumn: 0,
      endColumn: sheet.columnCount - 1 + netAxisDelta(finalOps, 'column'),
    })
    markSheetPreloaded(state, sheetId)
  }
  if (only !== undefined) return
  if (lazyWorkbookRef.current === state) {
    state.flags.preloadComplete = true
    if (state.formulaMode) {
      state.closure.pinned.clear()
      state.recalc.overlay.clear()
      state.recalc.incompleteRuns.clear()
      if (!isManualCalculation(runtime)) requestFullRecalcAfterStream()
    }
    setMessage(t('appFullyLoaded'))
  }
}

function recordHyperlinks(
  state: LazyWorkbookState,
  sheetId: string,
  hyperlinks: WorkbookRangeResult['hyperlinks'],
): void {
  if (hyperlinks.length === 0) return
  let targets = state.hyperlinkTargets.get(sheetId)
  if (!targets) {
    targets = new Map()
    state.hyperlinkTargets.set(sheetId, targets)
  }
  for (const link of hyperlinks) {
    targets.set(`${link.row}:${link.column}`, link.target)
  }
}

/// Wait for the file state available at EOF, including print settings and
/// protection when connected to an older sidecar.
export async function ensureSheetFileState(
  state: LazyWorkbookState,
  sheetId: string,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
): Promise<boolean> {
  if (state.sheetPageBreaks.has(sheetId) || state.editJournal.sheets.added.has(sheetId)) {
    return true
  }
  if (!lazySheetMeta(state, sheetId)) return true
  const result = await readSheetMetadata(state, sheetId, lazyWorkbookRef)
  if (!result) return false
  captureSheetFileState(state, sheetId, result)
  return true
}

/// The file's conditional formats of a sheet whose cells loaded before its index was ready: they
/// wait in `decorationsPendingSheets` for the sheet to be looked at, which a print does not do.
export async function ensureConditionalRules(
  state: LazyWorkbookState,
  worksheet: UniverWorksheet,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
): Promise<void> {
  const sheetId = worksheet.getSheetId()
  const running = conditionalInstalls.get(state)?.get(sheetId)
  if (running) return running
  // installed in file coordinates, as everywhere: not once rows or columns have moved
  const moved = () => (state.editJournal.structuralOps.get(sheetId) ?? []).length > 0
  if (!state.decorationsPendingSheets.has(sheetId) || moved()) return
  const result = await readSheetMetadata(state, sheetId, lazyWorkbookRef)
  if (!result || moved() || lazyWorkbookRef.current !== state) return
  await applyConditionalRules(worksheet, state, sheetId, result.conditionalRules)
}

/// What the sidecar knows of a sheet besides its cells, once it has indexed it.
async function readSheetMetadata(
  state: LazyWorkbookState,
  sheetId: string,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
): Promise<WorkbookRangeResult | null> {
  const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }
  for (let attempt = 0; attempt < 100; attempt += 1) {
    if (lazyWorkbookRef.current !== state) return null
    let result: WorkbookRangeResult
    try {
      result = await window.desktopApi.readWorkbookRange({
        sessionId: state.file.sessionId,
        sheetId,
        range,
      })
    } catch {
      return null
    }
    if (result.metadataReady ?? result.indexingComplete) return result
    await new Promise((resolve) => setTimeout(resolve, 100))
  }
  return null
}

function recordMetadataScanFailure(
  state: LazyWorkbookState,
  sheetId: string,
  result: WorkbookRangeResult,
): void {
  const failures = state.metadataScanFailedSheets
  if (
    result.metadataScanFailed &&
    failures &&
    !failures.has(sheetId) &&
    !state.sheetProtections.has(sheetId)
  ) {
    failures.add(sheetId)
    state.onMetadataScanFailed?.(sheetId)
  }
}

/// Records protection and other sheet metadata as soon as the tail arrives.
function captureSheetFileState(
  state: LazyWorkbookState,
  sheetId: string,
  result: WorkbookRangeResult,
): void {
  const first = !state.sheetPageBreaks.has(sheetId)
  if (!state.sheetProtections.has(sheetId)) {
    state.sheetProtections.set(sheetId, fileSheetProtection(result.sheetProtection))
  }
  state.metadataScanFailedSheets?.delete(sheetId)
  if (!state.sheetPageBreaks.has(sheetId)) {
    state.sheetPageBreaks.set(sheetId, {
      rowBreaks: [...result.rowBreaks],
      colBreaks: [...result.colBreaks],
    })
  }
  if (!state.sheetFilePageSetups.has(sheetId) && result.pageSetup != null) {
    state.sheetFilePageSetups.set(sheetId, result.pageSetup)
  }
  if (!state.sheetProtectedRanges.has(sheetId)) {
    // File coordinates → this session's screen space; later structural ops
    // remap the stored set incrementally (see the App structural listener).
    state.sheetProtectedRanges.set(
      sheetId,
      mapProtectedRanges(
        result.protectedRanges,
        state.editJournal.structuralOps.get(sheetId) ?? [],
      ),
    )
  }
  const meta = lazySheetMeta(state, sheetId)
  if (meta?.progressive) {
    const counts = result.cellCounts
    if (counts && meta.storedCellCount === undefined) {
      const fileSheetId = lazyFileSheetId(state, sheetId)
      state.file = {
        ...state.file,
        sheets: state.file.sheets.map((sheet) =>
          sheet.id === fileSheetId ? { ...sheet, ...counts } : sheet,
        ),
      }
      const wasOverBudget = state.recalc.engineOverBudget
      state.recalc.engineOverBudget = recalcOverBudgetAtOpen(
        state.file.fileBytes,
        workbookCellCounts(state.file.sheets).gridCells,
      )
      state.onProgressiveCountsChanged?.(wasOverBudget && !state.recalc.engineOverBudget)
    }
    if (first) {
      if (result.sparklines) state.deferredSparklines?.set(sheetId, result.sparklines)
      state.onProgressiveSheetReady?.(sheetId)
    }
  }
}

function applySheetFilter(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheetId: string,
  autoFilter: WorkbookRangeResult['autoFilter'],
  autoFilterColumns: WorkbookRangeResult['autoFilterColumns'],
): void {
  if (state.appliedFilterSheets.has(sheetId)) return
  const sheet = state.file.sheets.find((candidate) => candidate.id === sheetId)
  // Excel allows one filter per sheet: worksheet autoFilter wins, else the
  // first table's own filter range.
  const area = autoFilter ?? sheet?.tables[0]?.range
  if (!area) return
  state.appliedFilterSheets.add(sheetId)
  const range: IRange = {
    startRow: area.startRow,
    startColumn: area.startColumn,
    endRow: area.endRow,
    endColumn: area.endColumn,
  }
  state.filterOrigins.set(sheetId, {
    origin: autoFilter ? 'worksheet' : 'table',
    range,
  })
  // Installing the file's own filter must not mark the sheet filter-dirty.
  journalSuppression.active = true
  try {
    worksheet
      .getRange(
        area.startRow,
        area.startColumn,
        area.endRow - area.startRow + 1,
        area.endColumn - area.startColumn + 1,
      )
      .createFilter()
    if (autoFilter && autoFilterColumns.length > 0) {
      restoreFilterCriteria(runtime, worksheet, state, sheetId, range, autoFilterColumns)
    } else if (!autoFilter) {
      // The Excel-table branch: the table part's own criteria read back from
      // the table metadata (table-relative colId, same restore path).
      const tableColumns = sheet?.tables[0]?.filterColumns ?? []
      if (tableColumns.length > 0) {
        restoreFilterCriteria(runtime, worksheet, state, sheetId, range, tableColumns)
      }
    }
  } catch {
    // A pre-existing filter is fine.
  } finally {
    journalSuppression.active = false
  }
}

/// Re-attaches the file's saved per-column criteria to the freshly created
/// filter model, through Univer's own no-recalc snapshot path — a recalc
/// here would evaluate criteria against a partially loaded grid. The file's
/// hidden rows inside the data span ARE the cached filter result (the save
/// side wrote them from getFilteredOutRows), so they seed the model's cache
/// and their row-level hidden flags are lifted: the filter owns their
/// visibility again, and a later criteria change can unhide them.
function restoreFilterCriteria(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheetId: string,
  range: IRange,
  autoFilterColumns: WorkbookRangeResult['autoFilterColumns'],
): void {
  const unitId = worksheet.getSheet().getUnitId()
  const subUnitId = worksheet.getSheetId()
  const filterModel = runtime.univer
    .__getInjector()
    .get(SheetsFilterService)
    .getFilterModel(unitId, subUnitId)
  if (!filterModel) return
  for (const column of autoFilterColumns) {
    // The wire colId is the OOXML offset; the model keys columns absolutely.
    const col = range.startColumn + column.colId
    if (col > range.endColumn) continue
    const filters: IFilterColumn['filters'] =
      column.values !== undefined || column.blank
        ? {
            ...(column.blank ? { blank: true as const } : {}),
            ...(column.values === undefined ? {} : { filters: [...column.values] }),
          }
        : undefined
    const toCustom = (custom: { val: string | number; operator?: string | undefined }) => ({
      val: custom.val,
      ...(custom.operator === undefined || custom.operator === 'equal'
        ? {}
        : { operator: custom.operator as CustomFilterOperator }),
    })
    let customFilters: IFilterColumn['customFilters']
    if (column.customs) {
      const [first, second] = column.customs.filters
      if (first !== undefined) {
        customFilters = {
          ...(column.customs.and && second !== undefined ? { and: BooleanNumber.TRUE } : {}),
          customFilters:
            second === undefined ? [toCustom(first)] : [toCustom(first), toCustom(second)],
        }
      }
    }
    if (!filters && !customFilters) continue
    const criteria: IFilterColumn = {
      colId: col,
      ...(filters === undefined ? {} : { filters }),
      ...(customFilters === undefined ? {} : { customFilters }),
    }
    filterModel.setCriteria(col, criteria, false)
  }
  const claimed = new Set<number>()
  const hidden = state.hiddenFileRows.get(sheetId)
  if (hidden) {
    for (const row of hidden) {
      if (row > range.startRow && row <= range.endRow) claimed.add(row)
    }
  }
  // The public setter seeds the cache and notifies the render controller.
  filterModel.filteredOutRows = claimed
  ;(filterModel as unknown as { _emitHasCriteria?: () => void })._emitHasCriteria?.()
  state.restoredFilterSpans.set(sheetId, { startRow: range.startRow + 1, endRow: range.endRow })
  if (claimed.size > 0) {
    runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-row-visible', {
      unitId,
      subUnitId,
      ranges: rowIndexRanges(worksheet, [...claimed]),
    })
  }
}

/// Whole-row IRanges (RANGE_TYPE.ROW) for a set of row indexes, one per
/// contiguous run.
function rowIndexRanges(worksheet: UniverWorksheet, rows: number[]): IRange[] {
  const ranges: IRange[] = []
  forEachRowRun(rows, (start, count) => {
    ranges.push({
      startRow: start,
      endRow: start + count - 1,
      startColumn: 0,
      endColumn: worksheet.getSheet().getColumnCount() - 1,
      rangeType: RANGE_TYPE.ROW,
    })
  })
  return ranges
}

/// Snapshots the live filter model of every filter-dirty sheet into the
/// declarative save payload. Color filters have no XLSX mapping here and
/// abort the save.
/// Snapshots the full CF rule set of every dirty sheet (Univer's model is
/// the wire format; the gateway maps it to OOXML and fails closed on shapes
/// it cannot represent).
export function collectCfStates(
  runtime: UniverRuntime | null,
  state: LazyWorkbookState,
): WorkbookCfState[] {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return []
  const states: WorkbookCfState[] = []
  for (const sheetId of state.editJournal.cfDirty) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    const worksheet = workbook.getSheetBySheetId(sheetId)
    if (!worksheet) continue
    const rules = (
      worksheet as unknown as {
        getConditionalFormattingRules(): {
          ranges: IRange[]
          stopIfTrue?: boolean
          rule: Record<string, unknown>
        }[]
      }
    ).getConditionalFormattingRules()
    states.push({
      sheetId,
      rules: rules
        .map((rule) => ({
          ranges: areasOnGrid(
            rule.ranges.map(({ startRow, endRow, startColumn, endColumn }) => ({
              startRow,
              endRow,
              startColumn,
              endColumn,
            })),
          ),
          stopIfTrue: rule.stopIfTrue === true,
          rule: rule.rule,
        }))
        .filter((rule) => rule.ranges.length > 0),
    })
  }
  return states
}

/// Snapshots the full data-validation rule set of every dirty sheet (same
/// recipe as CF: Univer's rule JSON is the wire format, mapped strictly by
/// the gateway, failing closed on unrepresentable shapes).
export function collectDvStates(
  runtime: UniverRuntime | null,
  state: LazyWorkbookState,
): WorkbookDvState[] {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return []
  const states: WorkbookDvState[] = []
  for (const sheetId of state.editJournal.dvDirty) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    const worksheet = workbook.getSheetBySheetId(sheetId)
    if (!worksheet) continue
    const rules = (
      worksheet as unknown as {
        getDataValidations(): { rule: Record<string, unknown> & { ranges?: IRange[] } }[]
      }
    ).getDataValidations()
    states.push({
      sheetId,
      rules: rules
        .map(({ rule }) => {
          const { ranges, ...rest } = rule
          return {
            ranges: areasOnGrid(
              (ranges ?? []).map(({ startRow, endRow, startColumn, endColumn }) => ({
                startRow,
                endRow,
                startColumn,
                endColumn,
              })),
            ),
            rule: rest,
          }
        })
        .filter((rule) => rule.ranges.length > 0),
    })
  }
  return states
}

interface UniverDefinedName {
  getName(): string
  getFormulaOrRefString(): string
  getLocalSheetId(): string | undefined
  setName(name: string): void
  setRef(ref: string): void
  setScopeToWorkbook(): void
  delete(): void
}

export function univerDefinedNames(runtime: UniverRuntime | null): UniverDefinedName[] {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return []
  return (
    workbook as unknown as {
      getDefinedNames(): UniverDefinedName[]
    }
  ).getDefinedNames()
}

/// Snapshots the full defined-name model when it changed this session. A name of
/// one sheet is saved with the position of its tab. Names are written after sheet
/// changes, so that is the position in `sheetOrder`, the order those lead to
/// (empty without any). Names of a deleted sheet go with it.
export function collectDefinedNamesState(
  runtime: UniverRuntime | null,
  state: LazyWorkbookState,
  sheetOrder: readonly string[],
): {
  names: { name: string; formula: string; sheetIndex?: number }[]
  preserveNames: { name: string; sheetIndex?: number }[]
} | null {
  if (!state.editJournal.definedNames.dirty) return null
  const tabs = sheetOrder.length > 0 ? sheetOrder : state.file.sheets.map((sheet) => sheet.id)
  const names: { name: string; formula: string; sheetIndex?: number }[] = []
  for (const defined of univerDefinedNames(runtime)) {
    const localSheetId = defined.getLocalSheetId()
    // Univer reports workbook scope as the literal string 'AllDefaultWorkbook'.
    const scoped = localSheetId !== undefined && localSheetId !== 'AllDefaultWorkbook'
    const sheetIndex = scoped ? tabs.indexOf(localSheetId) : -1
    if (scoped && sheetIndex === -1) continue
    names.push({
      name: defined.getName(),
      formula: defined.getFormulaOrRefString().replace(/^=/, ''),
      ...(scoped ? { sheetIndex } : {}),
    })
  }
  const preserveNames = [...state.uninstalledDefinedNames].flatMap(({ name, sheetIndex }) => {
    if (sheetIndex === undefined) return [{ name }]
    const sheetId = state.file.sheets[sheetIndex]?.id
    const tab = sheetId === undefined ? sheetIndex : tabs.indexOf(sheetId)
    return tab === -1 ? [] : [{ name, sheetIndex: tab }]
  })
  return { names, preserveNames }
}

/// Snapshots the live note set of every note-dirty sheet. Notes installed
/// from the file carry an "Author:\n" first line (see encodeNoteText);
/// splitting it back keeps the author column on round-trip.
export function collectNoteStates(
  runtime: UniverRuntime | null,
  state: LazyWorkbookState,
): WorkbookNoteState[] {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return []
  const noteStates: WorkbookNoteState[] = []
  for (const sheetId of state.editJournal.noteDirty) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    const worksheet = workbook.getSheetBySheetId(sheetId)
    if (!worksheet) continue
    // A shape regex mistook "Status:\nOn track" for an authored note; only the
    // file encoding ever writes the marker, so decide by the file comment.
    const fileSheet = state.file.sheets.find((sheet) => sheet.id === sheetId)
    const fromFile = new Map(
      (fileSheet?.comments ?? []).map((comment) => [`${comment.row}:${comment.column}`, comment]),
    )
    // the pictures put into this sheet's notes this session
    const pictures = notePicturesFor(state.editJournal, sheetId)
    const threads = threadStore.sheetThreads(sheetId)
    const threaded = new Set(threads.map((thread) => `${thread.row}:${thread.column}`))
    const notes: WorkbookNoteState['notes'] = worksheet
      .getNotes()
      .filter((note) => !threaded.has(`${note.row}:${note.col}`))
      .map((note) => {
        const cell = { row: note.row, column: note.col }
        const comment = fromFile.get(`${note.row}:${note.col}`)
        // A plain note where the file (or an earlier save this session) had a
        // thread is a Convert to Note: thread: null drops the on-disk thread.
        const convertedAuthor = threadStore.convertedAuthor(sheetId, note.row, note.col)
        const converted = comment?.thread || convertedAuthor !== null ? { thread: null } : {}
        if (convertedAuthor && note.note.startsWith(`${convertedAuthor}:\n`)) {
          return {
            ...cell,
            author: convertedAuthor,
            text: note.note.slice(convertedAuthor.length + 2),
            ...converted,
          }
        }
        if (comment && encodeNoteText(comment.author, comment.text) === note.note) {
          return { ...cell, author: comment.author, text: comment.text, ...converted }
        }
        // Edited in place this session: split off the known author, not by shape.
        if (comment && comment.author && note.note.startsWith(`${comment.author}:\n`)) {
          return {
            ...cell,
            author: comment.author,
            text: note.note.slice(comment.author.length + 2),
            ...converted,
          }
        }
        return { ...cell, author: '', text: note.note, ...converted }
      })
      // The picture the reader put into a note this session rides along with
      // it: Univer's note model has no picture of its own, so the saver learns
      // about it here.
      .map((entry) => {
        const picture = pictures.get(`${entry.row}:${entry.column}`)
        if (picture === undefined) return entry
        if (picture === null) return { ...entry, picture: null }
        const base64 = picture.dataUrl.split(',')[1]
        // a data URL without its payload carries no picture
        if (!base64) return entry
        return {
          ...entry,
          picture: {
            mediaType: picture.mediaType,
            base64,
            widthPx: picture.widthPx,
            heightPx: picture.heightPx,
            name: picture.name,
          },
        }
      })
    for (const thread of threads) {
      const { row, column, text, ...rest } = thread
      notes.push({
        row,
        column,
        author: thread.author,
        text,
        thread: { ...rest, replies: [...rest.replies] },
      })
    }
    noteStates.push({ sheetId, notes })
  }
  return noteStates
}

/// Shared landing path for column filter criteria: the AI op
/// `set_filter_criteria` and the Advanced Filter dialog both come through
/// here, so manual and AI edits hit the same facade command (and journal
/// through the same filter mutations). null clears the column's criteria.
export function applyFilterCriteria(
  worksheet: UniverWorksheet,
  column: string,
  criteria:
    | { readonly values: readonly string[] }
    | {
        readonly customs: {
          readonly and: boolean
          readonly filters: readonly AdvancedFilterCondition[]
        }
      }
    | null,
): void {
  const filter = worksheet.getFilter()
  if (!filter) throw new Error('This sheet has no auto-filter — set_filter first.')
  const filterColumn = columnIndex(column)
  const filterBounds = filter.getRange().getRange()
  if (filterColumn < filterBounds.startColumn || filterColumn > filterBounds.endColumn) {
    throw new Error(`Column ${column} is outside the auto-filter range.`)
  }
  if (criteria === null) {
    filter.removeColumnFilterCriteria(filterColumn)
    return
  }
  const colId = filterColumn - filterBounds.startColumn
  if ('values' in criteria) {
    filter.setColumnFilterCriteria(filterColumn, {
      colId,
      filters: { filters: [...criteria.values] },
    })
    return
  }
  filter.setColumnFilterCriteria(filterColumn, {
    colId,
    customFilters: buildCustomFilters(criteria.customs.and, criteria.customs.filters),
  })
}

/// Column choices for the Advanced Filter dialog: the filter range's header
/// row texts, falling back to the column letter for blank headers.
export function advancedFilterColumnOptions(
  worksheet: UniverWorksheet,
  filter: NonNullable<ReturnType<UniverWorksheet['getFilter']>>,
): AdvancedFilterColumn[] {
  const bounds = filter.getRange().getRange()
  const width = Math.min(bounds.endColumn - bounds.startColumn + 1, 26)
  const headerRow =
    worksheet.getRange(bounds.startRow, bounds.startColumn, 1, width).getValues()[0] ?? []
  return Array.from({ length: width }, (unused, offset) => {
    const header = headerRow[offset]
    return {
      colId: offset,
      label:
        header === null || header === undefined || header === ''
          ? t('appColumnLabel', { col: columnLabel(bounds.startColumn + offset) })
          : String(header),
    }
  })
}

export function collectFilterStates(
  runtime: UniverRuntime | null,
  state: LazyWorkbookState,
): WorkbookFilterState[] {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!workbook) return []
  const filterStates: WorkbookFilterState[] = []
  for (const sheetId of state.editJournal.filterDirty) {
    if (isSheetRemoved(state.editJournal, sheetId)) continue
    const worksheet = workbook.getSheetBySheetId(sheetId)
    if (!worksheet) continue
    const origin = state.filterOrigins.get(sheetId)
    const filter = worksheet.getFilter()
    if (!filter) {
      // The user removed the filter; unhide what it was hiding.
      if (!origin) continue
      filterStates.push({
        sheetId,
        filter: null,
        hiddenRows: [],
        visibilityRange: toCellArea(origin.range),
      })
      continue
    }
    const filterRange = filter.getRange()
    const range: IRange = {
      startRow: filterRange.getRow(),
      startColumn: filterRange.getColumn(),
      endRow: filterRange.getRow() + filterRange.getHeight() - 1,
      endColumn: filterRange.getColumn() + filterRange.getWidth() - 1,
    }
    const columns: NonNullable<WorkbookFilterState['filter']>['columns'] = []
    for (let column = range.startColumn; column <= range.endColumn; column += 1) {
      const criteria = filter.getColumnFilterCriteria(column)
      if (!criteria) continue
      if (criteria.colorFilters) {
        throw new Error(t('appColorFiltersUnsaveable'))
      }
      if (!criteria.filters && !criteria.customFilters) continue
      columns.push({
        colId: column - range.startColumn,
        ...(criteria.filters?.filters ? { values: [...criteria.filters.filters] } : {}),
        ...(criteria.filters?.blank ? { blank: true } : {}),
        ...(criteria.customFilters
          ? {
              customs: {
                ...(criteria.customFilters.and ? { and: true } : {}),
                filters: criteria.customFilters.customFilters.map((custom) => ({
                  val: custom.val,
                  ...(custom.operator ? { operator: custom.operator } : {}),
                })),
              },
            }
          : {}),
      })
    }
    const visibilityRange = origin
      ? {
          startRow: Math.min(range.startRow, origin.range.startRow),
          startColumn: Math.min(range.startColumn, origin.range.startColumn),
          endRow: Math.max(range.endRow, origin.range.endRow),
          endColumn: Math.max(range.endColumn, origin.range.endColumn),
        }
      : range
    filterStates.push({
      sheetId,
      filter: { range: toCellArea(range), columns },
      hiddenRows: filter.getFilteredOutRows(),
      visibilityRange: toCellArea(visibilityRange),
    })
  }
  return filterStates
}

function toCellArea(range: IRange): WorkbookFilterState['visibilityRange'] {
  return {
    startRow: range.startRow,
    startColumn: range.startColumn,
    endRow: range.endRow,
    endColumn: range.endColumn,
  }
}

/// Journals every cell of a just-reordered (sorted) range straight from the
/// model, so the save writes the on-screen result.
/// Bounds of a Univer cell matrix (`{row: {col: cell}}`), for move-range
/// mutations that omit explicit from/to ranges.
export function matrixBounds(value: unknown): IRange | null {
  if (typeof value !== 'object' || value === null) return null
  let startRow = Number.POSITIVE_INFINITY
  let endRow = -1
  let startColumn = Number.POSITIVE_INFINITY
  let endColumn = -1
  for (const [rowKey, rowValue] of Object.entries(value)) {
    const row = Number(rowKey)
    if (!Number.isInteger(row) || typeof rowValue !== 'object' || rowValue === null) continue
    for (const columnKey of Object.keys(rowValue)) {
      const column = Number(columnKey)
      if (!Number.isInteger(column)) continue
      startRow = Math.min(startRow, row)
      endRow = Math.max(endRow, row)
      startColumn = Math.min(startColumn, column)
      endColumn = Math.max(endColumn, column)
    }
  }
  if (endRow < 0 || endColumn < 0) return null
  return { startRow, endRow, startColumn, endColumn }
}

export function journalRangeSnapshot(
  runtime: UniverRuntime,
  state: LazyWorkbookState,
  sheetId: string,
  range: IRange,
  order?: Readonly<Record<number, number>>,
): void {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getSheetBySheetId(sheetId)
  if (!workbook || !worksheet) return
  const rows = range.endRow - range.startRow + 1
  const columns = range.endColumn - range.startColumn + 1
  if (rows <= 0 || columns <= 0 || rows * columns > REORDER_JOURNAL_MAX_CELLS) return
  const cellDatas = worksheet
    .getRange(range.startRow, range.startColumn, rows, columns)
    .getCellDatas()
  const styles = workbook.getWorkbook().getStyles()
  // Reorder params map target row → source row; invert to find where the
  // cell that used to sit at a row ended up, so its style can be compared.
  const priorRowOf = new Map<number, number>()
  for (const [target, source] of Object.entries(order ?? {})) {
    priorRowOf.set(Number(source), Number(target))
  }
  const resets: Record<number, Record<number, { s: null }>> = {}
  const cellValue: Record<number, Record<number, unknown>> = {}
  for (let rowOffset = 0; rowOffset < rows; rowOffset += 1) {
    const row = range.startRow + rowOffset
    const rowValues: Record<number, unknown> = {}
    for (let columnOffset = 0; columnOffset < columns; columnOffset += 1) {
      const column = range.startColumn + columnOffset
      const cell = cellDatas[rowOffset]?.[columnOffset]
      // Interned style ids mean nothing to the file; the pool resolves them
      // (and object styles) to the full style the sorted cell carries.
      const style = cell?.s ? (styles.getStyleByCell(cell) ?? undefined) : undefined
      const priorRow = order ? (priorRowOf.get(row) ?? row) : row
      const priorCell = cellDatas[priorRow - range.startRow]?.[columnOffset]
      // Without an order every cell counts as moved (move-range targets).
      const styleMoved = order === undefined || !sameStyleRef(cell?.s, priorCell?.s)
      const hasContent =
        cell !== null &&
        cell !== undefined &&
        ('v' in cell ||
          (typeof cell.f === 'string' && cell.f.length > 0) ||
          (typeof cell.si === 'string' && cell.si.length > 0) ||
          cell.p !== undefined ||
          style !== undefined)
      if (!hasContent) {
        rowValues[column] = null
        continue
      }
      // A moved cell replaces the target's formatting wholesale: reset
      // first so the fill that used to live there does not linger.
      if (styleMoved) (resets[row] ??= {})[column] = { s: null }
      const styleOut = styleMoved
        ? style
        : typeof cell.s === 'object' && cell.s !== null
          ? cell.s
          : undefined
      rowValues[column] = {
        ...('v' in cell ? { v: cell.v } : {}),
        ...(cell.t != null ? { t: cell.t } : {}),
        ...(typeof cell.f === 'string' && cell.f.length > 0 ? { f: cell.f } : {}),
        // shared-formula followers carry si without f; the journal's
        // resolver materializes the real formula from the group master
        ...(typeof cell.si === 'string' && cell.si.length > 0 ? { si: cell.si } : {}),
        ...(cell.p !== undefined ? { p: cell.p } : {}),
        ...(styleOut !== undefined ? { s: styleOut } : {}),
      }
    }
    cellValue[row] = rowValues
  }
  recordSetRangeValues(state.editJournal, sheetId, resets)
  recordSetRangeValues(
    state.editJournal,
    sheetId,
    cellValue,
    sharedFormulaResolverFor(runtime, sheetId),
  )
}

function sameStyleRef(left: unknown, right: unknown): boolean {
  if (left === right) return true
  if (typeof left === 'object' && left !== null && typeof right === 'object' && right !== null) {
    return JSON.stringify(left) === JSON.stringify(right)
  }
  return !left && !right
}

/// OOXML errorStyle ↔ Univer DataValidationErrorStyle (INFO=0, STOP=1,
/// WARNING=2). "stop" is the OOXML default.
const DV_ERROR_STYLES: Record<string, number> = { stop: 1, warning: 2, information: 0 }

/// Installs the file's validation rules verbatim into Univer's model — the
/// model is the wire format for the declarative save, so install fidelity IS
/// save fidelity. Only called once indexing completes; marking the sheet even
/// when it has no rules unlocks DV editing (the gate above).
function applyDataValidations(
  runtime: UniverRuntime,
  state: LazyWorkbookState,
  sheetId: string,
  rules: WorkbookRangeResult['dataValidations'],
): void {
  if (state.appliedDvSheets.has(sheetId)) return
  state.appliedDvSheets.add(sheetId)
  const unitId = `file-${state.file.sha256}`
  journalSuppression.active = true
  try {
    for (const [index, rule] of rules.entries()) {
      const mapped = toUniverDvRule(rule, `file-dv-${sheetId}-${index}`, state.file)
      if (!mapped) continue
      try {
        runtime.univerAPI.syncExecuteCommand('data-validation.mutation.addRule', {
          unitId,
          subUnitId: sheetId,
          rule: mapped,
        })
      } catch {
        // Unsupported validation shapes must not break streaming.
      }
    }
  } finally {
    journalSuppression.active = false
  }
}

/// File rule → Univer IDataValidationRule. Transformations are bijective with
/// the save-side mapping in xlsx-dv.ts: none↔any, list literal `"a,b"`↔`a,b`,
/// reference/custom formulas gain a leading `=`; everything else verbatim.
export function toUniverDvRule(
  rule: WorkbookRangeResult['dataValidations'][number],
  uid: string,
  file?: DvListSourceContext,
): Record<string, unknown> | null {
  const type = rule.ruleType === 'none' ? 'any' : rule.ruleType
  if (!['any', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'].includes(type)) {
    return null
  }
  let formula1 = rule.formulas[0]
  const formula2 = rule.formulas[1]
  if (type === 'list' && formula1 !== undefined) {
    const literal = formula1.trim()
    // The insert-checkbox degrade writes list "1,0" (xlsx-dv.ts); restore it.
    if (literal === '"1,0"') {
      return {
        uid,
        type: 'checkbox',
        ranges: rule.ranges.map((area) => ({
          startRow: area.startRow,
          startColumn: area.startColumn,
          endRow: area.endRow,
          endColumn: area.endColumn,
        })),
        allowBlank: rule.allowBlank,
      }
    }
    formula1 =
      literal.startsWith('"') && literal.endsWith('"')
        ? trimListItems(literal.slice(1, -1))
        : `=${resolveDvListSource(literal.replace(/^=/, ''), file)}`
  } else if (type === 'custom' && formula1 !== undefined) {
    formula1 = `=${formula1.replace(/^=/, '')}`
  }
  const errorStyle = rule.errorStyle === undefined ? undefined : DV_ERROR_STYLES[rule.errorStyle]
  return {
    uid,
    type,
    ranges: rule.ranges.map((area) => ({
      startRow: area.startRow,
      startColumn: area.startColumn,
      endRow: area.endRow,
      endColumn: area.endColumn,
    })),
    allowBlank: rule.allowBlank,
    ...(rule.operator === undefined ? {} : { operator: rule.operator }),
    ...(formula1 === undefined ? {} : { formula1 }),
    // Univer overloads a list rule's formula2 as its per-item color list;
    // file list rules may carry a junk formula2 (LibreOffice writes "0"),
    // which would paint validated cells with that "color" (black).
    ...(formula2 === undefined || type === 'list' ? {} : { formula2 }),
    ...(type === 'list'
      ? {
          showDropDown: !rule.suppressDropdown,
          // Text mode preserves the workbook's normal cell appearance. The
          // app overlays only the small dropdown arrow on populated cells.
          renderMode: DataValidationRenderMode.TEXT,
        }
      : {}),
    ...(rule.showInputMessage ? { showInputMessage: true } : {}),
    ...(rule.showErrorMessage ? { showErrorMessage: true } : {}),
    ...(errorStyle === undefined ? {} : { errorStyle }),
    ...(rule.errorTitle === undefined ? {} : { errorTitle: rule.errorTitle }),
    ...(rule.error === undefined ? {} : { error: rule.error }),
    ...(rule.promptTitle === undefined ? {} : { promptTitle: rule.promptTitle }),
    ...(rule.prompt === undefined ? {} : { prompt: rule.prompt }),
  }
}

/// Excel ignores the whitespace around each item of a literal list
/// (`"Yes, No"`); Univer splits on the bare comma and would reject "No".
/// An embedded quote is doubled on write (`a"b` -> `"a""b"`), so un-double it
/// here — otherwise every save/reopen cycle of a dirty DV grows the item.
function trimListItems(items: string): string {
  return items
    .split(',')
    .map((item) => item.trim().replaceAll('""', '"'))
    .join(',')
}

type DvListSourceContext = Pick<WorkbookFile, 'definedNames' | 'sheets'>

/// A list source that is a structured reference (`tblStaff[NAME]`) or a
/// defined name aliasing one: Univer's engine has neither, so rewrite it to
/// the column's data rows on its sheet. Anything else stays verbatim.
export function resolveDvListSource(source: string, file?: DvListSourceContext): string {
  if (!file) return source
  let target = source.trim()
  if (/^[A-Za-z_\\][\w.\\]*$/.test(target)) {
    const defined = file.definedNames.find(
      (candidate) => candidate.name.toLowerCase() === target.toLowerCase(),
    )
    if (!defined) return source
    target = defined.formula.trim()
  }
  const match = /^([A-Za-z_][\w.]*)\[\[?([^\]]+?)\]?\]$/.exec(target)
  if (!match) return source
  const tableName = match[1] ?? ''
  const columnName = match[2] ?? ''
  for (const sheet of file.sheets) {
    for (const table of sheet.tables) {
      if (table.name?.toLowerCase() !== tableName.toLowerCase()) continue
      const column =
        table.columns?.findIndex((name) => name.toLowerCase() === columnName.toLowerCase()) ?? -1
      const firstRow = table.range.startRow + table.headerRowCount
      const lastRow = table.range.endRow - (table.totalsRowCount ?? 0)
      if (column < 0 || firstRow > lastRow) return source
      const letter = columnLetter(table.range.startColumn + column)
      const sheetName = sheet.name.replaceAll("'", "''")
      return `'${sheetName}'!$${letter}$${firstRow + 1}:$${letter}$${lastRow + 1}`
    }
  }
  return source
}

/// Excel paints only the highest-precedence rule of a "paint-once" type
/// (colorScale / dataBar / iconSet) on a cell; stacked rules of the same
/// type do not blend. Univer keeps whichever it evaluates last, so a
/// lower-precedence duplicate could win. Drop a rule whose every range is
/// fully covered by a higher-precedence same-type rule — the common shape
/// (tdf105272 carries three identical stacked scales plus the real one).
const PAINT_ONCE_TYPES = new Set(['colorScale', 'dataBar', 'iconSet'])

export function dropShadowedPaintOnceRules(
  rules: WorkbookRangeResult['conditionalRules'],
): WorkbookRangeResult['conditionalRules'] {
  const covers = (
    outer: (typeof rules)[number]['ranges'][number],
    inner: (typeof rules)[number]['ranges'][number],
  ): boolean =>
    outer.startRow <= inner.startRow &&
    outer.endRow >= inner.endRow &&
    outer.startColumn <= inner.startColumn &&
    outer.endColumn >= inner.endColumn
  return rules.filter(
    (rule) =>
      !PAINT_ONCE_TYPES.has(rule.ruleType) ||
      !rules.some(
        (other) =>
          other !== rule &&
          other.ruleType === rule.ruleType &&
          other.priority < rule.priority &&
          rule.ranges.every((range) => other.ranges.some((cover) => covers(cover, range))),
      ),
  )
}

/// Installs by sheet, so that one who finds a sheet marked applied can wait until it is.
const conditionalInstalls = new WeakMap<LazyWorkbookState, Map<string, Promise<void>>>()

function applyConditionalRules(
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheetId: string,
  rules: WorkbookRangeResult['conditionalRules'],
): Promise<void> {
  const installs = conditionalInstalls.get(state) ?? new Map<string, Promise<void>>()
  conditionalInstalls.set(state, installs)
  const running = installs.get(sheetId)
  if (running) return running
  if (rules.length === 0 || state.appliedCfSheets.has(sheetId)) return Promise.resolve()
  state.appliedCfSheets.add(sheetId)
  const install = installConditionalRules(worksheet, state, sheetId, rules)
  installs.set(sheetId, install)
  return install
}

async function installConditionalRules(
  worksheet: UniverWorksheet,
  state: LazyWorkbookState,
  sheetId: string,
  rules: WorkbookRangeResult['conditionalRules'],
): Promise<void> {
  // Lower xlsx priority number = higher precedence; Univer's addRule
  // unshifts, so the rule added LAST sits first and wins conflicts — add in
  // descending priority. Installing the file's own rules must not mark the
  // sheet's CF as edited.
  const ordered = [...dropShadowedPaintOnceRules(rules)].sort((a, b) => b.priority - a.priority)
  // Resolve name/reference cfvos to numbers BEFORE the suppression window —
  // the sidecar round-trips must not sit inside journalSuppression.
  const prepared = []
  for (const rule of ordered) {
    const limitsInCells = hasLimitsInCells(rule)
    try {
      const resolved = await resolveRuleCfvos(state, sheetId, rule)
      prepared.push({
        rule: await resolveDataBarLayout(state, sheetId, resolved),
        limitsInCells,
      })
    } catch {
      // Resolution is best-effort: an odd reference must not cost the
      // sheet its conditional formatting (this sheet is already marked
      // applied, so a throw here would skip CF permanently).
      prepared.push({ rule, limitsInCells })
    }
  }
  journalSuppression.active = true
  try {
    for (const { rule, limitsInCells } of prepared) {
      try {
        const built = buildConditionalRule(worksheet, state.file.dxfStyles, rule)
        if (built) {
          worksheet.addConditionalFormattingRule(limitsInCells ? withLimitsInCells(built) : built)
        }
      } catch {
        // An unsupported rule must not break the rest of the sheet.
      }
    }
  } finally {
    journalSuppression.active = false
  }
}

/// Bar geometry Univer cannot express directly: x14 autoMin/autoMax bounds
/// (anchored at zero for one-signed data), 2006/x14 minLength/maxLength
/// extents, and the x14 cell-midpoint axis. Each becomes a pair of static
/// num bounds computed from the rule range's cached values — see
/// cf-thresholds.ts for the math and its limits.
async function resolveDataBarLayout(
  state: LazyWorkbookState,
  sheetId: string,
  rule: WorkbookRangeResult['conditionalRules'][number],
): Promise<WorkbookRangeResult['conditionalRules'][number]> {
  if (rule.ruleType !== 'dataBar' || !dataBarNeedsLayout(rule)) return rule
  const values = dataBarNeedsValues(rule)
    ? await readCachedValues(state, sheetId, rule.ranges, CF_AUTO_BOUNDS_CELL_CAP)
    : null
  const cfvos = layoutDataBar(rule, values)
  return cfvos === null ? rule : { ...rule, cfvos }
}

/// Whether a limit of a scale is a formula, a defined name, or a cell.
function hasLimitsInCells({ cfvos }: WorkbookRangeResult['conditionalRules'][number]): boolean {
  return cfvos.some(
    (cfvo) =>
      cfvo.kind === 'formula' ||
      (cfvo.value !== undefined &&
        !Number.isFinite(Number(cfvo.value)) &&
        ['num', 'percent', 'percentile'].includes(cfvo.kind)),
  )
}

/// Scale cfvos (dataBar/colorScale/iconSet) whose value is a formula, a
/// defined name, or a cell reference: fold them to numbers against the
/// sidecar's cached cell values (Univer's formula registry only sees the
/// streamed window and knows no file table names). An unfoldable formula
/// takes the slot's default threshold rather than a stop Univer cannot
/// compute, which would leave the rule unpainted.
async function resolveRuleCfvos(
  state: LazyWorkbookState,
  sheetId: string,
  rule: WorkbookRangeResult['conditionalRules'][number],
): Promise<WorkbookRangeResult['conditionalRules'][number]> {
  if (!['dataBar', 'colorScale', 'iconSet'].includes(rule.ruleType) || rule.cfvos.length === 0) {
    return rule
  }
  let cfvos = rule.cfvos
  if (hasLimitsInCells(rule)) {
    const reader = thresholdReader(state, sheetId)
    const resolvedCfvos: typeof cfvos = []
    for (const [index, cfvo] of rule.cfvos.entries()) {
      if (cfvo.kind === 'formula') {
        const resolved =
          cfvo.value === undefined ? null : await evaluateThresholdFormula(cfvo.value, reader)
        if (resolved !== null) {
          resolvedCfvos.push({ ...cfvo, kind: 'num', value: String(resolved) })
        } else if (cfvo.value !== undefined && isSelfContainedFormula(cfvo.value)) {
          // `TODAY()-30` and friends: no cell input, so Univer's own engine
          // computes them correctly whatever the streamed window holds.
          resolvedCfvos.push(cfvo)
        } else {
          resolvedCfvos.push({
            ...defaultThreshold(rule.ruleType, index, rule.cfvos.length),
            gte: cfvo.gte,
          })
        }
        continue
      }
      if (
        cfvo.value === undefined ||
        Number.isFinite(Number(cfvo.value)) ||
        !['num', 'percent', 'percentile'].includes(cfvo.kind)
      ) {
        resolvedCfvos.push(cfvo)
        continue
      }
      // Legacy writers put defined names / expressions into typed cfvos.
      const resolved = await evaluateThresholdFormula(cfvo.value, reader)
      resolvedCfvos.push(
        resolved === null
          ? { ...defaultThreshold(rule.ruleType, index, rule.cfvos.length), gte: cfvo.gte }
          : { ...cfvo, value: String(resolved) },
      )
    }
    cfvos = resolvedCfvos
  }
  if (rule.ruleType === 'colorScale') cfvos = clampColorScaleStops(cfvos)
  return cfvos === rule.cfvos ? rule : { ...rule, cfvos }
}

/// Sidecar-backed lookups for the threshold evaluator, scoped to the sheet
/// the rule lives on.
function thresholdReader(state: LazyWorkbookState, sheetId: string): ThresholdReader {
  const sheetByName = (name: string | null) =>
    name === null
      ? state.file.sheets.find((entry) => entry.id === sheetId)
      : state.file.sheets.find((entry) => entry.name.toLowerCase() === name.toLowerCase())
  return {
    async readValues(sheetName, range) {
      const sheet = sheetByName(sheetName)
      if (!sheet) return null
      // Clip to the sheet's extent: a `$B$2:$B$1000` over a 20-row sheet
      // must read the 19 rows, not fail the whole threshold.
      const clipped = {
        startRow: range.startRow,
        startColumn: range.startColumn,
        endRow: Math.min(range.endRow, sheet.rowCount - 1),
        endColumn: Math.min(range.endColumn, sheet.columnCount - 1),
      }
      if (clipped.endRow < clipped.startRow || clipped.endColumn < clipped.startColumn) return []
      return readCachedValues(state, sheet.id, [clipped], THRESHOLD_RANGE_CELL_CAP)
    },
    definedName(name) {
      const lower = name.toLowerCase()
      return (
        state.file.definedNames.find((entry) => entry.name.toLowerCase() === lower)?.formula ?? null
      )
    },
    tableColumn(tableName, columnName) {
      for (const sheet of state.file.sheets) {
        const table = sheet.tables.find((entry) => entry.name === tableName)
        if (!table) continue
        const columnIndex = table.columns?.indexOf(columnName) ?? -1
        if (columnIndex < 0) return null
        const column = table.range.startColumn + columnIndex
        const startRow = table.range.startRow + table.headerRowCount
        const endRow = table.range.endRow - (table.totalsRowCount ?? 0)
        if (endRow < startRow) return null
        return {
          sheetName: sheet.name,
          range: { startRow, endRow, startColumn: column, endColumn: column },
        }
      }
      return null
    },
  }
}

/// Numeric values of the populated cells of `ranges` (NaN for text), read
/// from the sidecar cache in preload-sized chunks; null when the ranges
/// exceed `cap` cells or a read fails.
async function readCachedValues(
  state: LazyWorkbookState,
  sheetId: string,
  ranges: readonly { startRow: number; endRow: number; startColumn: number; endColumn: number }[],
  cap: number,
): Promise<number[] | null> {
  const totalCells = ranges.reduce(
    (sum, area) =>
      sum + (area.endRow - area.startRow + 1) * (area.endColumn - area.startColumn + 1),
    0,
  )
  if (totalCells > cap) return null
  const values: number[] = []
  for (const area of ranges) {
    // The preload rejects reads above MAX_RANGE_CELLS — chunk by rows.
    const columns = area.endColumn - area.startColumn + 1
    const rowsPerChunk = Math.max(1, Math.floor(SIDECAR_RANGE_CELL_LIMIT / columns))
    for (let startRow = area.startRow; startRow <= area.endRow; startRow += rowsPerChunk) {
      const cells = await readCachedRange(state, sheetId, {
        startRow,
        endRow: Math.min(area.endRow, startRow + rowsPerChunk - 1),
        startColumn: area.startColumn,
        endColumn: area.endColumn,
      })
      if (cells === null) return null
      for (const value of cells) values.push(value)
    }
  }
  return values
}

async function readCachedRange(
  state: LazyWorkbookState,
  sheetId: string,
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number },
): Promise<number[] | null> {
  // The referenced sheet may still be streaming when the rule's own sheet
  // renders (the budget's bar on sheet 1 sums a table on sheet 2) — an
  // incomplete read yields empty cells and a broken zero scale, so wait for
  // the index within a bounded window.
  const deadline = Date.now() + 15_000
  try {
    for (;;) {
      const result = await window.desktopApi.readWorkbookRange({
        sessionId: state.file.sessionId,
        sheetId,
        range,
      })
      // Row coverage is enough — matching how the streaming loader treats a
      // range as ready — so big sheets don't stall on full indexing.
      if (
        result.indexingComplete ||
        (result.indexedThroughRow !== null && result.indexedThroughRow >= range.endRow)
      ) {
        return result.cells.map((cell) => {
          const value = typeof cell.value === 'number' ? cell.value : Number(cell.value)
          return Number.isFinite(value) ? value : Number.NaN
        })
      }
      if (Date.now() > deadline) return null
      await new Promise((resolve) => setTimeout(resolve, 400))
    }
  } catch {
    return null
  }
}

type CfHighlightBuilder = ReturnType<
  ReturnType<UniverWorksheet['newConditionalFormattingRule']>['whenCellNotEmpty']
>

export function buildConditionalRule(
  worksheet: UniverWorksheet,
  dxfStyles: readonly WorkbookCellStyle[],
  rule: WorkbookRangeResult['conditionalRules'][number],
) {
  const ranges: IRange[] = rule.ranges.map((area) => ({
    startRow: area.startRow,
    startColumn: area.startColumn,
    endRow: area.endRow,
    endColumn: area.endColumn,
  }))
  const builder = worksheet.newConditionalFormattingRule()
  if (rule.ruleType === 'colorScale') {
    if (rule.colors.length < 2 || rule.cfvos.length !== rule.colors.length) return null
    return builder
      .setColorScale(
        rule.cfvos.map((cfvo, index) => ({
          index,
          color: rule.colors[index] ?? '#FFFFFF',
          value: toCfValue(cfvo),
        })),
      )
      .setRanges(ranges)
      .build()
  }
  if (rule.ruleType === 'dataBar') {
    const [min, max] = rule.cfvos
    if (!min || !max) return null
    const positive = rule.colors[0] ?? '#638EC6'
    return builder
      .setDataBar({
        min: toCfValue(min),
        max: toCfValue(max),
        positiveColor: positive,
        // Explicit x14 negative fill wins; an x14 twin flagged
        // same-as-positive reuses the positive fill; otherwise Excel's
        // default negative fill is red.
        nativeColor: rule.negativeColor ?? (rule.negativeSameAsPositive ? positive : '#FF0000'),
        isShowValue: rule.showValue,
        isGradient: rule.gradient ?? true,
      })
      .setRanges(ranges)
      .build()
  }
  if (rule.ruleType === 'iconSet') {
    if (rule.cfvos.length < 3) return null
    const iconType = rule.iconSetName ?? '3TrafficLights1'
    const count = rule.cfvos.length
    // xlsx cfvos are ascending thresholds (first one is the catch-all minimum);
    // Univer wants a descending greaterThanOrEqual chain per icon.
    const worstFirst = WORST_FIRST_ICON_SETS.has(iconType)
    const configs = []
    for (let index = count - 1; index >= 0; index -= 1) {
      const cfvo = rule.cfvos[index]
      if (!cfvo) return null
      // The file's icon order runs worst-first; Univer's iconMap runs
      // best-first except for the rating sets.
      const fileIcon = rule.iconReverse ? count - 1 - index : index
      const iconIndex = worstFirst ? fileIcon : count - 1 - fileIcon
      configs.push({
        iconType,
        iconId: String(iconIndex),
        operator: index > 0 && cfvo.gte === false ? 'greaterThan' : 'greaterThanOrEqual',
        value: index === 0 ? { type: CFValueType.min } : toCfValue(cfvo),
      })
    }
    return builder
      .setIconSet({
        iconConfigs: configs as Parameters<typeof builder.setIconSet>[0]['iconConfigs'],
        isShowValue: rule.showValue,
      })
      .setRanges(ranges)
      .build()
  }
  // Univer offsets relative CF formulas from the top-left-sorted first range,
  // not the file's sqref order.
  const first = [...ranges].sort(
    (a, b) => a.startRow - b.startRow || a.startColumn - b.startColumn,
  )[0]
  const anchor = first ? `${columnLetter(first.startColumn)}${first.startRow + 1}` : 'A1'
  const coveredCells = ranges.reduce(
    (sum, r) => sum + (r.endRow - r.startRow + 1) * (r.endColumn - r.startColumn + 1),
    0,
  )
  const highlight = buildHighlightCondition(builder, rule, anchor, coveredCells)
  if (!highlight) return null
  const built = applyDxfFormat(highlight, dxfStyles, rule.dxfIndex).setRanges(ranges).build()
  patchBuiltHighlightRule(
    built.rule as BuiltHighlightRule,
    rule.ruleType,
    rule.dxfIndex === undefined ? undefined : dxfStyles[rule.dxfIndex],
  )
  // The facade builder has no setter for cfRule/@stopIfTrue; Univer's
  // evaluator honors the flag on the installed rule (matched → skip
  // lower-priority rules). Only highlight rules carry it — Excel's UI does
  // not offer stop-if-true on color scales / data bars / icon sets.
  if (rule.stopIfTrue === true) {
    ;(built as { stopIfTrue?: boolean }).stopIfTrue = true
  }
  return built
}

export type BuiltHighlightRule = {
  operator?: string
  value?: string
  /// The builder's IStyleBase plus the patched-on keys.
  style?: {
    n?: { pattern: string }
    bd?: Partial<Record<'t' | 'b' | 'l' | 'r', ReturnType<typeof toUniverBorder>>>
    [key: string]: unknown
  }
}

/// IHighlightCell supports more than the facade builder exposes: style is an
/// IStyleBase (the paint path merges its n and bd verbatim), and the
/// error-presence text operators have no setter at all. Patch the built rule
/// for a dxf number format, dxf borders, and containsErrors /
/// notContainsErrors (built as a placeholder text condition in
/// buildHighlightCondition).
export function patchBuiltHighlightRule(
  target: BuiltHighlightRule,
  ruleType: string,
  dxf: WorkbookCellStyle | undefined,
): void {
  if (ruleType === 'containsErrors' || ruleType === 'notContainsErrors') {
    target.operator = ruleType
    delete target.value
  }
  if (!dxf) return
  // A numFmt-only dxf builds with no style object at all.
  if (dxf.numberFormat) {
    target.style = { ...target.style, n: { pattern: dxf.numberFormat } }
  }
  const bd = {
    ...(dxf.borderTop ? { t: toUniverBorder(dxf.borderTop) } : {}),
    ...(dxf.borderBottom ? { b: toUniverBorder(dxf.borderBottom) } : {}),
    ...(dxf.borderLeft ? { l: toUniverBorder(dxf.borderLeft) } : {}),
    ...(dxf.borderRight ? { r: toUniverBorder(dxf.borderRight) } : {}),
  }
  if (Object.keys(bd).length > 0) target.style = { ...target.style, bd }
}

function toCfValue(cfvo: { kind: string; value?: string | undefined }): IValueConfig {
  switch (cfvo.kind) {
    case 'min':
    case 'autoMin':
      return { type: CFValueType.min }
    case 'max':
    case 'autoMax':
      return { type: CFValueType.max }
    case 'percent':
      return { type: CFValueType.percent, value: Number(cfvo.value ?? 0) }
    case 'percentile':
      return { type: CFValueType.percentile, value: Number(cfvo.value ?? 0) }
    case 'formula':
      return { type: CFValueType.formula, value: toCfFormula(cfvo.value ?? '0') }
    default: {
      // Legacy writers put defined names / expressions into type="num" cfvos;
      // a NaN literal would collapse the scale to 0.
      const numeric = Number(cfvo.value ?? 0)
      return Number.isFinite(numeric)
        ? { type: CFValueType.num, value: numeric }
        : { type: CFValueType.formula, value: toCfFormula(cfvo.value ?? '0') }
    }
  }
}

/// Univer's CF formula service takes '='-prefixed formulas (same registry as
/// whenFormulaSatisfied); xlsx cfvo bodies come without the prefix.
function toCfFormula(body: string): string {
  return body.startsWith('=') ? body : `=${body}`
}

/// Formula CF costs one dependency tree per covered cell; above this, huge
/// (e.g. whole-column) rules keep the cheaper native condition.
const CELLIS_FORMULA_CELL_LIMIT = 20_000
/// Above this, auto dataBar bounds fall back to Univer's raw data extremes
/// instead of paying a chunked full-range read on open.
const CF_AUTO_BOUNDS_CELL_CAP = 512_000

/// Excel evaluates numeric cellIs rules on blank cells as 0; Univer's native
/// number conditions skip blanks (matching only notEqual/notBetween). True
/// when the two would paint blanks differently.
export function cellIsBlankDiverges(operator: string, first: number, second: number): boolean {
  let excelBlank: boolean
  switch (operator) {
    case 'greaterThan':
      excelBlank = 0 > first
      break
    case 'greaterThanOrEqual':
      excelBlank = 0 >= first
      break
    case 'lessThan':
      excelBlank = 0 < first
      break
    case 'lessThanOrEqual':
      excelBlank = 0 <= first
      break
    case 'equal':
      excelBlank = first === 0
      break
    case 'notEqual':
      excelBlank = first !== 0
      break
    case 'between':
      excelBlank = Math.min(first, second) <= 0 && 0 <= Math.max(first, second)
      break
    case 'notBetween':
      excelBlank = !(Math.min(first, second) <= 0 && 0 <= Math.max(first, second))
      break
    default:
      return false
  }
  const univerBlank = operator === 'notEqual' || operator === 'notBetween'
  return excelBlank !== univerBlank
}

function buildCellIsFormula(
  builder: ReturnType<UniverWorksheet['newConditionalFormattingRule']>,
  operator: string,
  anchor: string,
  first: number,
  second: number,
): CfHighlightBuilder | null {
  switch (operator) {
    case 'equal':
      return builder.whenFormulaSatisfied(`=${anchor}=${first}`)
    case 'notEqual':
      return builder.whenFormulaSatisfied(`=${anchor}<>${first}`)
    case 'greaterThan':
      return builder.whenFormulaSatisfied(`=${anchor}>${first}`)
    case 'greaterThanOrEqual':
      return builder.whenFormulaSatisfied(`=${anchor}>=${first}`)
    case 'lessThan':
      return builder.whenFormulaSatisfied(`=${anchor}<${first}`)
    case 'lessThanOrEqual':
      return builder.whenFormulaSatisfied(`=${anchor}<=${first}`)
    case 'between':
      return builder.whenFormulaSatisfied(
        `=AND(${anchor}>=${Math.min(first, second)},${anchor}<=${Math.max(first, second)})`,
      )
    case 'notBetween':
      return builder.whenFormulaSatisfied(
        `=NOT(AND(${anchor}>=${Math.min(first, second)},${anchor}<=${Math.max(first, second)}))`,
      )
    default:
      return null
  }
}

function buildHighlightCondition(
  builder: ReturnType<UniverWorksheet['newConditionalFormattingRule']>,
  rule: WorkbookRangeResult['conditionalRules'][number],
  anchor: string,
  coveredCells = 0,
): CfHighlightBuilder | null {
  const firstNumber = Number(rule.formulas[0])
  const secondNumber = Number(rule.formulas[1])
  switch (rule.ruleType) {
    case 'cellIs':
      if (!Number.isFinite(firstNumber)) {
        return buildCellIsNonNumeric(builder, rule, anchor, coveredCells)
      }
      if (
        (rule.operator === 'between' || rule.operator === 'notBetween') &&
        !Number.isFinite(secondNumber)
      ) {
        return null
      }
      if (
        rule.operator !== undefined &&
        coveredCells > 0 &&
        coveredCells <= CELLIS_FORMULA_CELL_LIMIT &&
        cellIsBlankDiverges(rule.operator, firstNumber, secondNumber)
      ) {
        return buildCellIsFormula(builder, rule.operator, anchor, firstNumber, secondNumber)
      }
      switch (rule.operator) {
        case 'greaterThan':
          return builder.whenNumberGreaterThan(firstNumber)
        case 'greaterThanOrEqual':
          return builder.whenNumberGreaterThanOrEqualTo(firstNumber)
        case 'lessThan':
          return builder.whenNumberLessThan(firstNumber)
        case 'lessThanOrEqual':
          return builder.whenNumberLessThanOrEqualTo(firstNumber)
        case 'equal':
          return builder.whenNumberEqualTo(firstNumber)
        case 'notEqual':
          return builder.whenNumberNotEqualTo(firstNumber)
        case 'between':
          return Number.isFinite(secondNumber)
            ? builder.whenNumberBetween(firstNumber, secondNumber)
            : null
        case 'notBetween':
          return Number.isFinite(secondNumber)
            ? builder.whenNumberNotBetween(firstNumber, secondNumber)
            : null
        default:
          return null
      }
    case 'containsText':
    case 'notContainsText':
    case 'beginsWith':
    case 'endsWith':
      return buildTextCondition(builder, rule, anchor, coveredCells)
    case 'containsBlanks':
      return builder.whenCellEmpty()
    case 'notContainsBlanks':
      return builder.whenCellNotEmpty()
    case 'containsErrors':
    case 'notContainsErrors':
      // Univer's calculate unit evaluates these operators but the facade
      // builder has no setter; build a placeholder text condition and
      // re-target the operator on the built rule (patchBuiltHighlightRule).
      return builder.whenTextContains('')
    case 'duplicateValues':
      return builder.setDuplicateValues()
    case 'uniqueValues':
      return builder.setUniqueValues()
    case 'top10':
      return rule.rank === undefined
        ? null
        : builder.setRank({
            isBottom: rule.bottom,
            isPercent: rule.percent,
            value: rule.rank,
          })
    case 'expression':
      return rule.formulas[0] ? builder.whenFormulaSatisfied(`=${rule.formulas[0]}`) : null
    default:
      return null
  }
}

/// Excel's text operators compare case-insensitively (containsText is
/// SEARCH-based), but Univer's evaluator is a raw indexOf — "SHORT" never
/// matches a containsText "Short" rule. Install the rule as a formula (the
/// file's own SEARCH/LEFT/RIGHT formula when present) and keep the cheaper
/// native condition for huge ranges, where the case gap is the lesser evil.
function buildTextCondition(
  builder: ReturnType<UniverWorksheet['newConditionalFormattingRule']>,
  rule: WorkbookRangeResult['conditionalRules'][number],
  anchor: string,
  coveredCells: number,
): CfHighlightBuilder | null {
  const text = rule.text
  if (!text) return null
  if (coveredCells > 0 && coveredCells <= CELLIS_FORMULA_CELL_LIMIT) {
    // Always synthesized: the file's own formula is anchored to its first
    // sqref cell, but Univer offsets from the top-left-sorted first range.
    const formula = synthesizeTextConditionFormula(rule.ruleType, text, anchor)
    if (formula) return builder.whenFormulaSatisfied(toCfFormula(formula))
  }
  switch (rule.ruleType) {
    case 'containsText':
      return builder.whenTextContains(text)
    case 'notContainsText':
      return builder.whenTextDoesNotContain(text)
    case 'beginsWith':
      return builder.whenTextStartsWith(text)
    case 'endsWith':
      return builder.whenTextEndsWith(text)
    default:
      return null
  }
}

function synthesizeTextConditionFormula(
  ruleType: string,
  text: string,
  anchor: string,
): string | null {
  const quoted = `"${text.replace(/"/g, '""')}"`
  switch (ruleType) {
    case 'containsText':
      return `NOT(ISERROR(SEARCH(${quoted},${anchor})))`
    case 'notContainsText':
      return `ISERROR(SEARCH(${quoted},${anchor}))`
    case 'beginsWith':
      return `LEFT(${anchor},LEN(${quoted}))=${quoted}`
    case 'endsWith':
      return `RIGHT(${anchor},LEN(${quoted}))=${quoted}`
    default:
      return null
  }
}

/// cellIs with a non-numeric operand: a quoted string or a cell reference /
/// expression, both installed as a formula rule so text compares the way
/// Excel does (case-insensitive: `"A"` highlights `a`). Univer's native text
/// rule is a strict `===`, so it is only the fallback for huge ranges where
/// a formula per cell is too expensive. `anchor` is the relative top-left of
/// the rule's first range, the cell Excel evaluates against.
function buildCellIsNonNumeric(
  builder: ReturnType<UniverWorksheet['newConditionalFormattingRule']>,
  rule: WorkbookRangeResult['conditionalRules'][number],
  anchor: string,
  coveredCells = 0,
): CfHighlightBuilder | null {
  const first = rule.formulas[0]
  const second = rule.formulas[1]
  if (!first) return null
  const quoted = /^"([\s\S]*)"$/.exec(first)
  switch (rule.operator) {
    case 'equal':
      if (!quoted) return builder.whenFormulaSatisfied(`=${anchor}=(${first})`)
      return coveredCells > 0 && coveredCells <= CELLIS_FORMULA_CELL_LIMIT
        ? builder.whenFormulaSatisfied(`=${anchor}=${escapeCfWildcards(first)}`)
        : builder.whenTextEqualTo(quoted[1]!.replace(/""/g, '"'))
    case 'notEqual':
      return builder.whenFormulaSatisfied(`=${anchor}<>${wrapOperand(first)}`)
    case 'greaterThan':
      return builder.whenFormulaSatisfied(`=${anchor}>${wrapOperand(first)}`)
    case 'greaterThanOrEqual':
      return builder.whenFormulaSatisfied(`=${anchor}>=${wrapOperand(first)}`)
    case 'lessThan':
      return builder.whenFormulaSatisfied(`=${anchor}<${wrapOperand(first)}`)
    case 'lessThanOrEqual':
      return builder.whenFormulaSatisfied(`=${anchor}<=${wrapOperand(first)}`)
    case 'between':
      return second
        ? builder.whenFormulaSatisfied(
            `=AND(${anchor}>=${wrapOperand(first)},${anchor}<=${wrapOperand(second)})`,
          )
        : null
    case 'notBetween':
      return second
        ? builder.whenFormulaSatisfied(
            `=NOT(AND(${anchor}>=${wrapOperand(first)},${anchor}<=${wrapOperand(second)}))`,
          )
        : null
    default:
      return null
  }
}

/// Univer's `=` treats `*` / `?` in a string operand as wildcards; Excel's
/// does not, so they are `~`-escaped before the literal enters the formula.
function escapeCfWildcards(quotedOperand: string): string {
  return quotedOperand.replace(/[*?]/g, '~$&')
}

/// Quoted strings must stay verbatim; anything else gets parenthesized so
/// composite expressions keep their precedence inside the comparison.
function wrapOperand(operand: string): string {
  return /^"[\s\S]*"$/.test(operand) ? operand : `(${operand})`
}

function applyDxfFormat(
  highlight: CfHighlightBuilder,
  dxfStyles: readonly WorkbookCellStyle[],
  dxfIndex: number | undefined,
): CfHighlightBuilder {
  const dxf = dxfIndex === undefined ? undefined : dxfStyles[dxfIndex]
  if (!dxf) return highlight
  let styled = highlight
  if (dxf.fillColor) styled = styled.setBackground(dxf.fillColor)
  if (dxf.fontColor) styled = styled.setFontColor(dxf.fontColor)
  if (dxf.bold) styled = styled.setBold(true)
  if (dxf.italic) styled = styled.setItalic(true)
  if (dxf.underline) styled = styled.setUnderline(true)
  if (dxf.strikethrough) styled = styled.setStrikethrough(true)
  return styled
}

function installCustom(
  shrink: boolean,
  style: WorkbookCellStyle | undefined,
): { custom?: Record<string, boolean> } {
  const custom = {
    ...(shrink ? { [SHRINK_TO_FIT_KEY]: true } : {}),
    ...protectionCustom(style).custom,
  }
  return Object.keys(custom).length > 0 ? { custom } : {}
}

/// xf protection flags ride along in ICellData.custom (Univer has no model).
export function protectionCustom(style: WorkbookCellStyle | undefined): {
  custom?: Record<string, boolean>
} {
  if (!style || (style.locked === undefined && style.hidden !== true)) return {}
  return {
    custom: {
      ...(style.locked === undefined ? {} : { [CELL_LOCKED_KEY]: style.locked }),
      ...(style.hidden === true ? { [CELL_HIDDEN_KEY]: true } : {}),
    },
  }
}

export function toUniverStyle(style: WorkbookCellStyle): IStyleData {
  const diagonal = style.borderDiagonal ? toUniverBorder(style.borderDiagonal) : undefined
  const borders = {
    ...(style.borderTop ? { t: toUniverBorder(style.borderTop) } : {}),
    ...(style.borderBottom ? { b: toUniverBorder(style.borderBottom) } : {}),
    ...(style.borderLeft ? { l: toUniverBorder(style.borderLeft) } : {}),
    ...(style.borderRight ? { r: toUniverBorder(style.borderRight) } : {}),
    ...(diagonal && style.diagonalDown ? { tl_br: diagonal } : {}),
    ...(diagonal && style.diagonalUp ? { bl_tr: diagonal } : {}),
  }
  return {
    ...(style.fontFamily ? { ff: escapeCssLeadingDigit(style.fontFamily) } : {}),
    ...(style.fontSize ? { fs: style.fontSize } : {}),
    bl: style.bold ? BooleanNumber.TRUE : BooleanNumber.FALSE,
    it: style.italic ? BooleanNumber.TRUE : BooleanNumber.FALSE,
    // Univer TextDecoration.DOUBLE = 10; the accounting variants read double
    // too (Excel draws them double over a wider line span).
    ...(style.underline
      ? {
          ul: {
            s: BooleanNumber.TRUE,
            ...(style.underlineStyle === 'double' || style.underlineStyle === 'doubleAccounting'
              ? { t: 10 }
              : {}),
          },
        }
      : {}),
    ...(style.strikethrough ? { st: { s: BooleanNumber.TRUE } } : {}),
    ...(style.vertAlign ? { va: baselineOffsetOf(style.vertAlign) } : {}),
    // xf alignment is fully resolved in the file: an explicit non-wrap cell
    // must override a WRAP column/row style at compose time.
    // centerContinuous rides on the overflow machinery (center-continuous.ts),
    // so it must not wrap: Excel renders a wrapText+centerContinuous title on
    // one line across the run, not folded inside the anchor cell (prod ref).
    tb:
      style.wrapText && style.horizontalAlignment !== 'centerContinuous'
        ? WrapStrategy.WRAP
        : WrapStrategy.OVERFLOW,
    ...(style.fontColor ? { cl: { rgb: style.fontColor } } : {}),
    // Like tb above: an explicit xf without a fill must BLOCK a filled
    // column/row style at compose time — Univer merges styles by key, so a
    // missing bg lets a <col style=> fill bleed through explicitly-styled
    // cells (Excel treats each xf as complete, never a merge). See
    // NO_FILL_STYLE for why the sentinel rather than bg: null.
    ...(style.fillColor ? { bg: { rgb: style.fillColor } } : { bg: { ...NO_FILL_STYLE } }),
    ...(style.numberFormat ? { n: { pattern: style.numberFormat } } : {}),
    ...(Object.keys(borders).length > 0 ? { bd: borders } : {}),
    ...(mapHorizontalAlignment(style.horizontalAlignment) === undefined
      ? {}
      : { ht: mapHorizontalAlignment(style.horizontalAlignment) }),
    ...(mapVerticalAlignment(style.verticalAlignment) === undefined
      ? {}
      : { vt: mapVerticalAlignment(style.verticalAlignment) }),
    ...(style.indent ? { pd: { l: style.indent * INDENT_STEP_PX } } : {}),
    ...(style.textRotation
      ? { tr: ooxmlTextRotationToUniver(style.textRotation) ?? undefined }
      : {}),
  }
}

function toUniverBorder(edge: NonNullable<WorkbookCellStyle['borderTop']>): {
  s: BorderStyleTypes
  cl: { rgb: string }
} {
  return {
    s: mapBorderStyle(edge.style),
    cl: { rgb: edge.color ?? '#000000' },
  }
}

export function mapBorderStyle(style: string): BorderStyleTypes {
  switch (style) {
    case 'hair':
      return BorderStyleTypes.HAIR
    case 'dotted':
      return BorderStyleTypes.DOTTED
    case 'dashed':
      return BorderStyleTypes.DASHED
    case 'dashDot':
      return BorderStyleTypes.DASH_DOT
    case 'dashDotDot':
      return BorderStyleTypes.DASH_DOT_DOT
    case 'double':
      return BorderStyleTypes.DOUBLE
    case 'medium':
      return BorderStyleTypes.MEDIUM
    case 'mediumDashed':
      return BorderStyleTypes.MEDIUM_DASHED
    case 'mediumDashDot':
      return BorderStyleTypes.MEDIUM_DASH_DOT
    case 'mediumDashDotDot':
      return BorderStyleTypes.MEDIUM_DASH_DOT_DOT
    case 'slantDashDot':
      return BorderStyleTypes.SLANT_DASH_DOT
    case 'thick':
      return BorderStyleTypes.THICK
    default:
      return BorderStyleTypes.THIN
  }
}

function mapHorizontalAlignment(value: string | undefined): HorizontalAlign | undefined {
  if (value === 'left') return HorizontalAlign.LEFT
  if (value === 'center') return HorizontalAlign.CENTER
  // Not a Univer alignment: center-continuous.ts paints it.
  if (value === 'centerContinuous') return CENTER_ACROSS_ALIGN as HorizontalAlign
  if (value === 'right') return HorizontalAlign.RIGHT
  if (value === 'justify') return HorizontalAlign.JUSTIFIED
  if (value === 'distributed') return HorizontalAlign.DISTRIBUTED
  return undefined
}

function mapVerticalAlignment(value: string | undefined): VerticalAlign | undefined {
  if (value === 'top') return VerticalAlign.TOP
  if (value === 'center') return VerticalAlign.MIDDLE
  if (value === 'bottom') return VerticalAlign.BOTTOM
  // Excel centres a justify/distributed block; Univer has no equivalent and
  // would otherwise fall through to its bottom default.
  if (value === 'justify' || value === 'distributed') return VerticalAlign.MIDDLE
  return undefined
}

export function disposeVisuals(disposables: { dispose(): void }[]): void {
  for (const disposable of disposables.splice(0)) disposable.dispose()
}

export function columnLetter(index: number): string {
  let label = ''
  for (let i = index; i >= 0; i = Math.floor(i / 26) - 1) {
    label = String.fromCharCode(65 + (i % 26)) + label
  }
  return label
}

/// Magic-byte check for downloaded images: the ai:fetch-image handler labels
/// bytes from the Content-Type header (JPEG fallback), so a WebP or other
/// unsupported payload could otherwise land in the xlsx as a mislabeled media
/// part that Excel cannot display.
export function sniffImageMime(base64: string): 'image/png' | 'image/jpeg' | 'image/gif' | null {
  let bytes: Uint8Array
  try {
    bytes = Uint8Array.from(atob(base64.slice(0, 16)), (char) => char.charCodeAt(0))
  } catch {
    return null
  }
  if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
    return 'image/png'
  }
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return 'image/jpeg'
  if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x38) {
    return 'image/gif'
  }
  return null
}

/// Natural dimensions of an image data URL (fallback matches the picker).
export function measureImage(dataUrl: string): Promise<{ width: number; height: number }> {
  return new Promise((resolve) => {
    const image = new Image()
    image.onload = () => resolve({ width: image.naturalWidth, height: image.naturalHeight })
    image.onerror = () => resolve({ width: 480, height: 320 })
    image.src = dataUrl
  })
}

/// Absolute A1 ref for a rectangular range string, quoted-sheet prefixed.
export function absRangeRef(sheetName: string, range: string): string {
  const bounds = parseRange(range)
  const name = sheetName.replace(/'/g, "''")
  return (
    `'${name}'!$${columnLabel(bounds.startColumn)}$${bounds.startRow + 1}` +
    `:$${columnLabel(bounds.endColumn)}$${bounds.endRow + 1}`
  )
}

/// Absolute A1 ref over one column, rows in 0-based coordinates.
export function a1RangeRef(
  sheetName: string,
  column: number,
  fromRow: number,
  toRow: number,
): string {
  const col = columnLetter(column)
  const name = sheetName.replace(/'/g, "''")
  return `'${name}'!$${col}$${fromRow + 1}:$${col}$${toRow + 1}`
}

/// Absolute A1 ref over one row, columns in 0-based coordinates.
export function a1RowRangeRef(
  sheetName: string,
  row: number,
  fromColumn: number,
  toColumn: number,
): string {
  const name = sheetName.replace(/'/g, "''")
  return `'${name}'!$${columnLetter(fromColumn)}$${row + 1}:$${columnLetter(toColumn)}$${row + 1}`
}

/// The sheet the float installs should target, resolved at timer-fire time —
/// and from the RENDERED sheet (the skeleton the canvas shows), not the
/// workbook model. A tab click during load can leave the model pointing at
/// the file's stored activeTab while the canvas already shows the clicked
/// sheet; trusting the model then installs (and Univer's float-DOM service,
/// which checks the model, keeps painting) the wrong sheet's floats over the
/// visible grid. Re-activating the rendered sheet heals the model so the
/// float service accepts the install; visually it is already there.
export function resolveRenderedSheetId(runtime: UniverRuntime): string | undefined {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return undefined
  const renderSheetId = (() => {
    try {
      return runtime.univer
        .__getInjector()
        .get(IRenderManagerService)
        .getRenderById(workbook.getId())
        ?.with(SheetSkeletonManagerService)
        .getCurrentParam()?.sheetId
    } catch {
      // Render modules not registered yet (redi throws): model fallback.
      return undefined
    }
  })()
  const sheetId = renderSheetId ?? workbook.getActiveSheet()?.getSheetId()
  if (!sheetId) return undefined
  if (workbook.getActiveSheet()?.getSheetId() !== sheetId) {
    const rendered = workbook.getSheetBySheetId(sheetId)
    if (rendered) workbook.setActiveSheet(rendered)
  }
  return sheetId
}

export function queueVisualInstall(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  visualDisposablesRef: { current: { dispose(): void }[] },
  visualInstallTimerRef: { current: ReturnType<typeof setTimeout> | null },
  chartEditRef?: { current: (chartPath: string, edit: ChartEditData) => void },
  chartVectorRef?: { current: (chartPath: string, range: string) => Promise<ChartVectorRead> },
  shapeEditRef?: { current: (visualId: string, changes: ShapeEditChanges) => void },
): void {
  const state = lazyWorkbookRef.current
  if (!state) return
  if (visualInstallTimerRef.current) clearTimeout(visualInstallTimerRef.current)
  visualInstallTimerRef.current = setTimeout(function install() {
    visualInstallTimerRef.current = null
    if (lazyWorkbookRef.current !== state) return
    const workbook = runtime.univerAPI.getActiveWorkbook()
    const workbookId = workbook?.getId()
    const render = workbookId
      ? runtime.univer.__getInjector().get(IRenderManagerService).getRenderById(workbookId)
      : null
    const renderMounted = (() => {
      try {
        return Boolean(render?.mainComponent && render.engine.getCanvasElement().isConnected)
      } catch {
        return false
      }
    })()
    if (!renderMounted) {
      visualInstallTimerRef.current = setTimeout(install, 100)
      return
    }
    const sheetId = resolveRenderedSheetId(runtime)
    if (!sheetId) return
    // Reinstalling mid-drag disposes the dragged node and kills its pointer
    // capture — hold off until the drop. Same for an open inline chart
    // editor, whose typed-in state lives in the float DOM.
    if (isVisualDragActive() || isChartEditorOpen()) {
      visualInstallTimerRef.current = setTimeout(install, 100)
      return
    }
    disposeVisuals(visualDisposablesRef.current)
    const addedVisuals = state.editJournal.visualAdds
    const visualEdits = state.editJournal.visualEdits
    // File visuals reflect pending edits: deleted ones disappear, moved ones
    // render at their journaled anchor.
    const fileVisuals =
      visualEdits.size === 0
        ? state.file.visuals
        : projectVisualEdits(state.file.visuals, visualEdits)
    const file =
      addedVisuals.length > 0 || fileVisuals !== state.file.visuals
        ? { ...state.file, visuals: [...fileVisuals, ...addedVisuals] }
        : state.file
    visualDisposablesRef.current = installWorkbookVisuals(
      runtime,
      file,
      sheetId,
      chartEditRef
        ? {
            edits: state.editJournal.chartEdits,
            onEdit: (chartPath, edit) => chartEditRef.current(chartPath, edit),
            ...(chartVectorRef
              ? { readVector: (chartPath, range) => chartVectorRef.current(chartPath, range) }
              : {}),
          }
        : undefined,
      shapeEditRef
        ? { onEdit: (visualId, changes) => shapeEditRef.current(visualId, changes) }
        : undefined,
    )
    state.installedVisualSheetId = sheetId
  }, 100)
}

/// Sparklines install separately from the floating visuals: dragging a
/// chart re-installs the visual pool, and rebuilding up to 200 sparkline
/// float DOMs with it would make every drag commit crawl.
export function queueSparklineInstall(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  sparklineDisposablesRef: { current: { dispose(): void }[] },
  sparklineTimerRef: { current: ReturnType<typeof setTimeout> | null },
): void {
  const state = lazyWorkbookRef.current
  if (!state) return
  if (sparklineTimerRef.current) clearTimeout(sparklineTimerRef.current)
  sparklineTimerRef.current = setTimeout(() => {
    sparklineTimerRef.current = null
    if (lazyWorkbookRef.current !== state) return
    // Fire-time rendered sheet, for the same stale-float reason as
    // queueVisualInstall above.
    const sheetId = resolveRenderedSheetId(runtime)
    if (!sheetId) return
    disposeVisuals(sparklineDisposablesRef.current)
    const sheetMeta = state.file.sheets.find((sheet) => sheet.id === sheetId)
    const sparklines: SparklineGroupState[] = [
      ...(state.deferredSparklines?.get(sheetId) ?? sheetMeta?.sparklines ?? []),
      ...state.editJournal.sparklineAdds
        .filter((entry) => entry.sheetId === sheetId)
        .map((entry) => ({
          type: entry.type,
          ...(entry.color === undefined ? {} : { color: entry.color }),
          cells: entry.cells,
        })),
    ]
    // In-cell rich-value pictures share the per-cell float DOM lifecycle.
    const cellImages = shownCellImages(state.editJournal, sheetId, sheetMeta?.cellImages ?? [])
    sparklineDisposablesRef.current = [
      ...(sparklines.length === 0 ? [] : installSparklines(runtime, sparklines, sheetId)),
      ...(cellImages.length === 0
        ? []
        : installCellImages(runtime, state.file.sessionId, cellImages, sheetId)),
    ]
  }, 100)
}

export function clearLazyState(state: LazyWorkbookState | null): void {
  if (!state) return
  for (const timer of state.retryTimers.values()) clearTimeout(timer)
  state.retryTimers.clear()
  state.loadingKeys.clear()
  state.loadedRanges.clear()
}

/**
 * A cell's stored value, as opposed to the text its number format renders.
 *
 * `lazyCellReader` reports both: `value` is the view model's display text and
 * `rawValue` the model value behind it. Display text is right for the AI's
 * reading tools (a date shows as a date) but wrong for anything that reports or
 * re-saves the data: General re-renders a number to fit the column width
 * (numfmt-fix.ts formatGeneral), so `=1/3` in a narrow column reads back as
 * "0.333333", and a consumer that treats that text as the value turns a
 * computed number into a string. Prefer the model value wherever the engine
 * has one.
 *
 * The exception is the cached-value fallback (formula-cached-fallback.ts):
 * when the engine's result is an error but the file carries a usable cached
 * value, the display deliberately shows the cache, and that visible value is
 * the better answer than the error literal behind it.
 */
export function modelCellValue(cell: {
  readonly value: CellScalar
  readonly rawValue?: CellScalar | undefined
}): CellScalar {
  const raw = cell.rawValue
  if (raw === undefined || raw === null) return cell.value
  if (typeof raw === 'string' && EXCEL_ERROR_LITERALS.has(raw)) {
    const display = cell.value
    // `null` is the engine not having written a result yet, not a fallback.
    if (
      display !== null &&
      display !== undefined &&
      !(typeof display === 'string' && EXCEL_ERROR_LITERALS.has(display))
    ) {
      return display
    }
  }
  return raw
}

/// Reads a cell's current content for AI previews and drift checks.
export function lazyCellReader(worksheet: UniverWorksheet): (address: string) => CellState {
  return (address) => {
    const range = worksheet.getRange(address)
    const formula = range.getFormula()
    // the AI and file-facing readers get the same text under every UI language
    const value = withCanonicalNumbers(() => range.getValue()) ?? null
    // getValue() reads the view model, where numfmt interceptors have
    // replaced dates/formatted numbers with display strings; keep the raw
    // model value alongside for type-sensitive consumers (find_replace).
    // Rich-text cells have no plain v (and no display v either — rendering
    // reads the p document directly): take the dataStream, minus the
    // document-terminating \r\n that would break wholeCell matches.
    const rawCell = range.getCellDatas()[0]?.[0]
    const richStream = rawCell?.p?.body?.dataStream
    // paragraph breaks (\r) become \n, matching extractRichText and typed text
    const richText =
      typeof richStream === 'string' ? richStream.replace(/\r\n$/, '').replace(/\r/g, '\n') : null
    const rawValue = (plainCellValue(rawCell?.v, rawCell?.t) ?? richText) as CellState['rawValue']
    // Formula cells also carry their computed value (the AI needs to see results
    // and error values like #REF!/#DIV/0!; drift checks compare only formula
    // text for formula cells, see planStillMatches)
    if (formula) return { value, formula, rawValue }
    return { value, rawValue }
  }
}

/// Sheet-aware variant: operations carry their own sheetId, which may differ
/// from the active sheet — resolve (and cache) the target worksheet per read.
export function lazyWorkbookCellReader(
  workbook: ActiveWorkbook,
): (address: string, sheetId: string) => CellState {
  const readers = new Map<string, (address: string) => CellState>()
  return (address, sheetId) => {
    let reader = readers.get(sheetId)
    if (!reader) {
      const worksheet = workbook.getSheetBySheetId(sheetId)
      if (!worksheet) throw new Error(`Unknown sheet: ${sheetId}`)
      reader = lazyCellReader(worksheet)
      readers.set(sheetId, reader)
    }
    return reader(address)
  }
}

/// Range-level variant of lazyCellEditable for bulk ops (fill_range / large
/// clear_range): checking the four corners is not enough because a range can
/// straddle the loaded region and the beyond-extent area with unloaded rows
/// in between — clamp to the file extent first, then require containment.
export function lazyRangeEditable(
  state: LazyWorkbookState,
  sheetId: string,
  bounds: { startRow: number; endRow: number; startColumn: number; endColumn: number },
): boolean {
  if (state.flags.preloadComplete) return true
  const extent = lazySheetScreenExtent(state, sheetId)
  if (!extent) return true
  const inExtentEndRow = Math.min(bounds.endRow, extent.rows - 1)
  const inExtentEndColumn = Math.min(bounds.endColumn, extent.columns - 1)
  // Entirely beyond the data extent: nothing left to stream in.
  if (inExtentEndRow < bounds.startRow || inExtentEndColumn < bounds.startColumn) return true
  // Rows/columns inserted this session are journal-owned — nothing streams
  // into them, so only the file-backed remainder needs the loaded window.
  // (A range fully inside an inserted column, like a fill source written
  // this session, is editable regardless of where the window sits.)
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  const fileBackedSpan = (
    axis: 'row' | 'column',
    start: number,
    end: number,
  ): { start: number; end: number } | null => {
    if (ops.length === 0) return { start, end }
    let first = -1
    let last = -1
    for (let position = start; position <= end; position += 1) {
      if (screenToFile(ops, axis, position) === null) continue
      if (first === -1) first = position
      last = position
    }
    return first === -1 ? null : { start: first, end: last }
  }
  const rows = fileBackedSpan('row', bounds.startRow, inExtentEndRow)
  const columns = fileBackedSpan('column', bounds.startColumn, inExtentEndColumn)
  if (rows === null || columns === null) return true
  const loaded = state.loadedRanges.get(sheetId)
  return (
    loaded !== undefined &&
    rows.start >= loaded.startRow &&
    rows.end <= loaded.endRow &&
    columns.start >= loaded.startColumn &&
    columns.end <= loaded.endColumn
  )
}

/// Mirrors the BeforeSheetEditStart streaming guard for AI-planned cells.
export function lazyCellEditable(
  state: LazyWorkbookState,
  sheetId: string,
  row: number,
  column: number,
): boolean {
  if (state.flags.preloadComplete) return true
  const extent = lazySheetScreenExtent(state, sheetId)
  if (!extent) return true
  if (row >= extent.rows || column >= extent.columns) return true
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  const journalOwned =
    ops.length > 0 &&
    (screenToFile(ops, 'row', row) === null || screenToFile(ops, 'column', column) === null)
  if (journalOwned) return true
  const loaded = state.loadedRanges.get(sheetId)
  return (
    loaded !== undefined &&
    row >= loaded.startRow &&
    row <= loaded.endRow &&
    column >= loaded.startColumn &&
    column <= loaded.endColumn
  )
}

/**
 * Applies an external-links update (genoffice#2109): installs the freshly
 * computed values into the recalc overlay so the grid shows them and the
 * next save writes them as the formulas' cached `<v>` — the stored `[n]`
 * formula text is untouched. Each cell's `kind` keeps its type: a boolean
 * stays a boolean and an error stays an error, instead of both becoming the
 * text of their display spelling. A cell whose report entry has no kind (the
 * file never cached a value for it) keeps whatever the file has.
 */
export function applyExternalLinkValues(
  state: LazyWorkbookState,
  runtime: UniverRuntime,
  report: { cells: readonly ExternalLinkCell[] },
): { applied: number; sheets: number } {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return { applied: 0, sheets: 0 }
  const idByName = new Map(
    workbook.getSheets().map((sheet) => [sheet.getSheetName().toLowerCase(), sheet.getSheetId()]),
  )
  const bySheet = new Map<string, Map<string, PinnedClosureCell>>()
  let applied = 0
  for (const cell of report.cells) {
    const overlayValue = externalLinkOverlayCell(cell)
    if (overlayValue === null) continue
    const sheetId = idByName.get(cell.sheet.toLowerCase())
    if (sheetId === undefined) continue
    const overlay = bySheet.get(sheetId) ?? new Map<string, PinnedClosureCell>()
    overlay.set(`${cell.row}:${cell.column}`, overlayValue)
    bySheet.set(sheetId, overlay)
    applied += 1
  }
  // The values go to a map of their own: they are a fresh sidecar
  // computation, so an incomplete engine run must not release them (the
  // incompleteRuns flag only qualifies engine-derived values), and a save
  // counts them as pending work of its own. A report is complete for the
  // workbook, so it replaces the previous external values.
  state.recalc.externalOverlay.clear()
  for (const [sheetId, overlay] of bySheet) {
    state.recalc.externalOverlay.set(sheetId, overlay)
    const loaded = state.loadedRanges.get(sheetId)
    const worksheet = workbook.getSheets().find((sheet) => sheet.getSheetId() === sheetId)
    if (worksheet && loaded && overlay.size > 0) {
      journalSuppression.active = true
      loadAutoHeightSuppression.active = true
      try {
        applyPinnedOverlay(worksheet, overlay, undefined, loaded)
      } finally {
        journalSuppression.active = false
        loadAutoHeightSuppression.active = false
      }
    }
  }
  return { applied, sheets: bySheet.size }
}

const SET_RANGE_VALUES_COMMAND = 'sheet.command.set-range-values'

/** What journalExternalLinkLiterals did, and how to undo it. */
export interface ExternalLinkLiteralJournal {
  /** Cells rewritten as literals. */
  readonly journaled: number
  /**
   * Puts the previous cell contents back. The file only gets the break if the
   * save that carries it lands, so a failed save must not leave the grid
   * showing literals the workbook does not have.
   */
  readonly restore: () => Promise<void>
}

type CellMatrix = { [row: number]: { [column: number]: ICellData | null } }

/**
 * Breaks one link's cells in the model (genoffice#2109): every formula cell
 * the usage scan reported becomes the literal its cached `<v>` holds, through
 * the set-range-values command so the edit journal records a literal
 * overwrite. A cell whose cache is an error or empty stays on the formula —
 * the save-time break transform freezes those file-side (`t="e"` survives
 * there, a journal edit would not).
 *
 * The previous cells are kept so the caller can roll the formulas back when
 * the save that was supposed to write the break does not happen.
 */
export async function journalExternalLinkLiterals(
  runtime: UniverRuntime,
  cells: readonly {
    sheet: string
    row: number
    column: number
    value: { kind: string; value?: number | string | boolean }
  }[],
): Promise<ExternalLinkLiteralJournal> {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) return { journaled: 0, restore: async () => {} }
  const unitId = workbook.getId()
  const commandService = runtime.univer.__getInjector().get(ICommandService)
  const sheetByName = new Map(
    workbook.getSheets().map((sheet) => [sheet.getSheetName().toLowerCase(), sheet]),
  )
  const patches = new Map<string, CellMatrix>()
  const previous = new Map<string, CellMatrix>()
  let journaled = 0
  for (const cell of cells) {
    const kind = cell.value.kind
    if (kind !== 'number' && kind !== 'text' && kind !== 'bool') continue
    const sheet = sheetByName.get(cell.sheet.toLowerCase())
    if (!sheet) continue
    const raw = cell.value.value
    const patch: ICellData =
      kind === 'number'
        ? { v: raw as number, t: CellValueType.NUMBER, f: null, si: null, p: null }
        : kind === 'bool'
          ? { v: raw as boolean, t: CellValueType.BOOLEAN, f: null, si: null, p: null }
          : { v: String(raw), t: CellValueType.STRING, f: null, si: null, p: null }
    const sheetId = sheet.getSheetId()
    // the formula (and its cache) the cell holds right now — what a failed
    // save has to put back
    const before = (sheet.getSheet().getCellMatrix().getMatrix() as unknown as CellMatrix)[
      cell.row
    ]?.[cell.column]
    const restoreMatrix = previous.get(sheetId) ?? {}
    restoreMatrix[cell.row] = {
      ...restoreMatrix[cell.row],
      [cell.column]: before === undefined || before === null ? null : { ...before },
    }
    previous.set(sheetId, restoreMatrix)
    const matrix = patches.get(sheetId) ?? {}
    matrix[cell.row] = { ...matrix[cell.row], [cell.column]: patch }
    patches.set(sheetId, matrix)
    journaled += 1
  }
  const apply = async (entries: ReadonlyMap<string, CellMatrix>): Promise<void> => {
    for (const [sheetId, matrix] of entries) {
      const rows = Object.keys(matrix).map(Number)
      const startRow = Math.min(...rows)
      const endRow = Math.max(...rows)
      const columns = rows.flatMap((row) => Object.keys(matrix[row]!).map(Number))
      await commandService.executeCommand(SET_RANGE_VALUES_COMMAND, {
        unitId,
        subUnitId: sheetId,
        range: {
          startRow,
          endRow,
          startColumn: Math.min(...columns),
          endColumn: Math.max(...columns),
        },
        value: matrix as Nullable<Record<number, Record<number, ICellData>>>,
      })
    }
  }
  await apply(patches)
  return { journaled, restore: () => apply(previous) }
}
