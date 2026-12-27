/**
 * The ribbon command dispatcher. Extracted from App.tsx; the App component
 * passes a RibbonCommandContext built fresh per call so refs and state never
 * go stale. Page-layout, export and save flows stay in App and arrive here
 * as callbacks.
 */
import {
  BaselineOffset,
  BooleanNumber,
  BorderStyleTypes,
  EDITOR_ACTIVATED,
  FOCUSING_EDITOR_INPUT_FORMULA,
  FOCUSING_EDITOR_STANDALONE,
  IConfirmService,
  IContextService,
  IUndoRedoService,
  LocaleService,
  WrapStrategy,
  type ICellData,
  type IStyleData,
} from '@univerjs/core'
import {
  mergeWouldDiscardValues,
  planRibbonMergeAction,
  selectionReachesUnloadedCells,
} from './merge-helpers'
import {
  SetInlineFormatBoldCommand,
  SetInlineFormatFontFamilyCommand,
  SetInlineFormatFontSizeCommand,
  SetInlineFormatItalicCommand,
  SetInlineFormatStrikethroughCommand,
  SetInlineFormatSubscriptCommand,
  SetInlineFormatSuperscriptCommand,
  SetInlineFormatTextColorCommand,
  SetInlineFormatUnderlineCommand,
} from '@univerjs/docs-ui'
import { IRenderManagerService, SHEET_VIEWPORT_KEY } from '@univerjs/engine-render'
import { SheetSkeletonManagerService } from '@univerjs/preset-sheets-core'
import { columnLabel, formatAddress } from '@genoffice/xlsx-gateway/domain/cell-address'
import type { WorkbookOperation } from '@genoffice/xlsx-gateway/domain/workbook-dsl'
import type { ApplyOutcome } from '@genoffice/xlsx-gateway/domain/workbook.types'
import { SET_ROW_IS_AUTO_HEIGHT_COMMAND } from './autofit-multi-row'
import { CELL_HIDDEN_KEY, CELL_LOCKED_KEY, effectiveSheetProtection } from './sheet-protection'
import { fullColumnSpans, fullRowSpans } from './autofit-selection'
import { applyFormatPainterClick } from './format-painter'
import { nextSheetName } from './op-executor'
import { handleInsertNotePicture } from './note-picture-actions'
import {
  comboSeriesSetDefaults,
  transposeChartSeries,
  type ChartSeriesVisualState,
} from '@genoffice/xlsx-gateway/domain/chart-visual'
import {
  applyFlashFillTemplate,
  flashFillFirstSource,
  inferFlashFillTemplate,
} from '@genoffice/xlsx-gateway/domain/flash-fill'
import type {
  WorkbookChartEdit,
  WorkbookStyleEdit,
  WorkbookVisualObject,
} from '../shared/desktop-api'
import {
  CELL_STYLE_PRESETS,
  CHART_LABEL_COMMANDS,
  CHART_LEGEND_COMMANDS,
  CHART_PALETTES,
  CHART_TYPE_COMMANDS,
} from './app-constants'
import {
  handleApplyFormula,
  handleCreateNamesFromSelection,
  handleFormatAsTable,
  handleImportCsv,
  handleOutline,
  openAdvancedFilterDialog,
  type DataToolsContext,
} from './data-tools-actions'
import {
  handleTableDesignCommand,
  selectedTableEcho,
  type TableDesignContext,
} from './table-design-actions'
import { outlineSummarySettings, setOutlineSummary } from './outline-actions'
import { handleVisualCommand, type VisualArrangeContext } from './visual-arrange-actions'
import { dedupeRows } from './dedupe'
import { workbookCellCounts } from './load-budget'
import {
  fullLoadGate,
  largestRangeCells,
  rangeHasStreamedFormulas,
  reorderGate,
  type ReorderGateVerdict,
} from './reorder-gate'
import { runStreamedErrorCheck } from './error-checking'
import { sortExpansion, type SortBounds, type SortExpansion } from './sort-expansion'
import {
  hyperlinkEditAt,
  isSheetRemoved,
  journalSize,
  NO_FILL_STYLE,
  recordNeutralStyleEdit,
  recordPageSetup,
  recordSparklineAdd,
  recordStructuralOp,
  removeStructuralOp,
  recordWorkbookProtection,
  removeSparklineAdd,
} from './edit-journal'
import { applyShowFormulasView, formulaViewSheets } from './formula-view'
import { t } from './i18n/locale'
import { requestCellsAction } from './insert-delete-cells'
import { applyRightToLeftView, sheetIsRightToLeft } from './sheet-rtl-view'
import type { CellsMode } from './insert-delete-cells'
import { mergeWorkbooksIntoCurrent } from './merge-workbooks'
import { openActiveDataValidationDropdown } from './data-validation-dropdown'
import {
  handleOpenSlicerPicker,
  handleOpenTimelinePicker,
  handleRefreshAllPivots,
  type PivotActionContext,
} from './pivot-actions'
import { CENTER_ACROSS_ALIGN, isBlankCell } from './center-across'
import { INDENT_STEP_PX, indentStepsOf, normalizeHexColor } from './selection-format'
import { collectDependents, collectPrecedents, installTraceArrows } from './trace-arrows'
import { stepFontSize } from './font-size-ladder'
import { handleThreadedCommentCommand } from './threaded-comment-actions'
import { threadStore } from './threaded-comments'
import {
  absRangeRef,
  applyFormatPatchToRange,
  characterWidthToPixels,
  attachVisualUndoToLastStep,
  getScrollAnchor,
  normalizeLinkTarget,
  topUndoElement,
  pushVisualUndo,
  revealCellBelowFreeze,
  queueSparklineInstall,
  workbookStructureLocked,
} from './univer-sync'
import {
  BORDER_COMMAND_TYPES,
  type ActiveWorkbook,
  lazySheetScreenExtent,
  type LazyWorkbookState,
  type UniverRuntime,
  type UniverWorksheet,
} from './univer-state'
import { stepSelectionDecimals } from './decimal-step'
import {
  handleInsertChart,
  handleInsertPicture,
  handleInsertPivotChart,
  handleInsertShape,
  startShapeDraw,
  type VisualActionContext,
} from './visual-actions'
import type { ChartDialogKind, ChartEditData, ShapeEditChanges } from './WorkbookVisuals'
import { clampZoomPercent, percentFromRatio, stepZoomPercent } from './zoom-range'
import { EXCEL_MAX_COL_WIDTH_CHARS, EXCEL_MAX_ROW_HEIGHT_PT } from './axis-size-limit'

/** The App refs/state the ribbon dispatcher needs; built fresh per call. */
export interface RibbonCommandContext {
  univerRef: { readonly current: UniverRuntime | null }
  lazyWorkbookRef: { current: LazyWorkbookState | null }
  /// Imported workbooks: run workbook DSL ops through the shared executor
  /// (op-executor.ts), the same path AI proposals take.
  runOps: (
    ops: readonly WorkbookOperation[],
    successMessage?: string | null,
  ) => Promise<ApplyOutcome>
  traceArrowsRef: { current: { disposables: { dispose(): void }[]; nextId: number } }
  sparklineDisposablesRef: { current: { dispose(): void }[] }
  sparklineTimerRef: { current: ReturnType<typeof setTimeout> | null }
  chartEditRef: { readonly current: (chartPath: string, edit: ChartEditData) => void }
  shapeEditRef: { readonly current: (visualId: string, changes: ShapeEditChanges) => void }
  refreshSelectionFormatRef: { readonly current: () => void }
  /// The grid's one zoom entry point: it applies the ratio and re-places the
  /// open cell editor, so the slider and the +/- buttons keep zooming while a
  /// cell is edited (worksheet.zoom() is refused there). It takes the percent
  /// the user sees (zoom-range.ts) and resolves once the zoom has landed.
  applyZoom: (percent: number) => Promise<unknown>
  selectedVisual: WorkbookVisualObject | null
  selectedChart: {
    readonly isPie: boolean
    readonly canLabel: boolean
    readonly seriesCount: number
    readonly categoryCount: number
    /// Current chart type echo ('combo' for a bar+line combo) — drives the
    /// combo tagging of Switch Row/Column.
    readonly currentType: string | null
    /// Current series (pending edits applied) for Switch Row/Column.
    readonly series: readonly ChartSeriesVisualState[]
  } | null
  setMessage: (message: string) => void
  /// Shows why an action that needs the complete data was refused: the
  /// Load-all offer, the in-progress notice, or `tooLarge` when the workbook
  /// is over the load budget.
  reportFullLoadGate: (verdict: Exclude<ReorderGateVerdict, 'allow'>, tooLarge: string) => void
  setChartDialog: (dialog: { kind: ChartDialogKind; editKey: string }) => void
  setSymbolDialogOpen: (open: boolean) => void
  openCellsDialog: (mode: CellsMode) => void
  /// Opens the Sort Warning; `answer` gets true for "expand the selection", false for "continue
  /// with the current selection", and is not called on Cancel.
  askSortExpansion: (answer: (expand: boolean) => void) => void
  setScreenshotDialogOpen: (open: boolean) => void
  setIconsDialogOpen: (open: boolean) => void
  setEquationDialogOpen: (open: boolean) => void
  openRecommendedCharts: () => void
  setPendingEdits: (count: number) => void
  visualContext: () => VisualActionContext
  dataToolsContext: () => DataToolsContext
  tableDesignContext: () => TableDesignContext
  visualArrangeContext: () => VisualArrangeContext
  pivotContext: () => PivotActionContext
  handlePageLayoutCommand: (rest: string) => void
  handleExportPdf: () => Promise<boolean>
}

/// Resolves interned style references and merges row/col/sheet styles —
/// raw getCellData().s can be a style-id string with no fields on it.
function selectionStyle(
  range: NonNullable<ReturnType<ActiveWorkbook['getActiveRange']>>,
): IStyleData {
  return range.getCellStyleData() ?? {}
}

/// The in-cell editor holds a text edit (not a formula, and not the formula
/// bar's standalone editor): a font button then formats the selected
/// characters — or arms the typing style at a caret — as Excel does, instead
/// of restyling the whole cell behind the editor. EDITOR_ACTIVATED tracks the
/// edit session itself; the FOCUSING_* bits follow DOM focus, which the
/// clicked ribbon button holds at this point.
function cellEditorHoldsText(runtime: UniverRuntime): boolean {
  const context = runtime.univer.__getInjector().get(IContextService)
  return (
    context.getContextValue(EDITOR_ACTIVATED) &&
    !context.getContextValue(FOCUSING_EDITOR_INPUT_FORMULA) &&
    !context.getContextValue(FOCUSING_EDITOR_STANDALONE)
  )
}

/// Commands whose wire format is `name:argument:extra` (three segments).
/// Every other command treats the whole remainder after the first colon as
/// the argument, because arguments like number-format patterns
/// ("h:mm:ss AM/PM") legitimately contain colons.
const EXTRA_SEGMENT_COMMANDS = new Set(['cellprot', 'sort-custom', 'border'])

/// `align:` arguments written straight to the style's `ht`. General is 0,
/// a value of the cell's own: without one it would show its row's or column's.
const RAW_HORIZONTAL: Record<string, number> = {
  general: 0,
  justify: 4,
  distributed: 6,
  centerContinuous: CENTER_ACROSS_ALIGN,
}

/// Univer's built-in header sizes, restored when headings toggle back on.
const DEFAULT_ROW_HEADER_WIDTH = 46
const DEFAULT_COLUMN_HEADER_HEIGHT = 20

/// OOXML error literals (Formulas › Error Checking scans display values).
const ERROR_VALUE_PATTERN = /^#(DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!)/
/// Row-major ordinal for "next error after the active cell" (> max columns).
const COLUMN_LIMIT = 20_000

/// ST_BorderStyle names accepted by the Format Cells line-style picker.
const BORDER_LINE_STYLE_TYPES: Record<string, BorderStyleTypes> = {
  thin: BorderStyleTypes.THIN,
  medium: BorderStyleTypes.MEDIUM,
  thick: BorderStyleTypes.THICK,
  double: BorderStyleTypes.DOUBLE,
  hair: BorderStyleTypes.HAIR,
  dashed: BorderStyleTypes.DASHED,
  dotted: BorderStyleTypes.DOTTED,
}

type ActiveRange = NonNullable<ReturnType<ActiveWorkbook['getActiveRange']>>

/// What the gate on the engine's reorder commands (App) answers for these cells.
function reorderVerdict(
  state: LazyWorkbookState,
  sheetId: string,
  bounds: readonly SortBounds[],
): ReorderGateVerdict {
  return reorderGate({
    formulaMode: state.formulaMode,
    preloadComplete: state.flags.preloadComplete,
    preloadRunning: state.flags.preloadRunning,
    isAddedSheet: state.editJournal.sheets.added.has(sheetId),
    cellCounts: workbookCellCounts(state.file.sheets),
    rangeCells: largestRangeCells(bounds),
    rangeHasStreamedFormulas: () => rangeHasStreamedFormulas(state, sheetId, bounds),
  })
}

function rangeBounds(range: ActiveRange): SortBounds {
  const startRow = range.getRow()
  const startColumn = range.getColumn()
  return {
    startRow,
    endRow: startRow + range.getHeight() - 1,
    startColumn,
    endColumn: startColumn + range.getWidth() - 1,
  }
}

/**
 * What the Sort Warning has to offer before a sort of the selection: the
 * selection with the data next to it, or null when nothing lies next to it.
 * Null too when the sort is going to be refused, by the sheet's protection or
 * by the gate on a workbook that is not fully loaded (its cells are not all
 * here to be looked at): the refusal then explains itself as it did before,
 * without a question in front of it. A selection that cannot be looked at is
 * not asked about either.
 */
export function sortExpansionOffer(
  state: LazyWorkbookState | null,
  worksheet: UniverWorksheet | undefined,
  range: ActiveRange,
): SortExpansion | null {
  if (!worksheet) return null
  try {
    const selection = rangeBounds(range)
    if (state) {
      const sheetId = worksheet.getSheetId()
      const protection = effectiveSheetProtection(state, sheetId)
      if (!protection || (protection.protected && !protection.allow.sort)) return null
      if (reorderVerdict(state, sheetId, [selection]) !== 'allow') return null
    }
    const sheet = worksheet.getSheet()
    // The last used row keeps whole columns from being read to the sheet's end. Sideways the
    // first empty column ends the reading, so the last used one is not looked for: finding it
    // takes a pass over every row.
    return sortExpansion(
      (row, column) => !isBlankCell(sheet.getCellRaw(row, column) ?? null),
      selection,
      { row: worksheet.getLastRow(), column: worksheet.getMaxColumns() - 1 },
    )
  } catch {
    return null
  }
}

/// Selects what "expand the selection" sorts, so the grid shows it, and returns it.
function selectSortExpansion(
  worksheet: UniverWorksheet,
  range: ActiveRange,
  expansion: SortExpansion,
): ActiveRange {
  const { startColumn, endColumn } = expansion.range
  return worksheet.getRange({ ...range.getRange(), startColumn, endColumn }).activate()
}

/**
 * Ribbon Custom Sort: asks the Sort Warning's question first, where it has one,
 * so the Sort dialog lists the columns of what will be sorted. `open` opens the
 * dialog; it gets the column the selection started on when the selection grew,
 * so the first level still stands on that one, and null otherwise.
 */
export function prepareCustomSort(
  ctx: RibbonCommandContext,
  open: (keyColumn: number | null) => void,
): void {
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  const range = workbook?.getActiveRange()
  // one row is refused when the dialog is confirmed, as before
  const expansion =
    range && range.getHeight() >= 2
      ? sortExpansionOffer(ctx.lazyWorkbookRef.current, worksheet, range)
      : null
  if (!worksheet || !range || !expansion) {
    open(null)
    return
  }
  ctx.askSortExpansion((expand) => {
    if (!expand) {
      open(null)
      return
    }
    try {
      selectSortExpansion(worksheet, range, expansion)
      open(range.getColumn())
    } catch (error: unknown) {
      ctx.setMessage(error instanceof Error ? error.message : t('appCommandFailed'))
    }
  })
}

/** Splits a `name:argument[:extra]` ribbon style command (see above). */
export function parseStyleCommand(command: string): {
  name: string
  argument: string
  extra: string
} {
  const nameEnd = command.indexOf(':')
  if (nameEnd === -1) return { name: command, argument: '', extra: '' }
  const name = command.slice(0, nameEnd)
  const rest = command.slice(nameEnd + 1)
  if (!EXTRA_SEGMENT_COMMANDS.has(name)) return { name, argument: rest, extra: '' }
  const argumentEnd = rest.indexOf(':')
  if (argumentEnd === -1) return { name, argument: rest, extra: '' }
  return { name, argument: rest.slice(0, argumentEnd), extra: rest.slice(argumentEnd + 1) }
}

export function handleRibbonCommand(ctx: RibbonCommandContext, command: string): void {
  if (command.startsWith('table-') && handleTableDesignCommand(ctx.tableDesignContext(), command)) {
    return
  }
  if (command.startsWith('visual:')) {
    handleVisualCommand(ctx.visualArrangeContext(), command)
    return
  }
  const runtime = ctx.univerRef.current
  if (!runtime) return
  if (command === 'undo' || command === 'redo') {
    void runtime.univerAPI[command]()
    return
  }
  if (command === 'redo-or-repeat') {
    // Excel's Ctrl+Y semantics: Redo when there is something to redo,
    // otherwise repeat the last action on the current selection (F4's
    // command). Keeps "Ctrl+Y after typing" doing what Excel users expect.
    const undoRedo = runtime.univer.__getInjector().get(IUndoRedoService)
    if (undoRedo.pitchTopRedoElement()) void runtime.univerAPI.redo()
    else void runtime.univerAPI.executeCommand('sheet.command.repeat-last-action')
    return
  }
  if (command.startsWith('error:')) {
    ctx.setMessage(command.slice('error:'.length))
    return
  }
  if (command === 'chart-select-data' || command === 'chart-format-pane') {
    const editKey = ctx.selectedVisual
      ? (ctx.selectedVisual.chartPath ?? ctx.selectedVisual.id)
      : undefined
    if (editKey) {
      ctx.setChartDialog({
        kind: command === 'chart-select-data' ? 'select-data' : 'format',
        editKey,
      })
    }
    return
  }
  // Chart Design tab commands act on the selected floating chart; file
  // charts key on their chart part path, in-memory ones on the visual id.
  if (command.startsWith('chart-') && command !== 'chart-delete') {
    const editKey = ctx.selectedVisual
      ? (ctx.selectedVisual.chartPath ?? ctx.selectedVisual.id)
      : undefined
    if (!editKey) return
    if (command.startsWith('chart-type-')) {
      const chartType = CHART_TYPE_COMMANDS.find((type) => command === `chart-type-${type}`)
      if (chartType) ctx.chartEditRef.current(editKey, { chartType })
    } else if (command.startsWith('chart-legend:')) {
      const legend = CHART_LEGEND_COMMANDS.find((pos) => command === `chart-legend:${pos}`)
      if (legend) ctx.chartEditRef.current(editKey, { legend })
    } else if (command.startsWith('chart-labels:')) {
      const labels = CHART_LABEL_COMMANDS.find((mode) => command === `chart-labels:${mode}`)
      // scatter/radar cannot save plot-level labels — fail here, not at ⌘S.
      if (labels && ctx.selectedChart?.canLabel) {
        ctx.chartEditRef.current(editKey, { dataLabels: labels })
      }
    } else if (command.startsWith('chart-grouping:')) {
      const grouping = (['clustered', 'stacked', 'percentStacked'] as const).find(
        (mode) => command === `chart-grouping:${mode}`,
      )
      if (grouping) ctx.chartEditRef.current(editKey, { grouping })
    } else if (command.startsWith('chart-colors:')) {
      const palette = CHART_PALETTES[command.slice('chart-colors:'.length)]
      if (!palette) return
      if (ctx.selectedChart?.isPie) {
        // Pie recolor varies by point, not by series.
        const count = Math.min(ctx.selectedChart.categoryCount, 64)
        if (count === 0) return
        ctx.chartEditRef.current(editKey, {
          pointColors: {
            '0': Object.fromEntries(
              Array.from({ length: count }, (_, index) => [
                String(index),
                palette[index % palette.length] ?? '#4472c4',
              ]),
            ),
          },
        })
        return
      }
      const count = Math.min(ctx.selectedChart?.seriesCount ?? 0, 24)
      if (count === 0) return
      ctx.chartEditRef.current(editKey, {
        seriesColors: Object.fromEntries(
          Array.from({ length: count }, (_, index) => [
            String(index),
            palette[index % palette.length] ?? '#4472c4',
          ]),
        ),
      })
    } else if (command.startsWith('chart-layout:')) {
      // Quick Layout presets: legend placement + data labels together,
      // labels picked per chart family (pie vs. axis charts).
      const labelsOn = ctx.selectedChart?.isPie ? ('category-percent' as const) : ('value' as const)
      const preset = {
        'chart-layout:1': { legend: 'right', dataLabels: labelsOn },
        'chart-layout:2': { legend: 'top', dataLabels: labelsOn },
        'chart-layout:3': { legend: 'bottom', dataLabels: 'none' },
        'chart-layout:4': { legend: 'none', dataLabels: labelsOn },
      }[command] as Pick<WorkbookChartEdit, 'legend' | 'dataLabels'> | undefined
      if (preset) {
        // Label-less families take the preset's legend only.
        const applied = ctx.selectedChart?.canLabel
          ? preset
          : { ...(preset.legend === undefined ? {} : { legend: preset.legend }) }
        ctx.chartEditRef.current(editKey, applied)
      }
    } else if (command.startsWith('chart-title:')) {
      ctx.chartEditRef.current(editKey, {
        title: command.slice('chart-title:'.length).slice(0, 255),
      })
    } else if (command.startsWith('chart-axis-cat:')) {
      const text = command.slice('chart-axis-cat:'.length).slice(0, 255)
      ctx.chartEditRef.current(editKey, { axisTitles: { category: text || null } })
    } else if (command.startsWith('chart-axis-val:')) {
      const text = command.slice('chart-axis-val:'.length).slice(0, 255)
      ctx.chartEditRef.current(editKey, { axisTitles: { value: text || null } })
    } else if (command === 'chart-switch-row-col') {
      const seriesSet = transposeChartSeries(ctx.selectedChart?.series ?? [], (n) =>
        t('appSeriesN', { n }),
      )
      if (!seriesSet) {
        ctx.setMessage(t('appNoCategoriesToSwitch'))
      } else {
        // A transposed combo keeps Insert Chart's shape; an untagged set
        // would collapse it into plain bars.
        ctx.chartEditRef.current(editKey, {
          seriesSet:
            ctx.selectedChart?.currentType === 'combo'
              ? comboSeriesSetDefaults(seriesSet)
              : seriesSet,
        })
      }
    }
    return
  }
  if (command === 'chart-delete' || command === 'shape-delete') {
    if (ctx.selectedVisual) ctx.shapeEditRef.current(ctx.selectedVisual.id, { remove: true })
    return
  }
  // Shape Format tab paints: `shape-fill:#rrggbb` / `shape-outline:none`.
  const paint = /^shape-(fill|outline):(#[0-9A-Fa-f]{6}|none)$/.exec(command)
  if (paint) {
    const [, target, color] = paint as unknown as [string, 'fill' | 'outline', string]
    if (ctx.selectedVisual) {
      ctx.shapeEditRef.current(
        ctx.selectedVisual.id,
        target === 'fill' ? { fillColor: color } : { lineColor: color },
      )
    }
    return
  }
  // Read-only-safe commands work on imported workbooks too.
  const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
  switch (command) {
    case 'find':
      void runtime.univerAPI.executeCommand('ui.operation.open-find-dialog')
      return
    case 'dv-dropdown-open':
      openActiveDataValidationDropdown(runtime)
      return
    case 'scroll-to-active': {
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveCell()
      if (worksheet && active) worksheet.scrollToCell(active.getRow(), active.getColumn())
      return
    }
    case 'copy':
    case 'cut':
    case 'paste':
      // The sheet clipboard implementation registers on the shared UI
      // command ids; paste falls back to the internal copy cache when the
      // Clipboard API is unavailable.
      void runtime.univerAPI.executeCommand(`univer.command.${command}`)
      return
    case 'paste-special:value':
      // Excel's Paste Special: Univer ships each variant as its own sheet
      // command, so they undo exactly like a plain paste.
      void runtime.univerAPI.executeCommand('sheet.command.paste-value')
      return
    case 'paste-special:formula':
      void runtime.univerAPI.executeCommand('sheet.command.paste-formula')
      return
    case 'paste-special:format':
      void runtime.univerAPI.executeCommand('sheet.command.paste-format')
      return
    case 'paste-special:col-width':
      void runtime.univerAPI.executeCommand('sheet.command.paste-col-width')
      return
    case 'paste-special:besides-border':
      void runtime.univerAPI.executeCommand('sheet.command.paste-besides-border')
      return
    case 'insert-sheet': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      if (!workbook) return
      if (ctx.lazyWorkbookRef.current) {
        const taken = workbook.getSheets().map((sheet) => sheet.getSheetName())
        void ctx.runOps([{ op: 'add_sheet', name: nextSheetName(taken) }], t('appSheetAdded'))
        return
      }
      if (workbookStructureLocked(ctx.lazyWorkbookRef.current)) {
        ctx.setMessage(t('appWorkbookStructureLocked'))
        return
      }
      try {
        workbook.insertSheet()
        ctx.setMessage(t('appSheetAdded'))
      } catch (error: unknown) {
        ctx.setMessage(error instanceof Error ? error.message : t('appSheetAddFailed'))
      }
      return
    }
    case 'format-painter':
    case 'format-painter:dblclick': {
      // Style deltas land as set-range-values mutations, so they journal
      // and save like any ribbon style edit.
      const action = applyFormatPainterClick(runtime, command === 'format-painter' ? 1 : 2)
      if (action === 'once') ctx.setMessage(t('appFormatCopied'))
      else if (action === 'lock') ctx.setMessage(t('appFormatPainterLocked'))
      return
    }
    case 'cf-open':
      // value 2 = the manage-rules list; other values preseed a new rule.
      void runtime.univerAPI.executeCommand('sheet.operation.open.conditional.formatting.panel', {
        value: 2,
      })
      return
    case 'dv-open':
      // Same trap as the CF panel: a missing params object silently no-ops.
      void runtime.univerAPI.executeCommand('data-validation.operation.open-validation-panel', {})
      return
    // Protecting goes through the shell's dialog; this is the no-password
    // unprotect and the "nothing to protect yet" feedback.
    case 'sheet-protect':
    case 'sheet-unprotect': {
      const state = ctx.lazyWorkbookRef.current
      if (!state) {
        ctx.setMessage(t('appProtectionNeedsFile'))
        return
      }
      const sheetId = worksheet?.getSheetId()
      if (!sheetId || isSheetRemoved(state.editJournal, sheetId)) return
      if (command === 'sheet-protect') {
        ctx.setMessage(t('appProtectionNeedsIndexed'))
        return
      }
      void ctx.runOps(
        [{ op: 'protect_sheet', sheetId, protected: false }],
        t('appProtectionWillRemove'),
      )
      return
    }
    case 'workbook-protect': {
      const state = ctx.lazyWorkbookRef.current
      if (!state) {
        ctx.setMessage(t('appProtectionNeedsFile'))
        return
      }
      const file = state.file.workbookProtection
      const original = file?.lockStructure ?? false
      const current = state.editJournal.workbookProtection.desired ?? original
      // Locking would be as irreversible as unlocking is impossible: the
      // gateway refuses to touch a password-bearing element either way.
      if (file?.hasPassword) {
        ctx.setMessage(t('appWorkbookProtectedWithPassword'))
        return
      }
      recordWorkbookProtection(state.editJournal, !current, original)
      ctx.setPendingEdits(journalSize(state.editJournal))
      ctx.setMessage(
        !current ? t('appWorkbookProtectionWillWrite') : t('appWorkbookProtectionWillRemove'),
      )
      return
    }
    case 'outline-group:rows':
    case 'outline-group:cols':
    case 'outline-group:auto':
    case 'outline-ungroup:rows':
    case 'outline-ungroup:cols':
    case 'outline-ungroup:auto':
    case 'outline-hide-detail:rows':
    case 'outline-hide-detail:cols':
    case 'outline-show-detail:rows':
    case 'outline-show-detail:cols':
    case 'outline-clear': {
      const [action, axis = 'auto'] = command.slice('outline-'.length).split(':')
      handleOutline(
        ctx.dataToolsContext(),
        action as 'group' | 'ungroup' | 'hide-detail' | 'show-detail' | 'clear',
        axis as 'rows' | 'cols' | 'auto',
      )
      return
    }
    case 'outline-summary-below':
    case 'outline-summary-right': {
      const sheetId = worksheet?.getSheetId()
      const current = outlineSummarySettings(ctx.lazyWorkbookRef.current, sheetId)
      const below = command === 'outline-summary-below'
      const next = below ? !current.below : !current.right
      setOutlineSummary(ctx.dataToolsContext(), below ? { below: next } : { right: next })
      // The toggle may not change journalSize; the message re-renders the ribbon.
      ctx.setMessage(
        `${next ? '✓' : '✗'} ${t(below ? 'appOutlineSummaryBelow' : 'appOutlineSummaryRight')}`,
      )
      return
    }
    case 'fill-down':
    case 'fill-right':
      void runtime.univerAPI.executeCommand(
        command === 'fill-down' ? 'sheet.command.copy-down' : 'sheet.command.copy-right',
      )
      return
    case 'fill-up':
    case 'fill-left': {
      // Univer ships copy-down/right only; up/left mirror them through the
      // auto-fill command with the selection's last row/column as source.
      const workbook = runtime.univerAPI.getActiveWorkbook()
      const active = workbook?.getActiveRange()
      if (!workbook || !worksheet || !active) return
      const up = command === 'fill-up'
      const { startRow, startColumn } = active.getRange()
      let { endRow, endColumn } = active.getRange()
      if (up && startRow === endRow) {
        if (endRow + 1 >= worksheet.getMaxRows()) return
        endRow += 1
      } else if (!up && startColumn === endColumn) {
        if (endColumn + 1 >= worksheet.getMaxColumns()) return
        endColumn += 1
      }
      void runtime.univerAPI.executeCommand('sheet.command.auto-fill', {
        unitId: workbook.getId(),
        subUnitId: worksheet.getSheetId(),
        sourceRange: {
          startRow: up ? endRow : startRow,
          endRow,
          startColumn: up ? startColumn : endColumn,
          endColumn,
        },
        targetRange: { startRow, endRow, startColumn, endColumn },
        applyType: 'COPY',
      })
      return
    }
    case 'clear-comments': {
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!worksheet || !active) return
      const { startRow, endRow, startColumn, endColumn } = active.getRange()
      const notes = worksheet
        .getNotes()
        .filter(
          (note) =>
            note.row >= startRow &&
            note.row <= endRow &&
            note.col >= startColumn &&
            note.col <= endColumn,
        )
      if (notes.length === 0) return
      const sheetId = worksheet.getSheetId()
      if (ctx.lazyWorkbookRef.current) {
        void ctx.runOps(
          notes.map((note) => ({
            op: 'set_note' as const,
            sheetId,
            address: formatAddress(note.row, note.col),
            text: null,
          })),
          null,
        )
        return
      }
      for (const note of notes) worksheet.getRange(note.row, note.col, 1, 1).deleteNote()
      return
    }
    case 'clear-hyperlinks': {
      const state = ctx.lazyWorkbookRef.current
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!state || !worksheet || !active) {
        ctx.setMessage(t('appLinksNeedFile'))
        return
      }
      const sheetId = worksheet.getSheetId()
      const { startRow, endRow, startColumn, endColumn } = active.getRange()
      if ((endRow - startRow + 1) * (endColumn - startColumn + 1) > 10_000) {
        ctx.setMessage(t('appClearLinksTooLarge'))
        return
      }
      const fileLinks = state.hyperlinkTargets.get(sheetId)
      const ops: WorkbookOperation[] = []
      for (let row = startRow; row <= endRow; row += 1) {
        for (let column = startColumn; column <= endColumn; column += 1) {
          const journaled = hyperlinkEditAt(state.editJournal, sheetId, row, column)
          const target = journaled === undefined ? fileLinks?.get(`${row}:${column}`) : journaled
          if (target) {
            ops.push({
              op: 'set_hyperlink',
              sheetId,
              address: formatAddress(row, column),
              target: null,
            })
          }
        }
      }
      if (ops.length === 0) return
      void ctx.runOps(ops, t('appLinkRemoved')).then(() => ctx.refreshSelectionFormatRef.current())
      return
    }
    case 'clear-contents':
      void runtime.univerAPI.executeCommand('sheet.command.clear-selection-content')
      return
    case 'clear-formats':
      void runtime.univerAPI.executeCommand('sheet.command.clear-selection-format')
      return
    case 'clear-all':
      void runtime.univerAPI.executeCommand('sheet.command.clear-selection-all')
      return
    case 'decimal-inc':
    case 'decimal-dec':
      // Not Univer's add/subtract-decimal commands: those read an explicit
      // "General" record as 9 decimals, so one click exploded to 10 places.
      // SetNumfmt mutations journal like any format edit either way.
      stepSelectionDecimals(runtime, command === 'decimal-inc' ? 1 : -1)
      return
    case 'filter-toggle': {
      // While the sheet is still loading the App.tsx gate already explains the
      // decline, so stay quiet rather than talk over it.
      const lazy = ctx.lazyWorkbookRef.current
      const stillLoading = lazy !== null && !lazy.flags.preloadComplete
      void runtime.univerAPI.executeCommand('sheet.command.smart-toggle-filter').then((ok) => {
        if (ok !== false || stillLoading) return
        // A canceling protection guard also answers false and has already spoken.
        const state = ctx.lazyWorkbookRef.current
        const sheetId = worksheet?.getSheetId()
        if (state && sheetId) {
          const protection = effectiveSheetProtection(state, sheetId)
          if (!protection || (protection.protected && !protection.allow.autoFilter)) return
        }
        ctx.setMessage(t('appFilterToggleFailed'))
      })
      return
    }
    case 'autofit-row-height':
    case 'autofit-col-width': {
      if (!worksheet) return
      const selections = (worksheet.getSelection()?.getActiveRangeList() ?? []).map((range) =>
        range.getRange(),
      )
      if (selections.length === 0) return
      const ranges =
        command === 'autofit-row-height'
          ? fullRowSpans(selections, worksheet.getMaxColumns())
          : fullColumnSpans(selections, worksheet.getMaxRows())
      void runtime.univerAPI.executeCommand(
        command === 'autofit-row-height'
          ? SET_ROW_IS_AUTO_HEIGHT_COMMAND
          : 'sheet.command.set-col-auto-width',
        { ranges },
      )
      return
    }
    case 'refresh-all': {
      const error = handleRefreshAllPivots(ctx.pivotContext())
      if (error) ctx.setMessage(error)
      return
    }
    case 'error-checking': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      if (!workbook || !worksheet) return
      const lazyState = ctx.lazyWorkbookRef.current
      if (lazyState && !lazyState.flags.preloadComplete) {
        // Streamed: the cell matrix only holds loaded regions, so page the
        // whole underlying file instead (same approach as Ctrl+F). The jump
        // loads the hit's range before scrolling to it.
        void runStreamedErrorCheck({
          runtime,
          lazyWorkbookRef: ctx.lazyWorkbookRef,
          setMessage: ctx.setMessage,
          refreshSelectionEcho: () => ctx.refreshSelectionFormatRef.current(),
        })
        return
      }
      const errors: { row: number; column: number; value: string }[] = []
      worksheet
        .getSheet()
        .getCellMatrix()
        .forValue((row, column, cell) => {
          const value = cell?.v
          if (typeof value === 'string' && ERROR_VALUE_PATTERN.test(value)) {
            errors.push({ row, column, value })
          }
          return undefined
        })
      if (errors.length === 0) {
        ctx.setMessage(t('appNoErrorsFound'))
        return
      }
      // Step to the first error after the active cell, wrapping around, so
      // repeated clicks cycle through all of them.
      const active = workbook.getActiveRange()
      const afterActive = active ? active.getRow() * COLUMN_LIMIT + active.getColumn() : -1
      const next =
        errors.find((error) => error.row * COLUMN_LIMIT + error.column > afterActive) ?? errors[0]
      if (!next) return
      worksheet.getRange(next.row, next.column, 1, 1).activate()
      // Programmatic selection emits no SelectionChanged; refresh the echo.
      ctx.refreshSelectionFormatRef.current()
      void runtime.univerAPI.executeCommand('sheet.command.scroll-to-cell', {
        range: {
          startRow: next.row,
          endRow: next.row,
          startColumn: next.column,
          endColumn: next.column,
        },
      })
      ctx.setMessage(
        t('appErrorsFound', {
          count: errors.length,
          cell: formatAddress(next.row, next.column),
          value: next.value,
        }),
      )
      return
    }
    case 'filter-reapply':
      void runtime.univerAPI.executeCommand('sheet.command.re-calc-filter')
      return
    case 'filter-clear':
      void runtime.univerAPI.executeCommand('sheet.command.clear-filter-criteria')
      return
    case 'filter-advanced':
      if (!worksheet) return
      if (!worksheet.getFilter()) {
        // No auto-filter yet: create one over the smart selection first
        // (the filter-toggle equivalent), then open on the fresh range.
        void runtime.univerAPI
          .executeCommand('sheet.command.smart-toggle-filter')
          .then(() => openAdvancedFilterDialog(ctx.dataToolsContext()))
        return
      }
      openAdvancedFilterDialog(ctx.dataToolsContext())
      return
    case 'insert-symbol':
      ctx.setSymbolDialogOpen(true)
      return
    case 'insert-screenshot':
      ctx.setScreenshotDialogOpen(true)
      return
    case 'recommended-charts-open':
      ctx.openRecommendedCharts()
      return
    case 'insert-icons':
      ctx.setIconsDialogOpen(true)
      return
    case 'insert-equation':
      ctx.setEquationDialogOpen(true)
      return
    case 'import-csv':
      handleImportCsv(ctx.dataToolsContext())
      return
    case 'insert-checkbox': {
      // The DV command gate in App cancels this (with its own message) while
      // the sheet's file rules are still streaming in.
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!active) {
        ctx.setMessage(t('appSelectCellFirst'))
        return
      }
      active.setDataValidation(runtime.univerAPI.newDataValidation().requireCheckbox().build())
      return
    }
    case 'comment-new':
    case 'comment-reply':
    case 'comment-delete':
    case 'comment-resolve':
    case 'comment-prev':
    case 'comment-next':
    case 'comments-pane-toggle':
    case 'note-pictures-pane-toggle':
    case 'note-show-all':
    case 'notes-convert':
      handleThreadedCommentCommand(ctx, command, (fallback) => handleRibbonCommand(ctx, fallback))
      return
    case 'note-insert-picture': {
      handleInsertNotePicture(ctx, runtime)
      return
    }
    case 'note-open': {
      // A cell holds either a thread or a note (Excel); the save keeps the thread.
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (
        worksheet &&
        active &&
        threadStore.get(worksheet.getSheetId(), active.getRow(), active.getColumn())
      ) {
        ctx.setMessage(t('appNoteCellHasThread'))
        return
      }
      // Opens the note editor popup at the primary selected cell; the
      // journal snapshots the sheet's notes and ⌘S writes legacy comments.
      void runtime.univerAPI.executeCommand('sheet.operation.add-note-popup')
      return
    }
    case 'note-delete': {
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (ctx.lazyWorkbookRef.current && worksheet && active) {
        void ctx.runOps(
          [
            {
              op: 'set_note',
              sheetId: worksheet.getSheetId(),
              address: formatAddress(active.getRow(), active.getColumn()),
              text: null,
            },
          ],
          null,
        )
        return
      }
      void runtime.univerAPI.executeCommand('sheet.command.delete-note')
      return
    }
    case 'note-prev':
    case 'note-next': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      const sheet = workbook?.getActiveSheet()
      const active = workbook?.getActiveRange()
      if (!sheet || !active) return
      const notes = [...sheet.getNotes()].sort((a, b) => a.row - b.row || a.col - b.col)
      if (notes.length === 0) {
        ctx.setMessage(t('appNoNotesOnSheet'))
        return
      }
      const row = active.getRow()
      const column = active.getColumn()
      // Reading order with wrap-around, like Excel's Previous/Next Comment.
      const target =
        command === 'note-next'
          ? (notes.find((note) => note.row > row || (note.row === row && note.col > column)) ??
            notes[0])
          : ([...notes]
              .reverse()
              .find((note) => note.row < row || (note.row === row && note.col < column)) ??
            notes[notes.length - 1])
      if (!target) return
      sheet.getRange(target.row, target.col, 1, 1).activate()
      void revealCellBelowFreeze(sheet, target.row, target.col)
      void runtime.univerAPI.executeCommand('sheet.operation.add-note-popup')
      return
    }
    case 'note-show-toggle':
      // Pins/unpins the popup of the note at the selection (no-op elsewhere).
      void runtime.univerAPI.executeCommand('sheet.command.toggle-note-popup')
      return
    case 'zoom-in':
    case 'zoom-out':
    case 'zoom-reset': {
      if (!worksheet) return
      const percent =
        command === 'zoom-reset'
          ? 100
          : stepZoomPercent(percentFromRatio(worksheet.getZoom()), command === 'zoom-in' ? 1 : -1)
      ctx.applyZoom(percent)
      ctx.setMessage(t('appZoom', { percent }))
      return
    }
    case 'zoom-to-selection': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      const selection = workbook?.getActiveRange()?.getRange()
      if (!workbook || !worksheet || !selection) {
        ctx.setMessage(t('appSelectCellFirst'))
        return
      }
      const render = runtime.univer
        .__getInjector()
        .get(IRenderManagerService)
        .getRenderById(workbook.getId())
      const skeleton = render?.with(SheetSkeletonManagerService).getCurrentSkeleton()
      if (!render || !skeleton) return
      const rows = skeleton.rowHeightAccumulation
      const columns = skeleton.columnWidthAccumulation
      // Accumulation arrays are unscaled; entry i is the bottom/right edge of
      // line i, so the selection's extent is end-edge minus start-1-edge.
      const top = selection.startRow > 0 ? (rows[selection.startRow - 1] ?? 0) : 0
      const bottom = rows[Math.min(selection.endRow, rows.length - 1)] ?? 0
      const left = selection.startColumn > 0 ? (columns[selection.startColumn - 1] ?? 0) : 0
      const right = columns[Math.min(selection.endColumn, columns.length - 1)] ?? 0
      const viewWidth = render.engine.width - skeleton.rowHeaderWidthAndMarginLeft
      const viewHeight = render.engine.height - skeleton.columnHeaderHeightAndMarginTop
      if (right <= left || bottom <= top || viewWidth <= 0 || viewHeight <= 0) return
      // the fit, as the whole percent the user will see
      const percent = percentFromRatio(
        Math.min(viewWidth / (right - left), viewHeight / (bottom - top)),
      )
      // Scroll only after the zoom lands: the scroll target clamps against
      // the viewport extents, and at the old ratio a selection near the grid
      // edge clamps short and ends up off-screen.
      void ctx.applyZoom(percent).then(() =>
        runtime.univerAPI.executeCommand('sheet.command.scroll-to-cell', {
          range: selection,
          forceTop: true,
          forceLeft: true,
        }),
      )
      ctx.setMessage(t('appZoom', { percent }))
      return
    }
    case 'toggle-headings': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      if (!workbook || !worksheet) return
      const sheetId = worksheet.getSheetId()
      const config = worksheet.getSheet().getConfig()
      const nextHidden = config.rowHeader.hidden !== BooleanNumber.TRUE
      // The skeleton reads these on every rebuild (sheet switches, reloads);
      // the two size commands below repaint the current view.
      config.rowHeader.hidden = nextHidden ? BooleanNumber.TRUE : BooleanNumber.FALSE
      config.columnHeader.hidden = nextHidden ? BooleanNumber.TRUE : BooleanNumber.FALSE
      const unitId = workbook.getId()
      // Univer's set-row-header-width infers the horizontal shift from the
      // corner viewport's width with a `|| 46` fallback; after hiding, that
      // reads 46 either way (stale value, or the fallback swallowing 0), so
      // re-showing computes a zero shift and leaves the grid under the
      // row-header strip. Record the expected viewport lefts and correct
      // after the commands — a no-op whenever Univer shifts correctly.
      const render = runtime.univer.__getInjector().get(IRenderManagerService).getRenderById(unitId)
      const scene = render?.scene
      const skeleton = render?.with(SheetSkeletonManagerService).getCurrentSkeleton()
      const viewMain = scene?.getViewport(SHEET_VIEWPORT_KEY.VIEW_MAIN)
      const viewColumnRight = scene?.getViewport(SHEET_VIEWPORT_KEY.VIEW_COLUMN_RIGHT)
      const nextWidth = nextHidden ? 0 : DEFAULT_ROW_HEADER_WIDTH
      const shift = skeleton ? nextWidth - skeleton.rowHeaderWidth : 0
      const mainLeft = (viewMain?.left ?? 0) + shift
      const columnRightLeft = (viewColumnRight?.left ?? 0) + shift
      void Promise.all([
        runtime.univerAPI.executeCommand('sheet.command.set-row-header-width', {
          unitId,
          subUnitId: sheetId,
          size: nextWidth,
        }),
        runtime.univerAPI.executeCommand('sheet.command.set-col-header-height', {
          unitId,
          subUnitId: sheetId,
          size: nextHidden ? 0 : DEFAULT_COLUMN_HEADER_HEIGHT,
        }),
      ]).then(() => {
        if (!viewMain || viewMain.left === mainLeft) return
        viewMain.left = mainLeft
        viewColumnRight?.setViewportSize({ left: columnRightLeft })
        scene?.makeDirty(true)
      })
      const state = ctx.lazyWorkbookRef.current
      if (state && !isSheetRemoved(state.editJournal, sheetId)) {
        recordPageSetup(state.editJournal, sheetId, { showHeadings: !nextHidden })
        ctx.setPendingEdits(journalSize(state.editJournal))
      }
      ctx.setMessage(t(nextHidden ? 'appHeadingsHidden' : 'appHeadingsShown'))
      return
    }
    case 'freeze-top-row':
      if (!worksheet) return
      if (ctx.lazyWorkbookRef.current) {
        void ctx.runOps(
          [{ op: 'set_freeze', sheetId: worksheet.getSheetId(), rows: 1, columns: 0 }],
          t('appTopRowFrozen'),
        )
        return
      }
      // Freeze/gridline changes journal from their mutations (App listener),
      // so Univer's undo/redo keeps the journal in step.
      worksheet.setFreeze({ startRow: 1, startColumn: -1, xSplit: 0, ySplit: 1 })
      ctx.setMessage(t('appTopRowFrozen'))
      return
    case 'freeze-first-col':
      if (!worksheet) return
      if (ctx.lazyWorkbookRef.current) {
        void ctx.runOps(
          [{ op: 'set_freeze', sheetId: worksheet.getSheetId(), rows: 0, columns: 1 }],
          t('appFirstColFrozen'),
        )
        return
      }
      worksheet.setFreeze({ startRow: -1, startColumn: 1, xSplit: 1, ySplit: 0 })
      ctx.setMessage(t('appFirstColFrozen'))
      return
    case 'replace':
      // Replacing over a partially streamed workbook would silently skip
      // unloaded regions; fully-loaded ones are safe.
      if (ctx.lazyWorkbookRef.current && !ctx.lazyWorkbookRef.current.flags.preloadComplete) {
        const lazy = ctx.lazyWorkbookRef.current
        ctx.reportFullLoadGate(
          fullLoadGate({
            formulaMode: lazy.formulaMode,
            preloadRunning: lazy.flags.preloadRunning,
            cellCounts: workbookCellCounts(lazy.file.sheets),
          }),
          t('appReplaceNeedsFullLoad'),
        )
        return
      }
      void runtime.univerAPI.executeCommand('ui.operation.open-replace-dialog')
      return
    case 'toggle-gridlines': {
      if (!worksheet) return
      const nextHidden = !worksheet.hasHiddenGridLines()
      worksheet.setHiddenGridlines(nextHidden)
      // The display toggle persists as sheetView@showGridLines on save.
      // The message also forces the render that refreshes the ribbon
      // checkbox (journalSize may not change here).
      const state = ctx.lazyWorkbookRef.current
      const sheetId = worksheet.getSheetId()
      if (state && !isSheetRemoved(state.editJournal, sheetId)) {
        ctx.setMessage(nextHidden ? t('appGridlinesHiddenSave') : t('appGridlinesShownSave'))
      } else {
        ctx.setMessage(nextHidden ? t('appGridlinesHidden') : t('appGridlinesShown'))
      }
      return
    }
    case 'toggle-show-formulas': {
      // Formula view is per-sheet state (sheetView/@showFormulas): remember it
      // for sheet switches and persist it on save.
      const sheetId = worksheet?.getSheetId()
      if (!sheetId) return
      const state = ctx.lazyWorkbookRef.current
      const sheets = formulaViewSheets(state)
      const next = !sheets.has(sheetId)
      if (next) sheets.add(sheetId)
      else sheets.delete(sheetId)
      applyShowFormulasView(runtime, state, sheetId)
      if (state && !isSheetRemoved(state.editJournal, sheetId)) {
        recordPageSetup(state.editJournal, sheetId, { showFormulas: next })
        ctx.setPendingEdits(journalSize(state.editJournal))
      }
      ctx.setMessage(next ? t('appShowingFormulas') : t('appShowingValues'))
      return
    }
    case 'toggle-right-to-left': {
      // Grid direction is per-sheet state (sheetView/@rightToLeft); the
      // mutation listener journals it, so Univer's own undo/redo of the
      // flip keeps the journal in step.
      if (!worksheet) return
      const next = !sheetIsRightToLeft(worksheet)
      applyRightToLeftView(runtime, next)
      ctx.setMessage(next ? t('appRightToLeftOn') : t('appRightToLeftOff'))
      return
    }
    case 'trace-precedents':
    case 'trace-dependents': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      const active = workbook?.getActiveRange()
      if (!workbook || !worksheet || !active) {
        ctx.setMessage(t('appSelectCellFirst'))
        return
      }
      const row = active.getRow()
      const column = active.getColumn()
      const idPrefix = `trace-${ctx.traceArrowsRef.current.nextId}`
      ctx.traceArrowsRef.current.nextId += 1
      if (command === 'trace-precedents') {
        const formula = worksheet.getRange(row, column).getFormula()
        if (!formula) {
          ctx.setMessage(t('appTraceNoFormula'))
          return
        }
        const result = collectPrecedents(formula, worksheet.getSheetName(), {
          lastRow: worksheet.getLastRow(),
          lastColumn: worksheet.getLastColumn(),
          maxRows: worksheet.getMaxRows(),
          maxColumns: worksheet.getMaxColumns(),
        })
        if (result.areas.length === 0 && result.offSheet === 0) {
          ctx.setMessage(t('appTraceNoRefs'))
          return
        }
        ctx.traceArrowsRef.current.disposables.push(
          ...installTraceArrows(
            runtime,
            worksheet,
            result.areas.map((area) => ({
              from: { row: area.startRow, column: area.startColumn },
              to: { row, column },
            })),
            result.areas,
            idPrefix,
          ),
        )
        ctx.setMessage(
          t('appTracedPrecedents', { count: result.areas.length }) +
            (result.offSheet > 0
              ? ` ${t('appTraceOffSheetRefs', { count: result.offSheet })}`
              : ''),
        )
        return
      }
      const result = collectDependents(workbook.getSnapshot(), worksheet.getSheetName(), {
        row,
        column,
      })
      const loadedNote =
        ctx.lazyWorkbookRef.current && !ctx.lazyWorkbookRef.current.flags.preloadComplete
          ? t('appLoadedRegionOnly')
          : ''
      if (result.cells.length === 0 && result.offSheet === 0) {
        ctx.setMessage(t('appTraceNoDependents', { note: loadedNote }))
        return
      }
      ctx.traceArrowsRef.current.disposables.push(
        ...installTraceArrows(
          runtime,
          worksheet,
          result.cells.map((cell) => ({ from: { row, column }, to: cell })),
          [],
          idPrefix,
        ),
      )
      ctx.setMessage(
        t('appTracedDependents', { count: result.cells.length, note: loadedNote }) +
          (result.offSheet > 0 ? ` ${t('appTraceOffSheetDeps', { count: result.offSheet })}` : ''),
      )
      return
    }
    case 'remove-arrows': {
      const traced = ctx.traceArrowsRef.current.disposables
      ctx.traceArrowsRef.current.disposables = []
      for (const disposable of traced) {
        try {
          disposable.dispose()
        } catch {
          // The float layer already died with a closed workbook.
        }
      }
      ctx.setMessage(traced.length > 0 ? t('appTraceArrowsRemoved') : t('appNoTraceArrows'))
      return
    }
    case 'workbook-statistics': {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      if (!workbook) return
      const snapshot = workbook.getSnapshot()
      let cells = 0
      let formulas = 0
      for (const sheet of Object.values(snapshot.sheets)) {
        for (const row of Object.values(sheet.cellData ?? {})) {
          for (const cell of Object.values(row ?? {}) as (ICellData | null | undefined)[]) {
            if (!cell) continue
            if (cell.v !== undefined && cell.v !== null && cell.v !== '') cells += 1
            if (typeof cell.f === 'string' && cell.f.length > 0) formulas += 1
          }
        }
      }
      const sheetCount = Object.keys(snapshot.sheets).length
      const loadedNote =
        ctx.lazyWorkbookRef.current && !ctx.lazyWorkbookRef.current.flags.preloadComplete
          ? t('appLoadedRegionOnly')
          : ''
      ctx.setMessage(
        t('appWorkbookStats', {
          sheets: sheetCount,
          cells: cells.toLocaleString(),
          formulas: formulas.toLocaleString(),
          note: loadedNote,
        }),
      )
      return
    }
    case 'freeze-here': {
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (worksheet && active && ctx.lazyWorkbookRef.current) {
        void ctx.runOps(
          [
            {
              op: 'set_freeze',
              sheetId: worksheet.getSheetId(),
              rows: active.getRow(),
              columns: active.getColumn(),
            },
          ],
          t('appFrozenAtSelection'),
        )
        return
      }
      if (worksheet && active) {
        const rows = active.getRow()
        const columns = active.getColumn()
        worksheet.setFreeze({
          startRow: rows > 0 ? rows : -1,
          startColumn: columns > 0 ? columns : -1,
          xSplit: columns,
          ySplit: rows,
        })
        ctx.setMessage(t('appFrozenAtSelection'))
      }
      return
    }
    case 'unfreeze':
      if (!worksheet) return
      if (ctx.lazyWorkbookRef.current) {
        void ctx.runOps(
          [{ op: 'set_freeze', sheetId: worksheet.getSheetId(), rows: 0, columns: 0 }],
          null,
        )
        return
      }
      worksheet.cancelFreeze()
      return
    case 'insert-cells':
    case 'delete-cells': {
      if (!worksheet) {
        ctx.setMessage(t('appSelectCellFirst'))
        return
      }
      requestCellsAction(
        runtime,
        command === 'insert-cells' ? 'insert' : 'delete',
        ctx.openCellsDialog,
      )
      return
    }
    case 'insert-row-here':
    case 'delete-row-here':
    case 'insert-col-here':
    case 'delete-col-here': {
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!worksheet || !active) {
        ctx.setMessage(t('appSelectCellFirst'))
        return
      }
      if (ctx.lazyWorkbookRef.current) {
        const sheetId = worksheet.getSheetId()
        const row = active.getRow() + 1
        const column = columnLabel(active.getColumn())
        const op: WorkbookOperation =
          command === 'insert-row-here'
            ? { op: 'insert_rows', sheetId, row, count: 1 }
            : command === 'delete-row-here'
              ? { op: 'delete_rows', sheetId, row, count: 1 }
              : command === 'insert-col-here'
                ? { op: 'insert_cols', sheetId, column, count: 1 }
                : { op: 'delete_cols', sheetId, column, count: 1 }
        void ctx.runOps([op], null)
        return
      }
      try {
        // BeforeCommandExecute gating decides whether the workbook allows it.
        if (command === 'insert-row-here') worksheet.insertRowsBefore(active.getRow(), 1)
        else if (command === 'delete-row-here') worksheet.deleteRows(active.getRow(), 1)
        else if (command === 'insert-col-here') worksheet.insertColumnsBefore(active.getColumn(), 1)
        else worksheet.deleteColumns(active.getColumn(), 1)
      } catch {
        // A canceled structural command already surfaced its own message.
      }
      return
    }
    default:
      break
  }
  if (command.startsWith('format-as-table:')) {
    const style = command.slice('format-as-table:'.length)
    const tableContext = ctx.tableDesignContext()
    if (selectedTableEcho(tableContext)) {
      handleTableDesignCommand(tableContext, `table-style:${style}`)
    } else {
      handleFormatAsTable(ctx.dataToolsContext(), style)
    }
    return
  }
  if (command.startsWith('use-in-formula:')) {
    // Unlike Excel, this commits immediately instead of opening the editor,
    // so a non-empty cell (say, the header a Create-from-Selection left
    // selected) would silently lose its formula or value — refuse instead.
    const workbook = runtime.univerAPI.getActiveWorkbook()
    const active = workbook?.getActiveRange()
    if (!workbook || !worksheet || !active) {
      ctx.setMessage(t('appSelectCellFirst'))
      return
    }
    const cell = worksheet.getRange(active.getRow(), active.getColumn(), 1, 1)
    const value = cell.getValue()
    if (cell.getFormula() || (value != null && value !== '')) {
      ctx.setMessage(t('appUseInFormulaNeedsEmptyCell'))
      return
    }
    // Defined names contain no colons, so the remainder is the whole name.
    const error = handleApplyFormula(
      ctx.dataToolsContext(),
      `=${command.slice('use-in-formula:'.length)}`,
    )
    if (error) ctx.setMessage(error)
    return
  }
  if (command === 'create-names:top' || command === 'create-names:left') {
    handleCreateNamesFromSelection(
      ctx.dataToolsContext(),
      command === 'create-names:top' ? 'top' : 'left',
    )
    return
  }
  if (command.startsWith('cell-style:')) {
    const presets = CELL_STYLE_PRESETS[command.slice('cell-style:'.length)]
    const range = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
    if (!presets || !range) {
      ctx.setMessage(t('appSelectCellsFirst'))
      return
    }
    for (const patch of presets) applyFormatPatchToRange(range, patch)
    ctx.setMessage(t('appCellStyleApplied'))
    return
  }
  if (command.startsWith('insert-chart:')) {
    void handleInsertChart(ctx.visualContext(), command.slice('insert-chart:'.length))
    return
  }
  if (command.startsWith('insert-pivot-chart:')) {
    void handleInsertPivotChart(ctx.visualContext(), command.slice('insert-pivot-chart:'.length))
    return
  }
  if (command === 'slicer-open') {
    handleOpenSlicerPicker(ctx.pivotContext())
    return
  }
  if (command === 'timeline-open') {
    handleOpenTimelinePicker(ctx.pivotContext())
    return
  }
  if (command.startsWith('insert-shape:')) {
    // Excel parity: gallery pick arms the crosshair draw mode (click = default
    // size, drag = custom, Shift = square, Esc = cancel)
    startShapeDraw(ctx.visualContext(), command.slice('insert-shape:'.length))
    return
  }
  if (command === 'insert-textbox') {
    handleInsertShape(ctx.visualContext(), 'rect', true)
    return
  }
  if (command === 'insert-picture') {
    handleInsertPicture(ctx.visualContext())
    return
  }
  if (command === 'format-as-table') {
    const existing = selectedTableEcho(ctx.tableDesignContext())
    if (existing) ctx.setMessage(t('appTableAlreadyInTable', { name: existing.name }))
    else handleFormatAsTable(ctx.dataToolsContext(), 'TableStyleMedium2')
    return
  }
  if (command.startsWith('page-layout:')) {
    ctx.handlePageLayoutCommand(command.slice('page-layout:'.length))
    return
  }
  if (command === 'export-pdf') {
    void ctx.handleExportPdf()
    return
  }
  if (command.startsWith('row-height:') || command.startsWith('col-width:')) {
    const active = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
    if (!worksheet || !active) {
      ctx.setMessage(t('appSelectCellFirst'))
      return
    }
    const isRow = command.startsWith('row-height:')
    const value = Number(command.slice(command.indexOf(':') + 1))
    // file units: points for rows, character width for columns
    const max = isRow ? EXCEL_MAX_ROW_HEIGHT_PT : EXCEL_MAX_COL_WIDTH_CHARS
    if (!Number.isFinite(value) || value < 0 || value > max) return
    const area = active.getRange()
    const pixels = Math.round(isRow ? (value * 96) / 72 : characterWidthToPixels(value))
    const first = isRow ? area.startRow : area.startColumn
    const count = (isRow ? area.endRow : area.endColumn) - first + 1
    // a size that comes to no pixels hides the lines, as Excel does with 0;
    // Unhide brings them back at the height they had
    if (pixels <= 0) {
      if (isRow) worksheet.hideRows(first, count)
      else worksheet.hideColumns(first, count)
    } else if (isRow) worksheet.setRowHeightsForced(first, count, pixels)
    else worksheet.setColumnWidths(first, count, pixels)
    return
  }
  if (command.startsWith('zoom:')) {
    const raw = Number(command.slice('zoom:'.length))
    if (worksheet && Number.isFinite(raw)) {
      const percent = clampZoomPercent(raw)
      ctx.applyZoom(percent)
      ctx.setMessage(t('appZoom', { percent }))
    }
    return
  }
  // Excel's PageUp/PageDown (Alt+ = one screen left/right): move the active
  // cell by one viewport of rows/columns and scroll the view with it, keeping
  // the cell's on-screen position.
  if (command.startsWith('page-row:') || command.startsWith('page-col:')) {
    const horizontal = command.startsWith('page-col:')
    const direction = command.endsWith(':-1') ? -1 : 1
    const workbook = runtime.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    const active = workbook?.getActiveRange()
    if (!workbook || !sheet || !active) return
    // typing in a cell: PageUp/Down belongs to the editor, not navigation
    const editing = workbook as unknown as { isCellEditing?(): boolean }
    if (editing.isCellEditing?.()) return
    let visible: {
      startRow: number
      endRow: number
      startColumn: number
      endColumn: number
    } | null = null
    try {
      visible = sheet.getVisibleRange()
    } catch {
      /* no scroll render controller yet (still booting) */
    }
    if (!visible) return
    const page = horizontal
      ? Math.max(1, visible.endColumn - visible.startColumn)
      : Math.max(1, visible.endRow - visible.startRow)
    const maxRow = sheet.getMaxRows() - 1
    const maxColumn = sheet.getMaxColumns() - 1
    const clamp = (value: number, max: number): number => Math.min(max, Math.max(0, value))
    const row = horizontal ? active.getRow() : clamp(active.getRow() + direction * page, maxRow)
    const column = horizontal
      ? clamp(active.getColumn() + direction * page, maxColumn)
      : active.getColumn()
    // Anchor from the scroll state, not visible.start*: on RTL sheets
    // getVisibleRange().startColumn is not what scrollToCell anchors, and a
    // vertical page must keep the horizontal scroll bit-exact (and vice
    // versa). Paging keeps logical direction, like the arrow keys.
    const rtl = sheet.getSheet().getConfig().rightToLeft === BooleanNumber.TRUE
    const anchor = getScrollAnchor(workbook, sheet) ?? {
      row: visible.startRow,
      column: rtl ? visible.endColumn : visible.startColumn,
    }
    // The RTL scroll state records home as a flush-right sentinel (column 0).
    // scrollToCell round-trips it absolutely (vertical pages keep it so the
    // horizontal position stays capped at exactly flush), but horizontal page
    // arithmetic needs the true visually-left column.
    const anchorColumn =
      rtl && horizontal ? Math.max(anchor.column, visible.endColumn) : anchor.column
    const viewRow = horizontal ? anchor.row : clamp(anchor.row + direction * page, maxRow)
    const viewColumn = horizontal
      ? clamp(anchorColumn + direction * page, maxColumn)
      : anchor.column
    workbook.setActiveRange(sheet.getRange(row, column))
    sheet.scrollToCell(viewRow, viewColumn)
    return
  }
  const range = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
  if (!range) {
    ctx.setMessage(t('appSelectRangeFirst'))
    return
  }
  const { name, argument, extra } = parseStyleCommand(command)
  // Excel persists select-all / full-column formatting as the columns'
  // DEFAULT format: new cells inherit it at any row, forever. Univer only
  // materializes styles onto cells within the current grid bounds, so
  // without this a reopened workbook types in the theme font again (r124),
  // and a column whose <col style=> carried a fill shows it again below the
  // grid after No Fill.
  const recordFullHeightColumnStyle = (delta: WorkbookStyleEdit, undoTopBefore: unknown): void => {
    const state = ctx.lazyWorkbookRef.current
    const sheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
    const sheetId = sheet?.getSheetId()
    if (!state || !sheet || !sheetId || isSheetRemoved(state.editJournal, sheetId)) return
    if (range.getRow() !== 0 || range.getHeight() < sheet.getMaxRows()) return
    const op = {
      kind: 'set-col-style' as const,
      start: range.getColumn(),
      end: range.getColumn() + range.getWidth() - 1,
      style: delta,
    }
    recordStructuralOp(state.editJournal, sheetId, op)
    ctx.setPendingEdits(journalSize(state.editJournal))
    // ⌘Z must also retract the column default, or a save after undo would
    // still write <col style> and new cells would inherit the undone format.
    // Attached to the font command's own undo entry: one press reverts the
    // whole action, and no extra undo-carry truncation point appears
    attachVisualUndoToLastStep(
      runtime,
      {
        undo: () => {
          removeStructuralOp(state.editJournal, sheetId, op)
          ctx.setPendingEdits(journalSize(state.editJournal))
        },
        redo: () => {
          recordStructuralOp(state.editJournal, sheetId, op)
          ctx.setPendingEdits(journalSize(state.editJournal))
        },
      },
      undoTopBefore,
    )
  }
  // The facade's "no line" takes the underline and the strikethrough off together. One of them
  // alone goes by the command the facade itself uses, which leaves filtered-out rows as they are.
  const clearFontLine = (type: 'ul' | 'st'): void => {
    const workbook = runtime.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    if (!workbook || !sheet) return
    runtime.univerAPI.syncExecuteCommand('sheet.command.set-style', {
      unitId: workbook.getId(),
      subUnitId: sheet.getSheetId(),
      range: range.getRange(),
      style: { type, value: null },
    })
  }
  try {
    const style = selectionStyle(range)
    switch (name) {
      case 'bold':
        // An explicit :on/:off argument sets absolutely (Format Cells
        // dialog); no argument keeps ribbon toggle behavior. In the cell
        // editor the toggle works on the selected characters only — the
        // whole-cell write would overwrite that key on every rich-text run
        // (the inline command derives the toggle from the selection itself).
        if (!argument && cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(SetInlineFormatBoldCommand.id)
          break
        }
        range.setFontWeight(
          argument
            ? argument === 'on'
              ? 'bold'
              : null
            : style.bl === BooleanNumber.TRUE
              ? null
              : 'bold',
        )
        break
      case 'italic':
        if (!argument && cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(SetInlineFormatItalicCommand.id)
          break
        }
        range.setFontStyle(
          argument
            ? argument === 'on'
              ? 'italic'
              : null
            : style.it === BooleanNumber.TRUE
              ? null
              : 'italic',
        )
        break
      case 'underline': {
        if (!argument && cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(SetInlineFormatUnderlineCommand.id)
          break
        }
        if (argument === 'double') {
          // Toggle: Excel's double-underline button removes an existing
          // double underline. setValue merges the style patch range-wide.
          const current = style.ul as { s?: number; t?: number } | undefined
          const isDouble = current?.s === BooleanNumber.TRUE && current.t === 10
          range.setValue({
            s: { ul: isDouble ? null : { s: BooleanNumber.TRUE, t: 10 } },
          } as unknown as ICellData)
          break
        }
        if (argument ? argument === 'on' : style.ul?.s !== BooleanNumber.TRUE)
          range.setFontLine('underline')
        else clearFontLine('ul')
        break
      }
      case 'superscript':
      case 'subscript': {
        // Inside the cell editor the buttons work on the selected characters
        // ("1st" with a raised "st"); Univer's inline command toggles the run
        // style and arms the typing style when the caret is collapsed.
        if (cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(
            name === 'superscript'
              ? SetInlineFormatSuperscriptCommand.id
              : SetInlineFormatSubscriptCommand.id,
          )
          break
        }
        // Whole-cell font vertAlign; the two are mutually exclusive, and
        // pressing the active one returns the cell to the baseline.
        const offset =
          name === 'superscript' ? BaselineOffset.SUPERSCRIPT : BaselineOffset.SUBSCRIPT
        range.setValue({
          s: { va: style.va === offset ? null : offset },
        } as unknown as ICellData)
        break
      }
      case 'strike':
        if (!argument && cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(SetInlineFormatStrikethroughCommand.id)
          break
        }
        if (argument ? argument === 'on' : style.st?.s !== BooleanNumber.TRUE)
          range.setFontLine('line-through')
        else clearFontLine('st')
        break
      case 'align':
        // The alignments the facade helper lacks set the raw style key (same
        // mutation shape, journals identically). The helper only accepts
        // 'left' | 'center' | 'normal' — and 'normal' (confusingly) maps to
        // RIGHT — so translate 'right' before calling it; anything else
        // would hit its throwing default branch.
        if (Object.hasOwn(RAW_HORIZONTAL, argument)) {
          range.setValue({ s: { ht: RAW_HORIZONTAL[argument] } } as unknown as ICellData)
        } else {
          range.setHorizontalAlignment(
            argument === 'right' ? 'normal' : (argument as 'left' | 'center'),
          )
        }
        break
      case 'valign':
        range.setVerticalAlignment(argument as 'top' | 'middle' | 'bottom')
        break
      case 'wrap':
        // An explicit :on/:off sets absolutely (Format Cells dialog).
        range.setWrap(argument ? argument === 'on' : style.tb !== WrapStrategy.WRAP)
        break
      case 'indent': {
        // Renders as left padding (pd) and journals through the normal
        // set-range-values channel, so it is visible and undoable.
        const steps = Number(argument)
        if (!Number.isInteger(steps) || steps < 0 || steps > 250) return
        range.setValue({
          s: { pd: steps === 0 ? null : { l: steps * INDENT_STEP_PX } },
        } as unknown as ICellData)
        break
      }
      case 'indent-step': {
        // Ribbon buttons move every selected cell by one step relative to its
        // own indent, so mixed levels stay mixed (Excel behavior).
        const delta = Number(argument)
        if (!worksheet || (delta !== 1 && delta !== -1)) return
        const rows = range.getHeight()
        const columns = range.getWidth()
        if (rows * columns > 10_000) {
          ctx.setMessage(t('appClearLinksTooLarge'))
          return
        }
        const top = range.getRow()
        const left = range.getColumn()
        const matrix = Array.from({ length: rows }, (_, r) =>
          Array.from({ length: columns }, (_, c) => {
            const current = indentStepsOf(
              worksheet.getRange(top + r, left + c, 1, 1).getCellStyleData() ?? {},
            )
            const steps = Math.min(250, Math.max(0, current + delta))
            return { s: { pd: steps === 0 ? null : { l: steps * INDENT_STEP_PX } } }
          }),
        )
        range.setValues(matrix as unknown as ICellData[][])
        break
      }
      case 'cellprot': {
        // No Univer model for cell protection — journal the neutral delta
        // directly. File-only: not rendered, not undoable.
        const state = ctx.lazyWorkbookRef.current
        if (!state) {
          ctx.setMessage(t('appSettingNeedsFile'))
          return
        }
        const sheetId = worksheet?.getSheetId()
        if (!sheetId || isSheetRemoved(state.editJournal, sheetId)) return
        if (range.getHeight() * range.getWidth() > 10_000) {
          ctx.setMessage(t('appTooManyCellsForSetting'))
          return
        }
        const delta: WorkbookStyleEdit = {}
        if (argument === 'locked-on') delta.protectionLocked = true
        else if (argument === 'locked-off') delta.protectionLocked = false
        if (extra === 'hidden-on') delta.protectionHidden = true
        else if (extra === 'hidden-off') delta.protectionHidden = false
        if (Object.keys(delta).length === 0) return
        const protection = effectiveSheetProtection(state, sheetId)
        if (protection?.protected && !protection.allow.formatCells) {
          ctx.setMessage(t('appProtectedSheetCommandBlocked'))
          return
        }
        const sheet = worksheet?.getSheet()
        const flags = {
          ...(delta.protectionLocked === undefined
            ? {}
            : { [CELL_LOCKED_KEY]: delta.protectionLocked }),
          ...(delta.protectionHidden === undefined
            ? {}
            : { [CELL_HIDDEN_KEY]: delta.protectionHidden }),
        }
        const customs: ICellData[][] = []
        for (let row = range.getRow(); row < range.getRow() + range.getHeight(); row += 1) {
          const line: ICellData[] = []
          for (
            let column = range.getColumn();
            column < range.getColumn() + range.getWidth();
            column += 1
          ) {
            recordNeutralStyleEdit(state.editJournal, sheetId, row, column, delta)
            line.push({ custom: { ...sheet?.getCellRaw(row, column)?.custom, ...flags } })
          }
          customs.push(line)
        }
        // Mirror the flags into the grid so the protection guard sees them.
        range.setValues(customs)
        ctx.setPendingEdits(journalSize(state.editJournal))
        ctx.setMessage(t('appProtectionFlagsRecorded'))
        return
      }
      case 'merge': {
        const sheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
        const top = range.getRow()
        const left = range.getColumn()
        const bottom = top + range.getHeight() - 1
        const right = left + range.getWidth() - 1
        const selection = {
          startRow: top,
          endRow: bottom,
          startColumn: left,
          endColumn: right,
        }
        const rawWorksheet = sheet?.getSheet()
        const existingMerges = rawWorksheet?.getConfig().mergeData ?? []
        const plan = planRibbonMergeAction({ argument, selection, existingMerges })
        if (plan.kind === 'noop') return
        void (async () => {
          try {
            if (plan.kind === 'merge' || plan.kind === 'merge-across') {
              const cellMatrix = rawWorksheet?.getCellMatrix()
              // a streamed sheet holds only its loaded window: cells of the sheet
              // outside it may carry values, so the merge asks first. A sheet
              // added this session has no file extent and is whole in the grid, as
              // is a formula-mode workbook once its preload has finished
              const lazy = ctx.lazyWorkbookRef.current
              const extent =
                lazy && sheet && !(lazy.formulaMode && lazy.flags.preloadComplete)
                  ? lazySheetScreenExtent(lazy, sheet.getSheetId())
                  : null
              const unseenCells =
                !!lazy &&
                !!sheet &&
                !!extent &&
                selectionReachesUnloadedCells(
                  selection,
                  lazy.loadedRanges.get(sheet.getSheetId()),
                  extent,
                )
              const wouldDiscard = unseenCells
                ? true
                : cellMatrix
                  ? mergeWouldDiscardValues({
                      mode: plan.kind === 'merge-across' ? 'merge-across' : 'merge',
                      selection,
                      forEachCell: (cb) => {
                        cellMatrix.forValue(cb)
                      },
                    })
                  : false
              if (wouldDiscard) {
                const injector = runtime.univer.__getInjector()
                const confirmService = injector.get(IConfirmService)
                const locale = injector.get(LocaleService)
                const confirmed = await confirmService.confirm({
                  id: 'sheet.merge.confirm',
                  title: { title: locale.t('sheets.merge.confirm.warning') },
                  children: { title: locale.t('sheets.merge.confirm.title') },
                  cancelText: locale.t('sheets.merge.confirm.cancel'),
                  confirmText: locale.t('sheets.merge.confirm.confirm'),
                })
                if (!confirmed) return
              }
            }
            // Merge Across stays on Univer's command: there is no merge_across op
            // yet, and one merge_cells per row would fan a whole-column selection
            // out into a million ops.
            if (ctx.lazyWorkbookRef.current && sheet && plan.kind !== 'merge-across') {
              const sheetId = sheet.getSheetId()
              const a1 = `${columnLabel(left)}${top + 1}:${columnLabel(right)}${bottom + 1}`
              if (plan.kind === 'unmerge') {
                await ctx.runOps(
                  [{ op: 'unmerge_cells', sheetId, range: a1 }],
                  t('appAppliedToSelection'),
                )
                return
              }
              const ops: WorkbookOperation[] = []
              if (plan.needsUnmergeFirst) ops.push({ op: 'unmerge_cells', sheetId, range: a1 })
              ops.push({ op: 'merge_cells', sheetId, range: a1 })
              if (plan.center) {
                // The merged cell renders its anchor's format; formatting only the
                // anchor also keeps whole-column merges under the range-op cap.
                ops.push({
                  op: 'format_range',
                  sheetId,
                  range: `${columnLabel(left)}${top + 1}`,
                  format: { horizontalAlign: 'center' },
                })
              }
              await ctx.runOps(ops, t('appAppliedToSelection'))
              return
            }
            if (plan.kind === 'unmerge') {
              range.breakApart()
            } else if (plan.kind === 'merge-across') {
              range.mergeAcross({ isForceMerge: true })
            } else {
              range.merge({ isForceMerge: true })
              if (plan.center) range.setHorizontalAlignment('center')
            }
            ctx.setMessage(t('appAppliedToSelection'))
          } catch (error: unknown) {
            ctx.setMessage(error instanceof Error ? error.message : t('appApplyTxFailed'))
          }
        })()
        return
      }
      case 'format':
        range.setNumberFormat(argument)
        break
      case 'font-family': {
        if (cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(SetInlineFormatFontFamilyCommand.id, {
            value: argument,
          })
          break
        }
        const undoTopBefore = topUndoElement(runtime)
        range.setFontFamily(argument)
        if (argument.length > 0 && argument.length <= 128) {
          recordFullHeightColumnStyle({ fontFamily: argument }, undoTopBefore)
        }
        break
      }
      case 'font-size':
      case 'font-size-step': {
        const sizePt =
          name === 'font-size-step'
            ? stepFontSize(range.getFontSize() ?? 11, argument === '-1' ? -1 : 1)
            : Number(argument)
        if (cellEditorHoldsText(runtime)) {
          if (Number.isFinite(sizePt) && sizePt > 0 && sizePt <= 409) {
            void runtime.univerAPI.executeCommand(SetInlineFormatFontSizeCommand.id, {
              value: sizePt,
            })
          }
          break
        }
        const undoTopBefore = topUndoElement(runtime)
        range.setFontSize(sizePt)
        if (Number.isFinite(sizePt) && sizePt > 0 && sizePt <= 409) {
          recordFullHeightColumnStyle({ fontSize: sizePt }, undoTopBefore)
        }
        break
      }
      case 'fill': {
        const undoTopBefore = topUndoElement(runtime)
        if (argument === 'none') {
          // setBackground(null) reaches the mutation as bg: { rgb: null },
          // which removeNull strips to a MISSING bg — and a <col style=> fill
          // composes straight back through the cell the user just cleared.
          // Pin the clear with the empty-rgb sentinel instead. SetStyleCommand
          // (not range.setValue) so filtered-out rows stay untouched, exactly
          // like the facade helper.
          const workbook = runtime.univerAPI.getActiveWorkbook()
          if (!workbook || !worksheet) return
          runtime.univerAPI.syncExecuteCommand('sheet.command.set-style', {
            unitId: workbook.getId(),
            subUnitId: worksheet.getSheetId(),
            range: range.getRange(),
            style: { type: 'bg', value: { ...NO_FILL_STYLE } },
          })
          recordFullHeightColumnStyle({ fillColor: null }, undoTopBefore)
        } else {
          range.setBackground(argument)
          const fillColor = normalizeHexColor(argument)
          if (fillColor) recordFullHeightColumnStyle({ fillColor }, undoTopBefore)
        }
        break
      }
      case 'font-color':
        // In the cell editor the swatch colors the selected characters only
        // (or arms the typing color at a collapsed caret), as Excel does —
        // the whole-cell write below would force this color onto every run
        // of a rich-text cell, erasing the other runs' own colors.
        if (cellEditorHoldsText(runtime)) {
          void runtime.univerAPI.executeCommand(SetInlineFormatTextColorCommand.id, {
            value: argument === 'auto' ? null : argument,
          })
          break
        }
        // 'auto' clears the explicit color back to the default (Excel's
        // Automatic); null is the documented reset, same as setBackground
        range.setFontColor((argument === 'auto' ? null : argument) as unknown as string)
        break
      case 'sort': {
        if (range.getHeight() < 2) {
          ctx.setMessage(t('appSortSelectRows'))
          return
        }
        const ascending = argument === 'asc'
        const sortSelection = (): void => {
          // Set the outcome message first: if the streaming gate cancels the
          // sort command, its explanation lands afterwards and wins.
          ctx.setMessage(ascending ? t('appSortedAsc') : t('appSortedDesc'))
          range.sort({ column: 0, ascending })
        }
        // Part of a block of data: sorted alone, its rows would no longer
        // line up with the columns next to it, so Excel's Sort Warning asks.
        const expansion = sortExpansionOffer(ctx.lazyWorkbookRef.current, worksheet, range)
        if (!worksheet || !expansion) {
          sortSelection()
          return
        }
        ctx.askSortExpansion((expand) => {
          try {
            if (!expand) {
              sortSelection()
              return
            }
            // Still sorted by the column the selection started on, which is
            // no longer the first one of what is sorted: the message names it.
            const expanded = selectSortExpansion(worksheet, range, expansion)
            ctx.setMessage(
              t(ascending ? 'appSortedAscBy' : 'appSortedDescBy', {
                col: columnLabel(range.getColumn()),
              }),
            )
            expanded.sort({ column: expansion.keyOffset, ascending })
          } catch (error: unknown) {
            ctx.setMessage(error instanceof Error ? error.message : t('appCommandFailed'))
          }
        })
        return
      }
      case 'autofn': {
        if (!worksheet) return
        if (range.getHeight() < 2) {
          ctx.setMessage(t('appAutofnSelectCells', { fn: argument }))
          return
        }
        const startRow = range.getRow()
        const startColumn = range.getColumn()
        const lastRow = startRow + range.getHeight() - 1
        // Same protection as manual edits: never write into a row whose
        // original content has not streamed in yet (see BeforeSheetEditStart).
        const state = ctx.lazyWorkbookRef.current
        if (state && !state.flags.preloadComplete) {
          const sheetId = worksheet.getSheetId()
          const sheet = state.file.sheets.find((candidate) => candidate.id === sheetId)
          const loaded = state.loadedRanges.get(sheetId)
          const targetInData = sheet !== undefined && lastRow + 1 < sheet.rowCount
          const targetLoaded =
            loaded !== undefined && lastRow + 1 >= loaded.startRow && lastRow + 1 <= loaded.endRow
          if (targetInData && !targetLoaded) {
            ctx.setMessage(t('appRowBelowStreaming'))
            return
          }
        }
        for (let column = startColumn; column < startColumn + range.getWidth(); column += 1) {
          const letter = columnLabel(column)
          worksheet
            .getRange(lastRow + 1, column)
            .setFormula(`=${argument}(${letter}${startRow + 1}:${letter}${lastRow + 1})`)
        }
        ctx.setMessage(t('appAutofnInserted', { fn: argument }))
        return
      }
      case 'merge-workbooks': {
        const runtime = ctx.univerRef.current
        if (!runtime) return
        void mergeWorkbooksIntoCurrent({
          runtime,
          lazyWorkbookRef: ctx.lazyWorkbookRef,
          setMessage: ctx.setMessage,
        })
        return
      }
      case 'insert-now': {
        // Excel's Ctrl+; / Ctrl+Shift+;: static current date / time into the
        // ACTIVE cell (not the selection origin) as a real serial with a
        // date/time format (silent, like Excel — typing-equivalent write, so
        // the streaming guards apply).
        if (!worksheet) return
        const now = new Date()
        const localAsUtc = Date.UTC(
          now.getFullYear(),
          now.getMonth(),
          now.getDate(),
          now.getHours(),
          now.getMinutes(),
          now.getSeconds(),
        )
        const serial = (localAsUtc - Date.UTC(1899, 11, 30)) / 86400000
        const primary = ctx.univerRef.current?.univerAPI
          .getActiveWorkbook()
          ?.getActiveSheet()
          ?.getSelection()
          ?.getCurrentCell()
        const cell = worksheet.getRange(
          primary?.actualRow ?? range.getRow(),
          primary?.actualColumn ?? range.getColumn(),
        )
        if (argument === 'time') {
          cell.setValue(serial - Math.floor(serial))
          cell.setNumberFormat('h:mm')
        } else {
          // 1904-system workbooks store serials 1462 days lower
          const dayShift = ctx.lazyWorkbookRef.current?.file.date1904 === true ? 1462 : 0
          cell.setValue(Math.floor(serial) - dayShift)
          cell.setNumberFormat('yyyy/m/d')
        }
        return
      }
      case 'copy-above': {
        // Excel's Ctrl+' / Ctrl+Shift+": the cell above's formula text verbatim
        // (no reference shift) or its value only, into the ACTIVE cell.
        if (!worksheet) return
        const active = runtime.univerAPI.getActiveWorkbook()?.getActiveCell()
        const row = active?.getRow() ?? range.getRow()
        const column = active?.getColumn() ?? range.getColumn()
        if (row <= 0) return
        const above = worksheet.getRange(row - 1, column).getCellData()
        const target = worksheet.getRange(row, column)
        if (argument === 'formula') {
          const formula = above?.f
          if (typeof formula === 'string' && formula.length > 0) target.setValue({ f: formula })
          else if (above?.v !== undefined && above.v !== null) target.setValue(above.v)
        } else if (above?.v !== undefined && above.v !== null) {
          target.setValue(above.v)
        }
        return
      }
      case 'sort-custom': {
        // `argument` = header flag, `extra` = "12a,3d" (colIndex + order).
        if (!worksheet) return
        if (range.getHeight() < 2) {
          ctx.setMessage(t('appSortSelectRows'))
          return
        }
        const orderRules = extra.split(',').flatMap((token) => {
          const parsed = /^([0-9]+)([ad])$/.exec(token)
          if (!parsed?.[1]) return []
          return [{ type: parsed[2] === 'd' ? 'desc' : 'asc', colIndex: Number(parsed[1]) }]
        })
        if (orderRules.length === 0) return
        ctx.setMessage(t('appSortedCustom'))
        void runtime.univerAPI.executeCommand('sheet.command.sort-range', {
          unitId: runtime.univerAPI.getActiveWorkbook()?.getId(),
          subUnitId: worksheet.getSheetId(),
          range: {
            startRow: range.getRow(),
            endRow: range.getRow() + range.getHeight() - 1,
            startColumn: range.getColumn(),
            endColumn: range.getColumn() + range.getWidth() - 1,
          },
          orderRules,
          hasTitle: argument === '1',
        })
        return
      }
      case 'remove-duplicates': {
        if (!worksheet) return
        const state = ctx.lazyWorkbookRef.current
        const sheetId = worksheet.getSheetId()
        const startRow = range.getRow()
        const startColumn = range.getColumn()
        const width = range.getWidth()
        if (state) {
          const bounds = [
            {
              startRow,
              endRow: startRow + range.getHeight() - 1,
              startColumn,
              endColumn: startColumn + width - 1,
            },
          ]
          // Same gate as sorting: rows are compared and moved, so every cell
          // must be resident and none may be a formula the engine does not hold.
          const verdict = reorderVerdict(state, sheetId, bounds)
          if (verdict !== 'allow') {
            ctx.reportFullLoadGate(verdict, t('appDedupeNeedsFullLoad'))
            return
          }
        }
        if (range.getHeight() < 2) {
          ctx.setMessage(t('appDedupeSelectRows'))
          return
        }
        const values = range.getValues().map((row) => row.map((value) => value ?? null))
        const { rows, removed } = dedupeRows(values, argument === '1')
        if (removed === 0) {
          ctx.setMessage(t('appNoDuplicates'))
          return
        }
        while (rows.length < values.length) {
          rows.push(Array.from({ length: width }, () => null))
        }
        // Rows above the first removed one stay put, so their formulas
        // survive; everything below moves and lands as computed values.
        const firstChanged = rows.findIndex((row, offset) =>
          row.some((value, index) => value !== values[offset]?.[index]),
        )
        if (firstChanged >= 0) {
          worksheet
            .getRange(startRow + firstChanged, startColumn, rows.length - firstChanged, width)
            // null clears the cell (the facade type omits it, the runtime
            // treats it as a full delete — same as Clear All).
            .setValues(rows.slice(firstChanged) as unknown as ICellData[][])
        }
        ctx.setMessage(t('appDuplicatesRemoved', { count: removed }))
        return
      }
      case 'link-set':
      case 'link-remove': {
        const state = ctx.lazyWorkbookRef.current
        if (!state || !worksheet) {
          ctx.setMessage(t('appLinksNeedFile'))
          return
        }
        const sheetId = worksheet.getSheetId()
        const address = formatAddress(range.getRow(), range.getColumn())
        let target: string | null = null
        if (name === 'link-set') {
          target = normalizeLinkTarget(decodeURIComponent(argument))
          if (target === null) {
            ctx.setMessage(t('appLinkInvalid'))
            return
          }
        }
        void ctx
          .runOps(
            [{ op: 'set_hyperlink', sheetId, address, target }],
            target === null ? t('appLinkRemoved') : t('appLinkSaved'),
          )
          .then(() => ctx.refreshSelectionFormatRef.current())
        return
      }
      case 'rotate': {
        // Wire values map to Univer's set-text-rotation: a number of
        // degrees (counterclockwise positive) or 'v' for stacked text.
        const value = argument === 'vertical' ? 'v' : Number(argument)
        if (value !== 'v' && !Number.isFinite(value)) return
        void runtime.univerAPI.executeCommand('sheet.command.set-text-rotation', { value })
        break
      }
      case 'flash-fill': {
        if (!worksheet) return
        const targetColumn = range.getColumn()
        if (targetColumn === 0) {
          ctx.setMessage(t('appFlashFillNeedsLeft'))
          return
        }
        const startRow = range.getRow()
        let endRow = startRow + range.getHeight() - 1
        if (range.getHeight() === 1) {
          // Single-cell selection: follow the column to the left downward.
          const probeRows = Math.min(1000, worksheet.getMaxRows() - startRow)
          const probe = worksheet
            .getRange(startRow, targetColumn - 1, probeRows, 1)
            .getValues() as (string | number | boolean | null | undefined)[][]
          let last = startRow
          for (const [offset, rowValues] of probe.entries()) {
            const value = rowValues[0]
            if (value === null || value === undefined || String(value) === '') break
            last = startRow + offset
          }
          endRow = last
        }
        const rowCount = endRow - startRow + 1
        if (rowCount < 2) {
          ctx.setMessage(t('appFlashFillNeedsRows'))
          return
        }
        const firstSource = flashFillFirstSource(targetColumn, (column) =>
          (
            worksheet.getRange(startRow, column, rowCount, 1).getValues() as (
              string | number | boolean | null | undefined
            )[][]
          ).some(([value]) => String(value ?? '').trim() !== ''),
        )
        const grid = worksheet
          .getRange(startRow, firstSource, rowCount, targetColumn - firstSource + 1)
          .getValues() as (string | number | boolean | null | undefined)[][]
        const sourceOf = (
          row: readonly (string | number | boolean | null | undefined)[],
        ): string[] => row.slice(0, -1).map((value) => String(value ?? ''))
        const examples: { source: string[]; output: string }[] = []
        for (const row of grid) {
          const target = row[row.length - 1]
          if (target !== null && target !== undefined && String(target) !== '') {
            examples.push({ source: sourceOf(row), output: String(target) })
            if (examples.length >= 3) break
          }
        }
        if (examples.length === 0) {
          ctx.setMessage(t('appFlashFillNeedsExamples'))
          return
        }
        const template = inferFlashFillTemplate(examples)
        if (!template) {
          ctx.setMessage(t('appFlashFillNoPattern'))
          return
        }
        let filled = 0
        const matrix: (string | number | boolean)[][] = grid.map((row) => {
          const current = row[row.length - 1]
          if (current !== null && current !== undefined && String(current) !== '') {
            return [current]
          }
          const source = sourceOf(row)
          if (source.every((value) => value.trim() === '')) return ['']
          filled += 1
          return [applyFlashFillTemplate(template, source)]
        })
        if (filled === 0) {
          ctx.setMessage(t('appFlashFillNothingToFill'))
          return
        }
        worksheet.getRange(startRow, targetColumn, rowCount, 1).setValues(matrix)
        ctx.setMessage(t('appFlashFillDone', { count: filled }))
        return
      }
      case 'sparkline': {
        if (!worksheet) return
        const state = ctx.lazyWorkbookRef.current
        if (!state) {
          ctx.setMessage(t('appSparklineNeedsFile'))
          return
        }
        const type =
          argument === 'column'
            ? ('column' as const)
            : argument === 'stacked'
              ? ('stacked' as const)
              : ('line' as const)
        if (range.getWidth() < 2) {
          ctx.setMessage(t('appSparklineNeedsCols'))
          return
        }
        const sheetId = worksheet.getSheetId()
        const sheetName = worksheet.getSheetName()
        const startRow = range.getRow()
        const startColumn = range.getColumn()
        const endColumn = startColumn + range.getWidth() - 1
        const targetColumn = endColumn + 1
        if (targetColumn >= worksheet.getMaxColumns()) {
          ctx.setMessage(t('appSparklineNoSpace'))
          return
        }
        const rows = Math.min(range.getHeight(), 200)
        const cells = Array.from({ length: rows }, (_, offset) => ({
          cell: `${columnLabel(targetColumn)}${startRow + offset + 1}`,
          sourceRef: absRangeRef(
            sheetName,
            `${columnLabel(startColumn)}${startRow + offset + 1}` +
              `:${columnLabel(endColumn)}${startRow + offset + 1}`,
          ),
        }))
        const entry = {
          id: `sparkline-${Date.now().toString(36)}-${state.editJournal.sparklineAdds.length + 1}`,
          sheetId,
          type,
          cells,
        }
        recordSparklineAdd(state.editJournal, entry)
        const refreshSparklinesHere = (): void => {
          ctx.setPendingEdits(journalSize(state.editJournal))
          queueSparklineInstall(
            runtime,
            ctx.lazyWorkbookRef,
            ctx.sparklineDisposablesRef,
            ctx.sparklineTimerRef,
          )
        }
        pushVisualUndo(runtime, {
          undo: () => {
            removeSparklineAdd(state.editJournal, entry.id)
            refreshSparklinesHere()
          },
          redo: () => {
            recordSparklineAdd(state.editJournal, entry)
            refreshSparklinesHere()
          },
        })
        refreshSparklinesHere()
        ctx.setMessage(t('appSparklinesInserted', { count: cells.length }))
        return
      }
      case 'text-to-columns': {
        if (!worksheet) return
        if (range.getWidth() > 1) {
          ctx.setMessage(t('appTextToColsSelectOne'))
          return
        }
        const delimiter = Number(argument)
        if (!Number.isInteger(delimiter) || delimiter <= 0) return
        ctx.setMessage(t('appSplitIntoColumns'))
        void runtime.univerAPI.executeCommand('sheet.command.split-text-to-columns', {
          range: {
            startRow: range.getRow(),
            endRow: range.getRow() + range.getHeight() - 1,
            startColumn: range.getColumn(),
            endColumn: range.getColumn(),
          },
          delimiter,
        })
        return
      }
      case 'border': {
        const type = BORDER_COMMAND_TYPES[argument]
        if (!type) return
        // `extra` is "<#color>[:<line-style>]" — the ribbon sends only the
        // color, the Format Cells dialog appends an ST_BorderStyle name
        const [colorPart = '', stylePart = ''] = extra.split(':')
        const borderStyle =
          BORDER_LINE_STYLE_TYPES[stylePart] ??
          (argument === 'thick-outer' ? BorderStyleTypes.MEDIUM : BorderStyleTypes.THIN)
        range.setBorder(
          type,
          borderStyle,
          /^#[0-9a-fA-F]{6}$/.test(colorPart) ? colorPart : '#000000',
        )
        break
      }
      default:
        return
    }
    ctx.setMessage(t('appAppliedToSelection'))
  } catch (error: unknown) {
    ctx.setMessage(error instanceof Error ? error.message : t('appCommandFailed'))
  }
}
