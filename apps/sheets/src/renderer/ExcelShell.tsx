import type { IFunctionInfo } from '@univerjs/engine-formula'
import { useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { platformShortcuts } from '@genoffice/i18n'
import {
  Dropdown,
  SHAPE_GALLERY_GROUPS,
  ShapePreview,
  RibbonAiButton,
  RibbonEdgeScroll,
  SpinField,
  fieldLabel,
  stepOnGrid,
  useDismissablePopover,
  useRibbonCollapse,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  useAiSidebarEnabled,
  type AiTokenUsageView,
  type StepDirection,
} from '@genoffice/ui'

import { CaretIcon, GensparkMark, RedoIcon, SaveIcon, UndoIcon } from './ribbon-icons'
import { SheetIcon, type IconSlot, type SheetIconName } from './sheet-icons'
import { threadPane } from './threaded-comments'
import { FluentIcon } from '@genoffice/ui/fluent-icon'
import { FLUENT_RIBBON_ICONS } from './fluent-ribbon-icons'
import { sheetContextMenuAction } from './sheet-context-menu'

import { ColorDropdown } from './ColorDropdown'
import type { FormatSummary } from './format-summary'
import { FormatCellsDialog } from './FormatCellsDialog'
import type { SheetPasswordHash } from '@genoffice/xlsx-gateway/gateway/xlsx-protection-hash'

import { AllowEditRangesDialog } from './AllowEditRangesDialog'
import { ProtectSheetDialog } from './ProtectSheetDialog'
import type { SheetProtectionAllow } from '@genoffice/xlsx-gateway/gateway/xlsx-protection'
import { GoToDialog } from './GoToDialog'
import { QueriesDialog } from './QueriesDialog'
import { SheetTabContextMenu } from './SheetTabContextMenu'
import type { SheetTabActions } from './sheet-tab-actions'
import { PasteSpecialDialog } from './PasteSpecialDialog'
import {
  PASTE_SPECIAL_OPEN_SHELL_COMMAND,
  type PasteSpecialOptions,
  type PasteSpecialSource,
} from './paste-special'
import { COLOR_SCHEMES, FONT_SCHEMES, THEME_PRESETS } from './themes'
import { useI18n, type StringKey } from './i18n/locale'
import {
  NameManagerDialog,
  type DefinedNameAction,
  type DefinedNameFailure,
  type DefinedNameRow,
} from './NameManagerDialog'
import {
  NUMBER_FORMAT_LABEL,
  categoryOptionForPattern,
  numberFormatCategories,
} from './number-format'
import { setContextMenuCommandSink, registerPasteSpecialOpener } from './cell-context-menu'
import {
  alignmentEcho,
  numberFormatLabel,
  underlineEcho,
  type SelectionFormat,
} from './selection-format'
import { fontFamilyGroups, useSystemFontFamilies } from './system-fonts'
import {
  isFormulaBarKeyTarget,
  isGridKeyTarget,
  shouldInterceptClearSelection,
  shouldInterceptRedoRepeat,
} from './clear-selection-keyboard'
import { COMMA_STYLE, PERCENT_STYLE, ribbonAccountingStyle } from './excel-format-shortcuts'
import {
  isClearKeyUnderDialog,
  isFindKeyUnderDialog,
  isHistoryKeyUnderDialog,
  isModalOpen,
  resolveGlobalShortcut,
} from './global-shortcuts'
import { stepFontSize } from './font-size-ladder'
import { COLLAPSED_CLASS, installRibbonFit } from './ribbon-fit'
import { scrollRibbonOnWheel } from './ribbon-wheel'

import type { ChartSeriesVisualState } from '@genoffice/xlsx-gateway/domain/chart-visual'
import type { ChangePlan } from '@genoffice/xlsx-gateway/domain/workbook.types'
import type { PageMarginsSetting } from '@genoffice/xlsx-gateway/shared/edit-schemas'
import type {
  AttachmentMeta,
  WorkbookConnection as QueryConnection,
  WorkbookQueriesResult,
} from '../shared/desktop-api'
import { AiChatPanel, type AiChatMessage } from './ai/AiChatPanel'
import { AiSelectionAsk } from './ai/AiSelectionAsk'
import type { SelectionAskAnchor } from './ai/selection-ask'
import {
  PivotDialog,
  type PivotCreateRequest,
  type PivotField,
  type OoXmlPivotConfig,
} from './PivotDialog'
import { PivotFieldPane } from './PivotFieldPane'
import type { PivotEditSeed } from './pivot-actions'
import {
  modelToConfig,
  validatePivotModel,
  type PivotLayoutModel,
  type PivotModelError,
} from './pivot-field-model'
import type { GoalSeekResult } from './goal-seek'
import { GoalSeekDialog } from './GoalSeekDialog'
import type { DataTableInput, DataTableOutcome } from './data-table'
import { DataTableDialog } from './DataTableDialog'
import type { FillSeriesOptions, FillSeriesType } from './fill-series'
import type { FillSeriesContext } from './fill-series-apply'
import { FillSeriesDialog } from './FillSeriesDialog'
import {
  registerFxButtonOpener,
  type FunctionArgumentsHost,
  type FunctionTarget,
} from './function-arguments-runtime'
import { InsertFunctionFlow } from './InsertFunctionFlow'
import type { FieldFailure } from './error-slot'
import { firstSortColumn, sortColumnLabel, type SortColumn } from './sort-columns'
import { SubtotalDialog, type SubtotalConfig } from './SubtotalDialog'
import { ConsolidateDialog } from './ConsolidateDialog'
import type { ConsolidateConfig } from './consolidate'
import { HeaderFooterDialog, type HeaderFooterResult } from './HeaderFooterDialog'
import { PageMarginsDialog } from './PageMarginsDialog'
import { PageLayoutView, type PageLayoutResult } from './PageLayoutView'
import type { PrintPreviewHost } from './page-layout-actions'
import { PrintDialog } from './PrintDialog'
import type { HeaderFooterParts } from './edit-journal'
import type { PrintMargins } from './print-settings'
import { useErrorSlot } from './error-slot'
import { onEnter, useModalDialog } from './modal-dialog'
import type { SelectedTableRibbon } from './table-design-actions'
import type { TableOptionKey } from './table-design'
import { builtinTablePalette, tableStyleNames, type TableStyleFamily } from './table-styles'
import { STATUS_BAR_FUNCS, type StatusBarFunc } from './status-bar-stats'
import type { CellMode } from './cell-mode'
import { SHEET_ZOOM_MAX, SHEET_ZOOM_MIN, clampZoomPercent } from './zoom-range'
import { ZoomDialog } from './ZoomDialog'
import { EXCEL_MAX_COL_WIDTH_CHARS, EXCEL_MAX_ROW_HEIGHT_PT } from './axis-size-limit'
import { PanelGlyph } from './panel-glyphs'

// No File tab: file commands live in the macOS
// application menu (File → Open/Save/Save As) and the toolbar icons.
const ribbonTabs = ['Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Review', 'View'] as const

/// 'Chart Design' is contextual: it exists only while a chart is selected,
/// and appears without stealing the active tab.
type RibbonTab =
  (typeof ribbonTabs)[number] | 'Chart Design' | 'Table Design' | 'Shape Format' | 'Picture Format'
const CONTEXTUAL_TABS: readonly RibbonTab[] = [
  'Chart Design',
  'Table Design',
  'Shape Format',
  'Picture Format',
]

// Internal values keep English ids (=== matching, state values unchanged);
// translated only for display
const TAB_LABEL: Record<RibbonTab, StringKey> = {
  Home: 'appTabHome',
  Insert: 'appTabInsert',
  'Page Layout': 'appTabPageLayout',
  Formulas: 'appTabFormulas',
  Data: 'appTabData',
  Review: 'appTabReview',
  View: 'appTabView',
  'Chart Design': 'appTabChartDesign',
  'Shape Format': 'appTabShapeFormat',
  'Table Design': 'appTabTableDesign',
  'Picture Format': 'appTabPictureFormat',
}

/// Paint of the selected editable shape; `'none'` is an explicit no fill/line.
export interface SelectedShapeRibbon {
  readonly fillColor: string | undefined
  readonly lineColor: string | undefined
}

export interface SelectedChartRibbon {
  readonly title: string
  /// Non-null when the chart's type can be rewritten (single-plot
  /// column/bar/line/area/pie/doughnut); scatter/combo/3D keep their type.
  readonly convertible: string | null
  readonly currentType: string | null
  readonly canEdit: boolean
  readonly isPie: boolean
  readonly hasAxes: boolean
  /// Whether the save pipeline can write plot-level data labels for this
  /// chart family (scatter/radar cannot).
  readonly canLabel: boolean
  readonly seriesCount: number
  readonly categoryCount: number
  /// Current series (pending edits applied) for Switch Row/Column.
  readonly series: readonly ChartSeriesVisualState[]
  readonly legend?: string | undefined
  readonly axisTitles?:
    | {
        category?: string | null | undefined
        value?: string | null | undefined
      }
    | undefined
  readonly dataLabels?: string | undefined
  readonly grouping?: string | undefined
}

type ChartTextTarget = 'title' | 'axis-category' | 'axis-value'

const CHART_TEXT_LABELS: Record<ChartTextTarget, { heading: StringKey; command: string }> = {
  title: { heading: 'appChartTitleEl', command: 'chart-title' },
  'axis-category': { heading: 'appCategoryAxisTitle', command: 'chart-axis-cat' },
  'axis-value': { heading: 'appValueAxisTitle', command: 'chart-axis-val' },
}

/// mode=tab: embedded in the shell's tab strip, which owns the traffic
/// lights / caption buttons — the ribbon must not reserve space for them.
const IN_TAB = new URLSearchParams(window.location.search).get('mode') === 'tab'
const IS_MAC = navigator.platform.toLowerCase().includes('mac')

/// Univer's formula bar keeps its expanded state in React component state
/// with no command behind it; the fold arrow is the only way in.
function toggleFormulaBarExpand(): void {
  document
    .querySelector<HTMLElement>('[data-u-comp="formula-bar"] .univer-w-5.univer-cursor-pointer')
    ?.click()
}

/// Review > Translate targets, shown in their native names (never localized).
const TRANSLATE_LANGUAGES = [
  'English',
  '简体中文',
  '繁體中文',
  '日本語',
  '한국어',
  'Español',
  'Français',
  'Deutsch',
  'Português',
  'Русский',
  'العربية',
] as const

/// A tooltip with its Excel key, as Excel writes it ("Bold (⌘B)"); off macOS
/// platformShortcuts spells the chord the Windows way.
function withKey(tip: string, chord: string): string {
  return `${tip} (${platformShortcuts(chord)})`
}

/// One ribbon glyph by name (sheet-icons.tsx: Fluent where the meaning
/// matches, the suite's shared Office glyphs, Excel's own drawn ones). `slot`
/// sets the size: 32px on large buttons, the 20px Fluent / 18px drawn row
/// glyph on Home's two-row blocks, 16px in stacks and menus.
function ToolSymbol({
  icon,
  slot = 'stack',
  accent,
  small,
}: {
  readonly icon: SheetIconName
  readonly slot?: IconSlot
  readonly accent?: string
  readonly small?: boolean
}): React.JSX.Element {
  return (
    <span className="tool-symbol" data-slot={slot} aria-hidden="true">
      <SheetIcon
        name={icon}
        slot={slot}
        {...(accent ? { accent } : {})}
        {...(small ? { small } : {})}
      />
    </span>
  )
}

/// A ribbon check box: Docs' 14px rounded box, the tick drawn, not typed.
function CheckBox({ on }: { readonly on: boolean }): React.JSX.Element {
  return (
    <i className={`check-box${on ? ' on' : ''}`} aria-hidden="true">
      {on && (
        <svg viewBox="0 0 12 12" width="12" height="12">
          <path d="M2.75 6.25 5 8.5l4.25-5" />
        </svg>
      )}
    </i>
  )
}

/// Insert ▸ Charts in Excel's arrangement: category buttons with a menu of
/// the types under each (our nine types, grouped as Excel groups them), in
/// Excel's column order. Excel's Hierarchy and Statistic have no types of
/// ours and are left out; Radar takes the place of Excel's Waterfall button,
/// which is where Excel files its radar charts.
const CHART_CATEGORIES: readonly {
  readonly id: string
  readonly label: StringKey
  readonly icon: SheetIconName
  readonly types: readonly { id: string; label: StringKey; icon: SheetIconName }[]
}[] = [
  {
    id: 'column',
    label: 'appChartColumn',
    icon: 'chartColumn',
    types: [
      { id: 'column', label: 'appChartColumn', icon: 'chartColumn' },
      { id: 'bar', label: 'appChartBar', icon: 'chartBar' },
    ],
  },
  {
    id: 'line',
    label: 'appChartLine',
    icon: 'chartLine',
    types: [
      { id: 'line', label: 'appChartLine', icon: 'chartLine' },
      { id: 'area', label: 'appChartTypeArea', icon: 'chartArea' },
    ],
  },
  {
    id: 'pie',
    label: 'appChartPie',
    icon: 'chartPie',
    types: [
      { id: 'pie', label: 'appChartPie', icon: 'chartPie' },
      { id: 'doughnut', label: 'appChartDoughnut', icon: 'chartDoughnut' },
    ],
  },
  {
    id: 'scatter',
    label: 'appChartCatScatter',
    icon: 'chartScatter',
    types: [{ id: 'scatter', label: 'appChartScatter', icon: 'chartScatter' }],
  },
  {
    id: 'radar',
    label: 'appChartRadar',
    icon: 'chartRadar',
    types: [{ id: 'radar', label: 'appChartRadar', icon: 'chartRadar' }],
  },
  {
    id: 'combo',
    label: 'appChartCatCombo',
    icon: 'chartCombo',
    types: [{ id: 'combo', label: 'appChartCombo', icon: 'chartCombo' }],
  },
]

/// Chart Design ▸ Change Chart Type: each type wears its Insert glyph.
const CHART_TYPE_ICON: Record<
  'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut',
  SheetIconName
> = {
  column: 'chartColumn',
  bar: 'chartBar',
  line: 'chartLine',
  area: 'chartArea',
  pie: 'chartPie',
  doughnut: 'chartDoughnut',
}

interface ExcelShellProps {
  readonly openingWorkbook: boolean
  readonly prompt: string
  readonly preview: ChangePlan | null
  readonly selectionFormat: SelectionFormat | null
  readonly formatPainterActive: boolean
  /// True when the workbook has any cell content (the one-click AI action
  /// buttons are greyed out on an empty sheet).
  readonly sheetHasContent: boolean
  /// true while the real LLM agent is running (composer disabled meanwhile).
  readonly aiBusy: boolean
  /** tokens billed across the session, shown beside the composer */
  readonly sessionUsage?: AiTokenUsageView
  readonly chat: readonly AiChatMessage[]
  readonly historicChat?: readonly AiChatMessage[]
  /// Chat attachments (chips + 📎 button + drag-and-drop), same structure as the
  /// docs/slides AI panels.
  readonly attachments: readonly AttachmentMeta[]
  readonly attachedSkills: readonly string[]
  readonly onToggleSkill: (name: string) => void
  readonly attachNotice: string | null
  readonly onPickAttachments: () => void
  readonly onAddAttachmentPaths: (paths: readonly string[]) => void
  readonly onAddPastedImage: (data: ArrayBuffer, ext: string) => void
  readonly onRemoveAttachment: (path: string) => void
  /** files that arrive with a request handed over from outside the panel */
  readonly onAttach: (files: readonly AttachmentMeta[]) => void
  readonly onPromptChange: (prompt: string) => void
  /** Send the composer text, or the given instruction when provided (Retry also
   *  resends that message's original attachments and passes the failed bubble's
   *  chat index so the send replaces it in place) */
  readonly onSend: (
    instruction?: string,
    attachments?: readonly AttachmentMeta[],
    retryIndex?: number,
  ) => void
  readonly onStop: () => void
  readonly onNewChat: () => void
  readonly onUndo: () => void
  readonly onAiRollback: (index: number) => void
  readonly onAiReapply: () => void
  /// A1 notation of the multi-cell selection the AI composer offers as this
  /// run's scope, or null when the resting single-cell selection carries none.
  readonly aiScopeRange: string | null
  /// Header names when that scope covers whole columns: they label the chip in
  /// place of the range, because a column is a name to the user, not a letter.
  readonly aiScopeColumns: readonly string[] | null
  /// The range above belongs to a run in flight and can no longer be dropped.
  readonly aiScopeLocked: boolean
  /// Drag endpoint and viewport bounds used to place the localized trigger.
  readonly aiSelectionAskAnchor: SelectionAskAnchor | null
  readonly onAiSelectionAskDismiss: () => void
  /// Unsent text of the Ask AI popover, kept between openings.
  readonly aiAskDraft: { current: string }
  readonly onAiScopeDismiss: () => void
  /// Citation link in an AI answer: jumps the grid to the cited cell/range.
  readonly onAiCitation: (href: string) => void
  readonly onCommand: (command: string) => void
  /// True while Univer's in-cell editor is open (Backspace must delete
  /// characters, not clear the selection).
  readonly onIsCellEditing: () => boolean
  /// Left side of the status bar (ready / streaming / AI progress messages).
  readonly statusMessage: string
  /// Excel's status-bar mode: Ready / Enter / Edit
  readonly cellMode?: CellMode
  readonly emptyCsvNotice: boolean
  readonly onOpenWorkbook: () => void
  readonly onDismissEmptyCsvNotice: () => void
  /// Zoom of the active sheet in percent, echoed by the status-bar slider.
  readonly zoomPercent: number
  /// Aggregates ticked in the status bar's right-click menu (Excel parity).
  readonly statusBarFuncs: readonly StatusBarFunc[]
  readonly onToggleStatusBarFunc: (func: StatusBarFunc) => void
  /// True when the edit journal has unsaved changes (enables the QAT Save).
  readonly canSave: boolean
  readonly onSave: () => void
  /// QAT redo (workbook history, same path as the app menu's ⇧⌘Z).
  readonly onRedo: () => void
  /// Undo/redo stack occupancy: the QAT buttons grey out when there is nothing to apply.
  readonly canUndo: boolean
  readonly canRedo: boolean
  /// AutoSave toggle in the tab row (docs/slides parity).
  readonly autoSave: boolean
  readonly onAutoSaveChange: (on: boolean) => void
  /// Non-null while a floating chart is selected in the grid.
  readonly selectedChart: SelectedChartRibbon | null
  /// Non-null while an editable shape is selected (Shape Format tab).
  readonly selectedShape: SelectedShapeRibbon | null
  /// Kind of the selected floating picture/shape (Shape/Picture Format tab).
  readonly selectedVisualKind: 'image' | 'shape' | null
  /// Non-null while the selection sits inside a table (Table Design tab).
  readonly selectedTable: SelectedTableRibbon | null
  /// Active sheet's outlinePr echo for the Data > Group settings toggles.
  readonly outlineSummary: { below: boolean; right: boolean }
  /// Bumps after each successful Create Table; the Table Design tab activates.
  readonly tableCreatedSeq: number
  /// Default range for the Ctrl+T dialog (selection widened to its data block).
  readonly onGetCreateTableRange: () => string
  /// Column choices of the active selection, read when the Sort dialog opens.
  readonly onGetSortColumns: () => SortColumn[]
  /// Runs before the Sort dialog opens and opens it: a selection that covers part of a block of
  /// data is asked about first, and may have grown by then. `keyColumn` is the sheet column the
  /// first level starts on, null for the first one of the selection.
  readonly onPrepareCustomSort: (open: (keyColumn: number | null) => void) => void
  /// Effective protection of the active sheet (null = unknown / demo).
  readonly onGetSheetProtection: () => { protected: boolean; hasPassword: boolean } | null
  /// Protect Sheet dialog result; resolve to an error message or null.
  readonly onProtectSheet: (request: {
    password: string | null
    allow: SheetProtectionAllow
  }) => Promise<string | null>
  readonly onUnprotectSheet: (password: string) => Promise<string | null>
  readonly sheetTabActions: SheetTabActions | null
  /// Effective workbook structure lock (null = no file open).
  readonly onGetWorkbookProtection: () => boolean | null
  /// True when the current OOXML file is encrypted with a workbook-open password.
  readonly passwordProtected: boolean
  /// Spelling preference echo (Review ▸ Proofing toggle; gates F7 / Spelling).
  readonly spellcheckOn: boolean
  readonly formulaBarVisible: boolean
  /// Cross-highlight ("reading mode") of the active row/column, echoed by the View checkbox.
  readonly crossHighlightVisible: boolean
  /// View ▸ Split on for the active sheet, echoed by its button.
  readonly splitActive: boolean
  /// Data ▸ Filter on for the active sheet, echoed by its pressed button.
  readonly filterOn: boolean
  /// Formulas ▸ Watch Window open, echoed by its pressed button.
  readonly watchWindowOpen: boolean
  /// View ▸ Page Layout on, and its Ruler toggle.
  readonly pageLayoutView: boolean
  readonly showRuler: boolean
  /// The active sheet laid out as pages while Page Layout is on (null: laying out).
  readonly pageLayoutResult: PageLayoutResult | null
  readonly pageLayoutActiveCell: { row: number; column: number } | null
  readonly onGetGridCanvas: () => HTMLElement | null
  readonly onPageLayoutSelectCell: (row: number, column: number) => void
  readonly onPageLayoutOpenCell: (row: number, column: number) => void
  /// Allow-edit ranges of the active sheet, read when the dialog opens.
  readonly onGetProtectedRanges: () => {
    ranges: readonly {
      name: string
      sqref: string
      hasPassword: boolean
      password?: SheetPasswordHash
    }[]
    error: string | null
  }
  readonly onApplyProtectedRanges: (
    ranges: readonly { name: string; sqref: string; password?: string }[],
  ) => Promise<string | null> | string | null
  /// Name Manager data + actions (actions return an error message or null).
  readonly onGetDefinedNames: () => {
    names: DefinedNameRow[]
    sheets: { id: string; name: string }[]
    activeSheetId: string | null
  }
  readonly onDefinedNameAction: (action: DefinedNameAction) => DefinedNameFailure | null
  /// Subtotals use the selection; pivots pass their resolved source range.
  readonly onGetPivotFields: (sourceRange?: string) => PivotField[]
  readonly onGetSourceRange: () => string
  readonly onCreatePivot: (request: PivotCreateRequest) => FieldFailure<'target'> | null
  /// PivotTable Fields pane: seed of the pivot under the cursor (null = App
  /// already showed why), the apply callback, and the member list of one
  /// source field for the report-filter item picker.
  readonly onGetPivotEditSeed: () => PivotEditSeed | null
  readonly onEditPivot: (config: OoXmlPivotConfig) => string | null
  readonly onGetPivotFieldMembers: (fieldIndex: number) => string[]
  /// Identity of the pivot under the selection; the pane follows it like Excel.
  readonly pivotSelectionKey: string | null
  readonly onRefreshPivot: () => string | null
  readonly onIsSelectionInPivot: () => boolean
  readonly onGetActiveCell: () => string
  /// Value of the selection's top-left cell, read when Format Cells opens
  /// (number-format preview).
  readonly onGetAnchorValue: () => number | string | null
  /// The format the selected cells share, for Format Cells.
  readonly onReadFormatSummary: () => FormatSummary | null
  /// The height in points or width in characters the selected rows or columns share.
  readonly onReadAxisSize: (axis: 'row' | 'col') => number | null
  /// A1 label of the active cell, echoed live by the Name Box.
  readonly activeCellA1: string
  /// Name Box / Go To jump; returns an error message, or null on success.
  readonly onGoToReference: (ref: string) => string | null
  readonly onListDefinedNames: () => readonly { name: string; ref: string }[]
  /// Data › Queries & Connections: the open workbook's connections (read-only).
  readonly onReadWorkbookQueries: () => Promise<WorkbookQueriesResult>
  readonly onReadPasteSpecialSource: () => Promise<PasteSpecialSource>
  /// Resolves to an error message, or null on success.
  readonly onPasteSpecial: (
    source: PasteSpecialSource,
    options: PasteSpecialOptions,
  ) => Promise<string | null>
  /// Function descriptions from the running formula engine (Insert Function).
  readonly onListFunctions: () => readonly IFunctionInfo[]
  readonly functionArguments: FunctionArgumentsHost
  readonly onCreateSubtotal: (config: SubtotalConfig) => string | null
  readonly onCreateConsolidate: (config: ConsolidateConfig) => string | null
  /// Prefill for the Consolidate reference input (current multi-cell selection).
  readonly onGetConsolidateDefault: () => string
  /// Header & Footer dialog OK; returns an error message, or null on success.
  readonly onApplyHeaderFooter: (result: HeaderFooterResult) => string | null
  /// Print with Preview, open while non-null.
  readonly printHost: PrintPreviewHost | null
  readonly onClosePrint: () => void
  /// Session page-layout settings of the active sheet, echoed by the Page
  /// Layout tab's controls (untouched fields show the app default).
  readonly pageLayout: PageLayoutEcho
  /// Manual-recalc mode echo for the Calculation Options menu.
  readonly calcManual: boolean
  /// The workbook's refreshable web queries.
  readonly queryConnections: readonly QueryConnection[]
  /// Formula view (sheetView/@showFormulas) of the active sheet: the sheet
  /// renders formulas instead of their values.
  readonly showFormulas: boolean
  /// Goal Seek solve; rejects with a user-facing Error message.
  readonly onGoalSeek: (setCell: string, toValue: number, byCell: string) => Promise<GoalSeekResult>
  /// Data Table (What-If) run; rejects with a user-facing Error message.
  readonly onDataTable: (input: DataTableInput) => Promise<DataTableOutcome>
  /// Prefill for the Data Table range field (the multi-cell selection).
  readonly onGetDataTableRange: () => string
  /// Fill > Series… OK; returns an error message, or null on success.
  readonly onFillSeries: (options: FillSeriesOptions) => string | null
  /// Series dialog defaults (selection shape, workbook date system).
  readonly onGetFillSeriesContext: () => FillSeriesContext
}

export interface PageLayoutEcho {
  readonly orientation?: 'portrait' | 'landscape' | undefined
  readonly paperSize?: number | undefined
  readonly scale?: number | undefined
  readonly fitToWidth?: number | undefined
  readonly fitToHeight?: number | undefined
  readonly margins?: PageMarginsSetting | undefined
  /// What the active sheet prints with (session over file), in inches.
  readonly effectiveMargins: PrintMargins
  readonly printGridlines?: boolean | undefined
  readonly printHeadings?: boolean | undefined
  readonly showGridlines: boolean
  readonly showHeadings: boolean
  /// Mirrored grid (column A at the right edge) for the active sheet.
  readonly rightToLeft: boolean
  readonly printArea?: string | null | undefined
  readonly printTitles?: string | null | undefined
  readonly header?: HeaderFooterParts | null | undefined
  readonly footer?: HeaderFooterParts | null | undefined
  /// Page Break Preview overlay on for the active sheet (View tab echo).
  readonly pageBreakPreview?: boolean | undefined
}

interface PivotPaneState {
  readonly seed: PivotEditSeed
  readonly model: PivotLayoutModel
  readonly deferred: boolean
  readonly dirty: boolean
  readonly error: string | null
}

const PIVOT_MODEL_ERRORS: Record<PivotModelError, StringKey> = {
  needRow: 'appNeedRowField',
  needValue: 'dlgPivotErrNeedValue',
  colNeedsSingleValue: 'dlgPivotErrColNeedsSingleValue',
  calcIncomplete: 'dlgPivotErrCalcFieldIncomplete',
  rangeStep: 'dlgPivotErrRangeStep',
  labelFilterText: 'dlgPivotErrLabelFilterText',
  oneValueFilter: 'dlgPivotErrOneValueFilter',
  filterConflict: 'dlgPivotErrFilterConflict',
  dupValueName: 'dlgPivotErrDupValueName',
}

export function ExcelShell({
  prompt,
  preview,
  selectionFormat,
  formatPainterActive,
  sheetHasContent,
  aiBusy,
  sessionUsage,
  chat,
  historicChat,
  attachments,
  attachedSkills,
  onToggleSkill,
  attachNotice,
  onPickAttachments,
  onAddAttachmentPaths,
  onAddPastedImage,
  onRemoveAttachment,
  onAttach,
  onGetSortColumns,
  onPrepareCustomSort,
  onGetSheetProtection,
  onProtectSheet,
  onUnprotectSheet,
  sheetTabActions,
  onGetWorkbookProtection,
  passwordProtected,
  spellcheckOn,
  formulaBarVisible,
  crossHighlightVisible,
  splitActive,
  filterOn,
  watchWindowOpen,
  pageLayoutView,
  showRuler,
  pageLayoutResult,
  pageLayoutActiveCell,
  onGetGridCanvas,
  onPageLayoutSelectCell,
  onPageLayoutOpenCell,
  onGetProtectedRanges,
  onApplyProtectedRanges,
  onGetDefinedNames,
  onDefinedNameAction,
  onGetPivotFields,
  onGetSourceRange,
  onCreatePivot,
  onGetPivotEditSeed,
  onEditPivot,
  onGetPivotFieldMembers,
  pivotSelectionKey,
  onRefreshPivot,
  onIsSelectionInPivot,
  onGetActiveCell,
  onGetAnchorValue,
  onReadFormatSummary,
  onReadAxisSize,
  activeCellA1,
  onGoToReference,
  onListDefinedNames,
  onReadWorkbookQueries,
  onReadPasteSpecialSource,
  onPasteSpecial,
  functionArguments,
  onListFunctions,
  onCreateSubtotal,
  onCreateConsolidate,
  onGetConsolidateDefault,
  onApplyHeaderFooter,
  printHost,
  onClosePrint,
  onPromptChange,
  onSend,
  onStop,
  onNewChat,
  onUndo,
  onAiRollback,
  onAiReapply,
  aiScopeRange,
  aiScopeColumns,
  aiScopeLocked,
  aiSelectionAskAnchor,
  onAiSelectionAskDismiss,
  aiAskDraft,
  onAiScopeDismiss,
  onAiCitation,
  onCommand,
  onIsCellEditing,
  openingWorkbook,
  statusMessage,
  cellMode = 'ready',
  emptyCsvNotice,
  onOpenWorkbook,
  onDismissEmptyCsvNotice,
  zoomPercent,
  statusBarFuncs,
  onToggleStatusBarFunc,
  canSave,
  onSave,
  onRedo,
  canUndo,
  canRedo,
  autoSave,
  onAutoSaveChange,
  selectedChart,
  selectedShape,
  selectedTable,
  outlineSummary,
  selectedVisualKind,
  tableCreatedSeq,
  onGetCreateTableRange,
  pageLayout,
  calcManual,
  queryConnections,
  showFormulas,
  onGoalSeek,
  onDataTable,
  onGetDataTableRange,
  onFillSeries,
  onGetFillSeriesContext,
}: ExcelShellProps): React.JSX.Element {
  const { t } = useI18n()
  const [activeTab, setActiveTab] = useState<RibbonTab>('Home')
  const collapse = useRibbonCollapse('ai-sheets-ribbon-collapsed', {
    collapse: t('appRibbonCollapse'),
    expand: t('appRibbonExpand'),
    // ⌥⌘K / Ctrl+Alt+K: the icon-only middle density (docs parity, see #362)
    compact: t('appRibbonCompact'),
    expandFull: t('appRibbonExpand'),
  })
  // Persisted so a closed AI panel stays closed on next launch (docs/slides parity)
  const [isCopilotOpen, setIsCopilotOpen] = useState(() =>
    aiPanelInitiallyOpen('ai-sheets-show-ai'),
  )
  // the sidebar switch is a soft hide; it closes the panel when it turns off
  useAiSidebarEnabled(setIsCopilotOpen)
  // experimental voice control hands a request to the panel from the main process
  const sendRef = useRef(onSend)
  sendRef.current = onSend
  const attachRef = useRef(onAttach)
  attachRef.current = onAttach
  useEffect(() => {
    const ask = (event: Event): void => {
      const detail = (event as CustomEvent<unknown>).detail
      const request =
        typeof detail === 'string'
          ? { text: detail }
          : (detail as { text?: string; attachments?: AttachmentMeta[] } | null)
      const text = request?.text
      if (typeof text !== 'string' || !text.trim()) return
      setIsCopilotOpen(true)
      if (request?.attachments?.length) attachRef.current(request.attachments)
      sendRef.current(text)
    }
    window.addEventListener('genoffice:ask-assistant', ask)
    return () => window.removeEventListener('genoffice:ask-assistant', ask)
  }, [])
  // Native listener, delegated because each ribbon tab mounts its own `.ribbon`,
  // and because React registers wheel as passive, which forbids preventDefault.
  useEffect(() => {
    window.addEventListener('wheel', scrollRibbonOnWheel, { passive: false })
    return () => window.removeEventListener('wheel', scrollRibbonOnWheel)
  }, [])
  // Tight metrics, then icon-only groups from the right, only when the band would scroll
  const ribbonRoot = collapse.rootRef
  useEffect(() => {
    const header = ribbonRoot.current
    return header ? installRibbonFit(header) : undefined
  }, [ribbonRoot])
  useEffect(() => {
    rememberAiPanelOpen('ai-sheets-show-ai', isCopilotOpen)
  }, [isCopilotOpen])
  // the "show the AI sidebar" setting off hides the copilot rail (soft hide):
  // an explicit AI action (ribbon run, toggle) still opens the panel, and
  // closing it returns to hidden — no dead affordances, no invisible runs
  const [showFormatCells, setShowFormatCells] = useState(false)
  const [axisSizeTarget, setAxisSizeTarget] = useState<'row' | 'col' | null>(null)
  const [showLinkDialog, setShowLinkDialog] = useState(false)
  /// Non-null while the Sort dialog is open; see onPrepareCustomSort for `keyColumn`.
  const [sortDialog, setSortDialog] = useState<{ readonly keyColumn: number | null } | null>(null)
  const [showDedupeDialog, setShowDedupeDialog] = useState(false)
  const [showCreateTable, setShowCreateTable] = useState(false)
  const [showResizeTable, setShowResizeTable] = useState(false)
  const [showNameManager, setShowNameManager] = useState(false)
  const [showPivotDialog, setShowPivotDialog] = useState(false)
  const [pivotPane, setPivotPane] = useState<PivotPaneState | null>(null)
  /// Pane the user closed for this pivot; reopens once the selection leaves it.
  const dismissedPivotRef = useRef<string | null>(null)
  const openPivotPane = (): void => {
    const seed = onGetPivotEditSeed()
    if (!seed) return
    dismissedPivotRef.current = null
    setPivotPane({ seed, model: seed.model, deferred: false, dirty: false, error: null })
  }
  const applyPivotModel = (pane: PivotPaneState, model: PivotLayoutModel): PivotPaneState => {
    const invalid = validatePivotModel(model)
    if (invalid !== null)
      return { ...pane, model, dirty: false, error: t(PIVOT_MODEL_ERRORS[invalid]) }
    const failure = onEditPivot(modelToConfig(model, pane.seed.sourceRange, pane.seed.targetCell))
    return { ...pane, model, dirty: false, error: failure }
  }
  useEffect(() => {
    if (pivotSelectionKey === null) {
      // Leaving the pivot hides the pane unless deferred edits would be lost,
      // and a dismissed pane may open again on the next visit.
      dismissedPivotRef.current = null
      setPivotPane((current) => (current && !(current.deferred && current.dirty) ? null : current))
      return
    }
    if (pivotPane?.seed.key === pivotSelectionKey) return
    // Another pivot: the pane always follows the cursor so edits never land
    // on the previous table; a missing seed leaves it closed.
    setPivotPane(null)
    if (dismissedPivotRef.current !== pivotSelectionKey) openPivotPane()
    // Only the pivot identity drives this; the callbacks are App-scoped closures.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [pivotSelectionKey])
  /** null = closed; otherwise the catalog category to open on and the cell the formula lands in */
  const [insertFunction, setInsertFunction] = useState<{
    category: string
    target: FunctionTarget
  } | null>(null)
  const insertFunctionOpen = insertFunction !== null
  const liveFunctions = useMemo(
    () => (insertFunctionOpen ? onListFunctions() : []),
    [insertFunctionOpen],
  )
  const insertFunctionOpenRef = useRef(insertFunctionOpen)
  insertFunctionOpenRef.current = insertFunctionOpen
  const openInsertFunction = (category: string): void => {
    // The modeless Function Arguments card keeps its cell: a grid pick moved
    // the active cell, so a second fx click must not re-target the session.
    if (insertFunctionOpenRef.current) return
    void functionArguments.readTarget().then((target) => {
      if (target && !insertFunctionOpenRef.current) setInsertFunction({ category, target })
    })
  }
  const [showSubtotalDialog, setShowSubtotalDialog] = useState(false)
  const [showGoalSeek, setShowGoalSeek] = useState(false)
  const [showDataTable, setShowDataTable] = useState(false)
  const [showFillSeries, setShowFillSeries] = useState(false)
  const [showConsolidateDialog, setShowConsolidateDialog] = useState(false)
  const [showGoTo, setShowGoTo] = useState(false)
  const [showQueries, setShowQueries] = useState(false)
  const [pasteSpecialSource, setPasteSpecialSource] = useState<PasteSpecialSource | null>(null)
  const [showZoomDialog, setShowZoomDialog] = useState(false)
  const [statsMenuAt, setStatsMenuAt] = useState<{ x: number; y: number } | null>(null)
  const openStatsMenu = (event: { clientX: number; clientY: number; preventDefault(): void }) => {
    event.preventDefault()
    setStatsMenuAt({ x: event.clientX, y: event.clientY })
  }
  useEffect(() => {
    // Univer owns the footer that hosts the sheet tabs and the statistics;
    // right-clicking anywhere in it outside the tab strip opens our menu.
    // Everything else the decision covers is sheet-context-menu.ts's: the
    // grid right-click must cancel the DOM event or Electron's native menu
    // stacks on top of Univer's own (genoffice#1816).
    const onContextMenu = (event: MouseEvent): void => {
      const action = sheetContextMenuAction(event.target)
      if (action.statsMenu) openStatsMenu(event)
      else if (action.suppressNativeMenu) event.preventDefault()
    }
    document.addEventListener('contextmenu', onContextMenu)
    return () => document.removeEventListener('contextmenu', onContextMenu)
  }, [])
  const [showHeaderFooter, setShowHeaderFooter] = useState(false)
  const [showPageMargins, setShowPageMargins] = useState(false)
  const [printRevision, setPrintRevision] = useState(0)
  const [showAllowEditRanges, setShowAllowEditRanges] = useState(false)
  const [protectSheetMode, setProtectSheetMode] = useState<'protect' | 'unprotect' | null>(null)
  /// Non-null while the Chart Design → Add Chart Element text prompt is open.
  const [chartTextTarget, setChartTextTarget] = useState<ChartTextTarget | null>(null)
  const onCommandRef = useRef(onCommand)
  const onIsCellEditingRef = useRef(onIsCellEditing)
  const openingWorkbookRef = useRef(openingWorkbook)
  onCommandRef.current = onCommand
  onIsCellEditingRef.current = onIsCellEditing
  openingWorkbookRef.current = openingWorkbook
  const dispatchCommand = (command: string): void => {
    if (command === 'format-cells') setShowFormatCells(true)
    else if (command === 'row-height-open') setAxisSizeTarget('row')
    else if (command === 'col-width-open') setAxisSizeTarget('col')
    else if (command === 'link-open') setShowLinkDialog(true)
    else if (command === 'sort-custom-open')
      onPrepareCustomSort((keyColumn) => setSortDialog({ keyColumn }))
    else if (command === 'remove-duplicates-open') setShowDedupeDialog(true)
    else if (command === 'table-create-open') setShowCreateTable(true)
    else if (command === 'table-resize-open') setShowResizeTable(true)
    else if (command === 'name-manager-open') setShowNameManager(true)
    else if (command === 'pivot-open') setShowPivotDialog(true)
    else if (command === 'pivot-edit') openPivotPane()
    else if (command === 'insert-function-open') openInsertFunction('All')
    else if (command.startsWith('insert-function-open:'))
      openInsertFunction(command.slice('insert-function-open:'.length))
    else if (command === 'goal-seek-open') setShowGoalSeek(true)
    else if (command === 'data-table-open') setShowDataTable(true)
    else if (command === 'fill-series-open') setShowFillSeries(true)
    else if (command === 'subtotal-open') setShowSubtotalDialog(true)
    else if (command === 'consolidate-open') setShowConsolidateDialog(true)
    else if (command === 'goto-open') setShowGoTo(true)
    else if (command === 'queries-open') setShowQueries(true)
    else if (command === PASTE_SPECIAL_OPEN_SHELL_COMMAND) {
      void onReadPasteSpecialSource().then((source) => setPasteSpecialSource(source))
    } else if (command === 'header-footer-open') setShowHeaderFooter(true)
    else if (command === 'page-layout:margins:custom') setShowPageMargins(true)
    else if (command === 'allow-edit-ranges-open') setShowAllowEditRanges(true)
    else if (command === 'sheet-protect') {
      const protection = onGetSheetProtection()
      if (!protection) onCommand('sheet-protect')
      else if (!protection.protected) setProtectSheetMode('protect')
      else if (protection.hasPassword) setProtectSheetMode('unprotect')
      else onCommand('sheet-unprotect')
    } else if (command === 'ai-open-panel') setIsCopilotOpen(true)
    else if (command === 'ai-toggle-panel') setIsCopilotOpen((v) => !v)
    else if (command === 'chart-element-title') setChartTextTarget('title')
    else if (command === 'chart-element-axis-cat') setChartTextTarget('axis-category')
    else if (command === 'chart-element-axis-val') setChartTextTarget('axis-value')
    else if (command === 'formula-bar-toggle') toggleFormulaBarExpand()
    else onCommand(command)
  }
  const dispatchCommandRef = useRef(dispatchCommand)
  dispatchCommandRef.current = dispatchCommand
  useEffect(() => {
    setContextMenuCommandSink((command) => dispatchCommandRef.current(command))
    const unregisterFx = registerFxButtonOpener(() =>
      dispatchCommandRef.current('insert-function-open'),
    )
    const unregisterPasteSpecial = registerPasteSpecialOpener(() =>
      dispatchCommandRef.current(PASTE_SPECIAL_OPEN_SHELL_COMMAND),
    )
    return () => {
      setContextMenuCommandSink(null)
      unregisterPasteSpecial()
      unregisterFx()
    }
  }, [])
  useEffect(() => {
    // Table + gating live in global-shortcuts.ts; text fields (AI chat,
    // dialogs, Univer's find/replace and formula bar) never trigger these.
    const onKeyDown = (event: KeyboardEvent): void => {
      if (openingWorkbookRef.current) return
      const action = resolveGlobalShortcut(event, {
        isMac: IS_MAC,
        modalOpen: isModalOpen(),
        cellEditing: onIsCellEditingRef.current(),
        gridTarget: isGridKeyTarget(event.target),
        formulaBarTarget: isFormulaBarKeyTarget(event.target),
      })
      if (!action) return
      event.preventDefault()
      if (action.kind === 'dialog') {
        if (action.dialog === 'formatCells') setShowFormatCells(true)
        else setShowGoTo(true)
        return
      }
      dispatchCommandRef.current(action.command)
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [])
  // Univer's shortcut dispatcher captures keydown and binds Backspace to
  // "delete-and-start-editing" (active cell only). Register on window
  // capture *here* (child effect runs before App creates Univer) so we
  // win the race and clear the whole selection instead. Keep the listener
  // mounted once: re-binding after Univer starts would lose capture order.
  useEffect(() => {
    const onKeyDownCapture = (event: KeyboardEvent): void => {
      if (openingWorkbookRef.current) return
      if (isFindKeyUnderDialog(event, IS_MAC) || isHistoryKeyUnderDialog(event)) {
        event.preventDefault()
        event.stopImmediatePropagation()
        return
      }
      if (shouldInterceptRedoRepeat(event, onIsCellEditingRef.current(), isModalOpen())) {
        event.preventDefault()
        event.stopImmediatePropagation()
        dispatchCommandRef.current('redo-or-repeat')
        return
      }
      if (!shouldInterceptClearSelection(event, onIsCellEditingRef.current())) return
      event.preventDefault()
      event.stopImmediatePropagation()
      if (isClearKeyUnderDialog(event.target)) return
      onCommandRef.current('clear-contents')
    }
    window.addEventListener('keydown', onKeyDownCapture, true)
    return () => window.removeEventListener('keydown', onKeyDownCapture, true)
  }, [])
  // Deselecting while on the contextual tab lands back on Home.
  useEffect(() => {
    if (!selectedChart && activeTab === 'Chart Design') setActiveTab('Home')
  }, [selectedChart, activeTab])
  // Leaving a table while on its tab lands back on Home.
  useEffect(() => {
    if (!selectedTable && activeTab === 'Table Design') setActiveTab('Home')
  }, [selectedTable, activeTab])
  useEffect(() => {
    if (
      (activeTab === 'Shape Format' && selectedVisualKind !== 'shape') ||
      (activeTab === 'Picture Format' && selectedVisualKind !== 'image')
    ) {
      setActiveTab('Home')
    }
  }, [selectedVisualKind, activeTab])
  // A freshly created table activates its tab (Excel). The create may finish
  // asynchronously (streamed rows load first), so the signal is a counter,
  // consumed only once the selection echo has caught up with the new table.
  const seenTableCreatedSeq = useRef(tableCreatedSeq)
  useEffect(() => {
    if (tableCreatedSeq === seenTableCreatedSeq.current || !selectedTable) return
    seenTableCreatedSeq.current = tableCreatedSeq
    setActiveTab('Table Design')
  }, [tableCreatedSeq, selectedTable])
  // Univer's formula-bar Name Box (the defined-name selector) is the only
  // cell-reference box; the Go To ▾ arrow rides inside the bar next to it.
  // The bar is Univer-owned DOM that can remount with the workbench, so the
  // button is (re)inserted on mutation rather than rendered by React.
  const gotoTip = t('appGoToButtonTitle')
  const gotoTipRef = useRef(gotoTip)
  gotoTipRef.current = gotoTip
  useEffect(() => {
    const button = document.querySelector<HTMLButtonElement>('.goto-in-bar')
    if (button) button.dataset['tip'] = gotoTip
  }, [gotoTip])
  useEffect(() => {
    const ensure = (): void => {
      // The Name Box sits in a fixed-width block wrapper; the flex row is the
      // bar itself, so the button must ride as the wrapper's sibling.
      const wrapper = document.querySelector('[data-u-comp="defined-name"]')?.parentElement
      const bar = wrapper?.parentElement
      if (!wrapper || !bar) return
      let button = bar.querySelector<HTMLButtonElement>('.goto-in-bar')
      if (!button) {
        button = document.createElement('button')
        button.type = 'button'
        button.className = 'goto-in-bar'
        button.textContent = '▾'
        button.setAttribute('aria-label', 'Go To')
        button.addEventListener('click', () => setShowGoTo(true))
        wrapper.after(button)
      }
      if (button.dataset['tip'] !== gotoTipRef.current) button.dataset['tip'] = gotoTipRef.current
    }
    ensure()
    const container = document.getElementById('univer-container')
    if (!container) return undefined
    const observer = new MutationObserver(ensure)
    observer.observe(container, { childList: true, subtree: true })
    return () => {
      observer.disconnect()
      document.querySelector('.goto-in-bar')?.remove()
    }
  }, [])
  const visibleTabs: readonly RibbonTab[] = [
    ...ribbonTabs,
    ...(selectedChart ? (['Chart Design'] as const) : []),
    ...(selectedTable ? (['Table Design'] as const) : []),
    ...(selectedVisualKind === 'shape' ? (['Shape Format'] as const) : []),
    ...(selectedVisualKind === 'image' ? (['Picture Format'] as const) : []),
  ]

  const runAi = (nextPrompt: string): void => {
    setIsCopilotOpen(true)
    onSend(nextPrompt)
  }

  return (
    <main
      // closed, the AI panel leaves no rail behind: the ribbon's Genspark AI button reopens it
      // (copilot-off alone: copilot-collapsed keeps a 34px track for a rail)
      className={`app-shell ${isCopilotOpen ? '' : 'copilot-off'}`}
      inert={openingWorkbook}
      aria-busy={openingWorkbook}
    >
      <header className={`excel-header ${collapse.rootClass}`} ref={collapse.rootRef}>
        <nav
          className={`ribbon-tabs ${IN_TAB ? '' : IS_MAC ? 'ribbon-tabs-mac' : 'ribbon-tabs-win'}`}
          aria-label={t('appScopeWorkbook')}
          onDoubleClick={collapse.onTabsDoubleClick}
        >
          <RibbonAiButton
            state={collapse}
            open={isCopilotOpen}
            tip={t('aiOpenAssistant')}
            onToggle={() => setIsCopilotOpen((open) => !open)}
          />
          <label
            className={`autosave-toggle ${autoSave ? 'on' : ''}`}
            data-tip={t('appAutoSaveTip')}
          >
            <span className="autosave-text">{t('appAutoSave')}</span>
            <span className="autosave-knob" />
            <input
              type="checkbox"
              aria-label={t('appAutoSave')}
              checked={autoSave}
              onChange={(e) => onAutoSaveChange(e.target.checked)}
            />
          </label>
          <button
            type="button"
            className="qa-btn"
            data-tip={t('appSaveTitle')}
            aria-label={t('appSaveTitle')}
            disabled={!canSave}
            onClick={onSave}
          >
            <SaveIcon />
          </button>
          <button
            type="button"
            className="qa-btn"
            data-tip={t('appUndo')}
            aria-label={t('appUndo')}
            disabled={!canUndo}
            onClick={() => onUndo()}
          >
            <UndoIcon />
          </button>
          <button
            type="button"
            className="qa-btn"
            data-tip={t('appRedo')}
            aria-label={t('appRedo')}
            disabled={!canRedo}
            onClick={onRedo}
          >
            <RedoIcon />
          </button>
          <button
            type="button"
            className="qa-btn qa-versions"
            data-tip={t('versionsHistory')}
            aria-label={t('versionsHistory')}
            onClick={() => void window.desktopApi.versionsToggle()}
          >
            {/* clock with a rewind arrow: version history (same glyph as the
                shell tab-strip entry and the markdown ribbon, 2026-12-24) */}
            <svg width="16" height="16" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <path
                d="M12 7.5v4.5l3.2 1.9"
                stroke="currentColor"
                strokeWidth="1.5"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
              <path
                d="M20.5 12a8.5 8.5 0 1 1-2.6-6.1"
                stroke="currentColor"
                strokeWidth="1.5"
                strokeLinecap="round"
              />
              <path
                d="M18.4 2.6v3.6h-3.6"
                stroke="currentColor"
                strokeWidth="1.5"
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            </svg>
          </button>
          <span className="qa-sep" aria-hidden="true" />
          {visibleTabs.map((tab) => (
            <button
              className={`${collapse.tabClass(tab === activeTab)} ${CONTEXTUAL_TABS.includes(tab) ? 'contextual' : ''}`}
              data-tip={collapse.tabTip(tab === activeTab)}
              key={tab}
              onClick={() => {
                collapse.onTabPress(tab === activeTab)
                setActiveTab(tab)
              }}
            >
              {t(TAB_LABEL[tab])}
            </button>
          ))}
          <span className="ribbon-tabs-spacer" />
        </nav>

        {/* Genspark on a card of its own beside the band, on every tab, as one
            split button like Docs': the glyph opens the AI panel, the ⌄ lists
            the one-click actions (AI Check, AI Analyze). */}
        <div className="ribbon ribbon-ai-card">
          <RibbonGroup id="appGroupAiAssistant" label={t('appGroupAiAssistant')}>
            <LargeSplit
              className="ai-entry ai-split"
              label="Genspark"
              icon={<GensparkMark size={26} />}
              tip={t('aiOpenAssistant')}
              menuLabel="Genspark"
              active={isCopilotOpen}
              options={[
                {
                  value: 'check',
                  label: t('aiCheckBtn'),
                  icon: <SheetIcon name="aiCheck" />,
                  disabled: !sheetHasContent,
                },
                {
                  value: 'analyze',
                  label: t('aiAnalyzeBtn'),
                  icon: <SheetIcon name="aiAnalyze" />,
                  disabled: !sheetHasContent,
                },
              ]}
              onMain={() => setIsCopilotOpen((open) => !open)}
              onPick={(value) => runAi(t(value === 'check' ? 'aiCheckPrompt' : 'aiAnalyzePrompt'))}
            />
          </RibbonGroup>
        </div>
        <Ribbon
          activeTab={activeTab}
          selectionFormat={selectionFormat}
          formatPainterActive={formatPainterActive}
          sheetProtected={onGetSheetProtection()?.protected ?? null}
          workbookProtected={onGetWorkbookProtection()}
          passwordProtected={passwordProtected}
          spellcheckOn={spellcheckOn}
          formulaBarVisible={formulaBarVisible}
          crossHighlightVisible={crossHighlightVisible}
          splitActive={splitActive}
          filterOn={filterOn}
          watchWindowOpen={watchWindowOpen}
          pageLayoutView={pageLayoutView}
          showRuler={showRuler}
          zoomPercent={zoomPercent}
          pageLayout={pageLayout}
          selectedChart={selectedChart}
          selectedShape={selectedShape}
          selectedTable={selectedTable}
          outlineSummary={outlineSummary}
          onListNames={() => {
            // Names scoped to another sheet resolve to #NAME? here; only
            // workbook-scoped and active-sheet names are usable in a formula.
            const data = onGetDefinedNames()
            return data.names
              .filter(
                (entry) => entry.scopeSheetId === null || entry.scopeSheetId === data.activeSheetId,
              )
              .map((entry) => entry.name)
          }}
          calcManual={calcManual}
          queryConnections={queryConnections}
          showFormulas={showFormulas}
          onRefreshPivot={onRefreshPivot}
          onIsSelectionInPivot={onIsSelectionInPivot}
          onCommand={dispatchCommand}
          onAiRun={runAi}
        />
        <RibbonEdgeScroll />
      </header>

      {/* AI panel docks on the left, full height under the ribbon (unified with docs) */}
      <div className="sheet-body">
        <AiChatPanel
          isOpen={isCopilotOpen}
          hideRail
          hasContent={sheetHasContent}
          chat={chat}
          {...(historicChat !== undefined ? { historicChat } : {})}
          attachments={attachments}
          attachedSkills={attachedSkills}
          onToggleSkill={onToggleSkill}
          attachNotice={attachNotice}
          onPickAttachments={onPickAttachments}
          onAddAttachmentPaths={onAddAttachmentPaths}
          onAddPastedImage={onAddPastedImage}
          onRemoveAttachment={onRemoveAttachment}
          prompt={prompt}
          preview={preview}
          aiBusy={aiBusy}
          sessionUsage={sessionUsage}
          onPromptChange={onPromptChange}
          onSend={onSend}
          onSendQueued={(text, atts) => {
            if (aiBusy) return false
            onSend(text, atts)
            return true
          }}
          onStop={onStop}
          onNewChat={onNewChat}
          onRollback={onAiRollback}
          onReapply={onAiReapply}
          scopeRange={aiScopeRange}
          scopeColumns={aiScopeColumns}
          scopeLocked={aiScopeLocked}
          onScopeDismiss={onAiScopeDismiss}
          onCitation={onAiCitation}
          onExpand={() => setIsCopilotOpen(true)}
          onCollapse={() => setIsCopilotOpen(false)}
        />
        <div className="sheet-main">
          <section className="workbook-area">
            <div id="univer-container" className="spreadsheet" />
            {pageLayoutView && (
              <PageLayoutView
                result={pageLayoutResult}
                zoomPercent={zoomPercent}
                showRuler={showRuler}
                showGridlines={pageLayout.showGridlines}
                activeCell={pageLayoutActiveCell}
                getCanvas={onGetGridCanvas}
                onSelectCell={onPageLayoutSelectCell}
                onOpenCell={onPageLayoutOpenCell}
                onEditHeaderFooter={() => setShowHeaderFooter(true)}
              />
            )}
            {emptyCsvNotice && (
              <div className="csv-empty-notice" role="status">
                <span>{t('appCsvEmpty')}</span>
                <button type="button" onClick={onOpenWorkbook}>
                  {t('appOpenWorkbookTitle')}
                </button>
                <button
                  type="button"
                  className="csv-empty-notice-close"
                  aria-label={t('appClose')}
                  onClick={onDismissEmptyCsvNotice}
                >
                  <PanelGlyph name="close" />
                </button>
              </div>
            )}
          </section>
          {aiSelectionAskAnchor && aiScopeRange && !aiBusy && (
            <AiSelectionAsk
              anchor={aiSelectionAskAnchor}
              range={aiScopeRange}
              draft={aiAskDraft}
              onDismiss={onAiSelectionAskDismiss}
              onSend={(instruction) => {
                setIsCopilotOpen(true)
                onSend(instruction)
              }}
            />
          )}

          {/* Status bar spans the sheet column only — the AI dock keeps the full window height (unified with docs/slides). */}
          <footer className="status-bar" onContextMenu={openStatsMenu}>
            <div className="status-left">
              <span className="status-mode">{t(CELL_MODE_LABEL[cellMode])}</span>
              {/* Formula view is per sheet and survives a save, so a sheet can
                  open showing formulas instead of values. Say so in the status
                  bar: the one-off toast that announced the switch is gone by
                  the time anyone notices, and the sheet looks broken. */}
              {showFormulas && (
                <span className="status-flag" role="status" title={t('appShowingFormulas')}>
                  {t('appShowingFormulasActive')}
                </span>
              )}
              <span className="status-msg" role="status" aria-live="polite">
                {statusMessage}
              </span>
            </div>
            <div className="status-right">
              {/* One-of-N view switcher, so it is a radiogroup rather than a
                  second set of buttons named like the View tab's. */}
              <div
                className="view-switch"
                role="radiogroup"
                aria-label={t('appGroupWorkbookViews')}
              >
                <button
                  className="view-btn"
                  role="radio"
                  data-tip={t('appNormalViewTip')}
                  aria-label={t('appNormalViewTip')}
                  aria-checked={!pageLayoutView && pageLayout.pageBreakPreview !== true}
                  onClick={() => onCommand('view-normal')}
                >
                  <SheetIcon name="viewNormal" />
                </button>
                <button
                  className="view-btn"
                  role="radio"
                  data-tip={t('appPageLayoutViewTitle')}
                  aria-label={t('appPageLayoutViewTitle')}
                  aria-checked={pageLayoutView}
                  onClick={() => onCommand('view-page-layout')}
                >
                  <SheetIcon name="viewPageLayout" />
                </button>
                <button
                  className="view-btn"
                  role="radio"
                  data-tip={t('appPageBreakPreviewTip')}
                  aria-label={t('appPageBreakPreviewTip')}
                  aria-checked={!pageLayoutView && pageLayout.pageBreakPreview === true}
                  onClick={() => onCommand('view-page-break-preview')}
                >
                  <SheetIcon name="viewPageBreak" />
                </button>
              </div>
              <button
                className="zoom-btn"
                data-tip={t('appZoomOut')}
                aria-label={t('appZoomOut')}
                onClick={() => onCommand('zoom-out')}
              >
                <FluentIcon table={FLUENT_RIBBON_ICONS} name="zoomOut" size={12} />
              </button>
              <input
                className="zoom-slider"
                aria-label={t('appZoomLevel')}
                type="range"
                min={SHEET_ZOOM_MIN}
                max={SHEET_ZOOM_MAX}
                value={clampZoomPercent(zoomPercent)}
                onChange={(event) => onCommand(`zoom:${event.target.value}`)}
              />
              <button
                className="zoom-btn"
                data-tip={t('appZoomIn')}
                aria-label={t('appZoomIn')}
                onClick={() => onCommand('zoom-in')}
              >
                <FluentIcon table={FLUENT_RIBBON_ICONS} name="zoomIn" size={12} />
              </button>
              <button
                className="zoom-value"
                data-tip={t('appZoomLevel')}
                aria-label={t('appZoomLevel')}
                onClick={() => setShowZoomDialog(true)}
              >
                {zoomPercent}%
              </button>
            </div>
          </footer>
          {statsMenuAt && (
            <StatusBarStatsMenu
              at={statsMenuAt}
              enabled={statusBarFuncs}
              onToggle={onToggleStatusBarFunc}
              onClose={() => setStatsMenuAt(null)}
            />
          )}
        </div>
      </div>
      {showFormatCells && (
        <FormatCellsDialog
          readFormat={onReadFormatSummary}
          anchorValue={onGetAnchorValue()}
          onCommand={onCommand}
          onClose={() => setShowFormatCells(false)}
        />
      )}
      {axisSizeTarget && (
        <AxisSizeDialog
          axis={axisSizeTarget}
          readSize={onReadAxisSize}
          onCommand={onCommand}
          onClose={() => setAxisSizeTarget(null)}
        />
      )}
      {showLinkDialog && (
        <LinkDialog
          currentTarget={selectionFormat?.link ?? null}
          onCommand={onCommand}
          onClose={() => setShowLinkDialog(false)}
        />
      )}
      {chartTextTarget && selectedChart && (
        <ChartTextDialog
          target={chartTextTarget}
          initial={
            chartTextTarget === 'title'
              ? selectedChart.title
              : ((chartTextTarget === 'axis-category'
                  ? selectedChart.axisTitles?.category
                  : selectedChart.axisTitles?.value) ?? '')
          }
          onCommand={onCommand}
          onClose={() => setChartTextTarget(null)}
        />
      )}
      {sortDialog && (
        <SortDialog
          columns={onGetSortColumns()}
          keyColumn={sortDialog.keyColumn}
          onCommand={onCommand}
          onClose={() => setSortDialog(null)}
        />
      )}
      {showDedupeDialog && (
        <RemoveDuplicatesDialog onCommand={onCommand} onClose={() => setShowDedupeDialog(false)} />
      )}
      {showCreateTable && (
        <TableRangeDialog
          title={t('appCreateTable')}
          note={t('appCreateTableWhere')}
          initialRange={onGetCreateTableRange()}
          headersOption
          onSubmit={(range, headers) => dispatchCommand(`table-create:${range}:${headers ? 1 : 0}`)}
          onClose={() => setShowCreateTable(false)}
        />
      )}
      {showResizeTable && selectedTable && (
        <TableRangeDialog
          title={t('appResizeTable')}
          note={t('appResizeTableNote')}
          initialRange={selectedTable.rangeA1}
          onSubmit={(range) => onCommand(`table-resize:${range}`)}
          onClose={() => setShowResizeTable(false)}
        />
      )}
      {showNameManager &&
        (() => {
          const data = onGetDefinedNames()
          return (
            <NameManagerDialog
              names={data.names}
              sheets={data.sheets}
              onAction={onDefinedNameAction}
              onClose={() => setShowNameManager(false)}
            />
          )
        })()}
      {showPivotDialog &&
        (() => {
          const sourceRange = onGetSourceRange()
          return (
            <PivotDialog
              hasFields={onGetPivotFields(sourceRange).length > 0}
              sourceRange={sourceRange}
              onCreate={(request) => {
                const failure = onCreatePivot(request)
                if (failure === null) openPivotPane()
                return failure
              }}
              onClose={() => setShowPivotDialog(false)}
            />
          )
        })()}
      {pivotPane && (
        <PivotFieldPane
          fields={pivotPane.seed.fields}
          model={pivotPane.model}
          deferred={pivotPane.deferred}
          dirty={pivotPane.dirty}
          error={pivotPane.error}
          onModelChange={(model) =>
            setPivotPane(
              pivotPane.deferred
                ? { ...pivotPane, model, dirty: true, error: null }
                : applyPivotModel(pivotPane, model),
            )
          }
          onDeferredChange={(deferred) =>
            setPivotPane(
              !deferred && pivotPane.dirty
                ? { ...applyPivotModel(pivotPane, pivotPane.model), deferred }
                : { ...pivotPane, deferred },
            )
          }
          onUpdate={() => setPivotPane(applyPivotModel(pivotPane, pivotPane.model))}
          onGetFieldMembers={onGetPivotFieldMembers}
          onClose={() => {
            dismissedPivotRef.current = pivotPane.seed.key
            setPivotPane(null)
          }}
        />
      )}
      {showFillSeries && (
        <FillSeriesDialog
          context={onGetFillSeriesContext()}
          defaultType={fillSeriesDefaultType(selectionFormat?.numberFormat)}
          onApply={onFillSeries}
          onClose={() => setShowFillSeries(false)}
        />
      )}
      {showGoalSeek && (
        <GoalSeekDialog
          initialSetCell={onGetActiveCell()}
          onSolve={onGoalSeek}
          onClose={() => setShowGoalSeek(false)}
        />
      )}
      {showDataTable && (
        <DataTableDialog
          initialRange={onGetDataTableRange()}
          onApply={onDataTable}
          onClose={() => setShowDataTable(false)}
        />
      )}
      {insertFunction !== null && (
        <InsertFunctionFlow
          functions={liveFunctions}
          target={insertFunction.target}
          initialCategory={insertFunction.category}
          host={functionArguments}
          onClose={() => setInsertFunction(null)}
        />
      )}
      {showSubtotalDialog && (
        <SubtotalDialog
          fields={onGetPivotFields()}
          onCreate={onCreateSubtotal}
          onClose={() => setShowSubtotalDialog(false)}
        />
      )}
      {showConsolidateDialog && (
        <ConsolidateDialog
          defaultReference={onGetConsolidateDefault()}
          targetLabel={onGetActiveCell()}
          onCreate={onCreateConsolidate}
          onClose={() => setShowConsolidateDialog(false)}
        />
      )}
      {showZoomDialog && (
        <ZoomDialog
          zoomPercent={zoomPercent}
          onCommand={onCommand}
          onClose={() => setShowZoomDialog(false)}
        />
      )}
      {pasteSpecialSource && (
        <PasteSpecialDialog
          source={pasteSpecialSource}
          onApply={(options) => onPasteSpecial(pasteSpecialSource, options)}
          onClose={() => setPasteSpecialSource(null)}
        />
      )}
      {showQueries && (
        <QueriesDialog
          load={onReadWorkbookQueries}
          onGo={onGoToReference}
          refreshable={queryConnections}
          onRefresh={(connectionId) => onCommand(`query-refresh:${connectionId}`)}
          onClose={() => setShowQueries(false)}
        />
      )}
      {showGoTo && (
        <GoToDialog
          names={onListDefinedNames()}
          onGo={onGoToReference}
          onClose={() => setShowGoTo(false)}
        />
      )}
      {protectSheetMode && (
        <ProtectSheetDialog
          mode={protectSheetMode}
          onProtect={onProtectSheet}
          onUnprotect={onUnprotectSheet}
          onClose={() => setProtectSheetMode(null)}
        />
      )}
      {showAllowEditRanges &&
        (() => {
          const snapshot = onGetProtectedRanges()
          return (
            <AllowEditRangesDialog
              ranges={
                snapshot.error === null
                  ? snapshot.ranges.map((range) => ({
                      name: range.name,
                      sqref: range.sqref,
                      hasPassword: range.hasPassword,
                      locked: range.hasPassword && range.password === undefined,
                    }))
                  : []
              }
              defaultRef={activeCellA1}
              onApply={(ranges) => {
                const failed = snapshot.error ?? onApplyProtectedRanges(ranges)
                return failed instanceof Promise ? failed : Promise.resolve(failed)
              }}
              onClose={() => setShowAllowEditRanges(false)}
            />
          )
        })()}
      {printHost && (
        <PrintDialog
          host={printHost}
          onClose={onClosePrint}
          onPageSetup={() => setShowHeaderFooter(true)}
          revision={printRevision}
        />
      )}
      {showHeaderFooter && (
        <HeaderFooterDialog
          initialHeader={pageLayout.header ?? null}
          initialFooter={pageLayout.footer ?? null}
          onApply={onApplyHeaderFooter}
          onClose={() => {
            setShowHeaderFooter(false)
            setPrintRevision((value) => value + 1)
          }}
        />
      )}
      {showPageMargins && (
        <PageMarginsDialog
          initial={pageLayout.effectiveMargins}
          onCommand={onCommand}
          onClose={() => setShowPageMargins(false)}
        />
      )}
      <SheetTabContextMenu
        actions={sheetTabActions}
        getSheetProtected={() => onGetSheetProtection()?.protected ?? null}
        getWorkbookLocked={onGetWorkbookProtection}
        onProtectSheet={() => dispatchCommand('sheet-protect')}
      />
    </main>
  )
}

const NO_SORT_LEVEL = -1

function SortDialog({
  columns,
  keyColumn,
  onCommand,
  onClose,
}: {
  readonly columns: readonly SortColumn[]
  readonly keyColumn: number | null
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [hasHeader, setHasHeader] = useState(true)
  const first = firstSortColumn(columns, keyColumn) ?? NO_SORT_LEVEL
  const [levels, setLevels] = useState<{ colIndex: number; order: 'a' | 'd' }[]>([
    { colIndex: first, order: 'a' },
    { colIndex: NO_SORT_LEVEL, order: 'a' },
    { colIndex: NO_SORT_LEVEL, order: 'a' },
  ])
  const apply = (): void => {
    const rules = levels
      .filter((level) => level.colIndex !== NO_SORT_LEVEL)
      .map((level) => `${level.colIndex}${level.order}`)
    if (rules.length > 0) onCommand(`sort-custom:${hasHeader ? 1 : 0}:${rules.join(',')}`)
    onClose()
  }
  const setLevel = (
    index: number,
    patch: Partial<{ colIndex: number; order: 'a' | 'd' }>,
  ): void => {
    setLevels((previous) =>
      previous.map((level, at) => (at === index ? { ...level, ...patch } : level)),
    )
  }
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div className="modal dlg sort-dlg" role="dialog" {...modal} aria-label={t('appCustomSort')}>
        <h2>{t('appSort')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-check-list">
              <label className="dlg-check">
                <input
                  type="checkbox"
                  checked={hasHeader}
                  onChange={(event) => setHasHeader(event.target.checked)}
                />
                {t('appMyDataHasHeaders')}
              </label>
            </div>
            <div className="sort-dlg-levels">
              <span className="sort-dlg-head sort-dlg-column">{t('dlgAdvFilterColumn')}</span>
              <span className="sort-dlg-head">{t('dlgSortOrder')}</span>
              {levels.map((level, index) => (
                <div className="dlg-field" key={index}>
                  <span className="dlg-label">{t(index === 0 ? 'appSortBy' : 'appThenBy')}</span>
                  <Dropdown
                    ariaLabel={t(index === 0 ? 'appSortBy' : 'appThenBy')}
                    value={String(level.colIndex)}
                    options={[
                      ...(index > 0
                        ? [{ value: String(NO_SORT_LEVEL), label: t('appSortNone') }]
                        : []),
                      ...columns.map((column) => ({
                        value: String(column.colIndex),
                        label: sortColumnLabel(column, hasHeader),
                      })),
                    ]}
                    onPick={(v) => setLevel(index, { colIndex: Number(v) })}
                  />
                  <Dropdown
                    value={level.order}
                    options={[
                      { value: 'a', label: t('appSortAsc') },
                      { value: 'd', label: t('appSortDesc') },
                    ]}
                    onPick={(v) => setLevel(index, { order: v })}
                  />
                </div>
              ))}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button
            type="button"
            className="primary"
            disabled={levels.every((level) => level.colIndex === NO_SORT_LEVEL)}
            onClick={apply}
          >
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

function RemoveDuplicatesDialog({
  onCommand,
  onClose,
}: {
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [hasHeader, setHasHeader] = useState(true)
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg dedupe-dlg"
        role="dialog"
        {...modal}
        aria-label={t('appRemoveDuplicates')}
      >
        <h2>{t('appRemoveDuplicates')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-check-list">
              <label className="dlg-check">
                <input
                  type="checkbox"
                  checked={hasHeader}
                  onChange={(event) => setHasHeader(event.target.checked)}
                />
                {t('appMyDataHasHeaders')}
              </label>
            </div>
            <p className="dlg-note">{t('appRemoveDuplicatesNote')}</p>
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button
            type="button"
            className="primary"
            onClick={() => {
              onCommand(`remove-duplicates:${hasHeader ? 1 : 0}`)
              onClose()
            }}
          >
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

/// Table Name box: commits on Enter / blur, Esc restores.
function TableNameInput({
  name,
  onCommit,
}: {
  readonly name: string
  readonly onCommit: (name: string) => void
}): React.JSX.Element {
  const [value, setValue] = useState(name)
  // Escape blurs the box; the blur must then restore, not commit the stale text.
  const cancelledRef = useRef(false)
  const commit = (): void => {
    if (cancelledRef.current) {
      cancelledRef.current = false
      setValue(name)
      return
    }
    const next = value.trim()
    if (next.length > 0 && next !== name) onCommit(next)
    else setValue(name)
  }
  return (
    <input
      className="table-name-input"
      value={value}
      spellCheck={false}
      onChange={(event) => setValue(event.target.value)}
      onBlur={commit}
      onKeyDown={(event) => {
        if (event.key === 'Enter') {
          event.preventDefault()
          commit()
          event.currentTarget.blur()
        } else if (event.key === 'Escape') {
          cancelledRef.current = true
          setValue(name)
          event.currentTarget.blur()
        }
        event.stopPropagation()
      }}
    />
  )
}

/// Excel's Table Styles gallery: Light / Medium / Dark rows of swatches
/// drawn from the same palette rules the grid renders with.
function TableStyleGallery({
  current,
  onPick,
}: {
  readonly current: string | null
  readonly onPick: (style: string) => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const wrapRef = useRef<HTMLDivElement>(null)
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))
  const families: { family: TableStyleFamily; label: string }[] = [
    { family: 'Light', label: t('appTableStyleFamilyLight') },
    { family: 'Medium', label: t('appTableStyleFamilyMedium') },
    { family: 'Dark', label: t('appTableStyleFamilyDark') },
  ]
  const swatch = (style: string, label: string): React.JSX.Element => {
    const palette = builtinTablePalette(style, undefined)
    const rowFill = (index: number): string | undefined =>
      index % 2 === 0 ? palette.stripeFill : (palette.secondRowStripeFill ?? palette.wholeTableFill)
    return (
      <button
        key={style}
        className={`table-style-swatch ${current === style ? 'active' : ''}`}
        data-tip={label}
        onClick={() => {
          onPick(style)
          setOpen(false)
        }}
      >
        <span
          className="swatch-row header"
          style={{
            background: palette.headerFill,
            borderColor: palette.borderColor ?? palette.wholeTableBorderColor ?? palette.headerFill,
          }}
        >
          {[0, 1, 2].map((cell) => (
            <i key={cell} style={{ background: palette.headerFontColor }} />
          ))}
        </span>
        {[0, 1, 2, 3].map((row) => (
          <span
            key={row}
            className="swatch-row"
            style={{ background: rowFill(row), borderColor: palette.innerHorizontalBorderColor }}
          >
            {[0, 1, 2].map((cell) => (
              <i key={cell} style={{ background: palette.bodyFontColor }} />
            ))}
          </span>
        ))}
      </button>
    )
  }
  const currentLabel = (() => {
    const match = current ? /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(current) : null
    if (!match) return t('appGroupTableStyles')
    const family = families.find((entry) => entry.family === match[1])
    return `${family?.label ?? match[1]} ${match[2]}`
  })()
  return (
    <div className="table-style-gallery" ref={wrapRef}>
      <button
        className="styles-row as-button"
        data-tip={t('appTableStylesGalleryTip')}
        aria-haspopup="dialog"
        aria-expanded={open}
        onClick={() => setOpen((value) => !value)}
      >
        <ToolSymbol icon="formatAsTable" />
        {currentLabel}
        <CaretIcon />
      </button>
      {open && (
        <div className="table-style-panel" role="dialog" aria-label={t('appGroupTableStyles')}>
          {families.map(({ family, label }) => (
            <section key={family}>
              <header>{label}</header>
              <div className="table-style-grid">
                {tableStyleNames(family).map((style, index) =>
                  swatch(style, `${label} ${index + 1}`),
                )}
              </div>
            </section>
          ))}
        </div>
      )}
    </div>
  )
}

/// Create Table (Ctrl+T) / Resize Table: one range box, optionally the
/// "My table has headers" check.
function TableRangeDialog({
  title,
  note,
  initialRange,
  headersOption = false,
  onSubmit,
  onClose,
}: {
  readonly title: string
  readonly note: string
  readonly initialRange: string
  readonly headersOption?: boolean
  readonly onSubmit: (range: string, headers: boolean) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [range, setRange] = useState(initialRange)
  const [headers, setHeaders] = useState(true)
  const modal = useModalDialog(onClose)
  const submit = (): void => {
    if (range.trim().length === 0) return
    onSubmit(range.trim().toUpperCase(), headers)
    onClose()
  }
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div className="modal dlg table-range-dlg" role="dialog" {...modal} aria-label={title}>
        <h2>{title}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <label className="dlg-above">
              <span className="dlg-label">{fieldLabel(note)}</span>
              <input
                className="dlg-input"
                autoFocus
                value={range}
                spellCheck={false}
                onChange={(event) => setRange(event.target.value)}
                onKeyDown={onEnter(submit)}
              />
            </label>
            {headersOption && (
              <div className="dlg-check-list">
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={headers}
                    onChange={(event) => setHeaders(event.target.checked)}
                  />
                  {t('appMyTableHasHeaders')}
                </label>
              </div>
            )}
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button type="button" className="primary" disabled={range.trim() === ''} onClick={submit}>
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

/// Chart Design → Add Chart Element text prompt (title / axis titles).
/// An empty axis title removes that axis title; an empty chart title blanks it.
function ChartTextDialog({
  target,
  initial,
  onCommand,
  onClose,
}: {
  readonly target: ChartTextTarget
  readonly initial: string
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [value, setValue] = useState(initial)
  const { heading, command } = CHART_TEXT_LABELS[target]
  const apply = (): void => {
    onCommand(`${command}:${value.trim()}`)
    onClose()
  }
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div className="modal dlg chart-text-dlg" role="dialog" {...modal} aria-label={t(heading)}>
        <h2>{t(heading)}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-grid dlg-one">
              <label className="dlg-field">
                <span className="dlg-label">
                  {t(target === 'title' ? 'appTitleText' : 'appAxisTitleText')}
                </span>
                <input
                  autoFocus
                  type="text"
                  value={value}
                  maxLength={255}
                  onChange={(event) => setValue(event.target.value)}
                  onKeyDown={onEnter(apply)}
                />
              </label>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button type="button" className="primary" onClick={apply}>
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

/// Numeric row-height / column-width entry (Excel's Format → Row Height /
/// Column Width). Applies to the rows/columns of the current selection.
function AxisSizeDialog({
  axis,
  readSize,
  onCommand,
  onClose,
}: {
  readonly axis: 'row' | 'col'
  readonly readSize: (axis: 'row' | 'col') => number | null
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [initial] = useState(() => {
    const size = readSize(axis)
    return size === null ? '' : String(Math.round(size * 100) / 100)
  })
  const [value, setValue] = useState(initial)
  const max = axis === 'row' ? EXCEL_MAX_ROW_HEIGHT_PT : EXCEL_MAX_COL_WIDTH_CHARS
  const parsed = Number(value.trim().replace(',', '.'))
  const valid = value.trim() !== '' && Number.isFinite(parsed) && parsed >= 0 && parsed <= max
  const { slot, invalid } = useErrorSlot(
    valid || value.trim() === ''
      ? null
      : { field: 'size', text: t('dlgZoomRangeError', { min: 0, max }) },
  )
  const apply = (): void => {
    if (!valid) return
    if (value !== initial) onCommand(`${axis === 'row' ? 'row-height' : 'col-width'}:${parsed}`)
    onClose()
  }
  const step = (direction: StepDirection): void => {
    if (Number.isFinite(parsed))
      setValue(String(stepOnGrid(parsed, direction, { step: 1, min: 0, max })))
  }
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg axis-size-dlg"
        role="dialog"
        {...modal}
        aria-label={t(axis === 'row' ? 'appRowHeight' : 'appColWidth')}
      >
        <h2>{t(axis === 'row' ? 'appRowHeight' : 'appColWidth')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-grid">
              <label className="dlg-field">
                <span className="dlg-label">
                  {t(axis === 'row' ? 'appRowHeightLabel' : 'appColWidthLabel')}
                </span>
                <SpinField onStep={step}>
                  <input
                    autoFocus
                    onFocus={(event) => event.target.select()}
                    type="text"
                    inputMode="decimal"
                    value={value}
                    {...invalid('size')}
                    onChange={(event) => setValue(event.target.value)}
                    onKeyDown={onEnter(apply)}
                  />
                </SpinField>
              </label>
              {slot('size')}
              {slot('end')}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button type="button" className="primary" disabled={!valid} onClick={apply}>
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

function LinkDialog({
  currentTarget,
  onCommand,
  onClose,
}: {
  readonly currentTarget: string | null
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [value, setValue] = useState(currentTarget ?? '')
  const apply = (): void => {
    if (value.trim()) onCommand(`link-set:${encodeURIComponent(value)}`)
    onClose()
  }
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg cell-link-dlg"
        role="dialog"
        {...modal}
        aria-label={t(currentTarget ? 'appEditLinkTitle' : 'appInsertLinkTitle')}
      >
        <h2>{t(currentTarget ? 'appEditLinkTitle' : 'appInsertLinkTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-grid dlg-one">
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgHyperlinkAddress')}</span>
                <input
                  autoFocus
                  type="text"
                  aria-label={t('appLinkAddressLabel')}
                  value={value}
                  placeholder={t('appLinkPlaceholder')}
                  onChange={(event) => setValue(event.target.value)}
                  onKeyDown={onEnter(apply)}
                />
              </label>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          {currentTarget && (
            <button
              type="button"
              onClick={() => {
                onCommand('link-remove')
                onClose()
              }}
            >
              {t('appRemoveLink')}
            </button>
          )}
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button type="button" className="primary" disabled={!value.trim()} onClick={apply}>
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

function Ribbon({
  activeTab,
  selectionFormat,
  formatPainterActive,
  sheetProtected,
  workbookProtected,
  passwordProtected,
  spellcheckOn,
  formulaBarVisible,
  crossHighlightVisible,
  splitActive,
  filterOn,
  watchWindowOpen,
  pageLayoutView,
  showRuler,
  zoomPercent,
  pageLayout,
  selectedChart,
  selectedShape,
  selectedTable,
  outlineSummary,
  onCommand,
  onAiRun,
  onListNames,
  calcManual,
  queryConnections,
  showFormulas,
  onRefreshPivot,
  onIsSelectionInPivot,
}: {
  readonly activeTab: RibbonTab
  readonly selectionFormat: SelectionFormat | null
  readonly formatPainterActive: boolean
  readonly sheetProtected: boolean | null
  readonly workbookProtected: boolean | null
  readonly passwordProtected: boolean
  /// Spelling preference echo for the Review ▸ Proofing toggle.
  readonly spellcheckOn: boolean
  /// View > Show echo for the formula bar toggle (app-level, not per sheet).
  readonly formulaBarVisible: boolean
  readonly crossHighlightVisible: boolean
  readonly splitActive: boolean
  readonly filterOn: boolean
  readonly watchWindowOpen: boolean
  readonly pageLayoutView: boolean
  readonly showRuler: boolean
  readonly zoomPercent: number
  readonly pageLayout: PageLayoutEcho
  readonly selectedChart: SelectedChartRibbon | null
  readonly selectedShape: SelectedShapeRibbon | null
  readonly selectedTable: SelectedTableRibbon | null
  readonly outlineSummary: { below: boolean; right: boolean }
  readonly onCommand: (command: string) => void
  /// Formula view of the active sheet; the button reads as pressed.
  readonly showFormulas: boolean
  /** Defined names for the Use in Formula menu. */
  readonly onListNames: () => readonly string[]
  /** Manual-recalc mode echo for the Calculation Options menu. */
  readonly calcManual: boolean
  /** The workbook's refreshable web queries, listed under Data ▸ Get data. */
  readonly queryConnections: readonly QueryConnection[]
  /** Open the AI panel and immediately send the given prompt */
  readonly onAiRun: (prompt: string) => void
  readonly onRefreshPivot: () => string | null
  readonly onIsSelectionInPivot: () => boolean
}): React.JSX.Element {
  const { t, lang } = useI18n()
  // Review ▸ Show Comments is pressed while the comments pane is open
  const commentsPaneOpen = useSyncExternalStore(
    threadPane.subscribe,
    () => threadPane.getState().open,
  )
  const [fontColor, setFontColor] = useState('#C00000')
  const [fillColor, setFillColor] = useState('#FFF2CC')
  const [borderColor, setBorderColor] = useState('#000000')
  const { families: systemFontFamilies, load: loadSystemFonts } = useSystemFontFamilies()
  // the selection's alignment, pressed on the Alignment group as in Excel
  const alignEcho = alignmentEcho(selectionFormat)
  // Large menu button: a native select stretched invisibly over the tool,
  // each option carrying its full command string.
  const largeMenu = (
    label: string,
    icon: SheetIconName,
    title: string,
    options: readonly MenuOption[],
    // accessible name when the visible label is ambiguous (Cells › Insert
    // beside the Insert tab)
    ariaLabel = label,
  ): React.JSX.Element => (
    <div className="ribbon-tool large" data-tip={title}>
      <span className="tool-icon-row">
        <ToolSymbol icon={icon} slot="big" />
        <CaretIcon />
      </span>
      <span>
        <strong>{label}</strong>
      </span>
      <MenuSelect cover label={ariaLabel} options={options} onPick={onCommand} />
    </div>
  )
  if (activeTab === 'Chart Design') {
    const canConvert = Boolean(selectedChart?.convertible && selectedChart.canEdit)
    const canEditChart = Boolean(selectedChart?.canEdit)
    const labelValue = selectedChart?.isPie ? 'percent' : 'value'
    // ✓ mirrors the chart's current state (parsed from the file + pending
    // edits), so the menu reads as checked toggles.
    const activeLabels = selectedChart?.dataLabels ?? 'none'
    const activeLegend = selectedChart?.legend ?? 'none'
    const elementOptions = [
      { value: 'chart-element-title', label: t('appChartElTitle') },
      ...(selectedChart?.hasAxes
        ? [
            {
              value: 'chart-element-axis-cat',
              label: t('appChartElAxisCat'),
              checked: Boolean(selectedChart.axisTitles?.category),
            },
            {
              value: 'chart-element-axis-val',
              label: t('appChartElAxisVal'),
              checked: Boolean(selectedChart.axisTitles?.value),
            },
          ]
        : []),
      ...(selectedChart?.canLabel
        ? [
            ...(selectedChart.isPie
              ? [
                  {
                    value: 'chart-labels:category-percent',
                    label: t('appChartElLabelsNamePct'),
                    checked: activeLabels === 'category-percent',
                  },
                ]
              : []),
            {
              value: `chart-labels:${labelValue}`,
              label: t(selectedChart.isPie ? 'appChartElLabelsPct' : 'appChartElLabelsValues'),
              checked: activeLabels === labelValue,
            },
            {
              value: 'chart-labels:none',
              label: t('appChartElLabelsNone'),
              checked: activeLabels === 'none',
            },
          ]
        : []),
      {
        value: 'chart-legend:right',
        label: t('appChartElLegendRight'),
        checked: activeLegend === 'right',
      },
      {
        value: 'chart-legend:top',
        label: t('appChartElLegendTop'),
        checked: activeLegend === 'top',
      },
      {
        value: 'chart-legend:bottom',
        label: t('appChartElLegendBottom'),
        checked: activeLegend === 'bottom',
      },
      {
        value: 'chart-legend:left',
        label: t('appChartElLegendLeft'),
        checked: activeLegend === 'left',
      },
      {
        value: 'chart-legend:none',
        label: t('appChartElLegendNone'),
        checked: activeLegend === 'none',
      },
    ]
    const layoutLabels = t(selectedChart?.isPie ? 'appLayoutLabelsNamePct' : 'appLayoutLabelsValue')
    const layoutOptions = [
      { value: 'chart-layout:1', label: t('appLayout1', { labels: layoutLabels }) },
      { value: 'chart-layout:2', label: t('appLayout2', { labels: layoutLabels }) },
      { value: 'chart-layout:3', label: t('appLayout3') },
      { value: 'chart-layout:4', label: t('appLayout4', { labels: layoutLabels }) },
    ]
    const colorOptions = [
      { value: 'chart-colors:office', label: t('appColorsOffice') },
      { value: 'chart-colors:blue', label: t('appColorsBlue') },
      { value: 'chart-colors:green', label: t('appColorsGreen') },
      { value: 'chart-colors:warm', label: t('appColorsWarm') },
      { value: 'chart-colors:gray', label: t('appColorsGray') },
    ]
    const canRecolor =
      canEditChart &&
      ((selectedChart?.isPie ? selectedChart.categoryCount : selectedChart?.seriesCount) ?? 0) > 0
    const stackable =
      canEditChart && ['column', 'bar', 'line', 'area'].includes(selectedChart?.currentType ?? '')
    // 'standard' is how line/area spell side-by-side in OOXML.
    const activeGrouping =
      selectedChart?.grouping === 'stacked' || selectedChart?.grouping === 'percentStacked'
        ? selectedChart.grouping
        : 'clustered'
    const groupingOptions = [
      {
        value: 'chart-grouping:clustered',
        label: t('appGroupingClustered'),
        checked: activeGrouping === 'clustered',
      },
      {
        value: 'chart-grouping:stacked',
        label: t('appGroupingStacked'),
        checked: activeGrouping === 'stacked',
      },
      {
        value: 'chart-grouping:percentStacked',
        label: t('appGroupingPercent'),
        checked: activeGrouping === 'percentStacked',
      },
    ]
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupChartLayouts" label={t('appGroupChartLayouts')}>
          {canEditChart ? (
            largeMenu(
              t('appAddChartElement'),
              'addChartElement',
              t('appAddChartElementTitle'),
              elementOptions,
            )
          ) : (
            <RibbonButton
              large
              menu
              label={t('appAddChartElement')}
              detail={t('appSelectEditableChart')}
              icon="addChartElement"
              disabled
              onClick={() => {}}
            />
          )}
          {canEditChart ? (
            largeMenu(t('appQuickLayout'), 'quickLayout', t('appQuickLayoutTitle'), layoutOptions)
          ) : (
            <RibbonButton
              large
              menu
              label={t('appQuickLayout')}
              detail={t('appSelectEditableChart')}
              icon="quickLayout"
              disabled
              onClick={() => {}}
            />
          )}
          {canRecolor ? (
            largeMenu(
              t('appChangeColors'),
              'chartColors',
              t(selectedChart?.isPie ? 'appRecolorSlices' : 'appRecolorSeries'),
              colorOptions,
            )
          ) : (
            <RibbonButton
              large
              label={t('appChangeColors')}
              detail={t('appSelectEditableChart')}
              icon="chartColors"
              disabled
              onClick={() => {}}
            />
          )}
        </RibbonGroup>
        <RibbonGroup id="appChangeChartType" label={t('appChangeChartType')}>
          {(
            [
              ['column', 'appChartColumn'],
              ['bar', 'appChartBar'],
              ['line', 'appChartLine'],
              ['area', 'appChartTypeArea'],
              ['pie', 'appChartPie'],
              ['doughnut', 'appChartDoughnut'],
            ] as const
          ).map(([type, labelKey]) => (
            <RibbonButton
              key={type}
              large
              label={t(labelKey)}
              detail={
                selectedChart?.currentType === type
                  ? t('appCurrentType')
                  : canConvert
                    ? t('appChangeChartType')
                    : t('appScatterKeepType')
              }
              icon={CHART_TYPE_ICON[type]}
              active={selectedChart?.currentType === type}
              disabled={!canConvert}
              onClick={() => onCommand(`chart-type-${type}`)}
            />
          ))}
          {stackable
            ? largeMenu(t('appGroupingBtn'), 'chartStacked', t('appGroupingTitle'), groupingOptions)
            : null}
        </RibbonGroup>
        <RibbonGroup id="appGroupData" label={t('appGroupData')}>
          <RibbonButton
            large
            label={t('appSelectDataBtn')}
            detail={t('appSeriesNamesRanges')}
            icon="selectData"
            disabled={!canEditChart}
            onClick={() => onCommand('chart-select-data')}
          />
          <RibbonButton
            large
            label={t('appSwitchRowColumn')}
            detail={t('appSwitchRowColumnDetail')}
            icon="switchRowCol"
            disabled={!canEditChart || (selectedChart?.categoryCount ?? 0) === 0}
            onClick={() => onCommand('chart-switch-row-col')}
          />
          <RibbonButton
            large
            label={t('appFormatPane')}
            detail={t('appFormatPaneDetail')}
            icon="formatPane"
            disabled={!canEditChart}
            onClick={() => onCommand('chart-format-pane')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupChartActions" label={t('appGroupChartActions')}>
          <RibbonButton
            large
            label={t('appDeleteChart')}
            detail={selectedChart?.title ?? t('appRemoveFromSheet')}
            icon="delete"
            onClick={() => onCommand('chart-delete')}
          />
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'Shape Format' || activeTab === 'Picture Format') {
    const paintSwatch = (color: string | undefined): string =>
      color === undefined || color === 'none' ? 'transparent' : color
    // No current paint: the glyph opens the palette instead of re-applying
    // a placeholder color.
    const hasPaint = (color: string | undefined): color is string =>
      color !== undefined && color !== 'none'
    const zOrder = (prefix: 'front' | 'back') => [
      {
        value: `visual:z:${prefix}`,
        label: t(prefix === 'front' ? 'appVisualBringToFront' : 'appVisualSendToBack'),
      },
      {
        value: `visual:z:${prefix === 'front' ? 'forward' : 'backward'}`,
        label: t(prefix === 'front' ? 'appVisualBringForward' : 'appVisualSendBackward'),
      },
    ]
    const alignOptions = [
      { value: 'visual:align:left', label: t('appVisualAlignLeft') },
      { value: 'visual:align:center', label: t('appVisualAlignCenter') },
      { value: 'visual:align:right', label: t('appVisualAlignRight') },
      { value: 'visual:align:top', label: t('appVisualAlignTop') },
      { value: 'visual:align:middle', label: t('appVisualAlignMiddle') },
      { value: 'visual:align:bottom', label: t('appVisualAlignBottom') },
      { value: 'visual:distribute:horizontal', label: t('appVisualDistributeH') },
      { value: 'visual:distribute:vertical', label: t('appVisualDistributeV') },
    ]
    const rotateOptions = [
      { value: 'visual:rotate:cw', label: t('appVisualRotateCw') },
      { value: 'visual:rotate:ccw', label: t('appVisualRotateCcw') },
      { value: 'visual:flip:v', label: t('appVisualFlipV') },
      { value: 'visual:flip:h', label: t('appVisualFlipH') },
    ]
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        {selectedShape && (
          <RibbonGroup id="appGroupShapeStyles" label={t('appGroupShapeStyles')}>
            <ColorDropdown
              label={t('appShapeFill')}
              data-tip={t('appShapeFill')}
              split={hasPaint(selectedShape.fillColor)}
              display={
                <ToolSymbol
                  icon="shading"
                  slot="row"
                  accent={paintSwatch(selectedShape.fillColor)}
                />
              }
              value={hasPaint(selectedShape.fillColor) ? selectedShape.fillColor : '#FFFFFF'}
              auto={t('dlgFcNoFill')}
              onPick={(hex) => onCommand(`shape-fill:${hex ?? 'none'}`)}
            />
            <ColorDropdown
              label={t('appShapeOutline')}
              data-tip={t('appShapeOutline')}
              split={hasPaint(selectedShape.lineColor)}
              display={
                <ToolSymbol
                  icon="lineColor"
                  slot="row"
                  accent={paintSwatch(selectedShape.lineColor)}
                />
              }
              value={hasPaint(selectedShape.lineColor) ? selectedShape.lineColor : '#FFFFFF'}
              auto={t('appShapeNoOutline')}
              onPick={(hex) => onCommand(`shape-outline:${hex ?? 'none'}`)}
            />
            <RibbonButton
              large
              label={t('appDeleteShape')}
              detail={t('appRemoveFromSheet')}
              icon="delete"
              onClick={() => onCommand('shape-delete')}
            />
          </RibbonGroup>
        )}
        <RibbonGroup id="appGroupArrange" label={t('appGroupArrange')}>
          {largeMenu(
            t('appVisualBringToFront'),
            'arrangeForward',
            t('appVisualBringToFront'),
            zOrder('front'),
          )}
          {largeMenu(
            t('appVisualSendToBack'),
            'arrangeBackward',
            t('appVisualSendToBack'),
            zOrder('back'),
          )}
          {largeMenu(t('appVisualAlign'), 'arrangeAlign', t('appVisualAlignTitle'), alignOptions)}
          {largeMenu(
            t('appVisualRotate'),
            'arrangeRotate',
            t('appVisualRotateTitle'),
            rotateOptions,
          )}
        </RibbonGroup>
        <RibbonGroup id="appGroupSize" label={t('appGroupSize')}>
          <RibbonButton
            large
            label={t('appVisualSizeProperties')}
            detail=""
            icon="resize"
            onClick={() => onCommand('visual:size')}
          />
          <RibbonButton
            large
            label={t('appVisualEditAltText')}
            detail=""
            icon="altText"
            onClick={() => onCommand('visual:alt-text')}
          />
        </RibbonGroup>
      </div>
    )
  }
  if (activeTab === 'Table Design') {
    const table = selectedTable
    const option = (key: TableOptionKey, label: string): React.JSX.Element => (
      <button
        className="check-item"
        role="checkbox"
        aria-checked={Boolean(table?.[key])}
        data-tip={label}
        disabled={!table}
        onClick={() => onCommand(`table-option:${key}:${table?.[key] ? 0 : 1}`)}
      >
        <CheckBox on={Boolean(table?.[key])} />
        {label}
      </button>
    )
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupTableProperties" label={t('appGroupTableProperties')}>
          <div className="row-stack table-name-field">
            <label className="table-name-label">{t('appTableNameLabel')}</label>
            <TableNameInput
              key={table?.key ?? ''}
              name={table?.name ?? ''}
              onCommit={(name) => onCommand(`table-rename:${name}`)}
            />
          </div>
          <RibbonButton
            large
            label={t('appResizeTable')}
            detail={table?.rangeA1 ?? ''}
            icon="resizeTable"
            disabled={!table}
            onClick={() => onCommand('table-resize-open')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupTableTools" label={t('appGroupTableTools')}>
          <RibbonButton
            large
            label={t('appRemoveDuplicates')}
            detail={t('appInSelection')}
            icon="removeDuplicates"
            onClick={() => onCommand('remove-duplicates-open')}
          />
          <RibbonButton
            large
            label={t('appConvertToRange')}
            detail={table?.name ?? ''}
            icon="convertToRange"
            disabled={!table}
            onClick={() => onCommand('table-convert-range')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupTableStyleOptions" label={t('appGroupTableStyleOptions')}>
          <div className="row-stack table-options">
            {option('headerRow', t('appTableOptHeaderRow'))}
            {option('totalsRow', t('appTableOptTotalRow'))}
            {option('bandedRows', t('appTableOptBandedRows'))}
          </div>
          <div className="row-stack table-options">
            {option('firstColumn', t('appTableOptFirstColumn'))}
            {option('lastColumn', t('appTableOptLastColumn'))}
            {option('bandedColumns', t('appTableOptBandedColumns'))}
          </div>
          <div className="row-stack table-options">
            {option('filterButton', t('appTableOptFilterButton'))}
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupTableStyles" label={t('appGroupTableStyles')}>
          <TableStyleGallery
            current={table?.style ?? null}
            onPick={(style) => onCommand(`table-style:${style}`)}
          />
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'Insert') {
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupTables" label={t('appGroupTables')}>
          <RibbonButton
            large
            label={t('appPivotTable')}
            detail={t('appFromSelection')}
            icon="pivotTable"
            onClick={() => onCommand('pivot-open')}
          />
          <RibbonButton
            large
            label={t('appEditPivotTable')}
            detail={t('appChangeFields')}
            icon="pivotEdit"
            onClick={() => onCommand('pivot-edit')}
          />
          <RibbonButton
            large
            label={t('appTableBtn')}
            detail={t('appRealExcelTable')}
            icon="table"
            onClick={() => onCommand('format-as-table')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupIllustrations" label={t('appGroupIllustrations')}>
          <RibbonButton
            large
            label={t('appPictures')}
            detail={t('appPictureTypes')}
            icon="picture"
            onClick={() => onCommand('insert-picture')}
          />
          {/* Shapes, Icons and Screenshot are large buttons beside Pictures.
              Excel keeps Screenshot a captioned small row; one small row
              between large buttons read as a different kind of control. */}
          <div className="ribbon-tool large" data-tip={t('appInsertShapeTitle')}>
            <span className="tool-icon-row">
              <ToolSymbol icon="shapes" slot="big" />
              <CaretIcon />
            </span>
            <span>
              <strong>{t('appShapes')}</strong>
            </span>
            <ShapeGallerySelect
              label={t('appShapes')}
              onPick={(prst) => onCommand(`insert-shape:${prst}`)}
            />
          </div>
          <RibbonButton
            large
            label={t('appIcons')}
            detail=""
            icon="iconSet"
            onClick={() => onCommand('insert-icons')}
          />
          <RibbonButton
            large
            label={t('appScreenshot')}
            detail=""
            icon="screenshot"
            onClick={() => onCommand('insert-screenshot')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupCheckbox" label={t('appGroupCheckbox')}>
          <RibbonButton
            large
            label={t('appGroupCheckbox')}
            detail={t('appAtSelection')}
            icon="checkbox"
            onClick={() => onCommand('insert-checkbox')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupCharts" label={t('appGroupCharts')}>
          <RibbonButton
            large
            label={t('appRecommendedCharts')}
            detail={t('appFromSelection')}
            icon="recommendedCharts"
            onClick={() => onCommand('recommended-charts-open')}
          />
          {/* Excel's chart types as small category buttons, each opening a menu
              of its types (Column or Bar, Line or Area, Pie or Doughnut, X Y
              Scatter, Radar, Combo). The nine chart types and their commands
              are the same as before; only their grouping changed. */}
          <div className="chart-grid">
            {CHART_CATEGORIES.map((category) => (
              <MenuSelect
                key={category.id}
                className="chart-cat"
                label={t(category.label)}
                data-tip={t(category.label)}
                display={<ToolSymbol icon={category.icon} />}
                options={category.types.map((type) => ({
                  value: `insert-chart:${type.id}`,
                  label: t('appChartGridTitle', { type: t(type.label) }),
                  icon: <SheetIcon name={type.icon} />,
                }))}
                onPick={onCommand}
              />
            ))}
          </div>
          {largeMenu(
            t('appPivotChart'),
            'pivotChart',
            onIsSelectionInPivot() ? t('appPivotChartHintIn') : t('appPivotChartHintOut'),
            [
              { value: 'insert-pivot-chart:column', label: t('appChartColumn') },
              { value: 'insert-pivot-chart:bar', label: t('appChartBar') },
              { value: 'insert-pivot-chart:line', label: t('appChartLine') },
              { value: 'insert-pivot-chart:pie', label: t('appChartPie') },
              { value: 'insert-pivot-chart:doughnut', label: t('appChartDoughnut') },
              { value: 'insert-pivot-chart:radar', label: t('appChartRadar') },
            ],
          )}
        </RibbonGroup>
        <RibbonGroup id="appGroupSparklines" label={t('appGroupSparklines')}>
          {largeMenu(t('appGroupSparklines'), 'sparklines', t('appSparklinesTitle'), [
            { value: 'sparkline:line', label: t('appSparkLine') },
            { value: 'sparkline:column', label: t('appSparkColumn') },
            { value: 'sparkline:stacked', label: t('appSparkWinLoss') },
          ])}
        </RibbonGroup>
        <RibbonGroup id="appGroupFilters" label={t('appGroupFilters')}>
          {/* Excel: Slicer and Timeline are two large buttons */}
          <RibbonButton
            large
            label={t('appSlicer')}
            detail={onIsSelectionInPivot() ? t('appSlicerHintIn') : t('appSlicerHintOut')}
            icon="slicer"
            onClick={() => onCommand('slicer-open')}
          />
          <RibbonButton
            large
            label={t('appTimeline')}
            detail={onIsSelectionInPivot() ? t('appTimelineHintIn') : t('appTimelineHintOut')}
            icon="timeline"
            onClick={() => onCommand('timeline-open')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupLinks" label={t('appGroupLinks')}>
          <RibbonButton
            large
            label={t('appLink')}
            detail={t('appAtSelection')}
            icon="link"
            onClick={() => onCommand('link-open')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupComments" label={t('appGroupComments')}>
          <RibbonButton
            large
            label={t('appNewComment')}
            detail={t('appAtSelection')}
            icon="comment"
            onClick={() => onCommand('note-open')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupText" label={t('appGroupText')}>
          <RibbonButton
            large
            label={t('appTextBox')}
            detail={t('appAtSelection')}
            icon="textBox"
            onClick={() => onCommand('insert-textbox')}
          />
          <RibbonButton
            large
            label={t('appHeaderFooter')}
            detail={t('appPrintedPages')}
            icon="headerFooter"
            onClick={() => onCommand('header-footer-open')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupSymbols" label={t('appGroupSymbols')}>
          {/* Excel: Equation and Symbol are two large buttons */}
          <RibbonButton
            large
            label={t('appEquation')}
            detail=""
            icon="equation"
            onClick={() => onCommand('insert-equation')}
          />
          <RibbonButton
            large
            label={t('appSymbol')}
            detail=""
            icon="symbol"
            onClick={() => onCommand('insert-symbol')}
          />
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'Page Layout') {
    const fitOptions = (axis: 'width' | 'height') => {
      const current = String(
        (axis === 'width' ? pageLayout.fitToWidth : pageLayout.fitToHeight) ?? 0,
      )
      const options = [
        { value: '0', label: t('appFitAutomaticOption') },
        ...[1, 2, 3, 4, 5].map((pages) => ({
          value: String(pages),
          label: t(pages === 1 ? 'appFitPage1' : 'appFitPagesN', { count: pages }),
        })),
      ]
      return (
        <MenuSelect
          className="select-like compact"
          label={axis === 'width' ? t('appWidth') : t('appHeight')}
          data-tip={axis === 'width' ? t('appWidth') : t('appHeight')}
          value={current}
          display={options.find((option) => option.value === current)?.label ?? current}
          options={options}
          onPick={(value) => onCommand(`page-layout:fit-${axis}:${value}`)}
        />
      )
    }
    const marginLabels = {
      normal: t('appMarginNormal'),
      wide: t('appMarginWide'),
      narrow: t('appMarginNarrow'),
    } as const
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupThemes" label={t('appGroupThemes')}>
          {largeMenu(
            t('appGroupThemes'),
            'designThemes',
            t('appThemesTitle'),
            THEME_PRESETS.map((preset) => ({
              value: `page-layout:theme:${preset.id}`,
              label: preset.name,
            })),
          )}
          <div className="row-stack">
            <span className="styles-row" data-tip={t('appThemeColorsTitle')}>
              <ToolSymbol icon="designColors" />
              {t('appColors')}
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appColors')}
                options={COLOR_SCHEMES.map((scheme) => ({
                  value: `page-layout:theme-colors:${scheme.id}`,
                  label: scheme.name,
                }))}
                onPick={onCommand}
              />
            </span>
            <span className="styles-row" data-tip={t('appThemeFontsTitle')}>
              <ToolSymbol icon="designFonts" />
              {t('appFonts')}
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appFonts')}
                options={FONT_SCHEMES.map((scheme) => ({
                  value: `page-layout:theme-fonts:${scheme.id}`,
                  label: scheme.name,
                }))}
                onPick={onCommand}
              />
            </span>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupPageSetup" label={t('appGroupPageSetup')}>
          {largeMenu(
            t('appMargins'),
            'layoutMargins',
            t('appMarginsTitle', {
              value:
                pageLayout.margins === undefined
                  ? t('appAsSavedInFile')
                  : typeof pageLayout.margins === 'string'
                    ? marginLabels[pageLayout.margins]
                    : t('appMarginCustom'),
            }),
            [
              { value: 'page-layout:margins:normal', label: t('appMarginNormal') },
              { value: 'page-layout:margins:wide', label: t('appMarginWide') },
              { value: 'page-layout:margins:narrow', label: t('appMarginNarrow') },
              { value: 'page-layout:margins:custom', label: t('appMarginCustomOpen') },
            ],
          )}
          {largeMenu(
            t('appOrientationLabel'),
            'layoutOrientation',
            t('appOrientationTitle', {
              value: pageLayout.orientation
                ? t(pageLayout.orientation === 'portrait' ? 'appPortrait' : 'appLandscape')
                : t('appAsSavedInFile'),
            }),
            [
              { value: 'page-layout:orientation:portrait', label: t('appPortrait') },
              { value: 'page-layout:orientation:landscape', label: t('appLandscape') },
            ],
          )}
          {largeMenu(t('appSizeLabel'), 'layoutSize', t('appPaperSizeTitle'), [
            { value: 'page-layout:paper:1', label: 'Letter' },
            { value: 'page-layout:paper:5', label: 'Legal' },
            { value: 'page-layout:paper:3', label: 'Tabloid' },
            { value: 'page-layout:paper:7', label: 'Executive' },
            { value: 'page-layout:paper:8', label: 'A3' },
            { value: 'page-layout:paper:9', label: 'A4' },
            { value: 'page-layout:paper:11', label: 'A5' },
          ])}
          {largeMenu(
            t('appPrintArea'),
            'printArea',
            pageLayout.printArea
              ? t('appPrintAreaTitle', { area: pageLayout.printArea })
              : t('appPrintAreaFromSelection'),
            [
              { value: 'page-layout:print-area:set', label: t('appSetPrintArea') },
              { value: 'page-layout:print-area:clear', label: t('appClearPrintArea') },
            ],
          )}
          {largeMenu(t('appBreaks'), 'layoutBreaks', t('appBreaksTitle'), [
            { value: 'page-layout:breaks:insert', label: t('appInsertPageBreak') },
            { value: 'page-layout:breaks:remove', label: t('appRemovePageBreak') },
            { value: 'page-layout:breaks:reset', label: t('appResetAllPageBreaks') },
          ])}
          {largeMenu(
            t('appPrintTitlesLabel'),
            'printTitles',
            pageLayout.printTitles
              ? t('appPrintTitlesTitle', { rows: pageLayout.printTitles })
              : t('appPrintTitlesHint'),
            [
              { value: 'page-layout:print-titles:first-row', label: t('appRepeatRow1') },
              { value: 'page-layout:print-titles:selection', label: t('appRepeatSelectedRows') },
              { value: 'page-layout:print-titles:clear', label: t('appClearPrintTitles') },
            ],
          )}
        </RibbonGroup>
        <RibbonGroup id="appGroupScaleToFit" label={t('appGroupScaleToFit')}>
          <div className="row-stack">
            <label className="styles-row" data-tip={t('appWidth')}>
              <ToolSymbol icon="fitWidth" />
              {t('appWidth')}:{fitOptions('width')}
            </label>
            <label className="styles-row" data-tip={t('appHeight')}>
              <ToolSymbol icon="fitHeight" />
              {t('appHeight')}:{fitOptions('height')}
            </label>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupSheetOptions" label={t('appGroupSheetOptions')} icon="checkbox">
          <div className="check-column">
            <span className="check-head">{t('appGridlines')}</span>
            <button
              className="check-item"
              role="checkbox"
              aria-checked={Boolean(pageLayout.showGridlines)}
              data-tip={t('appGridlines')}
              onClick={() => onCommand('toggle-gridlines')}
            >
              <CheckBox on={Boolean(pageLayout.showGridlines)} />
              {t('appViewCheck')}
            </button>
            <button
              className="check-item"
              role="checkbox"
              aria-checked={Boolean(pageLayout.printGridlines)}
              data-tip={t('appPrintGridlinesTitle')}
              onClick={() =>
                onCommand(`page-layout:print-gridlines:${pageLayout.printGridlines ? '0' : '1'}`)
              }
            >
              <CheckBox on={Boolean(pageLayout.printGridlines)} />
              {t('appPrintCheck')}
            </button>
          </div>
          <div className="check-column">
            <span className="check-head">{t('appHeadings')}</span>
            <button
              className="check-item"
              role="checkbox"
              aria-checked={Boolean(pageLayout.showHeadings)}
              data-tip={t('appHeadings')}
              onClick={() => onCommand('toggle-headings')}
            >
              <CheckBox on={Boolean(pageLayout.showHeadings)} />
              {t('appViewCheck')}
            </button>
            <button
              className="check-item"
              role="checkbox"
              aria-checked={Boolean(pageLayout.printHeadings)}
              data-tip={t('appPrintHeadingsTitle')}
              onClick={() =>
                onCommand(`page-layout:print-headings:${pageLayout.printHeadings ? '0' : '1'}`)
              }
            >
              <CheckBox on={Boolean(pageLayout.printHeadings)} />
              {t('appPrintCheck')}
            </button>
          </div>
          <div className="check-column">
            <button
              className="check-item"
              role="checkbox"
              aria-checked={Boolean(pageLayout.rightToLeft)}
              data-tip={t('appRightToLeft')}
              onClick={() => onCommand('toggle-right-to-left')}
            >
              <CheckBox on={Boolean(pageLayout.rightToLeft)} />
              {t('appSheetRightToLeft')}
            </button>
          </div>
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'Formulas') {
    const definedNames = onListNames()
    // Category buttons all open the same catalog dialog; the per-category
    // menus funnel into Insert Function.
    // Each button opens the catalog filtered to its own category; 'All'
    // for the ones the catalog has no counterpart for (Recently Used / More Functions).
    // No ⌄: each opens the Insert Function catalog on its category, a dialog,
    // not a menu, and a ⌄ promises a menu (Excel's buttons here do list
    // functions; ours open the catalog filtered instead).
    const functionCategory = (label: string, icon: SheetIconName, category: string) => (
      <RibbonButton
        large
        label={label}
        detail={category === 'All' ? t('appBrowseCatalog') : t('appBrowseCatalogFiltered')}
        icon={icon}
        onClick={() => onCommand(`insert-function-open:${category}`)}
      />
    )
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupFunctionLibrary" label={t('appGroupFunctionLibrary')}>
          <RibbonButton
            large
            label={t('appInsertFunction')}
            detail={t('appBrowseCatalog')}
            icon="insertFunction"
            onClick={() => onCommand('insert-function-open')}
          />
          {/* Excel's split AutoSum: the glyph sums, the ⌄ lists the others */}
          <LargeSplit
            label={t('appAutoSum')}
            icon={<ToolSymbol icon="autosum" slot="big" />}
            tip={t('appAutoSumTitle')}
            menuLabel={t('appAutoSum')}
            options={autoSumOptions(t)}
            onMain={() => onCommand('autofn:SUM')}
            onPick={(value) => onCommand(`autofn:${value}`)}
          />
          {functionCategory(t('appFnCatRecentlyUsed'), 'fnRecent', 'All')}
          {functionCategory(t('appFnCatFinancial'), 'fnFinancial', 'Financial')}
          {functionCategory(t('appFnCatLogical'), 'fnLogical', 'Logical')}
          {functionCategory(t('appFnCatText'), 'fnText', 'Text')}
          {functionCategory(t('appFnCatDateTime'), 'fnDateTime', 'Date & Time')}
          {functionCategory(t('appFnCatLookup'), 'fnLookup', 'Lookup')}
          {functionCategory(t('appFnCatMathTrig'), 'fnMath', 'Math')}
          {functionCategory(t('appFnCatMore'), 'fnMore', 'All')}
        </RibbonGroup>
        <RibbonGroup id="appGroupDefinedNames" label={t('appGroupDefinedNames')}>
          <RibbonButton
            large
            label={t('appNameManager')}
            detail={t('appNameManagerDetail')}
            icon="nameManager"
            onClick={() => onCommand('name-manager-open')}
          />
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appDefineName')}
              onClick={() => onCommand('name-manager-open')}
            >
              <ToolSymbol icon="nameManager" />
              {t('appDefineName')}
            </button>
            <span className="styles-row" data-tip={t('appUseInFormulaTitle')}>
              <ToolSymbol icon="useInFormula" />
              {t('appUseInFormula')}
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appUseInFormula')}
                options={
                  definedNames.length > 0
                    ? definedNames.map((name) => ({ value: `use-in-formula:${name}`, label: name }))
                    : [{ value: 'name-manager-open', label: t('appNoNamesYet') }]
                }
                onPick={onCommand}
              />
            </span>
            <span className="styles-row" data-tip={t('appCreateFromSelectionTitle')}>
              <ToolSymbol icon="createFromSelection" />
              {t('appCreateFromSelection')}
              <CaretIcon />
              <MenuSelect
                cover
                label={t('appCreateFromSelection')}
                options={[
                  { value: 'create-names:top', label: t('appCreateNamesTopRow') },
                  { value: 'create-names:left', label: t('appCreateNamesLeftCol') },
                ]}
                onPick={onCommand}
              />
            </span>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupFormulaAuditing" label={t('appGroupFormulaAuditing')}>
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appTracePrecedentsTitle')}
              onClick={() => onCommand('trace-precedents')}
            >
              <ToolSymbol icon="tracePrecedents" />
              {t('appTracePrecedents')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appTraceDependentsTitle')}
              onClick={() => onCommand('trace-dependents')}
            >
              <ToolSymbol icon="traceDependents" />
              {t('appTraceDependents')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appRemoveArrowsTitle')}
              onClick={() => onCommand('remove-arrows')}
            >
              <ToolSymbol icon="removeArrows" />
              {t('appRemoveArrows')}
            </button>
          </div>
          <RibbonButton
            large
            active={showFormulas}
            label={t('appShowFormulas')}
            detail={t('appShowFormulasDetail')}
            icon="showFormulas"
            onClick={() => onCommand('toggle-show-formulas')}
          />
          <RibbonButton
            large
            label={t('appErrorChecking')}
            detail={t('appErrorCheckingDetail')}
            icon="errorChecking"
            onClick={() => onCommand('error-checking')}
          />
          <RibbonButton
            large
            label={t('appWatchWindow')}
            detail={t('appWatchWindowDetail')}
            icon="watchWindow"
            active={watchWindowOpen}
            toggle
            onClick={() => onCommand('watch-window')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupCalculation" label={t('appGroupCalculation')}>
          {largeMenu(t('appCalculationOptions'), 'calcOptions', t('appCalculationOptionsTitle'), [
            { value: 'calc-mode:auto', label: t('appCalcAuto'), checked: !calcManual },
            { value: 'calc-mode:manual', label: t('appCalcManual'), checked: calcManual },
          ])}
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appCalculateNowTitle')}
              onClick={() => onCommand('calculate-now')}
            >
              <ToolSymbol icon="calcNow" />
              {t('appCalculateNow')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appCalculateSheetTitle')}
              onClick={() => onCommand('calculate-sheet')}
            >
              <ToolSymbol icon="calcSheet" />
              {t('appCalculateSheet')}
            </button>
          </div>
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'Data') {
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appPivotTable" label={t('appPivotTable')}>
          <RibbonButton
            large
            label={t('appPivotTable')}
            detail={t('appOoxmlPivot')}
            icon="pivotTable"
            onClick={() => onCommand('pivot-open')}
          />
          <RibbonButton
            large
            label={t('appRefresh')}
            detail={onIsSelectionInPivot() ? t('appRefreshHintIn') : t('appRefreshHintOut')}
            icon="pivotRefresh"
            onClick={() => {
              const err = onRefreshPivot()
              if (err) onCommand(`error:${err}`)
            }}
          />
        </RibbonGroup>
        {/* Excel's two groups here: Get Data (the import buttons, large) and
            Queries & Connections (a large Refresh All beside three small
            rows). Refresh query goes into Refresh All's ⌄ when the workbook
            has web queries; Workbook Links joins the rows from Formulas. */}
        <RibbonGroup id="appGroupGetData" label={t('appGroupGetData')}>
          <RibbonButton
            large
            label={t('appFromTextCsv')}
            detail={t('appFromTextCsvTitle')}
            icon="fromTextCsv"
            onClick={() => onCommand('import-csv')}
          />
          <RibbonButton
            large
            label={t('appMergeWorkbooks')}
            detail={t('appMergeWorkbooksTip')}
            icon="mergeWorkbooks"
            onClick={() => onCommand('merge-workbooks')}
          />
        </RibbonGroup>
        <RibbonGroup id="appQueriesConnections" label={t('appQueriesConnections')}>
          {queryConnections.length > 0 ? (
            <LargeSplit
              label={t('appRefreshAll')}
              icon={<ToolSymbol icon="refreshAll" slot="big" />}
              tip={t('appRefreshAllTitle')}
              caretTip={t('appQueryConnectionsTitle')}
              menuLabel={t('appRefreshQuery')}
              options={queryConnections.map((c) => ({
                value: `query-refresh:${c.id}`,
                label: `${c.name} — ${queryConnectionHost(c.source)}`,
              }))}
              onMain={() => onCommand('refresh-all')}
              onPick={onCommand}
            />
          ) : (
            <RibbonButton
              large
              label={t('appRefreshAll')}
              detail={t('appRefreshAllTitle')}
              icon="refreshAll"
              onClick={() => onCommand('refresh-all')}
            />
          )}
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appQueriesConnectionsTitle')}
              onClick={() => onCommand('queries-open')}
            >
              <ToolSymbol icon="queriesConnections" />
              {t('appQueriesConnections')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appLinksPanelDetail')}
              onClick={() => onCommand('external-links-panel')}
            >
              <ToolSymbol icon="workbookLinks" />
              {t('appWorkbookLinks')}
            </button>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupSortFilter" label={t('appGroupSortFilter')}>
          {/* Excel: Sort A to Z and Z to A as two small icon buttons, one over
              the other, left of the large Sort; Sort opens the custom sort */}
          <div className="row-stack sort-pair">
            <button
              className="styles-row as-button icon-only"
              data-tip={t('appSortAToZ')}
              aria-label={t('appSortAToZ')}
              onClick={() => onCommand('sort:asc')}
            >
              <ToolSymbol icon="sortAscending" />
            </button>
            <button
              className="styles-row as-button icon-only"
              data-tip={t('appSortZToA')}
              aria-label={t('appSortZToA')}
              onClick={() => onCommand('sort:desc')}
            >
              <ToolSymbol icon="sortDescending" />
            </button>
          </div>
          <RibbonButton
            large
            label={t('appSort')}
            detail={t('appCustomSort')}
            icon="sort"
            onClick={() => onCommand('sort-custom-open')}
          />
          <RibbonButton
            large
            label={t('appFilter')}
            detail={platformShortcuts(t('appFilterToggleDetail'))}
            icon="filter"
            active={filterOn}
            toggle
            onClick={() => onCommand('filter-toggle')}
          />
          <div className="row-stack">
            <button
              className="styles-row as-button"
              data-tip={t('appClearFilterTitle')}
              onClick={() => onCommand('filter-clear')}
            >
              <ToolSymbol icon="filterClear" />
              {t('appClear')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appReapplyTitle')}
              onClick={() => onCommand('filter-reapply')}
            >
              <ToolSymbol icon="filterReapply" />
              {t('appReapply')}
            </button>
            <button
              className="styles-row as-button"
              data-tip={t('appAdvancedFilterTitle')}
              onClick={() => onCommand('filter-advanced')}
            >
              <ToolSymbol icon="filterAdvanced" />
              {t('appAdvanced')}
            </button>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupDataTools" label={t('appGroupDataTools')}>
          {largeMenu(t('appTextToColumns'), 'textToColumns', t('appTextToColumnsTitle'), [
            { value: 'text-to-columns:2', label: t('appSplitByComma') },
            { value: 'text-to-columns:4', label: t('appSplitBySemicolon') },
            { value: 'text-to-columns:8', label: t('appSplitBySpace') },
            { value: 'text-to-columns:1', label: t('appSplitByTab') },
          ])}
          <RibbonButton
            large
            label={t('appFlashFill')}
            detail={t('appFlashFillDetail')}
            icon="flashFill"
            onClick={() => onCommand('flash-fill')}
          />
          <RibbonButton
            large
            label={t('appRemoveDuplicates')}
            detail={t('appInSelection')}
            icon="removeDuplicates"
            onClick={() => onCommand('remove-duplicates-open')}
          />
          <RibbonButton
            large
            label={t('appDataValidation')}
            detail={t('appRulesPanel')}
            icon="dataValidation"
            onClick={() => onCommand('dv-open')}
          />
          <RibbonButton
            large
            label={t('appConsolidate')}
            detail={t('appCombineRanges')}
            icon="consolidate"
            onClick={() => onCommand('consolidate-open')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupForecast" label={t('appGroupForecast')}>
          {largeMenu(t('appWhatIfAnalysis'), 'whatIf', t('appWhatIfTitle'), [
            { value: 'goal-seek-open', label: t('appGoalSeek') },
            { value: 'data-table-open', label: t('appDataTable') },
          ])}
        </RibbonGroup>
        <RibbonGroup id="appGroupOutline" label={t('appGroupOutline')}>
          {/* Excel's Group / Ungroup are split: the glyph runs the menu's first
              entry, the ⌄ lists the rest */}
          <LargeSplit
            label={t('appOutlineGroup')}
            icon={<ToolSymbol icon="group" slot="big" />}
            tip={t('appOutlineGroupTitle')}
            menuLabel={t('appOutlineGroupTitle')}
            // rows or columns by what is selected, as ⌥⇧→ does
            onMain={() => onCommand('outline-group:auto')}
            onPick={onCommand}
            options={[
              { value: 'outline-group:rows', label: t('appGroupRows') },
              { value: 'outline-group:cols', label: t('appGroupCols') },
              { value: 'outline-hide-detail:rows', label: t('appHideDetailRows') },
              { value: 'outline-hide-detail:cols', label: t('appHideDetailCols') },
              {
                value: 'outline-summary-below',
                label: t('appOutlineSummaryBelow'),
                checked: outlineSummary.below,
              },
              {
                value: 'outline-summary-right',
                label: t('appOutlineSummaryRight'),
                checked: outlineSummary.right,
              },
            ]}
          />
          <LargeSplit
            label={t('appOutlineUngroup')}
            icon={<ToolSymbol icon="ungroup" slot="big" />}
            tip={t('appOutlineUngroupTitle')}
            menuLabel={t('appOutlineUngroupTitle')}
            onMain={() => onCommand('outline-ungroup:auto')}
            onPick={onCommand}
            options={[
              { value: 'outline-ungroup:rows', label: t('appUngroupRows') },
              { value: 'outline-ungroup:cols', label: t('appUngroupCols') },
              { value: 'outline-show-detail:rows', label: t('appShowDetailRows') },
              { value: 'outline-show-detail:cols', label: t('appShowDetailCols') },
              { value: 'outline-clear', label: t('appClearOutline') },
            ]}
          />
          <RibbonButton
            large
            label={t('appSubtotal')}
            detail={t('appSubtotalDetail')}
            icon="subtotal"
            onClick={() => onCommand('subtotal-open')}
          />
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'View') {
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupWorkbookViews" label={t('appGroupWorkbookViews')}>
          <RibbonButton
            large
            label={t('appNormalView')}
            detail={t('appCurrentViewTitle')}
            icon="viewNormal"
            active={!pageLayoutView && pageLayout.pageBreakPreview !== true}
            onClick={() => onCommand('view-normal')}
          />
          <RibbonButton
            large
            label={t('appPageBreakPreview')}
            detail={t('appPageBreakPreviewTitle')}
            icon="viewPageBreak"
            active={!pageLayoutView && pageLayout.pageBreakPreview === true}
            onClick={() => onCommand('view-page-break-preview')}
          />
          <RibbonButton
            large
            label={t('appPageLayoutView')}
            detail={t('appPageLayoutViewTitle')}
            icon="viewPageLayout"
            active={pageLayoutView}
            onClick={() => onCommand('view-page-layout')}
          />
        </RibbonGroup>
        {/* Excel's Show group: Ruler, Gridlines and Formula Bar in one column,
            Headings and Focus Cell in the next */}
        <RibbonGroup id="appGroupShow" label={t('appGroupShow')} icon="checkbox">
          <div className="check-column check-column-view">
            <button
              className="check-item"
              role="checkbox"
              aria-checked={Boolean(showRuler)}
              data-tip={t('appRulerTip')}
              disabled={!pageLayoutView}
              onClick={() => onCommand('toggle-ruler')}
            >
              <CheckBox on={Boolean(showRuler)} />
              {t('appRuler')}
            </button>
            <button
              className="check-item"
              role="checkbox"
              aria-checked={Boolean(pageLayout.showGridlines)}
              data-tip={t('appGridlines')}
              onClick={() => onCommand('toggle-gridlines')}
            >
              <CheckBox on={Boolean(pageLayout.showGridlines)} />
              {t('appGridlines')}
            </button>
            <button
              className="check-item"
              role="checkbox"
              aria-checked={Boolean(formulaBarVisible)}
              data-tip={t('appFormulaBar')}
              onClick={() => onCommand('toggle-formula-bar')}
            >
              <CheckBox on={Boolean(formulaBarVisible)} />
              {t('appFormulaBar')}
            </button>
            <button
              className="check-item"
              role="checkbox"
              aria-checked={Boolean(pageLayout.showHeadings)}
              data-tip={t('appHeadings')}
              onClick={() => onCommand('toggle-headings')}
            >
              <CheckBox on={Boolean(pageLayout.showHeadings)} />
              {t('appHeadings')}
            </button>
            {/* Excel: Focus Cell is a toggle button with its glyph and name
                (pressed while on), not a check box */}
            <button
              className={`check-item focus-cell-toggle${crossHighlightVisible ? ' is-current' : ''}`}
              aria-pressed={crossHighlightVisible}
              data-tip={t('appFocusCellTip')}
              onClick={() => onCommand('toggle-cross-highlight')}
            >
              <ToolSymbol icon="focusCell" />
              {t('appCrossHighlight')}
            </button>
          </div>
        </RibbonGroup>
        <RibbonGroup id="appZoomLabel" label={t('appZoomLabel')}>
          <div className="row-stack zoom-stack">
            <ZoomBox
              percent={zoomPercent}
              label={t('appZoomLabel')}
              onCommit={(percent) => onCommand(`zoom:${percent}`)}
            />
            <button
              className="styles-row as-button"
              data-tip={t('appResetZoom')}
              onClick={() => onCommand('zoom-reset')}
            >
              <ToolSymbol icon="viewZoom100" />
              {t('appZoomTo100')}
            </button>
          </div>
          <RibbonButton
            large
            label={t('appZoomToSelection')}
            detail={t('appZoomToSelectionDetail')}
            icon="zoomSelection"
            onClick={() => onCommand('zoom-to-selection')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupWindow" label={t('appGroupWindow')}>
          {largeMenu(t('appFreezePanes'), 'freezePanes', t('appFreezeTitle'), [
            { value: 'freeze-here', label: t('appFreezeAtSelection') },
            { value: 'freeze-top-row', label: t('appFreezeTopRow') },
            { value: 'freeze-first-col', label: t('appFreezeFirstCol') },
            { value: 'unfreeze', label: t('appUnfreeze') },
          ])}
          {/* Split as a tall button beside Freeze Panes, pressed while on */}
          <button
            className={`ribbon-tool as-button large${splitActive ? ' is-current' : ''}`}
            aria-pressed={splitActive}
            data-tip={t('appSplitTip')}
            onClick={() => onCommand('toggle-split')}
          >
            <span className="tool-icon-row">
              <ToolSymbol icon="viewSplit" slot="big" />
            </span>
            <span>
              <strong>{t('appSplit')}</strong>
            </span>
          </button>
        </RibbonGroup>
      </div>
    )
  }

  if (activeTab === 'Review') {
    return (
      <div className="ribbon" data-ribbon-body={activeTab}>
        <RibbonGroup id="appGroupProofing" label={t('appGroupProofing')}>
          <RibbonButton
            large
            label={t('appSpellingBtn')}
            detail={t('appSpellBtnDetail')}
            icon="reviewSpelling"
            onClick={() => onCommand('spell-check')}
          />
          <RibbonButton
            large
            label={t('appWorkbookStatsLabel')}
            detail={t('appSheetsCellsFormulas')}
            icon="workbookStats"
            onClick={() => onCommand('workbook-statistics')}
          />
          {/* A tall toggle like its neighbours, pressed while on (it was the
              one small icon-beside-label row in a group of tall buttons). */}
          <button
            className={`ribbon-tool as-button large${spellcheckOn ? ' is-current' : ''}`}
            aria-pressed={spellcheckOn}
            data-tip={t('appSpellToggleTip')}
            onClick={() => onCommand('spellcheck-toggle')}
          >
            <span className="tool-icon-row">
              <ToolSymbol icon="spellAsYouType" slot="big" />
            </span>
            <span>
              <strong>{t('appSpellToggle')}</strong>
            </span>
          </button>
        </RibbonGroup>
        <RibbonGroup id="appGroupLanguage" label={t('appGroupLanguage')}>
          <div className="ribbon-tool large" data-tip={t('appTranslateTitle')}>
            <span className="tool-icon-row">
              <ToolSymbol icon="aiTranslate" slot="big" />
              <CaretIcon />
            </span>
            <span>
              <strong>{t('appTranslate')}</strong>
            </span>
            <MenuSelect
              cover
              label={t('appTranslate')}
              options={TRANSLATE_LANGUAGES.map((language) => ({
                value: language,
                label: language,
              }))}
              onPick={(language) => onAiRun(t('appTranslatePrompt', { language }))}
            />
          </div>
        </RibbonGroup>
        <RibbonGroup id="appGroupComments" label={t('appGroupComments')}>
          <RibbonButton
            large
            label={t('appNewComment')}
            detail={t('appNewCommentDetail')}
            icon="comment"
            onClick={() => onCommand('comment-new')}
          />
          <RibbonButton
            large
            label={t('appDeleteLabel')}
            detail={t('appCommentAtSelection')}
            icon="reviewDeleteComment"
            onClick={() => onCommand('comment-delete')}
          />
          {/* Excel's Comments group: Previous / Next / Show Comments as tall
              buttons beside New Comment and Delete */}
          <RibbonButton
            large
            label={t('appPrevComment')}
            detail={t('appNotePrevTitle')}
            icon="reviewPrevComment"
            onClick={() => onCommand('comment-prev')}
          />
          <RibbonButton
            large
            label={t('appNextComment')}
            detail={t('appNoteNextTitle')}
            icon="reviewNextComment"
            onClick={() => onCommand('comment-next')}
          />
          <RibbonButton
            large
            label={t('appShowComments')}
            detail={t('appShowCommentsPaneTitle')}
            icon="reviewShowComments"
            active={commentsPaneOpen}
            toggle
            onClick={() => onCommand('comments-pane-toggle')}
          />
        </RibbonGroup>
        <RibbonGroup id="appGroupNotes" label={t('appGroupNotes')}>
          {largeMenu(t('appGroupNotes'), 'note', t('appNotesDetail'), [
            { value: 'note-open', label: t('appNewNote') },
            { value: 'note-insert-picture', label: t('appNoteInsertPicture') },
            { value: 'note-show-toggle', label: t('appShowHideNote') },
            { value: 'note-show-all', label: t('appShowAllNotes') },
            { value: 'notes-convert', label: t('appConvertToNotes') },
            { value: 'note-pictures-pane-toggle', label: t('appNotePicturesToggle') },
          ])}
        </RibbonGroup>
        <RibbonGroup id="appGroupProtection" label={t('appGroupProtection')}>
          <RibbonButton
            large
            label={t(sheetProtected ? 'appUnprotectSheet' : 'appProtectSheet')}
            detail={t(sheetProtected === null ? 'appOpenFileFirst' : 'appProtectSheetDetail')}
            icon={sheetProtected ? 'unprotectSheet' : 'protectSheet'}
            onClick={() => onCommand('sheet-protect')}
          />
          <RibbonButton
            large
            label={t(workbookProtected ? 'appUnprotectWorkbook' : 'appProtectWorkbook')}
            detail={t(workbookProtected === null ? 'appOpenFileFirst' : 'appProtectWorkbookTitle')}
            icon={workbookProtected ? 'unprotectWorkbook' : 'protectWorkbook'}
            onClick={() => onCommand('workbook-protect')}
          />
          {passwordProtected && (
            <RibbonButton
              large
              label={t('appChangePassword')}
              detail={t('appChangePassword')}
              icon="changePassword"
              onClick={() => onCommand('workbook-change-password')}
            />
          )}
          <RibbonButton
            large
            label={t('appAllowEditRanges')}
            detail={t('appAllowEditRangesTitle')}
            icon="allowEditRanges"
            onClick={() => onCommand('allow-edit-ranges-open')}
          />
        </RibbonGroup>
      </div>
    )
  }

  const fontSizes = [9, 10, 11, 12, 14, 16, 18, 22, 26]
  const underline = underlineEcho(selectionFormat)
  const echoFamily = selectionFormat?.fontFamily ?? 'Aptos'
  const echoSize = selectionFormat?.fontSize ?? 11
  const fontGroups = fontFamilyGroups(lang, systemFontFamilies, echoFamily)
  const familyOptions = [
    ...fontGroups.common.map((family) => ({ value: family, label: family })),
    ...fontGroups.system.map((family, index) => ({
      value: family,
      label: family,
      sep: index === 0,
    })),
  ]
  const sizeOptions = fontSizes.includes(echoSize)
    ? fontSizes
    : [...fontSizes, echoSize].sort((a, b) => a - b)
  const borderOptions: MenuOption[] = [
    { value: 'all', label: t('appBorderAll'), icon: <SheetIcon name="borderAll" /> },
    { value: 'outer', label: t('appBorderOuter'), icon: <SheetIcon name="borderOuter" /> },
    {
      value: 'thick-outer',
      label: t('appBorderThickOuter'),
      icon: <SheetIcon name="borderThickOuter" />,
    },
    { value: 'top', label: t('appBorderTop'), icon: <SheetIcon name="borderTop" /> },
    { value: 'bottom', label: t('appBorderBottom'), icon: <SheetIcon name="borderBottom" /> },
    { value: 'left', label: t('appBorderLeft'), icon: <SheetIcon name="borderLeft" /> },
    { value: 'right', label: t('appBorderRight'), icon: <SheetIcon name="borderRight" /> },
    { value: 'none', label: t('appBorderNone'), icon: <SheetIcon name="borderNone" /> },
  ]
  return (
    <div className="ribbon" data-ribbon-body={activeTab}>
      <RibbonGroup id="appGroupClipboard" label={t('appGroupClipboard')}>
        {/* Excel's split Paste: the glyph pastes, the ⌄ beside it opens the
            Paste Special choices. */}
        <LargeSplit
          label={t('appPaste')}
          icon={<ToolSymbol icon="paste" slot="big" />}
          tip={t('appPasteTitle')}
          caretTip={t('appPasteSpecialTitle')}
          menuLabel={t('appPasteSpecial')}
          options={[
            { value: 'paste-special:value', label: t('appPasteValuesOnly') },
            { value: 'paste-special:formula', label: t('appPasteFormulasOnly') },
            { value: 'paste-special:format', label: t('appPasteFormattingOnly') },
            { value: 'paste-special:col-width', label: t('appPasteColWidths') },
            { value: 'paste-special:besides-border', label: t('appPasteExceptBorders') },
            { value: PASTE_SPECIAL_OPEN_SHELL_COMMAND, label: t('appPasteSpecialDialog') },
          ]}
          onMain={() => onCommand('paste')}
          onPick={onCommand}
        />
        <div className="tool-stack labeled">
          <button
            data-tip={t('appCutTitle')}
            aria-label={t('appCutTitle')}
            onClick={() => onCommand('cut')}
          >
            <ToolSymbol icon="cut" />
            {t('appVisualCut')}
          </button>
          <button
            data-tip={t('appCopyTitle')}
            aria-label={t('appCopyTitle')}
            onClick={() => onCommand('copy')}
          >
            <ToolSymbol icon="copy" />
            {t('appVisualCopy')}
          </button>
          <button
            data-tip={t('appFormatPainterTip')}
            aria-label={t('appFormatPainter')}
            aria-pressed={formatPainterActive}
            className={formatPainterActive ? 'is-active' : ''}
            data-group-stay=""
            onClick={(event) =>
              onCommand(event.detail >= 2 ? 'format-painter:dblclick' : 'format-painter')
            }
          >
            <ToolSymbol icon="formatPainter" />
            {/* Excel for Mac's short label; the tip keeps the full name */}
            {t('appFormatMenu')}
          </button>
        </div>
      </RibbonGroup>
      <RibbonGroup id="appGroupFont" label={t('appGroupFont')}>
        <div className="ribbon-rows">
          <div className="inline-tools">
            <EditableMenuSelect
              className="select-like font-name"
              label={t('appFontFamilyTip')}
              data-tip={t('appFontFamilyTip')}
              value={echoFamily}
              options={familyOptions}
              onOpen={loadSystemFonts}
              onPick={(value) => onCommand(`font-family:${value}`)}
              commit={(text) => onCommand(`font-family:${text}`)}
            />
            <EditableMenuSelect
              className="select-like font-size"
              label={t('appFontSizeTip')}
              data-tip={t('appFontSizeTip')}
              value={String(echoSize)}
              options={sizeOptions.map((size) => ({ value: String(size), label: String(size) }))}
              onPick={(value) => onCommand(`font-size:${value}`)}
              commit={(text) => {
                const size = Number(text.replace(',', '.'))
                // Excel's font-size bounds
                if (Number.isFinite(size) && size >= 1 && size <= 409)
                  onCommand(`font-size:${size}`)
              }}
            />
            <button
              data-tip={t('appIncreaseFontSize')}
              aria-label={t('appIncreaseFontSize')}
              onClick={() => onCommand(`font-size:${stepFontSize(echoSize, 1)}`)}
            >
              <ToolSymbol icon="growFont" slot="row" />
            </button>
            <button
              data-tip={t('appDecreaseFontSize')}
              aria-label={t('appDecreaseFontSize')}
              onClick={() => onCommand(`font-size:${stepFontSize(echoSize, -1)}`)}
            >
              <ToolSymbol icon="shrinkFont" slot="row" />
            </button>
          </div>
          {/* Excel's second font row: B I U▾ | Borders▾ | Fill▾ Font color▾.
              Double underline sits in the underline menu, and superscript /
              subscript with strikethrough under one effects menu (the Effects
              box of Excel's Format Cells), so the row stays Excel's width.
              The glyphs are the Docs Font row's, one drawing per meaning. */}
          <div className="inline-tools">
            <button
              data-tip={withKey(t('appBold'), '⌘B')}
              aria-label={t('appBold')}
              aria-pressed={Boolean(selectionFormat?.bold)}
              className={selectionFormat?.bold ? 'is-active' : ''}
              onClick={() => onCommand('bold')}
            >
              <ToolSymbol icon="bold" slot="row" small />
            </button>
            <button
              data-tip={withKey(t('appItalic'), '⌘I')}
              aria-label={t('appItalic')}
              aria-pressed={Boolean(selectionFormat?.italic)}
              className={selectionFormat?.italic ? 'is-active' : ''}
              onClick={() => onCommand('italic')}
            >
              <ToolSymbol icon="italic" slot="row" small />
            </button>
            <SplitMenu
              label={t('appUnderline')}
              pressed={underline.pressed}
              main={<ToolSymbol icon="underline" slot="row" small />}
              onMain={() => onCommand(underline.command)}
              value={underline.menuValue}
              options={[
                { value: 'underline:on', label: t('appUnderline') },
                { value: 'underline:double', label: t('appDoubleUnderline') },
              ]}
              onPick={onCommand}
            />
            <SplitMenu
              label={t('appStrikethrough')}
              pressed={Boolean(selectionFormat?.strike)}
              main={<ToolSymbol icon="strike" slot="row" small />}
              onMain={() => onCommand('strike')}
              value={selectionFormat?.vertAlign ?? ''}
              options={[
                { value: 'strike', label: t('appStrikethrough') },
                { value: 'superscript', label: t('appSuperscript') },
                { value: 'subscript', label: t('appSubscript') },
              ]}
              onPick={onCommand}
            />
            <span className="inline-sep" aria-hidden="true" />
            {/* Borders: glyph + ⌄ with no frame, like Underline beside it; the
                whole button opens the menu (there is no "repeat the last
                border" command to put on a split face) */}
            <MenuSelect
              className="icon-menu"
              label={t('appBorders')}
              data-tip={t('appBorders')}
              display={<ToolSymbol icon="borders" slot="row" />}
              options={borderOptions}
              onPick={(value) => onCommand(`border:${value}:${borderColor}`)}
            />
            <ColorDropdown
              label={t('appBorderColor')}
              data-tip={t('appBorderColor')}
              caret
              display={<ToolSymbol icon="lineColor" slot="row" accent={borderColor} />}
              value={borderColor}
              onPick={(hex) => {
                if (hex) setBorderColor(hex)
              }}
            />
            <span className="inline-sep" aria-hidden="true" />
            <ColorDropdown
              label={t('appFillShading')}
              data-tip={t('appFillShading')}
              split
              display={<ToolSymbol icon="shading" slot="row" accent={fillColor} />}
              value={fillColor}
              auto={t('dlgFcNoFill')}
              onPick={(hex) => {
                if (hex) setFillColor(hex)
                onCommand(hex ? `fill:${hex}` : 'fill:none')
              }}
            />
            <ColorDropdown
              label={t('appFontColor')}
              data-tip={t('appFontColor')}
              split
              display={<ToolSymbol icon="fontColor" slot="row" accent={fontColor} />}
              value={fontColor}
              auto={t('appAutomaticColor')}
              onPick={(hex) => {
                setFontColor(hex ?? '#000000')
                onCommand(hex ? `font-color:${hex}` : 'font-color:auto')
              }}
            />
          </div>
        </div>
      </RibbonGroup>
      <RibbonGroup id="appGroupAlignment" label={t('appGroupAlignment')}>
        <div className="ribbon-rows">
          <div className="inline-tools alignment-tools">
            <button
              data-tip={t('appTopAlign')}
              aria-label={t('appTopAlign')}
              className={alignEcho.vertical === 'top' ? 'is-active' : ''}
              aria-pressed={alignEcho.vertical === 'top'}
              onClick={() => onCommand('valign:top')}
            >
              <ToolSymbol icon="textAlignTop" slot="row" />
            </button>
            <button
              data-tip={t('appMiddleAlign')}
              aria-label={t('appMiddleAlign')}
              className={alignEcho.vertical === 'center' ? 'is-active' : ''}
              aria-pressed={alignEcho.vertical === 'center'}
              onClick={() => onCommand('valign:middle')}
            >
              <ToolSymbol icon="textAlignMiddle" slot="row" />
            </button>
            <button
              data-tip={t('appBottomAlign')}
              aria-label={t('appBottomAlign')}
              className={alignEcho.vertical === 'bottom' ? 'is-active' : ''}
              aria-pressed={alignEcho.vertical === 'bottom'}
              onClick={() => onCommand('valign:bottom')}
            >
              <ToolSymbol icon="textAlignBottom" slot="row" />
            </button>
            <span className="inline-sep" aria-hidden="true" />
            <MenuSelect
              className="icon-menu"
              label={t('dlgFcOrientation')}
              data-tip={t('dlgFcOrientation')}
              display={<ToolSymbol icon="textOrientation" slot="row" />}
              options={[
                { value: '45', label: t('appAngleCcw') },
                { value: '-45', label: t('appAngleCw') },
                { value: 'vertical', label: t('appVerticalText') },
                { value: '90', label: t('appRotateUp') },
                { value: '-90', label: t('appRotateDown') },
                { value: '0', label: t('appClearRotation') },
              ]}
              onPick={(value) => onCommand(`rotate:${value}`)}
            />
            <span className="inline-sep" aria-hidden="true" />
            <button
              data-tip={t('dlgFcWrapText')}
              aria-label={t('dlgFcWrapText')}
              aria-pressed={Boolean(selectionFormat?.wrap)}
              className={`labeled${selectionFormat?.wrap ? ' is-active' : ''}`}
              onClick={() => onCommand('wrap')}
            >
              <ToolSymbol icon="wrapText" slot="row" /> {t('dlgFcWrapText')}
            </button>
          </div>
          <div className="inline-tools alignment-tools">
            <button
              data-tip={t('appAlignLeft')}
              aria-label={t('appAlignLeft')}
              className={alignEcho.horizontal === 'left' ? 'is-active' : ''}
              aria-pressed={alignEcho.horizontal === 'left'}
              onClick={() => onCommand('align:left')}
            >
              <ToolSymbol icon="alignLeft" slot="row" />
            </button>
            <button
              data-tip={t('appAlignCenter')}
              aria-label={t('appAlignCenter')}
              className={alignEcho.horizontal === 'center' ? 'is-active' : ''}
              aria-pressed={alignEcho.horizontal === 'center'}
              onClick={() => onCommand('align:center')}
            >
              <ToolSymbol icon="alignCenter" slot="row" />
            </button>
            <button
              data-tip={t('appAlignRight')}
              aria-label={t('appAlignRight')}
              className={alignEcho.horizontal === 'right' ? 'is-active' : ''}
              aria-pressed={alignEcho.horizontal === 'right'}
              onClick={() => onCommand('align:right')}
            >
              <ToolSymbol icon="alignRight" slot="row" />
            </button>
            <span className="inline-sep" aria-hidden="true" />
            <button
              data-tip={t('appDecreaseIndent')}
              aria-label={t('appDecreaseIndent')}
              disabled={!selectionFormat?.indent}
              onClick={() => onCommand('indent-step:-1')}
            >
              <ToolSymbol icon="indentDec" slot="row" />
            </button>
            <button
              data-tip={t('appIncreaseIndent')}
              aria-label={t('appIncreaseIndent')}
              disabled={(selectionFormat?.indent ?? 0) >= 250}
              onClick={() => onCommand('indent-step:1')}
            >
              <ToolSymbol icon="indentInc" slot="row" />
            </button>
            <span className="inline-sep" aria-hidden="true" />
            <SplitMenu
              label={t('appMergeCenter')}
              mainClass="labeled"
              main={
                <>
                  <ToolSymbol icon="mergeCells" slot="row" /> {t('appMergeCenter')}
                </>
              }
              onMain={() => onCommand('merge:center')}
              options={[
                { value: 'merge:center', label: t('appMergeCenter') },
                { value: 'merge:across', label: t('appMergeAcross') },
                { value: 'merge:cells', label: t('appMergeCells') },
                { value: 'merge:unmerge', label: t('appUnmergeCells') },
              ]}
              onPick={onCommand}
            />
          </div>
        </div>
      </RibbonGroup>
      <RibbonGroup id="appGroupNumber" label={t('appGroupNumber')}>
        <div className="ribbon-rows">
          <NumberFormatSelect pattern={selectionFormat?.numberFormat ?? ''} onCommand={onCommand} />
          <div className="inline-tools">
            <button
              data-tip={t('appAccountingFormat')}
              aria-label={t('appAccountingFormat')}
              onClick={() => onCommand(`format:${ribbonAccountingStyle()}`)}
            >
              <ToolSymbol icon="accounting" slot="row" />
            </button>
            <button
              data-tip={withKey(t('appPercentStyle'), '⌃⇧%')}
              aria-label={t('appPercentStyle')}
              onClick={() => onCommand(`format:${PERCENT_STYLE}`)}
            >
              <ToolSymbol icon="percent" slot="row" />
            </button>
            <button
              data-tip={t('appCommaStyle')}
              aria-label={t('appCommaStyle')}
              onClick={() => onCommand(`format:${COMMA_STYLE}`)}
            >
              <ToolSymbol icon="commaStyle" slot="row" />
            </button>
            <span className="inline-sep" aria-hidden="true" />
            <button
              data-tip={t('appIncreaseDecimal')}
              aria-label={t('appIncreaseDecimal')}
              onClick={() => onCommand('decimal-inc')}
            >
              <ToolSymbol icon="decimalInc" slot="row" />
            </button>
            <button
              data-tip={t('appDecreaseDecimal')}
              aria-label={t('appDecreaseDecimal')}
              onClick={() => onCommand('decimal-dec')}
            >
              <ToolSymbol icon="decimalDec" slot="row" />
            </button>
          </div>
        </div>
      </RibbonGroup>
      {/* Styles, Cells and Editing as Excel draws them: tall buttons whose
          labels take two lines, so the band fits without dropping labels. */}
      <RibbonGroup id="appGroupStyles" label={t('appGroupStyles')}>
        <button
          className="ribbon-tool as-button large"
          data-tip={t('appConditionalFormatting')}
          onClick={() => onCommand('cf-open')}
        >
          <span className="tool-icon-row">
            <ToolSymbol icon="condFormat" slot="big" />
          </span>
          <span>
            <strong>{t('appConditionalFormatting')}</strong>
          </span>
        </button>
        {largeMenu(t('appFormatAsTable'), 'table', t('appFormatAsTableTitle'), [
          { value: 'format-as-table:TableStyleLight1', label: t('appTableStyleLight1') },
          { value: 'format-as-table:TableStyleLight9', label: t('appTableStyleLight9') },
          { value: 'format-as-table:TableStyleMedium2', label: t('appTableStyleMedium2') },
          { value: 'format-as-table:TableStyleMedium4', label: t('appTableStyleMedium4') },
          { value: 'format-as-table:TableStyleMedium7', label: t('appTableStyleMedium7') },
          { value: 'format-as-table:TableStyleDark2', label: t('appTableStyleDark2') },
        ])}
        {largeMenu(
          t('appCellStyles'),
          'cellStyles',
          t('appCellStylesTitle'),
          [
            { value: 'good', label: t('appStyleGood') },
            { value: 'bad', label: t('appStyleBad') },
            { value: 'neutral', label: t('appStyleNeutral') },
            { value: 'input', label: t('appStyleInput') },
            { value: 'output', label: t('appStyleOutput') },
            { value: 'calculation', label: t('appStyleCalculation') },
            { value: 'warning-text', label: t('appStyleWarningText') },
            { value: 'title', label: t('appTitle') },
            { value: 'heading-1', label: t('appStyleHeading1') },
            { value: 'heading-2', label: t('appStyleHeading2') },
            { value: 'total', label: t('appStyleTotal') },
            { value: 'accent1-20', label: t('appStyleAccent120') },
            { value: 'accent1-40', label: t('appStyleAccent140') },
            { value: 'accent1', label: t('appStyleAccent1') },
          ].map((option) => ({ ...option, value: `cell-style:${option.value}` })),
        )}
      </RibbonGroup>
      <RibbonGroup id="appGroupCells" label={t('appGroupCells')}>
        {/* Excel's Insert and Delete are split: the glyph runs the menu's
            first entry (Insert Cells… / Delete Cells…), the ⌄ lists the rest */}
        <LargeSplit
          label={t('appTabInsert')}
          mainLabel={t('appInsertCells')}
          icon={<ToolSymbol icon="insertCells" slot="big" />}
          tip={t('appInsertCells')}
          menuLabel={t('appInsertCells')}
          options={[
            { value: 'insert-cells', label: t('appInsertCells') },
            { value: 'insert-row-here', label: t('appInsertRow') },
            { value: 'insert-col-here', label: t('appInsertCol') },
          ]}
          onMain={() => onCommand('insert-cells')}
          onPick={onCommand}
        />
        <LargeSplit
          label={t('appDeleteLabel')}
          mainLabel={t('appDeleteCells')}
          icon={<ToolSymbol icon="deleteCells" slot="big" />}
          tip={t('appDeleteCells')}
          menuLabel={t('appDeleteCells')}
          options={[
            { value: 'delete-cells', label: t('appDeleteCells') },
            { value: 'delete-row-here', label: t('appDeleteRow') },
            { value: 'delete-col-here', label: t('appDeleteCol') },
          ]}
          onMain={() => onCommand('delete-cells')}
          onPick={onCommand}
        />
        {largeMenu(t('appFormatMenu'), 'formatCells', t('appFormatMenu'), [
          { value: 'row-height-open', label: `${t('appRowHeight')}…` },
          { value: 'autofit-row-height', label: t('appAutoFitRowHeight') },
          { value: 'col-width-open', label: `${t('appColWidth')}…` },
          { value: 'autofit-col-width', label: t('appAutoFitColWidth') },
          { value: 'format-cells', label: `${t('appFormatCells')}…` },
        ])}
      </RibbonGroup>
      <RibbonGroup id="appGroupEditing" label={t('appGroupEditing')}>
        <div className="inline-tools mini-stack">
          <SplitMenu
            label={t('appAutoSumTitle')}
            mainClass="labeled"
            main={
              <>
                <ToolSymbol icon="autosum" /> {t('appAutoSum')}
              </>
            }
            onMain={() => onCommand('autofn:SUM')}
            options={autoSumOptions(t).map((option) => ({
              ...option,
              value: `autofn:${option.value}`,
            }))}
            onPick={onCommand}
          />
          <MenuSelect
            className="select-like compact"
            label={t('appFillMenu')}
            data-tip={t('appFillMenu')}
            display={
              <>
                <ToolSymbol icon="fill" /> {t('appFillMenu')}
              </>
            }
            options={[
              { value: 'fill-down', label: t('appFillDown') },
              { value: 'fill-right', label: t('appFillRight') },
              { value: 'fill-up', label: t('appFillUp') },
              { value: 'fill-left', label: t('appFillLeft') },
              { value: 'fill-series-open', label: t('appFillSeries') },
              { value: 'flash-fill', label: t('appFlashFill') },
            ]}
            onPick={(value) => onCommand(value)}
          />
          <MenuSelect
            className="select-like compact"
            label={t('appClear')}
            data-tip={t('appClear')}
            display={
              <>
                <ToolSymbol icon="clear" /> {t('appClear')}
              </>
            }
            options={[
              { value: 'all', label: t('appClearAll') },
              { value: 'formats', label: t('appClearFormats') },
              { value: 'contents', label: t('appClearContents') },
              { value: 'comments', label: t('appClearComments') },
              { value: 'hyperlinks', label: t('appClearHyperlinks') },
            ]}
            onPick={(value) => onCommand(`clear-${value}`)}
          />
        </div>
        {largeMenu(t('appGroupSortFilter'), 'sortFilter', t('appGroupSortFilter'), [
          { value: 'sort:asc', label: t('appSortAToZ') },
          { value: 'sort:desc', label: t('appSortZToA') },
          { value: 'sort-custom-open', label: t('appCustomSort') },
          { value: 'filter-toggle', label: t('appFilter') },
          { value: 'filter-clear', label: t('appClearFilterTitle') },
          { value: 'filter-reapply', label: t('appReapplyTitle') },
        ])}
        {largeMenu(t('appFindSelect'), 'search', t('appFindSelect'), [
          { value: 'find', label: `${t('appFind')}…` },
          { value: 'replace', label: `${t('appReplace')}…` },
          { value: 'goto-open', label: `${t('appGoTo')}…` },
        ])}
      </RibbonGroup>
    </div>
  )
}

function autoSumOptions(t: (key: StringKey) => string): { value: string; label: string }[] {
  return [
    { value: 'SUM', label: t('appFnSum') },
    { value: 'AVERAGE', label: t('appFnAverage') },
    { value: 'COUNT', label: t('appFnCountNumbers') },
    { value: 'MAX', label: t('appFnMax') },
    { value: 'MIN', label: t('appFnMin') },
  ]
}

const CELL_MODE_LABEL: Record<CellMode, StringKey> = {
  ready: 'appModeReady',
  enter: 'appModeEnter',
  edit: 'appModeEdit',
}

const STAT_LABEL: Record<StatusBarFunc, StringKey> = {
  AVERAGE: 'appStatAverage',
  COUNTA: 'appStatCount',
  COUNT: 'appStatNumericalCount',
  MIN: 'appStatMin',
  MAX: 'appStatMax',
  SUM: 'appStatSum',
}

/// Excel's status bar right-click menu: tick the aggregates the footer shows.
function StatusBarStatsMenu({
  at,
  enabled,
  onToggle,
  onClose,
}: {
  readonly at: { x: number; y: number }
  readonly enabled: readonly StatusBarFunc[]
  readonly onToggle: (func: StatusBarFunc) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const ref = useRef<HTMLDivElement>(null)
  useEscapeClose(true, onClose)
  useEffect(() => {
    const onPress = (event: MouseEvent): void => {
      if (!ref.current?.contains(event.target as Node)) onClose()
    }
    window.addEventListener('mousedown', onPress)
    return () => window.removeEventListener('mousedown', onPress)
  }, [onClose])
  // Flip up when the cursor sits near the bottom: the status bar always does.
  const style: React.CSSProperties = {
    left: Math.min(at.x, window.innerWidth - 200),
    bottom: Math.max(8, window.innerHeight - at.y),
  }
  return (
    <div ref={ref} className="status-stats-menu" role="menu" style={style}>
      {STATUS_BAR_FUNCS.map((func) => (
        <button
          key={func}
          type="button"
          role="menuitemcheckbox"
          aria-checked={enabled.includes(func)}
          onClick={() => onToggle(func)}
        >
          <CheckBox on={enabled.includes(func)} />
          {t(STAT_LABEL[func])}
        </button>
      ))}
    </div>
  )
}

/// Escape-to-close for the ribbon dropdowns; outside-press / blur / shell
/// chrome-press dismissal lives in the shared useDismissablePopover.
function useEscapeClose(open: boolean, close: () => void): void {
  const closeRef = useRef(close)
  closeRef.current = close
  useEffect(() => {
    if (!open) return
    const onKey = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') closeRef.current()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [open])
}

/// One entry of a ribbon menu. `checked` marks a state the entry toggles
/// (Calculation Options, chart elements, outline settings) with a drawn tick
/// in the menu's check column, as Office menus do, instead of a typed ✓.
interface MenuOption {
  readonly value: string
  readonly label: string
  readonly icon?: React.ReactNode
  readonly checked?: boolean
  readonly disabled?: boolean
}

/// The open list of a ribbon menu, shared by MenuSelect, SplitMenu and the
/// large split buttons.
function MenuDrop({
  label,
  value = '',
  options,
  onPick,
}: {
  readonly label: string
  readonly value?: string
  readonly options: readonly MenuOption[]
  readonly onPick: (value: string) => void
}): React.JSX.Element {
  const checks = options.some((option) => option.checked !== undefined)
  return (
    <div className="menu-select-drop" role="listbox" aria-label={label}>
      {options.map((option) => (
        <button
          type="button"
          key={option.value}
          role="option"
          aria-selected={value !== '' && option.value === value}
          {...(option.checked !== undefined ? { 'aria-checked': option.checked } : {})}
          disabled={option.disabled}
          className={value !== '' && option.value === value ? 'on' : ''}
          onClick={() => onPick(option.value)}
        >
          {checks && (
            <span className="menu-option-check" aria-hidden="true">
              {option.checked && (
                <svg viewBox="0 0 12 12" width="12" height="12">
                  <path d="M2.75 6.25 5 8.5l4.25-5" />
                </svg>
              )}
            </span>
          )}
          {option.icon && <span className="menu-option-icon">{option.icon}</span>}
          {option.label}
        </button>
      ))}
    </div>
  )
}

/// Office's large split button (Paste, Insert, Delete, AutoSum, Genspark AI):
/// the glyph runs the main command, the ⌄ beside it opens the menu; the caption
/// sits under both and runs the main command too.
function LargeSplit({
  label,
  mainLabel,
  icon,
  tip,
  caretTip,
  menuLabel,
  options,
  onMain,
  onPick,
  active = false,
  disabled = false,
  className = '',
}: {
  readonly label: string
  /// accessible name of the glyph half when the caption alone is ambiguous
  /// (Cells ▸ Insert beside the Insert tab): defaults to the caption
  readonly mainLabel?: string
  readonly icon: React.ReactNode
  readonly tip: string
  readonly caretTip?: string
  readonly menuLabel: string
  readonly options: readonly MenuOption[]
  readonly onMain: () => void
  readonly onPick: (value: string) => void
  readonly active?: boolean
  readonly disabled?: boolean
  readonly className?: string
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const wrapRef = useRef<HTMLDivElement>(null)
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))
  // the glyph and the caption sit inside the menu's own wrapper, where a click
  // does not dismiss the menu: close it here, or it stays open over the result
  const runMain = (): void => {
    setOpen(false)
    onMain()
  }
  return (
    <div
      ref={wrapRef}
      className={`ribbon-tool large split-large menu-select${open ? ' is-open' : ''}${active ? ' active' : ''}${className ? ` ${className}` : ''}`}
      data-tip={tip}
    >
      <span className="tool-icon-row">
        <button
          type="button"
          className="split-large-main"
          aria-label={mainLabel ?? label}
          aria-pressed={active || undefined}
          disabled={disabled}
          onClick={runMain}
        >
          {icon}
        </button>
        <button
          type="button"
          className={`split-large-caret${open ? ' is-active' : ''}`}
          data-tip={caretTip ?? tip}
          aria-label={menuLabel}
          aria-haspopup="listbox"
          aria-expanded={open}
          disabled={disabled}
          onClick={() => setOpen((v) => !v)}
        >
          <CaretIcon />
        </button>
      </span>
      <button
        type="button"
        className="split-large-label"
        tabIndex={-1}
        // the caption repeats the glyph half's command for the pointer; it is
        // not a second control for assistive tech
        aria-hidden="true"
        disabled={disabled}
        onClick={runMain}
      >
        <strong>{label}</strong>
      </button>
      {open && (
        <MenuDrop
          label={menuLabel}
          options={options}
          onPick={(picked) => {
            setOpen(false)
            onPick(picked)
          }}
        />
      )}
    </div>
  )
}

/// Custom ribbon dropdown replacing the native <select>: macOS pops the native
/// menu over the control (covering ribbon content), while this panel is
/// anchored below its trigger — same pattern as the slides ribbon's .rb-drop.
function MenuSelect({
  label,
  'data-tip': tip,
  className,
  cover = false,
  display,
  value = '',
  options,
  onPick,
}: {
  /// aria-label (mirrors the old select's aria-label)
  readonly label: string
  readonly 'data-tip'?: string
  /// trigger classes for the combobox look (e.g. 'select-like compact')
  readonly className?: string
  /// invisible trigger stretched over the host tool (old .cover-select)
  readonly cover?: boolean
  /// content shown in the trigger (combobox variants)
  readonly display?: React.ReactNode
  /// currently applied value, highlighted in the open panel ('' = none)
  readonly value?: string
  readonly options: readonly MenuOption[]
  readonly onPick: (value: string) => void
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const wrapRef = useRef<HTMLDivElement>(null)
  // outside press / window blur / shell chrome press — the shared hook
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))
  return (
    <div ref={wrapRef} className={`menu-select${cover ? ' menu-select-cover' : ''}`}>
      <button
        type="button"
        className={cover ? 'cover-select' : className}
        data-tip={tip}
        aria-label={label}
        aria-haspopup="listbox"
        aria-expanded={open}
        onClick={() => setOpen((v) => !v)}
      >
        {!cover && (
          <>
            <span className="menu-select-value">{display}</span>
            <CaretIcon />
          </>
        )}
      </button>
      {open && (
        <MenuDrop
          label={label}
          value={value}
          options={options}
          onPick={(picked) => {
            setOpen(false)
            onPick(picked)
          }}
        />
      )}
    </div>
  )
}

/// Excel's split toggle: the face applies the command (Underline, Merge &
/// Center, AutoSum), the slim caret beside it opens the related choices. Same
/// pair styling as the split color tools.
function SplitMenu({
  label,
  main,
  mainClass,
  pressed,
  onMain,
  value = '',
  options,
  onPick,
}: {
  readonly label: string
  readonly main: React.ReactNode
  readonly mainClass?: string
  readonly pressed?: boolean
  readonly onMain: () => void
  /// currently applied choice, highlighted in the open panel ('' = none)
  readonly value?: string
  readonly options: readonly MenuOption[]
  readonly onPick: (value: string) => void
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const wrapRef = useRef<HTMLDivElement>(null)
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))
  return (
    <div ref={wrapRef} className={`menu-select color-split split-tool${open ? ' is-open' : ''}`}>
      <button
        type="button"
        className={`color-tool${mainClass ? ` ${mainClass}` : ''}${pressed ? ' is-active' : ''}`}
        data-tip={label}
        aria-label={label}
        aria-pressed={pressed}
        onClick={onMain}
      >
        {main}
      </button>
      <button
        type="button"
        className={`color-tool-caret${open ? ' is-active' : ''}`}
        data-tip={label}
        aria-label={label}
        aria-haspopup="listbox"
        aria-expanded={open}
        onClick={() => setOpen((v) => !v)}
      >
        <CaretIcon />
      </button>
      {open && (
        <MenuDrop
          label={label}
          value={value}
          options={options}
          onPick={(picked) => {
            setOpen(false)
            onPick(picked)
          }}
        />
      )}
    </div>
  )
}

/// Cross-app shared shape gallery (slides parity), minus Lines — the grid
/// renderer draws shapes as filled paths and cannot show stroke-only connectors.
const SHEET_SHAPE_GROUPS = SHAPE_GALLERY_GROUPS.filter(
  (g) => g.groupKey !== 'ribbonShapeGroupLines',
)

/// Shapes dropdown: grouped outline-icon grid (same look/content as docs and
/// slides); the trigger is an invisible cover like MenuSelect's `cover` mode.
function ShapeGallerySelect({
  label,
  onPick,
}: {
  readonly label: string
  readonly onPick: (prst: string) => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [open, setOpen] = useState(false)
  const wrapRef = useRef<HTMLDivElement>(null)
  // outside press / window blur / shell chrome press — the shared hook
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))
  return (
    <div ref={wrapRef} className="menu-select menu-select-cover">
      <button
        type="button"
        className="cover-select"
        aria-label={label}
        aria-haspopup="listbox"
        aria-expanded={open}
        onClick={() => setOpen((v) => !v)}
      />
      {open && (
        <div className="menu-select-drop rb-shape-gallery" role="listbox" aria-label={label}>
          {SHEET_SHAPE_GROUPS.map((group) => (
            <div key={group.groupKey}>
              <div className="rb-drop-title">{t(group.groupKey as StringKey)}</div>
              <div className="rb-shape-grid">
                {group.shapes.map((s) => (
                  <button
                    type="button"
                    key={s.prst}
                    className="rb-shape-cell"
                    data-tip={t(s.labelKey as StringKey)}
                    aria-label={t(s.labelKey as StringKey)}
                    onClick={() => {
                      setOpen(false)
                      onPick(s.prst)
                    }}
                  >
                    <ShapePreview prst={s.prst} size={18} />
                  </button>
                ))}
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  )
}

/// MenuSelect variant whose trigger is a free-text input (Excel's font
/// name/size boxes): Enter or clicking away commits the typed value, Esc
/// reverts, the caret opens the preset list.
function EditableMenuSelect({
  label,
  'data-tip': tip,
  className,
  value,
  options,
  onOpen,
  onPick,
  commit,
}: {
  readonly label: string
  readonly 'data-tip'?: string
  readonly className?: string
  readonly value: string
  readonly options: readonly { value: string; label: string; sep?: boolean }[]
  /// fired on the click that opens the list (lazy option loading)
  readonly onOpen?: () => void
  readonly onPick: (value: string) => void
  /// apply typed text (caller validates; invalid input is dropped silently)
  readonly commit: (text: string) => void
}): React.JSX.Element {
  const [open, setOpen] = useState(false)
  const [draft, setDraftState] = useState<string | null>(null)
  // mirrors draft synchronously: Enter/Esc call blur(), whose handler runs
  // before the setState above lands
  const draftRef = useRef<string | null>(null)
  const setDraft = (next: string | null): void => {
    draftRef.current = next
    setDraftState(next)
  }
  const wrapRef = useRef<HTMLDivElement>(null)
  // outside press / window blur / shell chrome press — the shared hook
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  useEscapeClose(open, () => setOpen(false))
  const commitDraft = (): void => {
    const text = draftRef.current?.trim()
    if (text && text !== value) commit(text)
    setDraft(null)
  }
  return (
    <div ref={wrapRef} className="menu-select">
      <span className={`${className ?? ''} menu-select-edit`} data-tip={tip}>
        <input
          value={draft ?? value}
          aria-label={label}
          onFocus={(event) => event.currentTarget.select()}
          onChange={(event) => setDraft(event.currentTarget.value)}
          onKeyDown={(event) => {
            if (event.key === 'Enter') {
              event.currentTarget.blur() // blur handler commits
            } else if (event.key === 'Escape') {
              setDraft(null)
              event.currentTarget.blur()
            }
          }}
          onBlur={(event) => {
            // focus moved into the dropdown → let the option click win
            if (wrapRef.current?.contains(event.relatedTarget as Node)) return
            commitDraft()
          }}
        />
        <button
          type="button"
          className="menu-select-caret"
          aria-label={label}
          aria-haspopup="listbox"
          aria-expanded={open}
          onClick={() => {
            if (!open) onOpen?.()
            setOpen(!open)
          }}
        >
          <CaretIcon />
        </button>
      </span>
      {open && (
        <div className="menu-select-drop" role="listbox" aria-label={label}>
          {options.map((option) => (
            <button
              type="button"
              key={option.value}
              role="option"
              aria-selected={option.value === value}
              className={`${option.value === value ? 'on' : ''}${option.sep ? ' sep-above' : ''}`}
              onClick={() => {
                setOpen(false)
                setDraft(null)
                onPick(option.value)
              }}
            >
              {option.label}
            </button>
          ))}
        </div>
      )}
    </div>
  )
}

function NumberFormatSelect({
  pattern,
  onCommand,
}: {
  readonly pattern: string
  readonly onCommand: (command: string) => void
}): React.JSX.Element {
  const { t } = useI18n()
  const current = categoryOptionForPattern(pattern)
  const localized = (label: string): string => {
    const labelKey = NUMBER_FORMAT_LABEL[label]
    return labelKey ? t(labelKey) : label
  }
  return (
    <MenuSelect
      className="select-like"
      label={t('appNumberFormatLabel')}
      data-tip={pattern || t('dlgFcNumGeneral')}
      value={current}
      display={localized(current)}
      options={numberFormatCategories().map((category) => ({
        value: category.label,
        label: localized(category.label),
      }))}
      onPick={(value) => {
        const category = numberFormatCategories().find((candidate) => candidate.label === value)
        if (category) onCommand(`format:${category.pattern}`)
      }}
    />
  )
}

/// The Zoom group's percent box, as on Excel's View tab: type a percent and
/// press Enter, or pick one of the presets. It shows the sheet's zoom while
/// the user is not typing in it.
const ZOOM_PRESETS = [400, 200, 150, 125, 100, 75, 50, 25] as const

function ZoomBox({
  percent,
  label,
  onCommit,
}: {
  readonly percent: number
  readonly label: string
  readonly onCommit: (percent: number) => void
}): React.JSX.Element {
  // what the user is typing; null shows the sheet's zoom. Kept in a ref as
  // well: Enter and Escape blur the box, and the blur must see their outcome
  // rather than the render's stale copy
  const [draft, setDraftState] = useState<string | null>(null)
  const draftRef = useRef<string | null>(null)
  const setDraft = (value: string | null): void => {
    draftRef.current = value
    setDraftState(value)
  }
  const commit = (): void => {
    const text = draftRef.current
    setDraft(null)
    if (text === null) return
    const value = Number(text.replace(/[%\s]/g, '').replace(',', '.'))
    if (Number.isFinite(value) && value > 0) onCommit(clampZoomPercent(Math.round(value)))
  }
  return (
    <label className="zoom-box">
      <span>{label}</span>
      <input
        type="text"
        inputMode="numeric"
        list="sheets-zoom-presets"
        aria-label={label}
        value={draft ?? `${percent}%`}
        onFocus={(event) => {
          setDraft(String(percent))
          event.currentTarget.select()
        }}
        onChange={(event) => {
          setDraft(event.target.value)
          // picking a preset from the list commits at once, as Excel's box does;
          // typing the same text key by key waits for Enter
          const inputType = (event.nativeEvent as InputEvent).inputType
          if (
            /^\d+%$/.test(event.target.value) &&
            (inputType === undefined || inputType === 'insertReplacementText')
          ) {
            commit()
          }
        }}
        onKeyDown={(event) => {
          if (event.key === 'Enter') {
            event.preventDefault()
            commit()
            event.currentTarget.blur()
          } else if (event.key === 'Escape') {
            setDraft(null)
            event.currentTarget.blur()
          }
        }}
        onBlur={commit}
      />
      <datalist id="sheets-zoom-presets">
        {ZOOM_PRESETS.map((preset) => (
          <option key={preset} value={`${preset}%`} />
        ))}
      </datalist>
    </label>
  )
}

function RibbonGroup({
  id,
  label,
  icon,
  children,
}: {
  /// the label's i18n key: ribbon-scaling.ts names the group by it
  readonly id?: string
  readonly label: string
  /// glyph of the folded group button; by default the group's first glyph
  readonly icon?: SheetIconName
  readonly children: React.ReactNode
}): React.JSX.Element {
  // No visible group captions — the label stays for assistive tech. When the
  // band runs out of room ribbon-fit folds the group (COLLAPSED_CLASS): the
  // contents hide behind one button named after the group, which drops them
  // down as a popup, as Excel's narrow ribbon does. The popup state is a data
  // attribute, not a class: re-rendering className would wipe the classes
  // ribbon-fit sets on this element.
  const [open, setOpen] = useState(false)
  const groupRef = useRef<HTMLElement>(null)
  const iconRef = useRef<HTMLSpanElement>(null)
  const contentRef = useRef<HTMLDivElement>(null)
  useDismissablePopover(open, () => setOpen(false), { inside: () => [groupRef.current] })
  useEscapeClose(open, () => setOpen(false))
  // A wider window unfolds the group; left open, the popup would come back
  // unasked the next time the group folds.
  useEffect(() => {
    const group = groupRef.current
    if (!open || !group) return
    const observer = new MutationObserver(() => {
      if (!group.classList.contains(COLLAPSED_CLASS)) setOpen(false)
    })
    observer.observe(group, { attributes: true, attributeFilter: ['class'] })
    return () => observer.disconnect()
  }, [open])
  // The folded button wears the group's first glyph, as Excel's group buttons
  // do; copied after each render so it follows the group's contents.
  useLayoutEffect(() => {
    const target = iconRef.current
    const content = contentRef.current
    if (icon || !target || !content) return
    const glyph =
      content.querySelector('.tool-symbol svg') ??
      content.querySelector('.tool-symbol') ??
      content.querySelector('svg')
    const html = glyph?.outerHTML ?? ''
    if (target.innerHTML !== html) target.innerHTML = html
  })
  return (
    <>
      <section
        ref={groupRef}
        className="ribbon-group"
        data-group={id}
        aria-label={label}
        data-group-open={open || undefined}
      >
        <button
          type="button"
          className="ribbon-group-fold"
          aria-haspopup="true"
          aria-expanded={open}
          data-tip={label}
          onClick={() => setOpen((v) => !v)}
        >
          <span className="tool-icon-row">
            {icon ? (
              <ToolSymbol icon={icon} slot="big" />
            ) : (
              <span className="tool-symbol" ref={iconRef} aria-hidden="true" />
            )}
            <CaretIcon />
          </span>
          <span>
            <strong>{label}</strong>
          </span>
        </button>
        <div
          ref={contentRef}
          className="ribbon-group-content"
          onClick={(event) => {
            // a command run from the popup closes it; a trigger that opens a
            // menu of its own (aria-haspopup) keeps it open, and so does a
            // button whose second click means something (data-group-stay)
            if (!open) return
            const button = (event.target as HTMLElement).closest('button')
            if (!button) return
            if (button.hasAttribute('aria-haspopup') || button.hasAttribute('data-group-stay'))
              return
            setOpen(false)
          }}
        >
          {children}
        </div>
      </section>
      {/* the cell between this group and the next (the Docs band's .ribbon-sep) */}
      <div className="ribbon-sep" aria-hidden="true" />
    </>
  )
}

function RibbonButton({
  label,
  detail,
  icon,
  accent = false,
  menu = false,
  compact = false,
  large = false,
  active = false,
  toggle = false,
  disabled = false,
  onClick,
}: {
  readonly label: string
  readonly detail: string
  readonly icon: SheetIconName
  readonly accent?: boolean
  readonly menu?: boolean
  /** Icon-only in narrow windows (e.g. Cut/Copy). */
  readonly compact?: boolean
  /** Icon over label, for the tall Insert-tab buttons. */
  readonly large?: boolean
  /** Pressed-state echo (e.g. highlighting the current chart type). */
  readonly active?: boolean
  /** A switch (a pane or mode it turns on and off): `active` is also announced as pressed. */
  readonly toggle?: boolean
  readonly disabled?: boolean
  readonly onClick: () => void
}): React.JSX.Element {
  return (
    <button
      className={`ribbon-tool as-button ${accent ? 'accent' : ''} ${compact ? 'compact-icon' : ''} ${large ? 'large' : ''} ${active ? 'active' : ''}`}
      onClick={onClick}
      disabled={disabled}
      {...(toggle ? { 'aria-pressed': !!active } : {})}
      data-tip={label}
      data-tip-detail={detail}
    >
      {large ? (
        // The dropdown caret sits beside the icon (top row, inside the
        // hover plate), not after the label
        <span className="tool-icon-row">
          <ToolSymbol icon={icon} slot="big" />
          {menu && <CaretIcon />}
        </span>
      ) : (
        <ToolSymbol icon={icon} />
      )}
      <span>
        <strong>
          {label}
          {!large && menu && <CaretIcon />}
        </strong>
        <small>{detail}</small>
      </span>
    </button>
  )
}

function fillSeriesDefaultType(numberFormat: string | undefined): FillSeriesType {
  return numberFormat && numberFormatLabel(numberFormat) === 'Date' ? 'date' : 'linear'
}

/// The host a query reads from, shown next to its name so the reader can see
/// where a refresh would go before they ask for one.
function queryConnectionHost(source: string): string {
  try {
    return new URL(source).host
  } catch {
    return source
  }
}
