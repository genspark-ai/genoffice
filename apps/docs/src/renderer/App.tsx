// Modified for ForaOffice from GenOffice v0.12.852.
import {
  getDocsHost,
  getDocsHarness,
  getDocsResources,
  getDocsDocumentHost,
  getDocsOutputHost,
  getDocsCheckers,
} from './host/docs-host'
import type { DocsEditorAction, DocsAiOperation } from '../shared/editor-action'
import { submitDocsEditorAction } from './runtime/editor-actions'
import { scriptFontHtml } from './editor/script-fonts'
import { carryDocSeen } from './ai/tools'
import { DOC_CSS_COMMITTED_EVENT, WRAP_WIDTHS_COMMITTED_EVENT } from './editor/cjk-punct-shrink'
import { justifyShrinkPluginKey } from './editor/justify-shrink'
import { tabReflowMeta } from './editor/decoration-extensions'
import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useReducer,
  useRef,
  useState,
  useSyncExternalStore,
} from 'react'
import { createDocsFileMenu, type DocsEditorUi } from './sdk/file-menu'
import { createDocsRibbon } from './sdk/ribbon'
import { QUICK_ACCESS_ICON_SIZE } from './components/ribbon-metrics'
import { useDocsAutoSave } from './auto-save'
import { hasActiveDocumentDraft } from './runtime/draft-landing'
import type { CSSProperties, MouseEvent as ReactMouseEvent, SetStateAction } from 'react'
import { flushSync } from 'react-dom'
import { EditorContent, useEditor } from '@tiptap/react'
import type { Editor, EditorEvents } from '@tiptap/core'
import {
  moveNativeDocumentBoundary,
  type DocumentBoundaryMove,
} from './editor/document-keyboard-boundary'
import type { EditorView } from '@tiptap/pm/view'
import { handleDocsControl, type ControlRequest } from './control'
import { DOMParser as PmDOMParser, Slice as PmSlice } from '@tiptap/pm/model'
import {
  EditorState,
  NodeSelection,
  TextSelection,
  type Command,
  type Transaction,
} from '@tiptap/pm/state'
import {
  Dropdown,
  ImageViewer,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  createZoomWheelClassifier,
  useAiSidebarEnabled,
} from '@genoffice/ui/editor'
import { commentAnchors, commentIdsAt, wordRangeAtCaret } from './editor/comments'
import {
  refreshFieldValues,
  setFieldInstr,
  toggleAllFieldCodes,
  type FieldRange,
} from './editor/field-codes'
import { linkTarget } from './editor/link-actions'
import { FieldDialog } from './components/FieldDialog'
import { DocumentCanvas } from './components/DocumentCanvas'
import { locatePageLead } from './editor/page-lead-anchor'
import { sourceCompositionKey } from './editor/source-composition'
import { AuthoredDocument, AuthoredEditor } from './editor/authored-document'
import {
  activePrintCapture,
  cancelGroupedPrint,
  outputResourcesSignal,
  PRINT_CANVAS_PARKED,
  PRINT_CANVAS_RESUMED,
} from './print-capture'
import { createModelMeasureWindow } from './editor/model-measure-window'
import { withoutScreenTypography, type HtmlFlowFactory } from './editor/model-html-typography'
import { createModelMeasurePreparation } from './editor/model-measure-presentation'
import { modelLayoutEnvironment } from './model-layout-environment'
import type { QueuedDocxOpen } from './queued-docx-open'
import {
  reserveModelLayoutPort,
  usesIsolatedModelLayout,
  type ModelLayoutReservation,
} from './model-layout-port'
import {
  modelPageStories,
  restoreModelStoryDisplay,
  storyFloatImages,
} from './editor/model-viewport-stories'
import {
  captureModelOutputBody,
  type CapturedOutputBody,
  startModelViewport,
  type ModelViewportOptions,
  mapViewportAnchor,
  rebindViewportAnchor,
  type NativeBodyTarget,
  type ViewportAnchor,
} from './editor/model-viewport-session'
import type { ModelPageSettings } from './pagination-model-layout'
import { markdownPasteHtml } from './editor/markdown-paste'
import { pasteTextSlice, singleCellPasteText } from './editor/paste-text'
import {
  imageFilesFromDataTransfer,
  insertImageFilesAtCoords,
  isImageFileDrag,
} from './editor/image-drop'
import {
  caretFontSlots,
  fillMissingRunFonts,
  isForeignPasteHtml,
  pushDownWebInlineStyles,
} from './editor/paste-web-html'
import {
  beginForeignPaste,
  caretParaFormat,
  caretStyleMark,
  consumeForeignPaste,
  defaultPasteMode,
  lastForeignPasteMode,
  mergeFormattingFragment,
  stashPastePayload,
  takeTextReroute,
} from './editor/paste-options'
import { PasteOptionsChip } from './components/PasteOptionsChip'
import {
  BLANK_BULLET_NUM_ID,
  BLANK_ORDERED_NUM_ID,
  DEFAULT_SECTION,
  applyPageNumType,
  customLevelFromNumberingLevel,
  applySectionSettings,
  applySectionStartType,
  applyTitlePg,
  verifyProtectionPassword,
  type Block,
  type CommentInfo,
  type CustomNumberingLevel,
  type NumberingDef,
  type DocProtection,
  type WriteProtection,
  mergeFieldName,
  nextNoteId,
  placeholderText,
  type HeaderFooter,
  type HfPictureEdit,
  type HfImage,
  type NoteInfo,
  type TextboxDisplay,
  type ParsedDocFull,
  type SectionInfo,
  type SectionSettings,
  type SourceInfo,
  pendingHeadingLevel,
  pictureWatermarkPreviewImage,
  textWatermarkPreviewImage,
  previewFontSettings,
  type StyleInfo,
  type StyleUpsert,
  type DefaultFonts,
  type ThemeColors,
  type ThemeFonts,
  type PictureWatermarkSpec,
  type Watermark,
  type WatermarkSpec,
  readSections,
  type CommentImage,
} from '@genoffice/docx-engine'
import type { AiDocContent, MenuCommand, MergeDataSource, OpenDocxResult } from '../shared/ipc'
import {
  buildMailMergeFiles,
  type MailMergeRequest,
  type MailMergeResponse,
} from './mail-merge/output'
import { ZoteroDocumentController } from './zotero/controller'
import { aiRevisionAuthor } from './ai/revision-author'
import type { DocsAgentUi } from './agent-ui'
import type { AiCommentsAccess, AiDocExtras, AiHeaderFooterAccess } from './ai/tools'
import type { AiStyleInfo } from './ai/style-ops'
import { applyResolvedPageSetup, describeSection, type AiPageSetupAccess } from './ai/page-setup'
import { patchPendingSectPr, sectionIndexAtBlock } from './ai/pending-sections'
import { protectedNoteMarkBlock, type AiNotesAccess } from './ai/note-ops'
import { createHeaderFooterAccess } from './ai/header-footer-access'
import {
  insertHfField,
  insertHfInstrField,
  insertHfPicture,
  mountHfEditor,
  type HfEditorHandle,
} from './editor/hf-editor'
import type { HfAction, HfEditingInfo } from './components/ribbon-hf-tab'
import {
  hfCommitTarget,
  hfLinked,
  ownHf,
  resolveHf,
  withHfLink,
  withHfEdit,
  withHfPictureEdit,
  type HfSectionState,
} from './hf-sections'
import { installHfFloatEdit, tagHfFloatEl } from './editor/hf-float-edit'
import { hfFooterLine, hfLayoutResolved, hfPhantomSpec, hfWithPhantom } from './hf-phantom'
import { hfVariantHeightsPx, sectionHfHeights } from './hf-heights'
import { makeGapNotesEl, measureNoteHeightDom, noteRowMetrics } from './editor/note-dom'
import { AiAskPopover } from './components/AiAskPopover'
import { EDIT_QUEUE_MAX, selectionForAnchor, type DocsEditQueueItem } from './ai/edit-queue'
import { addQueueAnchor, clearQueueAnchors, removeQueueAnchors } from './editor/ai-queue-anchors'
import {
  asianCharCount,
  countWords,
  documentTextForWordCount,
  documentWordCount,
  nonAsianWordCount,
  selectedWordCount,
} from './word-count'
import { CommentsPanel } from './components/CommentsPanel'
import { EquationModal } from './components/EquationModal'
import type { MathEditTarget } from './editor/equation'
import { HeaderFooterArea } from './components/HeaderFooterArea'
import { PageFootnotes, PageEndnotes } from './components/PageNoteAreas'
import type { NoteKind } from './note-format'
import {
  PaginationPreview,
  settleHtmlPaperFields,
  type OutputPaperSettings,
} from './components/PaginationPreview'
import { imageParaPaginationMeta, paraPaginationMeta, tableWidowOff } from './editor/para-flags'
import {
  buildBlockPlan,
  comparePlanToBlocks,
  planByElement,
  planDiffHistogram,
  planPropsOf,
  type BlockPlan,
  type PlanOf,
  type PlanDiff,
} from './pagination-plan'
import { PrintDialog } from './components/PrintDialog'
import {
  hfVariantOf,
  hfVariantReservedPx,
  assignSections,
  bumpLineSampleFontEpoch,
  carryStreamedSamples,
  endnotesAnchorY,
  createLineRectsCache,
  anchorElement,
  liveSectionsForDocument,
  documentSectionPositions,
  sourceSectionIndex,
  measureBlocks,
  alignJoinedParagraphs,
  docGridPitchPt,
  type LineAnchor,
  hfPartWidthPx,
  buildPageCuts,
  headingPagesOf,
  pageCutSignature,
  applyGapLedger,
  pagePaperEdges,
  pageReaderShadow,
  type FlowCarry,
  LEAD_ROW_TOL_PX,
  outerTableRows,
  type PageCut,
  pageNumbers,
  sliceWithLineSplit,
  type SliceOutputs,
  tableRowFlags,
  type BlockBox,
  type BlockMeta,
  type PageNoteItem,
  pageAt,
  pageOfY,
  singleCutCell,
  columnLayoutSpecs,
  widthPassGate,
  newWidthPassState,
  resetWidthPassHistory,
  vAlignShiftSpecs,
  verticalTextSpecs,
  blockInlineExtraPx,
  sectionVertical,
  sectionPageStartSpecs,
  wrapWidthSig,
  sectionTopMarginSpecs,
  sectionWidthSpecs,
  mirrorMarginSpecs,
  paperWidthPx,
  pageLeftPx,
  sectionGridPitchPt,
  sectionGridPitchSpecs,
  docCharSpacePt,
  sectionCharSpaceSpecs,
  singleByteCharSpacePt,
  type ColumnBlockPlacement,
  sectionBidi,
  sectionColGeom,
  sectionColumns,
  sectionGeoms,
  sectionPageBox,
  canvasContentTopPx,
  effectiveTopPx,
  effectiveBottomPx,
  singleVariantGeomOf,
  formatPageNumber,
  sectionPageCounts,
  visiblePageCount,
  sliceStartsVisiblePage,
  type SectionGeom,
  type SectionHfHeights,
  isResumePage,
  type PageSlice,
  type PassResume,
} from './pagination'
import {
  alignSplitRowContent,
  splitRowBand,
  splitRowDecorations,
  type SplitRowBand,
} from './editor/split-row-bands'
import {
  GAP_BAND,
  alignGapHfStrips,
  alignTableGapFills,
  clearFloatShifts,
  floatFlowChangedMeta,
  insideFloatTable,
  setFloatVShifts,
  floatCarriesOf,
  floatShiftsOf,
  setOversizeClips,
  setPageGaps,
  stampGapFlowTops,
  canvasZoomOf,
  type RowFillTarget,
  setRowFills,
  syncAnchorBands,
  syncCutOverlays,
  syncFloatShifts,
  syncPageBorders,
  syncPageSheets,
  clampCellBoxTops,
  clampCellImageTops,
  pinCellBoxesToPage,
  pinPageRelXPictures,
  pinParagraphRelVPictures,
  pageBorderStyleOf,
  type PageGapSpec,
  type GapMetrics,
  LayoutBatch,
  pageFramesFromGaps,
  gapLedgerOf,
  PAGE_TURN_SEL,
  type PageFrame,
} from './editor/pagination-gaps'
import { changesTableGrid, type TableGridEdit } from './editor/table-sizing'
import { COMMIT_GEOMETRY, type GeometryPaperAnchor } from './editor/geometry-edit'
import { displayedCanvasScale } from './canvas-scale'
import { syncWrapObstacles } from './editor/wrap-obstacles'
import { newObstacleShadow, obstaclePlanDiffs } from './editor/obstacle-plan'
import { MultipageGrid, snapshotCanvas, type CanvasSnapshot } from './components/MultipageGrid'
import { layoutMultipage, multipageColumns, multipageZoomForColumns } from './multipage'
import { setColumnLayout } from './editor/column-layout'
import { pageMargins } from './page-margins'
import { syncLineNumbers } from './editor/line-numbers'
import { formattingMarksPluginKey, sectionBreakMap } from './editor/formatting-marks'
import {
  COMMENT_AREA_W,
  clearMarginAnnotations,
  syncMarginAnnotations,
  type MarginHandlers,
} from './editor/margin-annotations'
import { sourceCommentEndpoints } from './editor/comment-endpoints'
import {
  bumpHfProbeFontEpoch,
  hfHasPageField,
  hfHasVisibleContent,
  hfPageNumberOnly,
  hfWithoutPageMarks,
  hfStripGeom,
  hfBodyObstacles,
  makeGapHfEl,
  hfImageHangsOnPara,
  makeHfFloatImgEl,
  type HfFloatBox,
} from './editor/hf-dom'
import {
  estimateFootnoteHeight,
  resolveNoteStyle,
  noteRunStyle,
  footnoteLineHeightPx,
  FOOTNOTE_SEPARATOR_H,
  takeSettledMetricFaces,
  textHasCjk,
} from './line-metrics'
import { saveUntilPersisted } from './save-until-persisted'
import { SPELLCHECK_KEY, spellcheckEnabled } from './spellcheck-pref'
import { cachedByDoc } from './doc-cache'
import { useShallowStable, useStableCallbacks } from './use-stable'
import { FindPanel } from './components/FindPanel'
import { ZoomDialog } from './components/ZoomDialog'
import { TrackChangesOptionsDialog } from './components/TrackChangesOptionsDialog'
import {
  loadTrackChangesOptions,
  movesByAuthor,
  saveTrackChangesOptions,
  trackChangesOptionsCss,
  trackChangesOptionsState,
  type TrackChangesOptions,
} from './editor/track-changes-options'
import { physicalPagePositions, type PageLayout } from './editor/goto'
import { documentFlowExtent } from './pagination-flow'
import { Ribbon, type ConvertFormat } from './components/Ribbon'
import {
  AdjustListIndentsDialog,
  DefineBulletDialog,
  DefineMultilevelDialog,
  DefineNumberFormatDialog,
  SetNumberingValueDialog,
  type ListDialogKind,
} from './components/ListDialogs'
import {
  documentListPresets,
  numberPresetLevels,
  recentListPresets,
  rememberListPreset,
} from './list-presets'
import { computeFormatState } from './components/ribbon-format-state'
import {
  IconOutlineView,
  IconPrintLayout,
  IconReadMode,
  IconRedo,
  IconSave,
  IconUndo,
  IconWebLayout,
} from './components/icons'
import { PdfOutputPreview } from './components/PdfOutputPreview'
import type { DocsOutputIntent, DocsOutputProgress } from '../shared/document-output'
import { ToastHost } from './components/toast'
import {
  imageSizeOf,
  AI_REWRITE_ACK_KEY,
  LinkInsertModal,
  TableInsertModal,
  applyParagraphStyle,
  clearParagraphFormatting,
  insertImageFromDataUrl,
  insertImageViaDialog,
  insertPageBreakAt,
  setParaAttrs,
  type RevisionDisplayMode,
  type ViewMode,
} from './components/ribbon-tabs'
import { ComparePanel } from './components/ComparePanel'
import {
  EditorContextMenu,
  FontDialog,
  ParagraphDialog,
  type ContextMenuState,
} from './components/ContextMenu'
import { RedactDialog } from './editor/RedactDialog'
import {
  CellMarginsDialog,
  DeleteCellsDialog,
  InsertCellsDialog,
  SplitCellsDialog,
  type TableDialogKind,
} from './components/TableDialogs'
import { TablePropertiesDialog } from './components/TablePropertiesDialog'
import { showToast } from './components/toast-bus'
import { setTableAutoFit, toggleRepeatHeaderRows } from './editor/table-properties'
import { distributeSelectedColumns } from './editor/table-sizing'
import {
  deleteTableColumn,
  distributeRowsEvenly,
  editableOrToast,
  ensureCaretInTable,
  insertRowsOrColumns,
  selectTablePart,
  splitTableAtSelection,
} from './editor/table-ops'
import { deleteTable, mergeCells } from '@tiptap/pm/tables'
import { deleteRowWithSource as deleteRow } from './ai/table-ops'
import { PromptModal } from './components/PromptModal'
import { ShortcutsDialog } from './components/ShortcutsDialog'
import { WordCountDialog, type DocStats } from './components/WordCountDialog'
import { AutoCorrectDialog } from './components/AutoCorrectDialog'
import { PreferencesDialog } from './components/PreferencesDialog'
import { applyCase, nextCaseMode, selectionText } from './editor/case-transform'
import { stepHangingIndent, stepParagraphIndent } from './editor/indent'
import { PasswordDialog } from './components/PasswordDialog'
import { ProtectDialog, type ProtectDialogResult } from './components/ProtectDialog'
import { t, useI18n, type LocalizedStatus } from './i18n/locale'
import {
  getActiveSubEditor,
  setActiveSubEditor,
  subscribeSubEditorState,
} from './editor/active-editor'
import { installSelectionBar } from './editor/selection-bar'
import type { CompareEntry } from './editor/compare'
import { collectHeadings } from './editor/headings'
import {
  applyTocPageDisplays,
  backfillTocAnchors,
  measuredHeadingPages,
  tocBookmarkPages,
} from './editor/toc-refresh'
import { setSelectionAlign } from './editor/direction'

import {
  editorExtensions,
  findFloatImageAt,
  floatingPictureAnchorLine,
  runPictureAtEvent,
  resolvedCommentsPluginKey,
  revisionDisplayState,
} from './editor/extensions'
import { resolveDarkPage, writeDarkPagePref } from './dark-page-pref'
import { useDocThemeIsDark, useUiThemeIsDark } from './ui-theme'
import { type InkAnnotation, type InkTool } from './editor/ink'
import { loadInkPresets, saveInkPresets, type InkPreset } from './editor/ink-presets'
import { InkOverlay } from './components/InkOverlay'
import {
  TRACK_IGNORE,
  collectRevisions,
  selectRevision,
  type RevisionRange,
  type TrackChangesStorage,
} from './editor/revisions'
import {
  DEFAULT_REVISION_FILTER,
  authorInkIndex,
  buildReviewEntries,
  filterRevisions,
  revisionAuthorCss,
  revisionAuthors,
  revisionsInSelection,
  type ReviewEntry,
  type RevisionFilter,
  type RevisionScope,
} from './editor/revision-filters'
import { ReviewingPane } from './components/ReviewingPane'
import {
  collectHfRevisions,
  collectNoteRevisions,
  collectTextboxRevisions,
  liveStoryRevision,
  ownHfSlots,
  resolveHfValue,
  resolveNotes,
  resolveTextboxes,
  type StoryRevision,
} from './editor/story-revisions'
import {
  BALLOON_MODE_KEY,
  balloonKindOf,
  balloonRevKinds,
  loadBalloonMode,
  markupPrintsIn,
  noteRunsInView,
  revisionHiddenIn,
  type BalloonMode,
} from './editor/revision-view'
import { setInlineComments } from './editor/balloon-markers'
import { NavPane } from './components/NavPane'
import { loadLeftPane, saveLeftPane, type LeftPane } from './components/pane-width'
import {
  commentsView,
  iconClickTarget,
  loadCommentsMode,
  saveCommentsMode,
  type CommentsMode,
} from './components/comments-mode'
import { StylesPane } from './components/StylesPane'
import { Ruler } from './components/Ruler'
import { docBodyFont, docHasCjk, docLineFactor, docStyleCss, docThemeCss } from './doc-style-css'
import { isDocDirty, runGuardedCandidate, runGuardedDocumentAction } from './doc-dirty'
import {
  EMPTY_HF_VARIANTS,
  restingHfAreaVariant,
  type DocState,
  type HfVariantKey,
  type HfVariantsState,
  type HfView,
  EMPTY_PENDING_NUMBERING,
  pendingNumberingDirty,
  type PendingNumbering,
} from './doc-state'
import {
  applyAiDocContent as applyAiDocContentImpl,
  canOutputDocument,
  buildDocBytes,
  exportPdf as exportPdfImpl,
  exportHtml as exportHtmlImpl,
  exportMarkdown as exportMarkdownImpl,
  exportImages as exportImagesImpl,
  hasQueuedOpeningInput,
  loadFile as loadFileImpl,
  newFile as newFileImpl,
  openPagePreview,
  openingRecoveryStatus,
  printDoc as printDocImpl,
  queueOpeningRecovery,
  save as saveImpl,
  saveExplicit,
  suggestedSaveAsName,
  writeRecoveryCopy as writeRecoveryCopyImpl,
  currentDocGeneration,
  type FileActionContext,
  type PendingPdfExport,
  type RenderPrintPages,
  type PreviewExportState,
} from './file-actions'
import { BlockIndex } from './pagination-index'
import { isPhasedContentPending, waitForFullContent } from './phased-content'
import { STREAMING_TAIL_INPUT_EVENT } from './editor/streaming-tail-guard'
import { sameSectionInfos } from './pagination-sections'
import {
  blocksKeepSlicing,
  firstChangedTopLevelIndex,
  singleInlineEditIndex,
  type FastPassBlock,
} from './editor/pagination-fast-path'
import { FollowUpChain } from './pagination-loop'
import { tabLayoutDiag } from './editor/decoration-extensions'
import { layoutHealth } from './editor/layout-health'

/** min gap between whole-document pagination passes while a phased open streams its tail */
const STREAMING_PASS_GAP_MS = 1500
/** passes wait at least this many times their own duration while streaming */
const STREAMING_PASS_DUTY = 4
const STREAMING_PASS_GAP_MAX_MS = 15_000
/** after an edit, the pass waits this many times its own last duration (300 ms floor) */
const EDIT_PASS_DUTY = 3
const EDIT_PASS_DEBOUNCE_MAX_MS = 2000
/** a pass re-running for its own late-applied widths / suppression: nobody is
 *  typing, so it only waits for the previous pass's DOM writes to commit */
const FOLLOW_UP_PASS_DELAY_MS = 100
const WORD_COUNT_THROTTLE_MS = 400
/** consecutive follow-up passes a pass may schedule for itself */
import { runHeadlessDocumentExport } from './headless-export'
import { installMcpBridge } from './mcp-bridge'
import { createDocsRuntime, type RuntimeDocument } from './runtime/docs-runtime'
import { createDocsCommandRouter } from './runtime/command-router'
import {
  invalidateImagePageLayout,
  publishImagePageLayout,
  renderedImageBounds,
} from './runtime/image-page-layout'
import { createDocsInspection } from './sdk/inspection'
import { createDocsAnnotations } from './sdk/annotations'
import type { DocsDocumentCommands } from '../shared/document-host'
import { findNumId } from './ai/protocol'
import {
  clampDocsZoom,
  DOCS_ZOOM_MAX,
  DOCS_ZOOM_MIN,
  nextDocsZoom,
  stepDocsZoom,
  type ZoomFitMode,
} from './wheel-zoom'
import {
  allocateListNumId as allocateListNumIdImpl,
  addPictureBullet,
  assignMissingListIds,
  changeListLevel as changeListLevelImpl,
  continueNumbering as continueNumberingImpl,
  currentListTarget as currentListTargetImpl,
  currentListValue,
  editListLevel as editListLevelImpl,
  hasPreviousList,
  setNumberingValue as setNumberingValueImpl,
  createCustomListDef as createCustomListDefImpl,
  restartNumbering as restartNumberingImpl,
  type NumberingContext,
} from './numbering-actions'
import {
  addInk as addInkImpl,
  addCommentAt as addCommentAtImpl,
  cancelNewComment as cancelNewCommentImpl,
  clearInks as clearInksImpl,
  commentThreadAtCaret as commentThreadAtCaretImpl,
  compareWithFile as compareWithFileImpl,
  deleteAllComments as deleteAllCommentsImpl,
  deleteComment as deleteCommentImpl,
  deleteCommentAtCaret as deleteCommentAtCaretImpl,
  deleteNote as deleteNoteImpl,
  editComment as editCommentImpl,
  gotoComment as gotoCommentImpl,
  handleRevision as handleRevisionImpl,
  handleRevisionRange as handleRevisionRangeImpl,
  removeInks as removeInksImpl,
  replyToComment as replyToCommentImpl,
  resolveComment as resolveCommentImpl,
  startNewComment as startNewCommentImpl,
  submitNewComment as submitNewCommentImpl,
  submitNote as submitNoteImpl,
  type NotePrompt,
  type ReviewContext,
} from './review-actions'
import { authorName, onAuthorNameChanged } from './author-name'

const IS_MAC = navigator.platform.toLowerCase().includes('mac')

const twipsToPx = (twips: number) => (twips / 1440) * 96

/** tiny stable string hash for decoration keys */
function hashStr(str: string): number {
  let h = 0
  for (let i = 0; i < str.length; i++) h = (h * 31 + str.charCodeAt(i)) | 0
  return h
}

const EMPTY_BLOCKS: Block[] = []

// Caret moves and unrelated state updates share this revision list.
const revisionsOfDoc = cachedByDoc((d) => collectRevisions(d))

/** Clean pasted Word/web HTML: mso conditional comments, <o:p>, and unwrapping <li><p>x</p></li>;
 *  foreign fragments also get block-level font/size/color pushed down onto
 *  spans so whole-paragraph web copies keep their formatting (r181) */
function cleanPastedHtml(html: string): string {
  const cleaned = unwrapSingleCellTable(
    html
      .replace(/<!--\[if[\s\S]*?<!\[endif\]-->/g, '')
      .replace(/<o:p>[\s\S]*?<\/o:p>/g, '')
      .replace(/<li([^>]*)>\s*<p[^>]*>([\s\S]*?)<\/p>\s*<\/li>/g, '<li$1>$2</li>'),
  )
  return isForeignPasteHtml(html) ? pushDownWebInlineStyles(cleaned) : cleaned
}

/** Plain text for a text-mode paste whose clipboard carries no text/plain
 *  flavor (some apps write HTML only) — the fragment's text content with
 *  block boundaries as line breaks. */
function htmlFallbackText(html: string): string {
  if (!html) return ''
  try {
    const body = new window.DOMParser().parseFromString(html, 'text/html').body
    for (const block of body.querySelectorAll('p,div,li,tr,h1,h2,h3,h4,h5,h6,br')) {
      block.after(body.ownerDocument.createTextNode('\n'))
    }
    return (body.textContent ?? '').replace(/\n{2,}/g, '\n').trim()
  } catch {
    return ''
  }
}

// The per-paste foreign-HTML handshake (mode selection, chip payload) lives
// in editor/paste-options.ts: the paste DOM handler and the ribbon Paste
// button arm it (the clipboard is parsed BEFORE handlePaste runs, so the
// mode must be decided when the paste event arrives), transformPasted and
// the handlePaste lanes consume it. Our own clipboard HTML keeps its exact
// run marks, plain-text pastes go through pasteTextSlice, and drops never
// arm anything.

/**
 * Word parity: pasting a copy of a SINGLE spreadsheet cell inserts its
 * content as text, not a 1x1 table (a lone cell copied from Sheets/Excel
 * pasted into Docs as a table and flipped the ribbon into table tools). Only a payload whose entire content is one table with one
 * cell unwraps; anything else — multi-cell tables, tables mixed with prose —
 * stays intact.
 */
function unwrapSingleCellTable(html: string): string {
  if (!/<table/i.test(html)) return html
  try {
    const doc = new window.DOMParser().parseFromString(html, 'text/html')
    const body = doc.body
    const tables = body.querySelectorAll('table')
    if (tables.length !== 1) return html
    const table = tables[0]!
    // The table must be the only real content of the paste. Text equality
    // covers prose ANYWHERE outside the table — including inside wrappers
    // that also contain it — and Element.textContent excludes HTML comments,
    // so Excel's StartFragment markers don't block the unwrap.
    if ((body.textContent ?? '').trim() !== (table.textContent ?? '').trim()) return html
    // text-less content outside the table (images, separators) also keeps it
    if (
      [...body.querySelectorAll('img,svg,video,hr')].some((element) => !table.contains(element))
    ) {
      return html
    }
    const cells = table.querySelectorAll('td,th')
    if (cells.length !== 1) return html
    if (cells[0]!.querySelector('table')) return html
    return cells[0]!.innerHTML
  } catch {
    return html
  }
}

/** All runs a footnote/endnote reference may live in: paragraph runs, plus table
 *  cell paragraphs (incl. nested tables) — refs inside cells still print their
 *  note at the page bottom like Word */
function blockNoteScanRuns(b: Block): NonNullable<Block['runs']> {
  const out: NonNullable<Block['runs']> = []
  if (b.runs) out.push(...b.runs)
  const walkTable = (table: NonNullable<Block['table']> | undefined): void => {
    for (const row of table?.rows ?? []) {
      for (const cell of row) {
        for (const p of cell.richParas ?? []) out.push(...p.runs)
        for (const nested of cell.nestedTables ?? []) walkTable(nested)
      }
    }
  }
  if (b.table) walkTable(b.table)
  return out
}

/** Table menu items that are plain editor commands (the dialogs and Distribute Rows are handled inline) */
const TABLE_MENU_COMMANDS: Partial<Record<MenuCommand, (widthPx: number) => Command>> = {
  'table-insert-rows-above': (w) => insertRowsOrColumns(1, 'above', w),
  'table-insert-rows-below': (w) => insertRowsOrColumns(1, 'below', w),
  'table-insert-cols-left': (w) => insertRowsOrColumns(1, 'left', w),
  'table-insert-cols-right': (w) => insertRowsOrColumns(1, 'right', w),
  'table-delete-table': () => deleteTable,
  'table-delete-columns': () => deleteTableColumn,
  'table-delete-rows': () => deleteRow,
  'table-select-table': () => selectTablePart('table'),
  'table-select-column': () => selectTablePart('column'),
  'table-select-row': () => selectTablePart('row'),
  'table-select-cell': () => selectTablePart('cell'),
  'table-merge-cells': () => mergeCells,
  'table-split-table': () => splitTableAtSelection(),
  'table-autofit-contents': (w) => setTableAutoFit('contents', w),
  'table-autofit-window': (w) => setTableAutoFit('window', w),
  'table-autofit-fixed': (w) => setTableAutoFit('fixed', w),
  'table-distribute-columns': (w) => distributeSelectedColumns(w),
  'table-repeat-header': () => toggleRepeatHeaderRows(),
}

/** heading level after a define_style patch: null outlineLevel drops heading status, a number sets it, absent keeps the current */
/** An encrypted file is not a document yet: the replace guard waits until the
 *  password prompt has decrypted one (submitDocPwd), so a cancelled or wrong
 *  password never saves or discards the document that is still open. */
function replacesDocument(result: NonNullable<OpenDocxResult>): boolean {
  return !('needsPassword' in result)
}

const warnedPlanClasses = new Set<string>()

/** I9 shadow: plan vs scrape for the measured blocks; disagreements are reported, never applied */
function shadowPlanDiff(
  planOf: PlanOf,
  blocks: BlockBox[],
  metaOf: (docxIndex: number) => BlockMeta | undefined,
): PlanDiff[] {
  const diffs = comparePlanToBlocks(blocks, planOf, metaOf)
  if (import.meta.env.DEV) {
    for (const d of diffs) {
      if (warnedPlanClasses.has(d.cls)) continue
      warnedPlanClasses.add(d.cls)
      console.warn(`[pagination] plan/scrape disagree on ${d.cls}`, d)
    }
  }
  return diffs
}

export interface DocsAppRuntime {
  ui: DocsEditorUi
  documents: DocsDocumentCommands
  runtime: ReturnType<typeof createDocsRuntime>
  commands: ReturnType<typeof createDocsCommandRouter>
  inspection: ReturnType<typeof createDocsInspection>
  annotations: ReturnType<typeof createDocsAnnotations>
}

export function App({
  onRuntime,
  agentUi,
  embedded = false,
  queuedOpen,
}: {
  onRuntime?: (value: DocsAppRuntime | null) => void
  agentUi?: DocsAgentUi
  embedded?: boolean
  queuedOpen?: Promise<QueuedDocxOpen | null>
} = {}) {
  const AgentPanel = agentUi?.Panel
  const nativeAgentEnabled = !!agentUi
  const externalActionRef = useRef<
    | ((
        kind: DocsEditorAction['kind'],
        instruction: string,
        operation?: DocsAiOperation,
      ) => Promise<void>)
    | null
  >(null)
  // subscribe to language switches for re-render; strings all go through module-level t, so memoized callbacks never capture stale closures
  const { lang, t: translateStatus } = useI18n()
  const [doc, setDoc] = useState<DocState | null>(null)
  /** a phased open is still streaming the document tail: editor stays read-only */
  const [docLoading, setDocLoading] = useState(false)
  /** true until the pending-open / new-blank boot checks settle; the start screen stays hidden meanwhile */
  const bootPendingRef = useRef<Promise<[QueuedDocxOpen, boolean, AiDocContent | null]> | null>(
    null,
  )
  const bootHandledRef = useRef(false)
  const [bootComplete, setBootComplete] = useState(false)
  /** password prompt for an ECMA-376 encrypted docx; submit retries via openDocxDecrypt */
  const [docPwdPrompt, setDocPwdPrompt] = useState<{
    path: string
    name: string
    value: string
    /** i18n key of the inline failure line ('' = none) */
    errorKey: '' | 'appDocPwdWrong' | 'appDocPwdUnsupported'
    busy: boolean
  } | null>(null)
  /** Review > Protect: the combined Word-style Protect Document dialog */
  const [showProtectDialog, setShowProtectDialog] = useState(false)
  /** prompt for a document with a password to modify (w:writeProtection): enter it or open read-only */
  const [modifyPwdPrompt, setModifyPwdPrompt] = useState<{
    value: string
    errorKey: '' | 'appDocPwdWrong'
  } | null>(null)
  const [_recent, setRecent] = useState<string[]>([])
  const [showAi, setShowAi] = useState(
    () => nativeAgentEnabled && aiPanelInitiallyOpen('aidocs.showAi'),
  )
  // Settings › "show the AI sidebar" off hides the panel and its rail the way Word
  // treats the Copilot pane: an explicit Ask-AI action (ribbon, context menu,
  // shortcut, preset) still opens the panel for this document, and closing it
  // returns to hidden. The dock stays mounted either way, so panel state and
  // in-flight runs survive; the hook closes it when the switch itself goes off.
  const aiSidebarEnabled = useAiSidebarEnabled(setShowAi)
  const [spellcheck, setSpellcheck] = useState(spellcheckEnabled)
  const [largeDocSpellOff, setLargeDocSpellOff] = useState(false)
  const spellcheckActive = spellcheck && !largeDocSpellOff
  const spellcheckActiveRef = useRef(spellcheckActive)
  spellcheckActiveRef.current = spellcheckActive
  /** Increments on every open/new document: AiPanel remounts by key to reset the conversation and history (save path changes don't bump it, so the session continues) */
  const [aiPanelKey, setAiPanelKey] = useState(0)
  const [ribbonTabRequest, setRibbonTabRequest] = useState<{ tab: string; nonce: number } | null>(
    null,
  )
  // Keep translated notices live. Raw host messages still display verbatim.
  const [statusValue, setStatus] = useReducer(
    (_previous: string | LocalizedStatus, message: string | LocalizedStatus) => message,
    '',
  )
  const status = typeof statusValue === 'function' ? statusValue(translateStatus) : statusValue
  const [zoom, setZoom] = useState(100)
  const scrollContainerRef = useRef<HTMLElement>(null)
  /** bumps after every pagination pass: the canvas' page gaps are in place */
  const [layoutRev, setLayoutRev] = useState(0)
  /** Multiple Pages grid: page index under the live editor, null while single-column */
  const multipageActiveRef = useRef<number | null>(null)
  const mpFramesRef = useRef<PageFrame[]>([])
  // Word-style dark page (editor/dark-page.ts): the shell's document-page-theme
  // setting (genoffice#1811) decides which theme the page follows; a light
  // page theme never shows a dark page, in the dark one it is on by default
  // until the user switches it off, and that choice sticks (dark-page-pref.ts)
  const themeDark = useUiThemeIsDark()
  const docThemeDark = useDocThemeIsDark()
  const [darkPage, setDarkPage] = useState(() => resolveDarkPage(docThemeDark))
  useEffect(() => {
    setDarkPage(resolveDarkPage(docThemeDark))
  }, [docThemeDark])
  // for toggle-by-one in the menu path, whose closure is not re-created per render
  const darkPageRef = useRef(darkPage)
  darkPageRef.current = darkPage
  /** View ▸ Dark Mode (menu and ribbon): remember the choice, then apply it */
  const updateDarkPage = useCallback(
    (next: boolean) => {
      if (docThemeDark) writeDarkPagePref(next)
      setDarkPage(next)
    },
    [docThemeDark],
  )
  const [section, setSection] = useState<SectionSettings | null>(null)
  /** All sections (readSections): pagination/preview use per-section geometry; layout edits apply to the cursor's section */
  const [sections, setSections] = useState<SectionInfo[]>([])
  const [sectionDirty, setSectionDirty] = useState(false)
  /** Index of the cursor's section (maintained by selectionUpdate) */
  const [activeSection, setActiveSection] = useState(0)
  // displayed number of the caret's page: a mirrored document's ruler follows its parity
  const [caretPageNo, setCaretPageNo] = useState(1)
  const locateCaretPageRef = useRef<() => void>(() => {})
  /** Indexes of edited non-final sections (their section-break paragraphs' sectPr is rewritten on save) */
  const [sectionsDirty, setSectionsDirty] = useState<number[]>([])
  /** Start type pending write to the trailing sectPr after inserting a continuous section break */
  const [trailingStartType, setTrailingStartType] = useState<SectionInfo['startType'] | null>(null)
  const [pageColor, setPageColor] = useState<string | null>(null)
  const [pageColorDirty, setPageColorDirty] = useState(false)
  const [header, setHeader] = useState<HeaderFooter | null>(null)
  const [headerDirty, setHeaderDirty] = useState(false)
  const [footer, setFooter] = useState<HeaderFooter | null>(null)
  const [footerDirty, setFooterDirty] = useState(false)
  const [hfVariants, setHfVariants] = useState<HfVariantsState>(EMPTY_HF_VARIANTS)
  const [hfVariantsDirty, setHfVariantsDirty] = useState<HfVariantKey[]>([])
  const [titlePg, setTitlePg] = useState(false)
  const [titlePgDirty, setTitlePgDirty] = useState(false)
  const [evenOddHf, setEvenOddHf] = useState(false)
  const [evenOddHfDirty, setEvenOddHfDirty] = useState(false)
  const [mirrorMargins, setMirrorMargins] = useState(false)
  const [mirrorMarginsDirty, setMirrorMarginsDirty] = useState(false)
  const [pageInfo, setPageInfo] = useState({ current: 1, total: 1 })
  // last page's number for the document-end footer: text for the page marker, num for
  // even/odd parity (section restarts / pageNumberFmt make both differ from the physical count)
  const [lastPageNo, setLastPageNo] = useState<{ text: string; num: number } | null>(null)
  /** SECTIONPAGES of the first and last pages (the canvas's own header and footer strips) */
  const [edgeSectionPages, setEdgeSectionPages] = useState<{ first: number; last: number } | null>(
    null,
  )
  /** Page-number-format dialog + pending final-section pgNumType write (non-final sections rewrite sectPr via pgNumDirtySections) */
  const [pgNumModal, setPgNumModal] = useState<{ fmt: string; start: string } | null>(null)
  const [pgNumEdit, setPgNumEdit] = useState<{ fmt?: string; start?: number } | null>(null)
  const [pgNumDirtySections, setPgNumDirtySections] = useState<number[]>([])
  /** Pending numbering definitions to append (saved via SaveOptions.numbering; restart numbering / new list definitions) */
  const [pendingNumbering, setPendingNumbering] =
    useState<PendingNumbering>(EMPTY_PENDING_NUMBERING)
  const numberingDirty = pendingNumberingDirty(pendingNumbering)
  /** Header/footer edits for non-final sections (key = `${lastBlockIndex}:${kind}`), saved via SaveOptions.sectionHf */
  const [sectionHfEdits, setSectionHfEdits] = useState<Record<string, HeaderFooter>>({})
  /** Link to Previous switched on for `${sectionIdx}:${kind}`: the section's own default reference goes on save */
  const [hfLinks, setHfLinks] = useState<Record<string, true>>({})
  /** the strip whose editor is open (drives the contextual Header & Footer tab) */
  const [hfEditing, setHfEditing] = useState<{
    kind: 'header' | 'footer'
    section: number
    variant: HfView
    /** absolute page index of the strip (formatted numbers repeat across restarted sections) */
    pageIdx: number
    /** section whose part the strip showed when the editor opened */
    owner: number
  } | null>(null)
  const hfEditingRef = useRef(hfEditing)
  hfEditingRef.current = hfEditing
  /** an edge strip commits to the variant its editor opened with, not the view a toggle switched to meanwhile */
  const edgeHfTarget = (kind: 'header' | 'footer', view: HfView) => {
    const open = hfEditingRef.current
    return open?.kind === kind
      ? { variant: open.variant, owner: open.owner }
      : { variant: view, owner: undefined }
  }
  /** bumps on document changes so derived section state follows deleted break paragraphs */
  const [docVersion, setDocVersion] = useState(0)
  const hfEditorRef = useRef<HfEditorHandle | null>(null)
  const [hfAreaEditRequest, setHfAreaEditRequest] = useState<{
    kind: 'header' | 'footer'
    nonce: number
  } | null>(null)
  const multiHf = sections.length > 1
  /** Variant an on-canvas edge area shows/edits: like Word, it follows its page — the header area is page 1 and the footer area the last page */
  const areaView = (kind: 'header' | 'footer'): HfView =>
    restingHfAreaVariant(kind, {
      titlePg,
      evenOddHf,
      pageCount: pageInfo.total,
      ...(lastPageNo ? { lastPageNo: lastPageNo.num } : {}),
    })
  const headerAreaView = areaView('header')
  const footerAreaView = areaView('footer')

  /** "Different first page" toggle (ribbon checkbox); page 1's header/footer become the first-page variant, as in Word */
  const toggleTitlePg = (on: boolean) => {
    hfEditorRef.current?.exit()
    setTitlePg(on)
    setTitlePgDirty(true)
    setStatus((t) => (on ? t('appTitlePgOn') : t('appTitlePgOff')))
  }
  const [showMarks, setShowMarks] = useState(false)
  const [showRuler, setShowRuler] = useState(false)
  const [leftPane, setLeftPane] = useState<LeftPane>(loadLeftPane)
  const showNav = leftPane === 'nav'
  const setShowNav = useCallback((on: boolean) => setLeftPane(on ? 'nav' : null), [])
  const closeNav = useCallback(() => setLeftPane(null), [])
  // Review → Reviewing Pane: the outermost right-edge panel (Word's vertical pane)
  const [showReviewPane, setShowReviewPane] = useState(false)
  const [viewMode, setViewMode] = useState<ViewMode>('print')
  const [readMode, setReadMode] = useState(false)
  const [showGrid, setShowGrid] = useState(false)
  const [splitView, setSplitView] = useState(false)
  // A model-backed preview keeps the immutable editing revision selected by its command.
  const nextPreviewKey = useRef(0)
  const [previewSource, setPreviewSource] = useState<{
    key: number
    state?: EditorState
    document?: EditorState['doc']
    layoutVersion: unknown
    backgroundOutput: boolean
    dirty: boolean
  } | null>(null)
  const previewPageRenderer = useRef<RenderPrintPages | undefined>(undefined)
  const showPagePreview = !!previewSource
  const [readyPreview, setReadyPreview] = useState<{
    source: typeof previewSource
    count: number
  } | null>(null)
  const previewReady = !!previewSource && previewSource === readyPreview?.source
  const onPreviewReady = useCallback(
    (count: number, renderPages?: RenderPrintPages) => {
      previewPageRenderer.current = renderPages
      setReadyPreview({ source: previewSource, count })
    },
    [previewSource],
  )
  const setShowPagePreview = useCallback(
    (show: boolean, state?: EditorState, backgroundOutput = false) => {
      if (activePrintCapture()) return
      if (!show) {
        previewPageRenderer.current = undefined
        setReadyPreview(null)
        setPreviewSource(null)
        return
      }
      const next = {
        key: ++nextPreviewKey.current,
        state,
        document: state?.doc ?? fileCtxRef.current.editor?.state.doc,
        layoutVersion: fileCtxRef.current.getOutputLayoutVersion?.(),
        backgroundOutput,
        dirty: dirtyRef.current,
      }
      setPreviewSource((previous) => {
        return previous &&
          previous.document === next.document &&
          !!previous.state === !!next.state &&
          previous.dirty === next.dirty &&
          previous.layoutVersion === next.layoutVersion
          ? previous
          : next
      })
    },
    [],
  )
  const [splitHtml, setSplitHtml] = useState('')
  const [showFind, setShowFind] = useState(false)
  const [imageDragOver, setImageDragOver] = useState(false)
  const [findFocusInput, setFindFocusInput] = useState(0)
  const [findFocusReplace, setFindFocusReplace] = useState(0)
  const [findFocusGoTo, setFindFocusGoTo] = useState(0)
  // last pagination pass, read by the Go To tab (page / section / line targets)
  const pageLayoutRef = useRef<PageLayout | null>(null)
  const annotationFirstPageRef = useRef<{ left: number; width: number } | undefined>(undefined)
  /** live section list of the last pass (header obstacles of the next pass) */
  const lastSecListRef = useRef<SectionInfo[] | null>(null)
  const cutsNow = useCallback(() => pageLayoutRef.current?.cuts, [])
  /** runs the debounced pagination pass now (set by the scheduler effect) */
  const flushPaginationRef = useRef<() => void>(() => {})
  const parkedCanvasFonts = useRef<{ doc: DocState; reprobeHf: boolean } | null>(null)
  /** the current pass's layout, after any pending pass: readers that need
   *  the document as it stands (TOC numbers, the preview snapshot) */
  const layoutNow = useCallback((): PageLayout | null => {
    flushPaginationRef.current()
    return pageLayoutRef.current
  }, [])
  const [showShortcuts, setShowShortcuts] = useState(false)
  const [showAutoCorrect, setShowAutoCorrect] = useState(false)
  const [showPreferences, setShowPreferences] = useState(false)
  const ribbonActionsRef = useRef<{
    stepFontSize?: (dir: 1 | -1) => void
    nudgeFontSize?: (dir: 1 | -1) => void
  }>({})
  // Show Comments (Word's top-right toggle): Contextual cards beside the page or the List panel
  const [showComments, setShowComments] = useState(true)
  const [commentsMode, setCommentsModeState] = useState<CommentsMode>(loadCommentsMode)
  const setCommentsMode = useCallback((mode: CommentsMode) => {
    saveCommentsMode(mode)
    setCommentsModeState(mode)
    setShowComments(true)
  }, [])
  // thread popped up from its anchor icon while Show Comments is off
  const [commentPopup, setCommentPopup] = useState<string | null>(null)
  // Contextual mode opens the panel for a composer or a focus the margin cannot host; it stays until closed
  const [commentPanelOpen, setCommentPanelOpen] = useState(false)
  const [showStylesPane, setShowStylesPane] = useState(false)
  const [commentFocus, setCommentFocus] = useState<{
    id: string
    nonce: number
    reply?: boolean
  } | null>(null)
  /** Style definitions pending write-back (key = styleId), saved via SaveOptions.styleUpserts */
  const [defaultFonts, setDefaultFonts] = useState<DefaultFonts>()
  const fontSettingsVersionRef = useRef(0)
  const fontSettingsPendingRef = useRef<Promise<void> | null>(null)
  const [styleUpserts, setStyleUpserts] = useState<Record<string, StyleUpsert>>({})
  const [comments, setCommentsState] = useState<CommentInfo[]>([])
  // Synchronous mirror of the comments state: an agent turn can run several
  // reply_comment calls with no render in between, and each id allocation
  // must see the previous write (stale reads minted duplicate comment ids).
  const commentsLiveRef = useRef<CommentInfo[]>([])
  const setComments = useCallback((action: SetStateAction<CommentInfo[]>) => {
    commentsLiveRef.current =
      typeof action === 'function' ? action(commentsLiveRef.current) : action
    setCommentsState(commentsLiveRef.current)
  }, [])
  const [commentsDirty, setCommentsDirty] = useState(false)
  const [watermark, setWatermark] = useState<string | null>(null)
  const [watermarkDirty, setWatermarkDirty] = useState(false)
  const [watermarkStyle, setWatermarkStyle] = useState<Omit<WatermarkSpec, 'text'> | null>(null)
  const [watermarkPicture, setWatermarkPicture] = useState<PictureWatermarkSpec | null>(null)
  // the pending picture watermark as the header image it will parse back as,
  // sized against the last section's margin box like the save path
  const pendingWatermarkImage = useMemo(() => {
    if (!watermarkDirty) return null
    if (watermarkPicture) {
      const s = sections[sections.length - 1]?.settings ?? section
      const box = s
        ? {
            widthPt: (s.pageWidth - s.marginLeft - s.marginRight) / 20,
            heightPt: (s.pageHeight - s.marginTop - s.marginBottom) / 20,
          }
        : null
      return pictureWatermarkPreviewImage(watermarkPicture, box)
    }
    if (watermark) return textWatermarkPreviewImage({ text: watermark, ...(watermarkStyle ?? {}) })
    return null
  }, [watermarkDirty, watermarkPicture, watermark, watermarkStyle, sections, section])
  /** Design tab / AI set_watermark: pending stores the save path drains */
  const applyWatermark = useCallback((spec: Watermark | null) => {
    const wm = typeof spec === 'string' ? { text: spec } : spec
    if (wm && 'image' in wm) {
      setWatermark(null)
      setWatermarkStyle(null)
      setWatermarkPicture(wm)
    } else if (wm) {
      const { text, ...style } = wm
      setWatermark(text)
      setWatermarkStyle(Object.keys(style).length > 0 ? style : null)
      setWatermarkPicture(null)
    } else {
      setWatermark(null)
      setWatermarkStyle(null)
      setWatermarkPicture(null)
    }
    setWatermarkDirty(true)
  }, [])
  const [inkAnnotations, setInkAnnotations] = useState<InkAnnotation[]>([])
  const [inksDirty, setInksDirty] = useState(false)
  const [inkTool, setInkTool] = useState<InkTool>('select')
  const [inkPresets, setInkPresetsState] = useState<InkPreset[]>(loadInkPresets)
  const [inkActiveId, setInkActiveId] = useState(() => inkPresets[0].id)
  const setInkPresets = useCallback((next: InkPreset[]) => {
    setInkPresetsState(next)
    saveInkPresets(next)
  }, [])
  const inkActive = inkPresets.find((p) => p.id === inkActiveId) ?? inkPresets[0]
  const [footnotes, setFootnotes] = useState<NoteInfo[]>([])
  /** Footnote ids already shown in canvas page gaps (the end-of-document list skips them to avoid duplication) */
  const [gapNoteIds, setGapNoteIds] = useState<Set<string>>(new Set())
  const [endnotes, setEndnotes] = useState<NoteInfo[]>([])
  /** Endnote-area anchor: measured flow-end Y (layout px from the page-wrap top); null until measured */
  const [endnotesAreaTop, setEndnotesAreaTop] = useState<number | null>(null)
  const [notesDirty, setNotesDirty] = useState(false)
  const [sources, setSources] = useState<SourceInfo[]>([])
  const [sourcesDirty, setSourcesDirty] = useState(false)
  const [zoteroDocumentData, setZoteroDocumentDataState] = useState('')
  const [zoteroDocumentDataDirty, setZoteroDocumentDataDirty] = useState(false)
  const zoteroDocumentDataRef = useRef('')
  const setZoteroDocumentData = useCallback((value: string) => {
    zoteroDocumentDataRef.current = value
    setZoteroDocumentDataState(value)
  }, [])
  const [themeFonts, setThemeFonts] = useState<ThemeFonts | null>(null)
  const [themeFontsDirty, setThemeFontsDirty] = useState(false)
  const [themeColors, setThemeColors] = useState<ThemeColors | null>(null)
  const [themeColorsDirty, setThemeColorsDirty] = useState(false)
  const [commentComposing, setCommentComposing] = useState(false)
  const [trackChanges, setTrackChanges] = useState(false)
  useEffect(() => {
    getDocsHost().reportDocumentPath?.(doc?.filePath ?? null)
  }, [doc?.filePath])
  // only the document toggle (ribbon / status bar / shortcut) maps to w:trackRevisions
  const [trackRevisionsDirty, setTrackRevisionsDirty] = useState(false)
  const setTrackChangesByUser = useCallback((on: boolean) => {
    setTrackChanges(on)
    setTrackRevisionsDirty(true)
  }, [])
  const toggleTrackChangesByUser = useCallback(() => {
    setTrackChanges((v) => !v)
    setTrackRevisionsDirty(true)
  }, [])
  const [revisionDisplay, setRevisionDisplay] = useState<RevisionDisplayMode>('all')
  /** the user picked a Markup view this session: opening another document keeps it */
  const revisionDisplayRef = useRef(revisionDisplay)
  revisionDisplayRef.current = revisionDisplay
  const [revisionFilter, setRevisionFilter] = useState<RevisionFilter>(DEFAULT_REVISION_FILTER)
  const revisionFilterRef = useRef(revisionFilter)
  revisionFilterRef.current = revisionFilter
  /** Show Markup → Balloons; an application preference like Word's */
  const [balloonMode, setBalloonMode] = useState<BalloonMode>(loadBalloonMode)
  useEffect(() => {
    localStorage.setItem(BALLOON_MODE_KEY, balloonMode)
  }, [balloonMode])
  /** Track Changes Options (Word's Advanced Options): screen markup styling + recorder switches */
  const [tcOptions, setTcOptions] = useState<TrackChangesOptions>(loadTrackChangesOptions)
  const [showTcOptions, setShowTcOptions] = useState(false)
  const tcOptionsStyle = useMemo(() => trackChangesOptionsCss(tcOptions), [tcOptions])
  // the original view restores old formatting via decorations: sync the mode and trigger one repaint
  const balloonsActive = markupPrintsIn(revisionDisplay, viewMode)
  const commentCardsPossible =
    balloonsActive && balloonMode !== 'inline' && revisionDisplay !== 'simple'
  const commentsUi = commentsView(
    showComments,
    commentsMode,
    commentCardsPossible,
    commentPanelOpen,
  )
  useEffect(() => {
    if (commentComposing) setCommentPanelOpen(true)
  }, [commentComposing])
  useEffect(() => {
    if (commentFocus && !commentCardsPossible) setCommentPanelOpen(true)
  }, [commentFocus, commentCardsPossible])
  useLayoutEffect(() => {
    revisionDisplayState.mode = revisionDisplay
    revisionDisplayState.balloons = balloonMode
    revisionDisplayState.balloonsActive = balloonsActive
    if (editor) editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false))
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [revisionDisplay, balloonMode, balloonsActive])
  // section breaks on tracked-deleted paragraph marks don't break in Word's
  // markup views (only the Original view restores them)
  const trackedDeletedSectBreaks = useMemo(
    () =>
      revisionDisplay === 'original'
        ? undefined
        : new Set(
            (doc?.parsed.blocks ?? [])
              .filter((b) => b.paraMarkDel && b.docxIndex != null)
              .map((b) => b.docxIndex as number),
          ),
    [doc, revisionDisplay],
  )
  const [protection, setProtection] = useState<DocProtection | null>(null)
  const [protectionDirty, setProtectionDirty] = useState(false)
  const [writeProtection, setWriteProtection] = useState<WriteProtection | null>(null)
  const [writeProtectionDirty, setWriteProtectionDirty] = useState(false)
  const [removePersonalInfo, setRemovePersonalInfo] = useState(false)
  const [removePersonalInfoDirty, setRemovePersonalInfoDirty] = useState(false)
  /** modify password entered (or set by the user this session) — false = write-locked, document read-only */
  const [modifyUnlocked, setModifyUnlocked] = useState(true)
  const [compareResult, setCompareResult] = useState<{
    otherName: string
    entries: CompareEntry[]
  } | null>(null)
  const {
    autoSave,
    setAutoSave,
    canToggle: canToggleAutoSave,
  } = useDocsAutoSave(doc?.hosted?.readOnly)
  // tab closed but this renderer kept alive (shell freeze workaround): go inert
  const [tornDown, setTornDown] = useState(false)
  const [aiPreset, setAiPreset] = useState<{
    text: string
    nonce: number
    autoRun?: boolean
  } | null>(null)
  const requestAgentAction = useCallback(
    (kind: DocsEditorAction['kind'], instruction: string, operation?: DocsAiOperation) => {
      if (nativeAgentEnabled) {
        setShowAi(true)
        if (instruction) setAiPreset({ text: instruction, nonce: Date.now(), autoRun: true })
        return
      }
      const submit = externalActionRef.current
      const result = submit
        ? submit(kind, instruction, operation)
        : Promise.reject(new Error('The document runtime is not ready'))
      void result.catch((error: unknown) =>
        setStatus((t) =>
          t('appExternalAgentFailed', {
            error: error instanceof Error ? error.message : String(error),
          }),
        ),
      )
    },
    [nativeAgentEnabled],
  )
  const toggleAgentPanel = useCallback(() => {
    if (nativeAgentEnabled) setShowAi((value) => !value)
    else requestAgentAction('ask', '')
  }, [nativeAgentEnabled, requestAgentAction])
  // selection-scoped AI edit queue (anchors live as editor decorations)
  const [editQueue, setEditQueue] = useState<DocsEditQueueItem[]>([])
  const editQueueRef = useRef(editQueue)
  editQueueRef.current = editQueue
  const queueSeqRef = useRef(0)
  // opening/creating a document drops every anchor with setContent; the queue
  // must not leak the previous file's items (they would sit orphaned at the cap)
  useEffect(() => {
    setEditQueue([])
  }, [aiPanelKey])
  const [docCss, setDocCss] = useState('')
  // Live CJK-ness of the body while editing; overrides docCss's --doc-line-factor
  const [liveDocCjk, setLiveDocCjk] = useState<boolean | null>(null)
  // header/footer push-down re-measures after the doc-scoped <style> elements
  // commit: the DOM probe (hfReservedHeightPx) keys on the mounted CSS content,
  // so a value computed in the render pass that introduced new CSS is replaced
  // by a post-commit measure instead of going stale
  const [hfMeasureEpoch, setHfMeasureEpoch] = useState(0)
  // docCss already carries the parse-time factor: the live override only
  // exists once the body's CJK-ness differs from what parsing saw. Keying the
  // commit event on it (not on liveDocCjk) spares the shrink measurers a
  // second whole-document pass when the first live recompute agrees.
  const parsedDocCjk = useMemo(() => (doc ? docHasCjk(doc.parsed) : false), [doc])
  const liveLineFactor =
    doc && liveDocCjk != null && liveDocCjk !== parsedDocCjk
      ? docLineFactor(doc.parsed, liveDocCjk)
      : null
  useEffect(() => {
    setHfMeasureEpoch((e) => e + 1)
    // measurement views that read computed alignment/spacing re-run once the
    // stylesheet is in the DOM (setContent measured against the previous one)
    document.dispatchEvent(new Event(DOC_CSS_COMMITTED_EVENT))
  }, [docCss, liveLineFactor, themeFonts, themeColors, revisionDisplay])
  const [stats, setStats] = useState<DocStats | null>(null)
  const [showLinkModal, setShowLinkModal] = useState(false)
  const [fieldEdit, setFieldEdit] = useState<FieldRange | null>(null)
  const [showTableModal, setShowTableModal] = useState(false)
  const [showZoomDialog, setShowZoomDialog] = useState(false)
  const [showEquationModal, setShowEquationModal] = useState(false)
  const [eqEditTarget, setEqEditTarget] = useState<MathEditTarget | null>(null)
  const [ctxMenu, setCtxMenu] = useState<ContextMenuState | null>(null)
  const ctxSeq = useRef(0)
  useEffect(() => {
    getDocsHost().armContextMenu?.()
    return getDocsHost().onContextMenuRequest?.((req) => {
      setCtxMenu((prev) =>
        prev && prev.seq === req.seq
          ? {
              ...prev,
              spell: req.misspelledWord
                ? { word: req.misspelledWord, suggestions: req.suggestions }
                : null,
            }
          : prev,
      )
    })
  }, [])
  const [viewImage, setViewImage] = useState<string | null>(null)
  useEffect(() => getDocsHost().onViewImage?.((src) => setViewImage(src)), [])
  const saveImageAs = useCallback((src: string) => void getDocsHost().saveImageAs(src), [])
  const [showFontDialog, setShowFontDialog] = useState(false)
  const [showParaDialog, setShowParaDialog] = useState(false)
  /** label the reader gives a span they are withholding from the model */
  const [redactTarget, setRedactTarget] = useState<{
    from: number
    to: number
    seed: string
  } | null>(null)
  /** Word's table dialogs, shared by the ribbon, the right-click menu and the Table menu */
  const [tableDialog, setTableDialog] = useState<TableDialogKind | null>(null)
  const [tableGridlines, setTableGridlines] = useState(
    () => localStorage.getItem('aidocs.tableGridlines') === '1',
  )
  const toggleTableGridlines = useCallback(
    () =>
      setTableGridlines((on) => {
        localStorage.setItem('aidocs.tableGridlines', on ? '0' : '1')
        return !on
      }),
    [],
  )
  // section content width the table commands / dialogs fit the grid into (same formula as the ribbon)
  const tableSection = sections[activeSection]?.settings ?? section
  const tableSectionWidthPx = tableSection
    ? Math.max(
        1,
        (tableSection.pageWidth - tableSection.marginLeft - tableSection.marginRight) / 15,
      )
    : 624
  const [, forceRender] = useReducer((x: number) => x + 1, 0)
  const dirtyRef = useRef(false)
  // serializes save(): overlapping saves (Cmd+S vs autosave timer vs blur) would
  // otherwise race on the write + reparse + setContent sequence
  const saveInFlightRef = useRef(false)
  // set when a save wrote successfully but the editor changed while it was in
  // flight, so the file on disk is already one step behind. save() still counts
  // as succeeded; callers that must not lose data (the close guard) save again.
  const saveIncompleteRef = useRef(false)

  const editorRef = useRef<Editor | null>(null)
  const zoteroControllerRef = useRef<ZoteroDocumentController | null>(null)
  const [authoredBody, setAuthoredBody] = useState<{
    owner: AuthoredDocument
    native: boolean
    initialLayout?: ModelLayoutReservation
  } | null>(null)
  const openedOwner = authoredBody?.owner
  const initialLayout = authoredBody?.initialLayout
  const modelOwner = authoredBody && !authoredBody.native ? authoredBody.owner : null
  const [modelPending, setModelPending] = useState(false)
  const [useIsolatedLayout] = useState(usesIsolatedModelLayout)
  const modelSession = useRef<ReturnType<typeof startModelViewport> | null>(null)
  const modelHost = useRef<HTMLDivElement>(null)
  const nativeEditor = useEditor({
    extensions: editorExtensions,
    content: { type: 'doc', content: [{ type: 'docParagraph' }] },
    editorProps: {
      // Word checks spelling as you type by default; user toggle in Review → Spelling.
      // useEditor re-applies these options on every render, so the value must
      // be the effective one or a re-render undoes the large-document override
      attributes: { class: 'doc-page', spellcheck: spellcheckActive ? 'true' : 'false' },
      // Word/web HTML cleanup: strip mso comments and <o:p>, unwrap <li><p>x</p></li>
      // (docListItem is an inline container; block-level p would shatter the list)
      transformPastedHTML: cleanPastedHtml,
      // plain-text paste takes the insertion point's formatting like typing
      // (Word Keep Text Only) — the default parser misses storedMarks (r172)
      clipboardTextParser: (text, $context, _plain, view) => pasteTextSlice(text, $context, view),
      handleDOMEvents: {
        paste: (_view, event) => {
          const html = event.clipboardData?.getData('text/html') ?? ''
          const armed = beginForeignPaste(html)
          stashPastePayload(
            armed
              ? {
                  html,
                  text: event.clipboardData?.getData('text/plain') ?? '',
                  mode: defaultPasteMode(),
                }
              : null,
          )
          return false
        },
      },
      // foreign-HTML paste, by the armed mode: 'source' fills runs that still
      // have no concrete font after the parse (generic-only family chains
      // like `sans-serif`) with the insertion point's font slots (r181);
      // 'merge' formats the whole fragment like typing at the insertion
      // point, keeping emphasis and structure; 'text' passes through — the
      // handlePaste reroute below sends it down the plain-text lane
      transformPasted: (slice, view) => {
        const mode = consumeForeignPaste()
        if (!mode || mode === 'text') return slice
        const schema = view.state.schema
        const markType = schema.marks.docTextStyle
        if (!markType) return slice
        const marks = view.state.storedMarks ?? view.state.selection.$from.marks()
        if (mode === 'merge') {
          return new PmSlice(
            mergeFormattingFragment(
              slice.content,
              schema,
              caretStyleMark(marks, schema),
              caretParaFormat(view.state.selection.$from, schema),
            ),
            slice.openStart,
            slice.openEnd,
          )
        }
        const slots = caretFontSlots(marks, markType)
        if (!slots) return slice
        return new PmSlice(
          fillMissingRunFonts(slice.content, slots, schema),
          slice.openStart,
          slice.openEnd,
        )
      },
      // image files dragged from the OS (or a browser) land as inline pictures
      // at the drop point, like Word; other drops keep the default handling
      handleDrop: (_view, event) => {
        const ed = editorRef.current
        const files = imageFilesFromDataTransfer(event.dataTransfer)
        if (!ed || files.length === 0) return false
        return insertImageFilesAtCoords(ed, files, { left: event.clientX, top: event.clientY })
      },
      // clipboard images (screenshots/copied images): become inline images; mixed content
      // with HTML still uses default parsing (text in the HTML takes priority)
      handlePaste: (view, event) => {
        const data = event.clipboardData
        if (!data) return false
        const html = data.getData('text/html')
        // text-mode foreign paste (default setting or chip choice): the whole
        // payload goes down the plain-text lane, formatting like typing
        if (takeTextReroute()) {
          const plain = data.getData('text/plain') || htmlFallbackText(html)
          if (plain) {
            const slice = pasteTextSlice(plain, view.state.selection.$from, view)
            view.dispatch(view.state.tr.replaceSelection(slice).scrollIntoView())
            return true
          }
        }
        // a lone unformatted spreadsheet cell is a text paste (the r146 unwrap
        // turns it into text) and takes the insertion point's formatting like
        // typing (r172) — the HTML lanes below keep no marks for it and would
        // land it in the theme font (r176: Sheets cell → Docs pasted as Aptos)
        if (html) {
          const cellText = singleCellPasteText(html)
          if (cellText !== null) {
            const slice = pasteTextSlice(cellText, view.state.selection.$from, view)
            view.dispatch(view.state.tr.replaceSelection(slice).scrollIntoView())
            return true
          }
        }
        // web-copied images (r139): "Copy image" in a browser puts a bitmap +
        // an <img src="http..."> HTML fragment + often the URL as text/plain
        // on the clipboard. Detect image-only HTML so the bitmap wins over
        // text parsing, and so a bitmap-less copy can fetch the referenced
        // image instead of pasting nothing (our parse rules are data:-only).
        let htmlImgSrcs: string[] = []
        let htmlHasText = false
        if (html) {
          try {
            const imgDom = new window.DOMParser().parseFromString(html, 'text/html')
            htmlImgSrcs = [...imgDom.querySelectorAll('img')]
              .map((img) => img.getAttribute('src') ?? '')
              .filter(Boolean)
            htmlHasText = (imgDom.body.textContent ?? '').trim().length > 0
          } catch {
            /* unparseable html: treat as not-an-image copy */
          }
        }
        // remote-only: in-app data: copies carry data-image-meta and must keep
        // going through the DocProtected parse rules (size/align/wrap round-trip
        // preserved); only web copies divert to bitmap/fetch handling
        const imageOnlyHtml =
          htmlImgSrcs.length > 0 &&
          !htmlHasText &&
          htmlImgSrcs.every((src) => /^https?:\/\//i.test(src))
        // pasting block HTML onto an empty paragraph: replace wholesale (ProseMirror's default
        // first-block merge would demote headings to body text; Word keeps the source block format on empty paragraphs)
        const { $from, empty: selEmpty } = view.state.selection
        if (
          !imageOnlyHtml &&
          html &&
          selEmpty &&
          $from.parent.isTextblock &&
          $from.parent.content.size === 0 &&
          $from.depth === 1
        ) {
          try {
            const dom = new window.DOMParser().parseFromString(cleanPastedHtml(html), 'text/html')
            const parsed = PmDOMParser.fromSchema(view.state.schema).parse(dom.body)
            if (parsed.content.childCount > 0) {
              // this lane re-parses and dispatches itself, bypassing
              // transformPasted — apply the armed paste mode to foreign
              // fragments here too (r181; the empty paragraph's pilcrow
              // memory lives in storedMarks, caret-marks.ts)
              let content = parsed.content
              if (isForeignPasteHtml(html)) {
                const schema = view.state.schema
                const markType = schema.marks.docTextStyle
                const marks = view.state.storedMarks ?? $from.marks()
                if (lastForeignPasteMode() === 'merge') {
                  content = mergeFormattingFragment(
                    content,
                    schema,
                    caretStyleMark(marks, schema),
                    caretParaFormat($from, schema),
                  )
                } else {
                  const slots = markType ? caretFontSlots(marks, markType) : null
                  if (slots) content = fillMissingRunFonts(content, slots, schema)
                }
              }
              view.dispatch(view.state.tr.replaceWith($from.before(1), $from.after(1), content))
              return true
            }
          } catch {
            /* fall back to default paste on parse failure */
          }
        }
        const imageFile = [...data.items]
          .find((item) => item.type.startsWith('image/'))
          ?.getAsFile()
        const text = data.getData('text/plain')
        // image-only copies keep the bitmap even when text/plain carries the
        // source URL (browser "Copy image" does that) — Word pastes the picture
        if (imageFile && (!text.trim() || imageOnlyHtml)) {
          const reader = new FileReader()
          reader.onload = () => {
            const ed = editorRef.current
            if (ed && typeof reader.result === 'string') {
              void insertImageFromDataUrl(ed, reader.result, 'Image (pasted)')
            }
          }
          reader.readAsDataURL(imageFile)
          return true
        }
        // bitmap-less web image copy: fetch the referenced image(s) through the
        // hardened main-process fetcher (SSRF-guarded, CDN headers) and insert
        if (!imageFile && imageOnlyHtml) {
          void (async () => {
            for (const src of htmlImgSrcs.slice(0, 10)) {
              const ed = editorRef.current
              if (!ed) return
              const fetched = await getDocsHost().fetchImage(src)
              if (fetched) {
                await insertImageFromDataUrl(
                  ed,
                  `data:${fetched.mime};base64,${fetched.base64}`,
                  'Image (pasted)',
                )
              }
            }
          })()
          return true
        }
        // text/plain-only Markdown (code blocks, terminals, .md files, LLM
        // output): convert and insert as formatted content instead of literal
        // "## Heading" / "**bold**" characters
        if (!html && text) {
          const markdownHtml = markdownPasteHtml(text)
          if (markdownHtml !== null) {
            try {
              // cleanPastedHtml unwraps <li><p>…</p></li> from loose lists —
              // docListItem only allows inline content and would shatter them.
              const dom = new window.DOMParser().parseFromString(
                cleanPastedHtml(markdownHtml),
                'text/html',
              )
              const parser = PmDOMParser.fromSchema(view.state.schema)
              if (
                selEmpty &&
                $from.parent.isTextblock &&
                $from.parent.content.size === 0 &&
                $from.depth === 1
              ) {
                // same wholesale replace as block HTML onto an empty paragraph
                const parsed = parser.parse(dom.body)
                if (parsed.content.childCount > 0) {
                  view.dispatch(
                    view.state.tr.replaceWith($from.before(1), $from.after(1), parsed.content),
                  )
                  return true
                }
              } else {
                view.dispatch(
                  view.state.tr.replaceSelection(parser.parseSlice(dom.body)).scrollIntoView(),
                )
                return true
              }
            } catch {
              /* fall back to default literal paste on parse failure */
            }
          }
        }
        return false
      },
    },
    onSelectionUpdate: () => forceRender(),
    // typing in the main document takes ribbon routing back from any textbox
    onFocus: () => setActiveSubEditor(null),
    onUpdate: () => {
      dirtyRef.current = true
      forceRender()
    },
  })
  const editor = openedOwner?.editor ?? nativeEditor
  useEffect(() => () => openedOwner?.destroy(), [openedOwner])
  useEffect(() => () => initialLayout?.destroy(), [initialLayout])
  const liveOwner = useRef(openedOwner)
  liveOwner.current = openedOwner
  const nativeHandoff = useRef<{
    holder: HTMLElement
    scrollTop: number
    focus: boolean
    reveal: boolean
    page?: number
    anchor?: ViewportAnchor
    keyboardBoundary?: DocumentBoundaryMove
    selection: EditorState['selection']
  } | null>(null)
  const deferredNativeScroll = useRef<{
    owner: AuthoredDocument
    destination:
      | { kind: 'selection' }
      | { kind: 'anchor'; anchor: ViewportAnchor }
      | { kind: 'page'; index: number }
      | { kind: 'offset'; top: number }
    selection: EditorState['selection']
  } | null>(null)
  const retainedNativePaint = useRef<{
    owner: AuthoredDocument
    ready: boolean
    focus: boolean
    keyboardBoundary?: { move: DocumentBoundaryMove; selection: EditorState['selection'] }
    release(): void
  } | null>(null)
  const pendingNative = useRef<(() => void) | undefined>(undefined)
  useEffect(() => {
    return () => {
      pendingNative.current?.()
      if (retainedNativePaint.current?.owner === openedOwner) {
        retainedNativePaint.current?.release()
        retainedNativePaint.current = null
      }
    }
  }, [openedOwner])
  const showNativeBody = useCallback(
    (target?: NativeBodyTarget) => {
      const body = modelOwner
      const host = modelHost.current
      if (
        !body ||
        liveOwner.current !== body ||
        !host ||
        body.editor.isDestroyed ||
        body.editor.nativeMounted
      )
        return
      if (sourceCompositionKey.getState(body.read().state)) {
        if (!pendingNative.current) {
          const afterInput = () => {
            if (sourceCompositionKey.getState(body.read().state)) return
            pendingNative.current?.()
            queueMicrotask(() => showNativeBody(target))
          }
          body.editor.on('transaction', afterInput)
          pendingNative.current = () => {
            body.editor.off('transaction', afterInput)
            pendingNative.current = undefined
          }
        }
        return
      }
      performance.mark('open-v2:native:begin')
      const holder = document.createElement('div')
      const scrollTop = scrollContainerRef.current?.scrollTop ?? 0
      const focus = host.contains(document.activeElement)
      const anchor = target ? undefined : modelSession.current?.handoffAnchor()
      const reveal = target && 'selection' in target ? target.selection : undefined
      const page = target && 'page' in target ? target.page : undefined
      const keyboardBoundary =
        target && 'keyboardBoundary' in target ? target.keyboardBoundary : undefined
      holder.style.cssText = 'position:absolute;visibility:hidden'
      host.append(holder)
      try {
        body.editor.mountNative(holder)
      } catch (error) {
        holder.remove()
        throw error
      }
      const selection = body.editor.state.selection
      const session = modelSession.current
      // Hold the outgoing paper only when the incoming view will paint
      // pages. Continuous views need their editable surface immediately.
      const restoreHost =
        viewMode === 'print' && !readMode ? session?.retainPaintForHandoff() : undefined
      if (session && restoreHost) {
        retainedNativePaint.current = {
          owner: body,
          ready: false,
          focus,
          keyboardBoundary: keyboardBoundary && { move: keyboardBoundary, selection },
          release() {
            session.destroy()
            restoreHost()
          },
        }
      } else session?.destroy()
      nativeHandoff.current = {
        holder,
        scrollTop,
        focus,
        anchor,
        page,
        keyboardBoundary,
        reveal: !!reveal && reveal.$head.doc === selection.$head.doc && reveal.eq(selection),
        selection,
      }
      modelSession.current = null
      setAuthoredBody({ owner: body, native: true })
      setModelPending(false)
    },
    [modelOwner, viewMode, readMode],
  )
  useLayoutEffect(() => {
    const handoff = nativeHandoff.current
    if (!handoff) return
    nativeHandoff.current = null
    // EditorContent has moved the mounted view into its React-owned wrapper.
    if (!handoff.holder.childElementCount) handoff.holder.remove()
    // Keep the incoming body first for the native paper readers. The outgoing
    // paper keeps its own layer until the incoming geometry is published.
    const host = modelHost.current
    const retained = host?.querySelector(':scope > [data-retained-paper]')
    if (retained) host?.append(retained)
    if (handoff.focus && !retainedNativePaint.current) openedOwner?.editor.view.focus()
    const scroll = scrollContainerRef.current
    const state = openedOwner?.editor.state
    if (handoff.keyboardBoundary) {
      if (openedOwner && !retainedNativePaint.current && state?.selection.eq(handoff.selection))
        moveNativeDocumentBoundary(openedOwner.editor.view, handoff.keyboardBoundary)
      return
    }
    if (scroll && openedOwner && state?.selection.eq(handoff.selection)) {
      // The native editor may mount an equivalent document instance.
      const anchor = handoff.anchor && rebindViewportAnchor(handoff.anchor, state.doc)
      if (!handoff.reveal) scroll.scrollTop = handoff.scrollTop
      if (
        anchor ||
        handoff.page !== undefined ||
        handoff.reveal ||
        Math.abs(scroll.scrollTop - handoff.scrollTop) > 1
      )
        deferredNativeScroll.current = {
          owner: openedOwner,
          destination: handoff.reveal
            ? { kind: 'selection' }
            : handoff.page !== undefined
              ? { kind: 'page', index: handoff.page }
              : anchor
                ? { kind: 'anchor', anchor }
                : { kind: 'offset', top: handoff.scrollTop },
          selection: state.selection,
        }
    }
  }, [modelOwner, openedOwner])
  useLayoutEffect(() => {
    const retained = retainedNativePaint.current
    if (retained?.ready && retained.owner === openedOwner) {
      retainedNativePaint.current = null
      retained.release()
      if (retained.focus) openedOwner.editor.view.focus()
      const boundary = retained.keyboardBoundary
      if (boundary && openedOwner.editor.state.selection.eq(boundary.selection))
        moveNativeDocumentBoundary(openedOwner.editor.view, boundary.move)
    }
    const pending = deferredNativeScroll.current
    const scroll = scrollContainerRef.current
    if (!pending || !scroll) return
    const discard = () => {
      deferredNativeScroll.current = null
    }
    if (pending.owner !== openedOwner) return discard()
    const { state } = openedOwner.editor
    if (pending.destination.kind === 'anchor' && state.selection.eq(pending.selection)) {
      const anchor = rebindViewportAnchor(pending.destination.anchor, state.doc)
      if (!anchor) return discard()
      pending.destination.anchor = anchor
      pending.selection = state.selection
    }
    if (state.doc !== pending.selection.$head.doc || !state.selection.eq(pending.selection)) {
      discard()
      return
    }
    if (pending.destination.kind === 'selection') {
      const caret = openedOwner.editor.view.coordsAtPos(pending.selection.head, 1)
      const pane = scroll.getBoundingClientRect()
      if (caret.top < pane.top || caret.bottom > pane.bottom)
        scroll.scrollTop += (caret.top + caret.bottom - pane.top - pane.bottom) / 2
      if (pageLayoutRef.current) {
        discard()
        return
      }
    } else if (pending.destination.kind === 'anchor') {
      const { anchor } = pending.destination
      const bounds = renderedImageBounds(openedOwner.editor.view.nodeDOM(anchor.position))
      if (bounds)
        scroll.scrollTop += bounds.top - scroll.getBoundingClientRect().top - anchor.screenOffset
      // Native pagination can refine float placements over several passes.
      // Explicit input or a selection change supersedes the anchored scroll.
    } else if (pending.destination.kind === 'page') {
      const wrap = openedOwner.editor.view.dom.closest<HTMLElement>('.page-wrap')
      const layout = pageLayoutRef.current
      if (wrap && layout) {
        const factor = displayedCanvasScale(wrap.closest<HTMLElement>('.doc-zoom'))
        const frames = pageFramesFromGaps(wrap, factor, undefined, layout.cuts)
        const page = frames[Math.min(pending.destination.index, frames.length - 1)]
        if (page) {
          scroll.scrollTop +=
            wrap.getBoundingClientRect().top +
            page.top * factor -
            scroll.getBoundingClientRect().top +
            8
          const lead = layout.pageStarts?.positions[pending.destination.index]
          if (lead != null) {
            const { state, view } = openedOwner.editor
            view.dispatch(state.tr.setSelection(TextSelection.near(state.doc.resolve(lead), 1)))
          }
        }
        discard()
        return
      }
    } else if (pageLayoutRef.current) {
      scroll.scrollTop = pending.destination.top
      discard()
      return
    }
    // A user-driven scroll supersedes either pending intent. A keyboard caret
    // move, however, replaces an explicit reveal with its new model selection.
    const trackCaret = () => {
      if (deferredNativeScroll.current !== pending) return
      const current = openedOwner.editor.state.selection
      if (current.$head.doc === pending.selection.$head.doc) pending.selection = current
      else discard()
    }
    const trackAnchor = ({ transaction, appendedTransactions }: EditorEvents['transaction']) => {
      if (deferredNativeScroll.current !== pending || pending.destination.kind !== 'anchor') return
      const { state } = openedOwner.editor
      const anchor = mapViewportAnchor(
        pending.destination.anchor,
        [transaction, ...(appendedTransactions ?? [])],
        state,
      )
      if (!anchor) return discard()
      pending.selection = state.selection
      pending.destination.anchor = anchor
    }
    const interrupt = (event: Event) => {
      if (
        pending.destination.kind === 'selection' &&
        event instanceof KeyboardEvent &&
        /^(Arrow|Home$|End$|PageUp$|PageDown$)/.test(event.key)
      )
        return
      discard()
    }
    if (pending.destination.kind === 'selection')
      openedOwner.editor.on('selectionUpdate', trackCaret)
    else if (pending.destination.kind === 'anchor')
      openedOwner.editor.on('transaction', trackAnchor)
    const events = ['wheel', 'pointerdown', 'touchstart', 'keydown'] as const
    for (const event of events) scroll.addEventListener(event, interrupt, { passive: true })
    return () => {
      openedOwner.editor.off('selectionUpdate', trackCaret)
      openedOwner.editor.off('transaction', trackAnchor)
      for (const event of events) scroll.removeEventListener(event, interrupt)
    }
  }, [openedOwner, modelOwner, layoutRev])
  useEffect(() => {
    saveTrackChangesOptions(tcOptions)
    trackChangesOptionsState.current = tcOptions
    if (!editor) return
    editor.storage.trackChanges.trackMoves = tcOptions.trackMoves
    editor.storage.trackChanges.trackFormatting = tcOptions.trackFormatting
    editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false))
  }, [tcOptions, editor])

  // every header/footer consumer (strips, gaps, heights, preview, AI, save) reads
  // through one resolver, so pending edits, Link to Previous and inheritance agree
  // the section list as Word sees it right now: a deleted break paragraph merges its
  // section into the next, pending breaks are already in `sections`. Derived from the
  // document itself (not the paint-time measurement), so a strip edit lands in the right
  // slot even before the canvas has re-measured
  const hfSectionsMemoRef = useRef<SectionInfo[] | null>(null)
  const delSectBreaks = useMemo(() => {
    const removed = new Set(trackedDeletedSectBreaks)
    editor?.state.doc.forEach((node) => {
      if (node.attrs.sectionBoundary === false && typeof node.attrs.docxIndex === 'number')
        removed.add(node.attrs.docxIndex)
    })
    return removed.size ? removed : undefined
    // The source marker changes with the document transaction, including undo.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, trackedDeletedSectBreaks, docVersion])
  const openingSectionCatalog = doc?.parsed.extras.openingSections
  const sectionBreaksTakeEffect = !!doc?.filePath
  const hfSections = useMemo(() => {
    // The opening catalog records breaks that the owner has yet to materialize.
    if (openingSectionCatalog || !editor || sections.length <= 1) return sections
    let next = liveSectionsForDocument(sections, editor.state.doc, delSectBreaks)
    if (!sectionBreaksTakeEffect && next.some((item) => item.pendingBreak)) {
      // A new document draws the page setup of each section's first part until
      // saving activates its pending breaks. Preserve any existing end marks.
      const layoutSections: SectionInfo[] = []
      let first = next[0]!
      for (const [index, item] of next.entries()) {
        if (item.pendingBreak && index < next.length - 1) continue
        layoutSections.push(
          item === first
            ? item
            : {
                ...first,
                lastBlockIndex: item.lastBlockIndex,
                pendingBreak: item.pendingBreak,
                pendingBreakId: item.pendingBreakId,
              },
        )
        first = next[index + 1]!
      }
      next = layoutSections
    }
    // every transaction re-runs this memo, and a streaming open appends a
    // chunk per frame: a fresh array per chunk re-ran the pagination effect
    // (a synchronous whole-document pass each) for every chunk. Unchanged
    // content keeps the previous identity.
    const prev = hfSectionsMemoRef.current
    if (prev && sameSectionInfos(prev, next)) return prev
    hfSectionsMemoRef.current = next
    return next
    // docVersion: the doc identity is what changes, and it is not a React value
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, sections, delSectBreaks, docVersion, openingSectionCatalog, sectionBreaksTakeEffect])
  const hfState = useMemo<HfSectionState>(
    () => ({
      sections: hfSections,
      edits: sectionHfEdits,
      links: hfLinks,
      docStrips: { header, footer, variants: hfVariants },
      parsed: doc?.parsed ?? null,
    }),
    [hfSections, sectionHfEdits, hfLinks, header, footer, hfVariants, doc],
  )
  const hfResolveAt = useCallback(
    (si: number, kind: 'header' | 'footer', variant: HfView) =>
      resolveHf(hfState, si, kind, variant),
    [hfState],
  )
  const hfValueAt = useCallback(
    (si: number, kind: 'header' | 'footer', variant: HfView) =>
      resolveHf(hfState, si, kind, variant).value,
    [hfState],
  )
  const hfLinkedAt = (si: number, kind: 'header' | 'footer', variant: HfView) =>
    hfLinked(hfState, si, kind, variant)
  const lastSectionIdx = Math.max(0, hfSections.length - 1)
  const shownHeader = hfValueAt(0, 'header', headerAreaView)
  const shownFooter = hfValueAt(lastSectionIdx, 'footer', footerAreaView)
  /** images of the strip an edge area shows (logos etc., display-only; floating shapes render separately) */
  const hfImagesOf = (kind: 'header' | 'footer') =>
    hfResolveAt(
      kind === 'header' ? 0 : lastSectionIdx,
      kind,
      kind === 'header' ? headerAreaView : footerAreaView,
    ).images?.filter((img) => !img.floating)
  /**
   * Write an edit made on section `si`'s strip to the part that owns it. `ownerAtOpen`
   * (the owner when the editor opened) refuses a write whose owner moved to an earlier
   * section meanwhile: Link to Previous under an open editor must not overwrite the
   * strip it reconnects to.
   */
  const commitHfAt = (
    si: number,
    kind: 'header' | 'footer',
    variant: HfView,
    next: HeaderFooter,
    ownerAtOpen?: number,
  ): boolean => {
    const target = hfCommitTarget(hfState, si, kind, variant, ownerAtOpen)
    if (!target) return false
    // functional: two commits in one turn (Remove Page Numbers on both strips, an
    // editor exit racing an AI set) must both land
    setSectionHfEdits(
      (m) => withHfEdit({ ...hfState, edits: m }, si, kind, variant, next, ownerAtOpen)?.edits ?? m,
    )
    return true
  }
  /** a floating header picture moved or resized on section `si`'s strip
   *  (hf-float-edit); false when the strip has no part to take it */
  const commitHfPictureAt = (
    si: number,
    kind: 'header' | 'footer',
    variant: HfView,
    drawing: number,
    edit: HfPictureEdit,
  ): boolean => {
    if (!hfCommitTarget(hfState, si, kind, variant)) return false
    setSectionHfEdits(
      (m) =>
        withHfPictureEdit({ ...hfState, edits: m }, si, kind, variant, drawing, edit)?.edits ?? m,
    )
    return true
  }
  /** pending changes outside the body, refreshed with the revision badge (see storyRevisions memo) */
  const storyRevisionsRef = useRef<StoryRevision[]>([])
  const hfStateRef = useRef(hfState)
  hfStateRef.current = hfState
  // live mirrors: an AI turn applies several decisions between renders
  const footnotesLiveRef = useRef(footnotes)
  footnotesLiveRef.current = footnotes
  const endnotesLiveRef = useRef(endnotes)
  endnotesLiveRef.current = endnotes
  /** accept / reject changes in notes, header / footer parts and textboxes; the count applied */
  const applyStoryRevisions = (
    targets: StoryRevision[],
    mode: 'accept' | 'reject',
    all = false,
  ): number => {
    const live = storyRevisionsRef.current
    const picked = targets
      .map((t) => liveStoryRevision(live, t))
      .filter((r): r is StoryRevision => !!r)
    if (picked.length === 0 && !all) return 0
    const locs = (kind: StoryRevision['story']['kind']) =>
      picked.filter((r) => r.story.kind === kind).map((r) => r.story)
    const nextNotes = { footnote: footnotesLiveRef.current, endnote: endnotesLiveRef.current }
    for (const kind of ['footnote', 'endnote'] as const) {
      const mine = locs(kind)
      if (mine.length === 0 && !all) continue
      // Accept All also clears what the models do not show (paragraph marks): every entry replays
      nextNotes[kind] = all
        ? resolveNotes(nextNotes[kind], mine, mode, true).map((n) =>
            n.revisionsResolved?.some((r) => !r.filter)
              ? n
              : { ...n, revisionsResolved: [...(n.revisionsResolved ?? []), { mode }] },
          )
        : resolveNotes(nextNotes[kind], mine, mode)
      ;(kind === 'footnote' ? setFootnotes : setEndnotes)(nextNotes[kind])
      ;(kind === 'footnote' ? footnotesLiveRef : endnotesLiveRef).current = nextNotes[kind]
      setNotesDirty(true)
    }
    let state = hfStateRef.current
    const slots = new Map<string, StoryRevision[]>()
    for (const r of picked) {
      if (!r.story.hf) continue
      const key = `${r.story.hf.section}:${r.story.hf.kind}:${r.story.hf.variant}`
      slots.set(key, [...(slots.get(key) ?? []), r])
    }
    const hfTargets = all
      ? ownHfSlots(state).map((slot) => ({
          ...slot,
          revs: slots.get(`${slot.si}:${slot.kind}:${slot.variant}`) ?? [],
        }))
      : [...slots.values()].map((revs) => {
          const { section: si, kind, variant } = revs[0].story.hf!
          return { si, kind, variant, value: ownHf(state, si, kind, variant)?.value, revs }
        })
    for (const slot of hfTargets) {
      const { si, kind, variant, revs } = slot
      let value = slot.value
      if (!value) continue
      let pending = Object.values(state.edits).includes(value)
      // a strip editor open on this part would commit its pre-resolution runs on
      // exit: drain what was typed into the value first, then drop the editor
      const open = hfEditingRef.current
      const handle = hfEditorRef.current
      if (handle && open && open.kind === kind && open.owner === si) {
        const typed = handle.changed()
        handle.discard()
        if (typed) {
          value = typed
          pending = true
        }
      }
      const next = resolveHfValue(
        value,
        revs.map((r) => r.story),
        mode,
        pending,
        all,
      )
      const target = hfCommitTarget(state, si, kind, variant)
      if (!target) continue
      commitHfAt(si, kind, variant, next)
      state = { ...state, edits: { ...state.edits, [target.key]: next } }
      hfStateRef.current = state
    }
    if (editor) {
      const tr = editor.state.tr.setMeta(TRACK_IGNORE, true)
      const byPos = new Map<number, StoryRevision[]>()
      for (const r of picked) {
        if (r.story.textbox)
          byPos.set(r.story.textbox.pos, [...(byPos.get(r.story.textbox.pos) ?? []), r])
      }
      for (const [pos, revs] of byPos) {
        const node = tr.doc.nodeAt(pos)
        const boxes = node?.attrs?.textboxes as TextboxDisplay[] | null | undefined
        if (!node || !boxes) continue
        tr.setNodeMarkup(pos, undefined, {
          ...node.attrs,
          textboxes: resolveTextboxes(
            boxes,
            revs.map((r) => r.story),
            mode,
          ),
        })
      }
      if (tr.docChanged) editor.view.dispatch(tr)
      // the list a follow-up in the same turn reads must already show the outcome
      storyRevisionsRef.current = [
        ...collectHfRevisions(state),
        ...collectTextboxRevisions(editor.state.doc),
        ...collectNoteRevisions(editor.state.doc, 'footnote', nextNotes.footnote),
        ...collectNoteRevisions(editor.state.doc, 'endnote', nextNotes.endnote),
      ]
    }
    dirtyRef.current = true
    return picked.length
  }
  const setHfLink = (si: number, kind: 'header' | 'footer', variant: HfView, on: boolean) => {
    if (
      on &&
      !window.confirm(t(kind === 'header' ? 'appHfLinkConfirmHeader' : 'appHfLinkConfirmFooter'))
    )
      return
    // the open editor holds the strip being discarded: it must not commit it anywhere
    if (on) hfEditorRef.current?.discard()
    if (!withHfLink(hfState, si, kind, variant, on)) return
    setSectionHfEdits(
      (m) => withHfLink({ ...hfState, edits: m }, si, kind, variant, on)?.edits ?? m,
    )
    setHfLinks((l) => withHfLink({ ...hfState, links: l }, si, kind, variant, on)?.links ?? l)
  }
  const setHfDistance = (si: number, kind: 'header' | 'footer', twips: number) => {
    // `si` indexes the live list; the saved list (what the save rewrites) is matched by its break paragraph
    const live = hfSections[si]
    const saved = live ? sections.findIndex((s) => s.lastBlockIndex === live.lastBlockIndex) : -1
    const cur = (saved >= 0 ? sections[saved].settings : undefined) ?? section
    if (!cur) return
    const next = { ...cur, [kind === 'header' ? 'headerDist' : 'footerDist']: twips }
    if (saved >= 0)
      setSections((prev) => prev.map((s, i) => (i === saved ? { ...s, settings: next } : s)))
    if (sections.length <= 1 || saved < 0 || saved === sections.length - 1) {
      setSection(next)
      setSectionDirty(true)
    } else setSectionsDirty((d) => (d.includes(saved) ? d : [...d, saved]))
  }

  // textbox sub-editors: re-render the ribbon on focus/selection changes and
  // mark the document dirty when their content changes
  useEffect(
    () =>
      subscribeSubEditorState((docChanged) => {
        if (docChanged) dirtyRef.current = true
        forceRender()
      }),
    [],
  )

  useEffect(() => {
    void getDocsHost().getRecentFiles().then(setRecent)
  }, [])

  useEffect(() => {
    if (nativeAgentEnabled) rememberAiPanelOpen('aidocs.showAi', showAi)
  }, [showAi, nativeAgentEnabled])

  useEffect(() => {
    saveLeftPane(leftPane)
  }, [leftPane])

  const spellcheckWasOn = useRef(spellcheckActive)
  const respellKickBusy = useRef(false)
  // bumped by the context menu after Add to Dictionary / a language change:
  // the session checker is updated but existing squiggles only refresh on typing
  const [respellNonce, setRespellNonce] = useState(0)
  const respellNonceSeen = useRef(0)
  // spell-diag trace: squiggle losses in the field are intermittent and
  // platform-bound, so the toggle/kick lifecycle leaves a line in
  // userData/spell-diag.log for support to collect (never breaks the app)
  const spellDiag = (line: string) => {
    try {
      getDocsHost().spellDiag?.(line)
    } catch {
      /* diagnostics only */
    }
  }
  useEffect(() => {
    let cancelRespellKick = () => {}
    localStorage.setItem(SPELLCHECK_KEY, spellcheck ? '1' : '0')
    spellDiag(
      `toggle spellcheck=${spellcheckActive} platform=${navigator.platform} composing=${editor.view.composing}`,
    )
    // setOptions (not a direct DOM write): ProseMirror re-applies editorProps
    // attributes on every updateState, so only the props route sticks
    editor.setOptions({
      editorProps: {
        ...editor.options.editorProps,
        attributes: {
          ...(editor.options.editorProps.attributes as Record<string, string>),
          spellcheck: spellcheckActive ? 'true' : 'false',
        },
      },
    })
    modelSession.current?.setSpellcheck(spellcheckActive)
    // Blink only respells an editable as a consequence of real (trusted)
    // typing of a word-committing character inside it. A retest ruled
    // everything else out pixel by pixel: attribute flips, focus cycles (the
    // first attempt at this fix), script or execCommand edits, fresh DOM
    // nodes, session spellchecker kicks, synthetic clicks and arrow keys —
    // even a typed zero-width space — existing typos stay unmarked. So on the
    // re-enable transition, have the main process type one trusted space at
    // the caret and remove it again by script (a trusted Backspace would work
    // too, but its deletion re-suppresses the caret paragraph's markers).
    // ProseMirror must not see any of it: its DOM observer is paused (no
    // transaction, no history entry, no dirty flag) and a capture-phase key
    // shield keeps its keymap and other key handlers out of the round trip —
    // the same shield also tells us when the keystroke has actually landed.
    const respellRequested = respellNonce !== respellNonceSeen.current
    if (spellcheckActive && (!spellcheckWasOn.current || respellRequested)) {
      let attempts = 0
      // cancel a pending retry/rAF if the effect re-runs (another off/on) or the
      // component unmounts — two overlapping kick chains would each pause the DOM
      // observer and install the key shield, swallowing keystrokes twice
      let cancelled = false
      let rafId = 0
      let retryTimer: ReturnType<typeof setTimeout> | undefined
      cancelRespellKick = () => {
        cancelled = true
        if (rafId) cancelAnimationFrame(rafId)
        if (retryTimer !== undefined) clearTimeout(retryTimer)
      }
      const runKick = () => {
        if (cancelled) return
        const view = modelSession.current?.inputView() ?? editor.view
        const dom = view.dom
        if (!dom?.isConnected) return spellDiag('kick abandoned: editor gone')
        if (!spellcheckActiveRef.current) return spellDiag('kick canceled: toggled off again')
        // a live IME composition (French dead keys, CJK input) or an in-flight
        // kick used to make the re-enable return silently, so existing typos
        // were never re-marked (one "the toggle worked only once" path).
        // Retry for a few seconds instead of dropping the kick.
        if (view.composing || respellKickBusy.current) {
          spellDiag(
            `kick deferred composing=${view.composing} busy=${respellKickBusy.current} attempt=${attempts}`,
          )
          if (attempts++ < 8) retryTimer = setTimeout(runKick, 600)
          else spellDiag('kick gave up after retries')
          return
        }
        respellKickBusy.current = true
        spellDiag('kick start')
        const sub = getActiveSubEditor()
        const prev = document.activeElement as HTMLElement | null
        // the caret can sit pages away from the viewport (last edit position);
        // focusing and typing there scrolls it into view and the toggle
        // "jumps to another page". Pin the scroller
        // for the whole round trip: the reset runs inside the scroll event,
        // before paint, so no jump ever shows.
        const scroller = scrollContainerRef.current
        const pinTop = scroller?.scrollTop ?? 0
        const pinLeft = scroller?.scrollLeft ?? 0
        const pinScroll = () => {
          if (!scroller) return
          if (scroller.scrollTop !== pinTop) scroller.scrollTop = pinTop
          if (scroller.scrollLeft !== pinLeft) scroller.scrollLeft = pinLeft
        }
        scroller?.addEventListener('scroll', pinScroll, true)
        view.focus() // puts the DOM caret where the state says it is
        const sel = window.getSelection()
        // typing over a range would replace it — kick from a caret instead;
        // view.focus() below restores the real selection from PM state after
        if (sel && !sel.isCollapsed) sel.collapseToEnd()
        // the kick inserts exactly one space at the caret; snapshot the caret
        // text node so the scrub can restore it byte-identically
        const caretNode = sel?.anchorNode
        const caretText = caretNode instanceof Text ? caretNode : null
        const caretData = caretText?.data ?? null
        let sawKick = false
        let kickDown = false
        let kickPress = false
        // shield: PM's keymap must not see the kick, and the user's own keys
        // must not mutate the DOM while the observer is paused (the dwell
        // below makes that window user-noticeable on Windows) — swallow them.
        // Exactly one space keydown and the keypress it produces pass (the
        // kick); a later user space would land behind PM's back too
        const shield = (e: KeyboardEvent) => {
          let pass = false
          if (e.key === ' ') {
            if (e.type === 'keydown' && !kickDown) pass = kickDown = true
            else if (e.type === 'keypress' && !kickPress) pass = kickPress = true
          }
          if (pass && e.type === 'keypress') sawKick = true
          else if (!pass) e.preventDefault()
          e.stopPropagation()
        }
        document.addEventListener('keydown', shield, true)
        document.addEventListener('keypress', shield, true)
        const observer = (
          view as unknown as { domObserver: { stop: () => void; start: () => void } }
        ).domObserver
        observer.stop()
        const scrub = () => {
          // caret in a text node: remove exactly the one inserted character.
          // deleteData keeps the node's other spell markers alive — a whole
          // `data` reassignment would wipe the paragraph's fresh squiggles.
          if (caretText && caretData !== null && caretText.data !== caretData) {
            const now = caretText.data
            if (now.length === caretData.length + 1) {
              let i = 0
              while (i < caretData.length && now[i] === caretData[i]) i++
              caretText.deleteData(i, 1)
            }
            if (caretText.data !== caretData) caretText.data = caretData
            return
          }
          // the space landed elsewhere: Blink canonicalizes the insertion point
          // (end of a link, mark boundary, empty paragraph) into a sibling or
          // fresh text node — the caret it left sits right after the space
          if (!sawKick) return
          const after = window.getSelection()
          const node = after?.anchorNode
          if (!(node instanceof Text) || !after || after.anchorOffset === 0) return
          if (node === caretText) return
          const ch = node.data[after.anchorOffset - 1]
          if (ch === ' ' || ch === '\u00a0') node.deleteData(after.anchorOffset - 1, 1)
        }
        void getDocsHost()
          .respellKick()
          .catch(() => undefined)
          .then(async () => {
            try {
              // the IPC can resolve before the input pipeline delivers the
              // keystroke — wait for the shield to see it (or give up quietly:
              // a kick that never landed left nothing to scrub)
              const deadline = Date.now() + 800
              while (!sawKick && Date.now() < deadline) {
                await new Promise((r) => setTimeout(r, 30))
              }
              // Blink respells from an idle task and drops the answer if the text
              // changed meanwhile: scrub behind the task and the checker's reply
              if (sawKick) {
                await new Promise<void>((r) => {
                  if (typeof requestIdleCallback === 'function')
                    requestIdleCallback(() => r(), { timeout: 400 })
                  else setTimeout(r, 250)
                })
                await new Promise((r) => setTimeout(r, /win/i.test(navigator.platform) ? 900 : 150))
              }
              scrub()
            } finally {
              // a throw anywhere above must not leave the DOM observer stopped,
              // the capture-phase key shield swallowing the user's keystrokes,
              // or the busy latch held — any of those outlives the toggle and
              // reads as "spellcheck died for good, even new typing").
              observer.start()
              document.removeEventListener('keydown', shield, true)
              document.removeEventListener('keypress', shield, true)
              respellKickBusy.current = false
              spellDiag(`kick done landed=${sawKick}`)
              // the kick already focused the main editor and collapsed the
              // range, so the selection/textbox-routing/focus resync must run
              // whenever the editor is still live — including a still-mounted
              // re-toggle (cancelled) — or the user is left typing in the body
              // with a dropped selection. Only a detached/destroyed view (where
              // focus would throw) is skipped.
              if (dom.isConnected) {
                view.focus() // resync the DOM selection from PM state
                // ribbon toggle during textbox editing: keep the routing and
                // hand the keyboard back where it was — typing must not replace
                // the box
                if (sub) {
                  setActiveSubEditor(sub)
                  if (prev && prev !== dom) prev.focus({ preventScroll: true })
                }
                // unpin after the focus resync so its selection scroll is caught too
                pinScroll()
              }
              // always drop the pin listener, even on a torn-down round trip
              scroller?.removeEventListener('scroll', pinScroll, true)
            }
          })
      }
      rafId = requestAnimationFrame(runKick)
    }
    spellcheckWasOn.current = spellcheckActive
    respellNonceSeen.current = respellNonce
    return () => cancelRespellKick()
  }, [editor, spellcheck, spellcheckActive, respellNonce])

  // Ctrl/⌘+wheel zoom: Chromium delivers a trackpad pinch as ctrlKey wheel
  // events with small fractional deltas (kept continuous), while a mouse notch
  // steps ten percentage points. Must be non-passive to preventDefault.
  // The viewport point under the cursor is stashed for the zoom layout effect
  // below so the content there stays put (public #238); set only when the zoom
  // actually changes, else a clamped tick would leave a stale anchor behind.
  const zoomAnchorRef = useRef<{ vx: number; vy: number } | null>(null)
  useEffect(() => {
    const zoomWheel = createZoomWheelClassifier()
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return
      if (!(e.target as HTMLElement | null)?.closest?.('.editor-scroll')) return
      e.preventDefault()
      const intent = zoomWheel.feed(e, e.timeStamp)
      if (!intent) return
      const rect = scrollContainerRef.current?.getBoundingClientRect()
      const anchor = rect ? { vx: e.clientX - rect.left, vy: e.clientY - rect.top } : null
      setZoom((z) => {
        const next = nextDocsZoom(z, intent, e.deltaY)
        if (next !== z) zoomAnchorRef.current = anchor
        return next
      })
    }
    window.addEventListener('wheel', onWheel, { passive: false })
    return () => window.removeEventListener('wheel', onWheel)
  }, [])

  // Keep the document point under the anchor (cursor for wheel zoom, viewport
  // center otherwise) fixed across a zoom change. Runs after the zoomed layout
  // is committed, so the page box is read post-zoom and the pre-zoom box is
  // derived from it: CSS zoom scales the box linearly, the top edge is a fixed
  // scroller padding, and `.doc-zoom` is margin-auto centered until it overflows.
  // The pre-zoom scroll offsets come from the last scroll event: a zoom-out can
  // shrink the overflow and clamp them before this effect gets to read them.
  const scrollPosRef = useRef({ left: 0, top: 0 })
  const prevZoomRef = useRef(zoom)

  // ---- protection enforcement (Review > Protect Document) ----
  const editRestriction = protection?.enforced ? protection.edit : null
  /** modify password set but not entered: honor-system write lock, document read-only */
  const writeLocked = !!writeProtection?.hash && !modifyUnlocked
  /** body is read-only (readOnly/forms/comments restriction or write lock) */
  const isProtected =
    doc?.hosted?.readOnly === true ||
    writeLocked ||
    editRestriction === 'readOnly' ||
    editRestriction === 'forms' ||
    editRestriction === 'comments'
  /** comments restriction: body read-only but adding comments stays allowed */
  const commentsAllowed = !writeLocked && editRestriction === 'comments'
  /** trackedChanges restriction: editing allowed, revision recording forced on */
  const trackChangesForced = !writeLocked && editRestriction === 'trackedChanges'

  // the trackedChanges restriction keeps the recorder on (the ribbon toggle is disabled)
  useEffect(() => {
    if (trackChangesForced && !trackChanges) setTrackChanges(true)
  }, [trackChangesForced, trackChanges])

  // Read Mode / Protect Document: the document becomes read-only; Esc leaves Read Mode.
  // A phased open stays editable (the append boundary is guarded by
  // StreamingTailGuardExtension; saves wait for the full content).
  useEffect(() => {
    if (!editor) return
    editor.setEditable(!readMode && !isProtected && !doc?.hosted?.readOnly, false)
    if (!readMode) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setReadMode(false)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [editor, readMode, isProtected, doc?.hosted?.readOnly])

  // Track Changes: the recorder plugin reads its toggle from extension storage
  useEffect(() => {
    if (!editor) return
    const storage = editor.storage.trackChanges as TrackChangesStorage
    storage.enabled = trackChanges
    storage.author = authorName()
    return onAuthorNameChanged(() => {
      storage.author = authorName()
    })
  }, [editor, trackChanges])

  // forms protection locks the body but the form's own checkboxes stay
  // clickable; Read Mode and a still-loading document keep them read-only
  useEffect(() => {
    if (!editor) return
    editor.storage.checkboxToggle.formsFill =
      !writeLocked && editRestriction === 'forms' && !readMode && !docLoading
  }, [editor, writeLocked, editRestriction, readMode, docLoading])

  // outline view (View ▸ Outline View) folds: the plugin draws the ⊕/⊖ handles
  // and hides folded heading rows only while the view mode is outline; leaving
  // the view clears the collapsed set (view state, not document state)
  useEffect(() => {
    if (!editor) return
    editor.commands.setOutlineViewActive(viewMode === 'outline')
  }, [editor, viewMode])

  // window title follows the document, so the OS window list and Switch Window show file names
  useEffect(() => {
    document.title = doc ? doc.fileName : 'GenOffice Docs'
  }, [doc])

  useEffect(() => getDocsHost().onTeardown?.(() => setTornDown(true)), [])

  // keep the native View menu's checkmarks (AI Sidebar / Dark Mode) in sync
  // (the IPC field keeps its historical darkCanvas name)
  useEffect(() => {
    getDocsHost().reportViewMenuState?.({ aiSidebar: showAi, darkCanvas: darkPage })
  }, [showAi, darkPage])

  // Crash-recovery copy: while the document is dirty, push a serialized
  // copy to the main process every 30s; a normal save (or discarding on close) removes
  // it, and reopening the file offers Restore/Discard when a newer copy exists.
  useEffect(() => {
    if (tornDown) return
    const timer = window.setInterval(() => {
      void writeRecoveryCopyImpl(fileCtxRef.current)
    }, 30_000)
    return () => window.clearInterval(timer)
  }, [tornDown])

  // MCP bridge: let an external agent drive this visible editor. Commands arrive
  // from the shell main process and run against the live ctx (refs refresh per render).
  // Recompute the document-level line-height factor while editing:
  // docStyleCss decides it once at parse time, so typing CJK into a blank document
  // kept the Western factor until save/reopen (whole page ~8% shorter than the file).
  useEffect(() => {
    setLiveDocCjk(null)
  }, [doc])
  useEffect(() => {
    if (!editor) return
    const recompute = () => {
      let has = false
      editor.state.doc.descendants((node) => {
        if (has) return false
        if (node.isText && node.text && textHasCjk(node.text)) has = true
        return !has
      })
      setLiveDocCjk(has)
    }
    let timer = 0
    const onUpdate = () => {
      window.clearTimeout(timer)
      timer = window.setTimeout(recompute, 300)
    }
    editor.on('update', onUpdate)
    return () => {
      window.clearTimeout(timer)
      editor.off('update', onUpdate)
    }
  }, [editor])

  // Split pane: keep the read-only bottom copy in sync with the editor (debounced)
  useEffect(() => {
    if (!splitView || !editor) {
      setSplitHtml('')
      return
    }
    const sync = () => setSplitHtml(scriptFontHtml(editor.getHTML()))
    sync()
    let timer = 0
    const onUpdate = () => {
      window.clearTimeout(timer)
      timer = window.setTimeout(sync, 300)
    }
    editor.on('update', onUpdate)
    return () => {
      window.clearTimeout(timer)
      editor.off('update', onUpdate)
    }
  }, [splitView, editor])

  // Mixed-paper menu export: after the preview mounts and renders, the merge export resumes automatically
  const pendingMixedExportRef = useRef<PendingPdfExport | false>(false)
  // deferrals bump this so the effect re-arms even when the preview is already open
  const [pendingExportTick, setPendingExportTick] = useState(0)
  // Print dialog (Word-style preview + range); the pagination preview is its print source
  const [showPrintDialog, setShowPrintDialog] = useState(false)
  const showPrintDialogRef = useRef(false)
  showPrintDialogRef.current = showPrintDialog
  // Chromium is capturing the live .pv-page sheets: Escape / Close must not unmount them
  const [previewExportState, setPreviewExportState] = useState<PreviewExportState>('idle')
  // the dialog auto-opened the pagination preview: close it again with the dialog
  const printAutoOpenedPreviewRef = useRef(false)

  /** App state bundle for the extracted file actions (file-actions.ts); refreshed every render. */
  const htmlFlow = useRef<HtmlFlowFactory | undefined>(undefined)
  const htmlFirstPageFloats = useRef<ModelViewportOptions['firstPageFloats']>(undefined)
  const fileCtxRef = useRef<FileActionContext>(null as unknown as FileActionContext)
  // style-pane previews patch the parsed styles; a font-settle rebuild must keep them
  const liveStylesRef = useRef<{ parsed: ParsedDocFull; styles: Map<string, StyleInfo> } | null>(
    null,
  )
  const htmlPaperSettings = useRef<OutputPaperSettings | null>(null)
  const captureOutputBody = useCallback(
    (
      signal: AbortSignal,
      state?: EditorState,
      dirty = dirtyRef.current,
      purpose: 'html' | 'paged' = 'html',
    ) => {
      const ctx = fileCtxRef.current
      const paper = htmlPaperSettings.current
      const canceled = AbortSignal.any([signal, outputResourcesSignal()])
      const settle = paper
        ? (
            view: EditorView,
            fields: NonNullable<CapturedOutputBody['refreshToc']>,
            blockPlans?: CapturedOutputBody['blockPlans'],
          ) => settleHtmlPaperFields(view, blockPlans ? { ...paper, blockPlans } : paper, fields)
        : undefined
      if (modelOwner) {
        const session = modelSession.current
        if (!session || ctx.editor !== modelOwner.editor)
          throw new DOMException('Document output session is no longer active', 'AbortError')
        return session.captureOutputBody(canceled, state, dirty, purpose, settle)
      }
      const source = htmlFlow.current
      const editor = ctx.editor
      const scroller = scrollContainerRef.current
      const host = editor?.view.dom.closest<HTMLElement>('.page-wrap')
      if (!editor || !state || !ctx.doc || !host || !scroller || !source || !settle)
        throw new Error('Document paper geometry is unavailable')
      return captureModelOutputBody(
        { editor, host, scroller, source, firstPageFloats: htmlFirstPageFloats.current },
        state,
        canceled,
        new Map(),
        { dirty, source: ctx.doc.parsed.blocks },
      ).then((body) => {
        if (purpose === 'paged') return body
        try {
          settle(body.view, body.refreshToc!, body.blockPlans)
          return body
        } catch (error) {
          body.destroy()
          throw error
        }
      })
    },
    [modelOwner],
  )
  fileCtxRef.current = {
    documentForSave: modelOwner
      ? async (state) => (await modelSession.current?.documentForSave(state)) ?? state.doc
      : undefined,
    withForegroundOutput: modelOwner
      ? (operation) => modelSession.current?.runForegroundOutput(operation) ?? operation()
      : undefined,
    getCommittedDocument: () => fileCtxRef.current.doc,
    getLiveContext: () => fileCtxRef.current,
    getHtmlFlow: () => htmlFlow.current,
    captureOutputBody,
    commitDocumentState: (operation) => flushSync(operation),
    reserveInitialLayout: !embedded && useIsolatedLayout ? reserveModelLayoutPort : undefined,
    finishOpeningLayout: () => modelSession.current?.finishOpeningLayout(),
    canPrepareBody: (parsed, openingSections) =>
      !parsed.footnotes.length &&
      !parsed.endnotes.length &&
      !parsed.inks.length &&
      (openingSections ?? readSections(parsed)).every(
        (part) => sectionColumns(part) === 1 && !sectionVertical(part.settings),
      ),
    prepareBody: nativeEditor
      ? ({ source, configure, signal, layout }) => {
          signal.throwIfAborted()
          const owner = new AuthoredEditor(editorExtensions)
          try {
            configure(owner)
            owner.setOptions({ editorProps: nativeEditor.options.editorProps })
            const sourceDocument = owner.schema.nodeFromJSON(source)
            owner.on('update', nativeEditor.options.onUpdate)
            owner.on('focus', nativeEditor.options.onFocus)
            owner.on('selectionUpdate', nativeEditor.options.onSelectionUpdate)
            return {
              editor: owner,
              activate: () => {
                // Layout plugins derive their initial decorations from this
                // document's committed typography and spacing settings.
                const body = new AuthoredDocument(owner, sourceDocument, (accepted) => {
                  if (accepted.some((tr) => tr.docChanged)) {
                    pageLayoutRef.current = null
                    setModelPending(true)
                  }
                  modelSession.current?.refresh(accepted)
                })
                if (!modelOwner) {
                  // React detaches the old EditorContent. Retain a blank
                  // native editor for New and for files using that surface.
                  nativeEditor.view.updateState(
                    EditorState.create({
                      schema: nativeEditor.schema,
                      plugins: nativeEditor.state.plugins,
                    }),
                  )
                }
                setModelPending(true)
                setPageInfo({ current: 1, total: 1 })
                setAuthoredBody({ owner: body, native: false, initialLayout: layout })
              },
              discard: () => owner.destroy(),
            }
          } catch (error) {
            owner.destroy()
            throw error
          }
        }
      : undefined,
    editor,
    doc,
    dirtyRef,
    saveInFlightRef,
    saveIncompleteRef,
    pendingMixedExportRef,
    getPreviewPageRenderer: () => previewPageRenderer.current,
    previewIsStale: () =>
      !!previewSource &&
      (previewSource.document !== fileCtxRef.current.editor?.state.doc ||
        previewSource.dirty !== dirtyRef.current ||
        previewSource.layoutVersion !== fileCtxRef.current.getOutputLayoutVersion?.()),
    bumpPendingExportTick: () => setPendingExportTick((n) => n + 1),
    printAutoOpenedPreviewRef,
    setPreviewExportState,
    isolatedOutput: false,
    reportOutputProgress: (progress) => getDocsHost().reportDocumentOutputProgress?.(progress),
    setShowPrintDialog,
    setStatus,
    setLocalizedStatus: setStatus,
    setRecent,
    setShowAi: (value) => {
      if (nativeAgentEnabled) setShowAi(value)
    },
    setDoc,
    setAiPanelKey,
    setDocCss,
    setDocLoading,
    setReadMode,
    setLargeDocSpellOff,
    setShowPagePreview,
    section,
    sectionDirty,
    sections,
    headerFooterState: hfState,
    sectionsDirty,
    trailingStartType,
    setSection,
    setSections,
    setSectionDirty,
    setSectionsDirty,
    setTrailingStartType,
    pageColor,
    pageColorDirty,
    setPageColor,
    setPageColorDirty,
    header,
    headerDirty,
    footer,
    footerDirty,
    setHeader,
    setHeaderDirty,
    setFooter,
    setFooterDirty,
    hfVariants,
    hfVariantsDirty,
    setHfVariants,
    setHfVariantsDirty,
    sectionHfEdits,
    setSectionHfEdits,
    pageCount: pageInfo.total,
    hfLinks,
    setHfLinks,
    titlePg,
    titlePgDirty,
    evenOddHf,
    evenOddHfDirty,
    setTitlePg,
    setTitlePgDirty,
    setEvenOddHf,
    setEvenOddHfDirty,
    mirrorMargins,
    mirrorMarginsDirty,
    setMirrorMargins,
    setMirrorMarginsDirty,
    pgNumEdit,
    pgNumDirtySections,
    setPgNumEdit,
    setPgNumDirtySections,
    pendingNumbering,
    numberingDirty,
    setPendingNumbering,
    styleUpserts,
    setStyleUpserts,
    defaultFonts,
    setDefaultFonts,
    fontSettingsVersionRef,
    settleFontSettings: async () => {
      await fontSettingsPendingRef.current?.catch(() => {})
      return fileCtxRef.current
    },
    comments,
    commentsDirty,
    setComments,
    setCommentsDirty,
    setShowComments,
    setCommentPanelOpen,
    setCommentPopup,
    setCommentComposing,
    watermark,
    watermarkDirty,
    setWatermark,
    setWatermarkDirty,
    watermarkStyle,
    setWatermarkStyle,
    watermarkPicture,
    setWatermarkPicture,
    inkAnnotations,
    inksDirty,
    setInkAnnotations,
    setInksDirty,
    setInkTool,
    footnotes,
    endnotes,
    notesDirty,
    setFootnotes,
    setEndnotes,
    setNotesDirty,
    sources,
    sourcesDirty,
    setSources,
    setSourcesDirty,
    zoteroDocumentData,
    zoteroDocumentDataDirty,
    setZoteroDocumentData,
    setZoteroDocumentDataDirty,
    themeFonts,
    themeFontsDirty,
    themeColors,
    themeColorsDirty,
    setThemeFonts,
    setThemeFontsDirty,
    setThemeColors,
    setThemeColorsDirty,
    trackChanges,
    setTrackChanges,
    trackRevisionsDirty,
    setTrackRevisionsDirty,
    protection,
    protectionDirty,
    setProtection,
    setProtectionDirty,
    writeProtection,
    writeProtectionDirty,
    setWriteProtection,
    setWriteProtectionDirty,
    removePersonalInfo,
    removePersonalInfoDirty,
    setRemovePersonalInfo,
    setRemovePersonalInfoDirty,
    onWriteProtectionLoaded: (wp) => {
      setModifyUnlocked(!wp?.hash)
      setModifyPwdPrompt(wp?.hash ? { value: '', errorKey: '' } : null)
    },
    setCompareResult,
    promptDocxPassword: (info) =>
      setDocPwdPrompt({ path: info.path, name: info.name, value: '', errorKey: '', busy: false }),
  }

  const loadFile = useCallback(async (result: OpenDocxResult, prepared?: QueuedDocxOpen) => {
    const outcome = await loadFileImpl(fileCtxRef.current, result, prepared)
    // a failed open with no document yet (boot, or the open that superseded the
    // boot open) must land on blank instead of the "Opening…" screen
    if (outcome === 'failed' && !fileCtxRef.current.doc && !getDocsDocumentHost())
      await newFileImpl(fileCtxRef.current)
    return outcome
  }, [])
  const resetFile = useCallback(() => newFileImpl(fileCtxRef.current), [])
  const commitOpenedFile = useCallback(
    async (result: OpenDocxResult) => {
      if (!result) return
      await loadFile(result)
    },
    [loadFile],
  )

  // file renamed externally (renamed in the shell Home list) → sync the save path and title-bar file name (content unchanged)
  useEffect(
    () =>
      getDocsHost().onRenamedDocx(({ oldPath, newPath }) => {
        setDoc((prev) =>
          prev && prev.filePath === oldPath
            ? {
                ...prev,
                filePath: newPath,
                fileName: newPath.split(/[\\/]/).pop() ?? prev.fileName,
              }
            : prev,
        )
      }),
    [],
  )

  useEffect(() => {
    if (!editor) return
    const unsubscribe = getDocsHost().onOpenDocx((result) => {
      void commitOpenedFile(result)
    })
    // With no pending file the window lands directly in the editor on a blank document
    // (the AI panel carries the generate-from-prompt flow). StrictMode runs the mount
    // effect twice but the pending queues can only be consumed once, so the consume
    // Promise lives in a ref and its result is processed only once.
    const consume = () =>
      getDocsHost()
        .consumePendingOpenDocx()
        .then((result) => ({ result }))
    bootPendingRef.current ??= Promise.all([
      queuedOpen ? queuedOpen.then((open) => open ?? consume()) : consume(),
      // Still consume the one-shot new-blank flag so it doesn't leak into the next open
      getDocsHost().consumeNewBlankDoc(),
      getDocsHost().consumeAiDocContent(),
    ])
    void bootPendingRef.current
      .then(async ([open, , aiContent]) => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        const pending = open.result
        // A failed open (corrupt file etc.) falls back to a blank document —
        // otherwise the tab shows "Opening…" forever with only a status-bar
        // line explaining why (github.com/genspark-ai/genoffice issue #102).
        // 'password': the prompt is up; its cancel path lands on blank instead.
        const outcome = pending ? await loadFile(pending, open) : 'canceled'
        if (outcome === 'canceled' && !getDocsDocumentHost()) await resetFile()
        if (aiContent && !pending) {
          // fileCtxRef refreshes per render: wait until resetFile's setDoc landed
          for (let i = 0; i < 100 && !fileCtxRef.current.doc; i++) {
            await new Promise((resolve) => setTimeout(resolve, 20))
          }
          try {
            const outcome = await applyAiDocContentImpl(fileCtxRef.current, aiContent)
            if (aiContent.creationId)
              getDocsHost().reportCreatedDocument({
                creationId: aiContent.creationId,
                outcome: outcome ?? {
                  ok: false,
                  committed: false,
                  pending: true,
                  error: 'The created Word document was not saved',
                  errorCode: 'unavailable',
                },
              })
          } catch (error) {
            if (!aiContent.creationId) throw error
            getDocsHost().reportCreatedDocument({
              creationId: aiContent.creationId,
              outcome: {
                ok: false,
                committed: null,
                pending: true,
                error: error instanceof Error ? error.message : String(error),
                errorCode: 'host_failure',
              },
            })
          }
        }
      })
      // Open failures also land on a blank document, or the tab stays at "Opening…" forever
      .catch((error: unknown) => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        void queuedOpen?.then(
          (open) => open?.layout?.destroy(),
          () => {},
        )
        if (getDocsDocumentHost()) setStatus((t) => t('appOpenFailed', { error: String(error) }))
        if (!getDocsDocumentHost()) void resetFile().catch(() => {})
      })
      .finally(() => setBootComplete(true))
    return unsubscribe
  }, [commitOpenedFile, editor, loadFile, queuedOpen, resetFile])

  const documentActionFailed = useCallback((error: unknown, creating = false) => {
    setStatus((t) =>
      creating
        ? t('appNewFailed', { error: String(error) })
        : t('appOpenFailed', { error: String(error) }),
    )
    return false
  }, [])
  const confirmCurrentDocumentReplace = useCallback(() => {
    const currentEditor = fileCtxRef.current.editor
    return currentEditor && !currentEditor.isDestroyed
      ? getDocsHost().confirmDocumentReplace()
      : Promise.resolve(false)
  }, [])
  const openFile = useCallback(
    () =>
      runGuardedCandidate(
        confirmCurrentDocumentReplace,
        () => getDocsHost().openDocx(),
        commitOpenedFile,
        replacesDocument,
      ).catch(documentActionFailed),
    [commitOpenedFile, documentActionFailed, confirmCurrentDocumentReplace],
  )

  /** new document from the built-in blank template (AI can then generate into it) */
  const newFile = useCallback(
    () =>
      runGuardedDocumentAction(confirmCurrentDocumentReplace, resetFile).catch((error: unknown) =>
        documentActionFailed(error, true),
      ),
    [resetFile, documentActionFailed, confirmCurrentDocumentReplace],
  )

  const openRecent = useCallback(
    (path: string) =>
      runGuardedCandidate(
        confirmCurrentDocumentReplace,
        () => getDocsHost().openDocxPath(path),
        commitOpenedFile,
        replacesDocument,
      ).catch(documentActionFailed),
    [commitOpenedFile, documentActionFailed, confirmCurrentDocumentReplace],
  )

  /** decrypt-and-open retry loop for the password prompt (wrong password stays in the dialog) */
  const submitDocPwd = async () => {
    if (!docPwdPrompt || docPwdPrompt.busy || !docPwdPrompt.value) return
    setDocPwdPrompt({ ...docPwdPrompt, busy: true, errorKey: '' })
    const res = await getDocsHost().openDocxDecrypt(docPwdPrompt.path, docPwdPrompt.value)
    if (res.ok) {
      // Open deferred the replace guard for the encrypted file (see
      // replacesDocument); it runs once, here, now that a real document exists.
      // Declining keeps both the prompt and the current document.
      if (!(await getDocsHost().confirmDocumentReplace())) {
        setDocPwdPrompt((current) => (current ? { ...current, busy: false } : current))
        return
      }
      setDocPwdPrompt(null)
      await commitOpenedFile(res.result)
      return
    }
    setDocPwdPrompt({
      ...docPwdPrompt,
      value: res.reason === 'wrong-password' ? '' : docPwdPrompt.value,
      busy: false,
      errorKey: res.reason === 'wrong-password' ? 'appDocPwdWrong' : 'appDocPwdUnsupported',
    })
  }

  const cancelDocPwd = () => {
    setDocPwdPrompt(null)
    // canceling a boot-time open leaves no document: land on blank, not "Opening…"
    if (!fileCtxRef.current.doc) void resetFile()
  }

  /** apply the diff the Protect Document dialog produced (undefined field = unchanged) */
  const applyProtectDialog = async (result: ProtectDialogResult) => {
    setShowProtectDialog(false)
    let changed = false
    if (result.openPassword !== undefined) {
      const cur = fileCtxRef.current.doc
      const res = await getDocsHost().setDocPassword(cur?.filePath ?? null, result.openPassword)
      if (res.ok) {
        setDoc((d) => (d ? { ...d, encrypted: !!result.openPassword } : d))
        // the on-disk file only changes on the next save
        dirtyRef.current = true
        changed = true
      }
    }
    if (result.writeProtection !== undefined) {
      setWriteProtection(result.writeProtection)
      setWriteProtectionDirty(true)
      // the user set (or removed) the modify password themselves: never lock them out
      setModifyUnlocked(true)
      dirtyRef.current = true
      changed = true
    }
    if (result.protection !== undefined) {
      setProtection(result.protection)
      setProtectionDirty(true)
      dirtyRef.current = true
      changed = true
    }
    if (result.removePersonalInfo !== undefined) {
      setRemovePersonalInfo(result.removePersonalInfo)
      setRemovePersonalInfoDirty(true)
      dirtyRef.current = true
      changed = true
    }
    if (changed) setStatus((t) => t('appProtectUpdated'))
  }

  /** modify-password prompt (write-protected document): verify, or fall back to read-only */
  const submitModifyPwd = async () => {
    if (!modifyPwdPrompt || !writeProtection) return
    if (await verifyProtectionPassword(modifyPwdPrompt.value, writeProtection)) {
      setModifyUnlocked(true)
      setModifyPwdPrompt(null)
    } else {
      setModifyPwdPrompt({ value: '', errorKey: 'appDocPwdWrong' })
    }
  }

  const save = useCallback(
    (saveAs: boolean, auto = false) => saveImpl(fileCtxRef.current, saveAs, auto),
    [],
  )

  // ---- Mailings: the data source and the merge ----

  /** the recipient list the user picked; null until they pick one */
  const [mergeSource, setMergeSource] = useState<MergeDataSource | null>(null)

  /** open the file dialog and read the recipient list the user chose */
  const pickMergeDataSource = useCallback(async () => {
    const result = await getDocsHost().pickMergeDataSource()
    if (!result) return
    if (!result.ok) {
      setStatus(result.error)
      return
    }
    setMergeSource(result.source)
    setStatus((t) =>
      t('appMergeSourceLoaded', {
        name: result.source.name,
        n: result.source.records.length,
      }),
    )
  }, [])

  /** build the merged documents and write them where the user says */
  const mergeMailings = useCallback(
    async (request: MailMergeRequest): Promise<MailMergeResponse> => {
      try {
        const files = await buildMailMergeFiles(fileCtxRef.current, request)
        if (files.length === 0) return { ok: false, error: t('appMergeNothingToWrite') }
        const written = await getDocsHost().writeMergeOutput({
          mode: request.mode,
          files: files.map((file) => ({
            name: file.name,
            data: file.bytes.buffer.slice(
              file.bytes.byteOffset,
              file.bytes.byteOffset + file.bytes.byteLength,
            ) as ArrayBuffer,
          })),
        })
        if (written.ok) {
          setStatus((t) => t('appMergeWritten', { n: written.count ?? files.length }))
        }
        return written
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
    [],
  )

  /**
   * The reader asked the model for a name on a document that already has one.
   *
   * The stem is a proposal for the Save As dialog, never a rename: the dialog
   * is where the reader confirms, and moving a file that may be open elsewhere
   * or synced is not ours to do quietly.
   */
  const nameWithAi = useCallback(async () => {
    if (!nativeAgentEnabled) {
      requestAgentAction('name_document', '', { operationId: 'name_document', parameters: {} })
      return
    }
    const proposed = await suggestedSaveAsName(fileCtxRef.current, agentUi!.suggestFileName)
    if (!proposed) return
    await saveImpl(fileCtxRef.current, true, false, proposed)
  }, [nativeAgentEnabled, requestAgentAction, agentUi])

  // inserting a section break needs one save for the new section to take effect; the
  // flag is consumed in the render after state commit, guaranteeing the save closure
  // sees the latest sectionsDirty/trailingStartType
  const pendingSectionSaveRef = useRef(false)
  useEffect(() => {
    if (pendingSectionSaveRef.current && doc?.filePath) {
      pendingSectionSaveRef.current = false
      void save(false, true)
    }
  })

  /**
   * Insert a section break: the new break paragraph takes a copy of the current
   * section's sectPr (content before the break keeps the original
   * section's settings); "continuous" is written to the following section's (the
   * original current section sectPr's) w:type.
   */
  /**
   * A section's sectPr as save would write it now: unsaved Layout-tab / AI edits
   * applied on top of the parsed XML (a break copies this, not the stale file bytes).
   */
  const effectiveSectPrXml = (idx: number): string | null => {
    const sec = sections[idx]
    if (!sec) return null
    if (sec.pendingBreak) return sec.sectPrXml
    const isLast = idx === sections.length - 1
    let xml = sec.sectPrXml
    if (isLast ? sectionDirty : sectionsDirty.includes(idx)) {
      xml = applySectionSettings(xml, (isLast && section) || sec.settings)
      xml = applyTitlePg(xml, isLast ? titlePg : sec.titlePg)
    } else if (isLast && titlePgDirty) {
      xml = applyTitlePg(xml, titlePg)
    }
    if (isLast ? pgNumEdit !== null : pgNumDirtySections.includes(idx)) {
      const pg = isLast ? pgNumEdit : { fmt: sec.pageNumberFmt, start: sec.pageNumberStart }
      xml = applyPageNumType(xml, pg?.fmt, pg?.start)
    }
    return xml
  }

  const insertSectionBreak = useCallback(
    (
      type: SectionInfo['startType'],
      afterBlockIndex?: number,
      // the AI tool's own section mirror (fresh between renders) and the sectPr copy it chose
      ai?: { sectPr: string; sections: SectionInfo[] },
    ) => {
      if (!editor || !doc) return
      const pmDoc = editor.state.doc
      const live = ai?.sections ?? sections
      // an explicit block (AI tool) targets that block's section instead of the cursor's
      const targetSection =
        afterBlockIndex === undefined
          ? activeSection
          : sectionIndexAtBlock(pmDoc, live, Math.max(afterBlockIndex, 0))
      const target = live[targetSection]
      const sectPrCopy =
        ai?.sectPr ||
        effectiveSectPrXml(targetSection) ||
        applySectionSettings(
          '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>',
          section ?? sections[0]?.settings ?? DEFAULT_SECTION,
        )
      const genXml = `<w:p><w:pPr>${sectPrCopy}</w:pPr></w:p>`
      // an unsaved section's sectPr lives in its own break paragraph: write the
      // type there before the copy goes in (the copy carries the same XML)
      const pendingXml = target?.pendingBreak ? applySectionStartType(target.sectPrXml, type) : null
      if (pendingXml) patchPendingSectPr(editor, live, targetSection, pendingXml)
      const { $head } = editor.state.selection
      let pos = $head.depth > 0 ? $head.after(1) : $head.pos
      if (afterBlockIndex !== undefined) {
        pos = 0
        for (let i = 0; i <= afterBlockIndex && i < pmDoc.childCount; i++)
          pos += pmDoc.child(i).nodeSize
      }
      const pendingBreakId = crypto.randomUUID()
      const inserted = editor
        .chain()
        .focus()
        .insertContentAt(pos, {
          type: 'docProtected',
          attrs: {
            blockType: 'passthrough',
            label: 'Section break paragraph',
            previewText: '',
            genXml,
            pendingSectionId: pendingBreakId,
          },
        })
        .run()
      if (!inserted) return
      // the section after the break is terminated by the "original current section sectPr",
      // whose w:type decides how the new section starts: always write the chosen type back
      // (including a nextPage reset, so a leftover continuous from the original section doesn't linger)
      if (pendingXml) {
        setSections((prev) =>
          prev.map((s, i) =>
            i === targetSection ? { ...s, startType: type, sectPrXml: pendingXml } : s,
          ),
        )
      } else if (live.length === 0 || targetSection === live.length - 1) {
        setTrailingStartType(type)
      } else {
        setSections((prev) =>
          prev.map((s, i) => (i === targetSection ? { ...s, startType: type } : s)),
        )
        setSectionsDirty((d) => (d.includes(targetSection) ? d : [...d, targetSection]))
      }
      const labels: Record<SectionInfo['startType'], string> = {
        nextPage: t('appBreakNextPage'),
        continuous: t('appBreakContinuous'),
        evenPage: t('appBreakEvenPage'),
        oddPage: t('appBreakOddPage'),
        // parse-only start type (single-column: acts like next page); the UI never inserts it
        nextColumn: t('appBreakNextPage'),
      }
      if (doc.filePath) {
        pendingSectionSaveRef.current = true
        setStatus((t) => t('appSectionBreakInserted', { type: labels[type] }))
      } else {
        setStatus((t) => t('appSectionBreakPending'))
      }
      return pendingBreakId
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps -- effectiveSectPrXml is rebuilt per render from the state listed here
    [
      editor,
      doc,
      sections,
      activeSection,
      section,
      sectionDirty,
      sectionsDirty,
      titlePg,
      titlePgDirty,
      pgNumEdit,
      pgNumDirtySections,
    ],
  )
  const insertSectionBreakRef = useRef(insertSectionBreak)
  insertSectionBreakRef.current = insertSectionBreak

  // ---- List numbering: restart numbering / new lists reuse document definitions (numbering.xml write-back) ----

  /** Floor of numIds allocated within the same render cycle (prevents double allocation before setState commits) */
  const numIdFloorRef = useRef(0)

  /** Allocate an unused numId (above parsed definitions + pending appends + this cycle's allocations) */
  /** App state bundle for the extracted numbering actions (numbering-actions.ts); refreshed every render. */
  const numberingCtxRef = useRef<NumberingContext>(null as unknown as NumberingContext)
  numberingCtxRef.current = {
    editor,
    doc,
    pendingNumbering,
    setPendingNumbering,
    numIdFloorRef,
    setStatus,
    linkStyle: (styleId, numId, ilvl) =>
      setStyleUpserts((prev) => ({
        ...prev,
        [styleId]: {
          ...(prev[styleId] ?? { styleId }),
          styleId,
          pPr: { ...(prev[styleId]?.pPr ?? {}), numPr: { numId, ilvl } },
        },
      })),
  }

  const createCustomListDef = useCallback(
    (levels: CustomNumberingLevel[]) => createCustomListDefImpl(numberingCtxRef.current, levels),
    [],
  )
  const allocateListNumId = useCallback(
    (kind: 'bullet' | 'ordered') => allocateListNumIdImpl(numberingCtxRef.current, kind),
    [],
  )
  const restartNumbering = useCallback(() => restartNumberingImpl(numberingCtxRef.current), [])
  const continueNumbering = useCallback(() => continueNumberingImpl(numberingCtxRef.current), [])

  /** which list dialog is open (ribbon galleries and the right-click menu open them) */
  const [listDialog, setListDialog] = useState<ListDialogKind | null>(null)
  const [listRecentsEpoch, setListRecentsEpoch] = useState(0)
  const recentLists = useMemo(
    () => ({
      bullets: recentListPresets('bullets'),
      numbers: recentListPresets('numbers'),
      multi: recentListPresets('multi'),
    }),
    // recomputed after every pick
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [listRecentsEpoch],
  )
  const documentLists = useMemo(() => {
    if (!doc) return undefined
    const defs = new Map(doc.parsed.numbering)
    for (const d of pendingNumbering.newDefs) {
      const overlay = (
        editor?.storage.listNumbering as { defs?: Map<string, NumberingDef> } | undefined
      )?.defs?.get(d.numId)
      if (overlay) defs.set(d.numId, overlay)
    }
    return documentListPresets(defs.values())
  }, [doc, pendingNumbering.newDefs, editor])
  const applyDefinedList = useCallback(
    (levels: CustomNumberingLevel[], kind: 'bullets' | 'numbers' | 'multi') => {
      if (!editor) return
      const numId = createCustomListDefImpl(numberingCtxRef.current, levels)
      if (!numId) return
      rememberListPreset(kind, levels)
      setListRecentsEpoch((n) => n + 1)
      const ilvl = editor.isActive('docListItem')
        ? Number(editor.getAttributes('docListItem').ilvl) || 0
        : 0
      editor
        .chain()
        .focus()
        .setNode('docListItem', {
          kind: levels[0]?.numFmt === 'bullet' ? 'bullet' : 'ordered',
          numId,
          ilvl,
        })
        .run()
      setListDialog(null)
    },
    [editor],
  )
  const changeListLevel = useCallback(
    (ilvl: number) => {
      if (editor) changeListLevelImpl(editor, ilvl)
    },
    [editor],
  )
  const listTarget = listDialog ? currentListTargetImpl(numberingCtxRef.current) : null

  // typed "- " / "1. " lists get real numbering definitions, like the ribbon buttons
  useEffect(() => {
    if (!editor) return
    const storage = editor.storage.autocorrect
    storage.hooks = {
      bulletNumId: () => allocateListNumId('bullet'),
      numberedNumId: (numFmt, pattern, start) => {
        const levels = numberPresetLevels(numFmt, pattern)
        if (start > 1) levels[0] = { ...levels[0], start }
        return createCustomListDef(levels)
      },
    }
    return () => {
      storage.hooks = null
    }
  }, [editor, allocateListNumId, createCustomListDef])

  // ---- Inline fields: insertion and F9 update (cached results recomputed locally) ----

  const fieldValue = useCallback(
    (instr: string): string => {
      const kw = instr.trim().split(/\s+/)[0]?.toUpperCase()
      const now = new Date()
      switch (kw) {
        case 'DATE':
        case 'CREATEDATE':
        case 'SAVEDATE':
          return now.toLocaleDateString('zh-CN')
        case 'TIME':
          return now.toLocaleTimeString('zh-CN', { hour: '2-digit', minute: '2-digit' })
        case 'NUMPAGES':
          return String(pageInfo.total)
        case 'PAGE':
          return String(pageInfo.current)
        case 'FILENAME':
          return doc?.fileName ?? ''
        case 'MERGEFIELD': {
          // a merge field shows its name in guillemets until the merge fills it
          const name = mergeFieldName(instr)
          return name ? placeholderText(name) : ''
        }
        default:
          return ''
      }
    },
    [pageInfo, doc],
  )

  const insertField = useCallback(
    (instr: string) => {
      if (!editor) return
      const value = fieldValue(instr) || ' '
      editor
        .chain()
        .focus()
        .insertContent({
          type: 'text',
          text: value,
          marks: [{ type: 'instrField', attrs: { instr } }],
        })
        .unsetMark('instrField')
        .run()
      setStatus((t) => t('appFieldInserted', { instr }))
    },
    [editor, fieldValue],
  )

  /** F9: recompute all inline field caches (PAGE/NUMPAGES/date-time/file name); REF/TOC are recomputed when Word opens the file */
  const updateFields = useCallback(() => {
    if (!editor) return
    const { state, view } = editor
    const { tr, count } = refreshFieldValues(state, fieldValue)
    if (!count) {
      setStatus((t) => t('appNoFieldsToUpdate'))
      return
    }
    view.dispatch(tr)
    setStatus((t) => t('appFieldsUpdated', { n: count }))
  }, [editor, fieldValue])

  // editorRef: lets the handlePaste closure (the useEditor config exists before the instance) reach the instance
  useEffect(() => {
    editorRef.current = editor
    zoteroControllerRef.current = null
  }, [editor])

  useEffect(
    () =>
      getDocsHost().onZoteroRequest(async (request) => {
        try {
          const activeEditor = editorRef.current
          if (!activeEditor) throw new Error('No active GenOffice document')
          const controller =
            zoteroControllerRef.current ??
            new ZoteroDocumentController(activeEditor, {
              get: () => zoteroDocumentDataRef.current,
              set: (value) => {
                setZoteroDocumentData(value)
                setZoteroDocumentDataDirty(true)
              },
            })
          zoteroControllerRef.current = controller
          const result = await controller.handle(request)
          getDocsHost().respondToZotero({ requestId: request.requestId, ok: true, result })
        } catch (error) {
          getDocsHost().respondToZotero({
            requestId: request.requestId,
            ok: false,
            error: error instanceof Error ? error.message : String(error),
          })
        }
      }),
    [setZoteroDocumentData],
  )

  useEffect(() => {
    if (!editor) return
    const fill = () => {
      const before = editor.state
      const transaction = assignMissingListIds(before, allocateListNumId)
      if (!transaction) return
      editor.view.dispatch(transaction)
      carryDocSeen(editor, before.doc)
    }
    editor.on('update', fill)
    return () => {
      editor.off('update', fill)
    }
  }, [editor, allocateListNumId])

  /** Open the page-number-format dialog (initial value = the cursor section's pgNumType) */
  const openPgNumModal = useCallback(() => {
    const sec = sections[Math.min(activeSection, sections.length - 1)]
    setPgNumModal({
      fmt: sec?.pageNumberFmt ?? 'decimal',
      start: sec?.pageNumberStart !== undefined ? String(sec.pageNumberStart) : '',
    })
  }, [sections, activeSection])

  /** Apply the page-number format to the cursor's section: final section via SaveOptions.pgNumType, others rewrite their sectPr */
  const applyPgNumFormat = useCallback(() => {
    if (!pgNumModal) return
    const fmt = pgNumModal.fmt === 'decimal' ? undefined : pgNumModal.fmt
    const start =
      pgNumModal.start.trim() === '' ? undefined : Math.max(0, parseInt(pgNumModal.start, 10) || 0)
    const idx = sections.length > 0 ? Math.min(activeSection, sections.length - 1) : -1
    if (idx >= 0) {
      setSections((prev) =>
        prev.map((s, i) => (i === idx ? { ...s, pageNumberFmt: fmt, pageNumberStart: start } : s)),
      )
    }
    if (idx < 0 || idx === sections.length - 1) {
      setPgNumEdit({
        ...(fmt !== undefined ? { fmt } : {}),
        ...(start !== undefined ? { start } : {}),
      })
    } else {
      setPgNumDirtySections((d) => (d.includes(idx) ? d : [...d, idx]))
    }
    setPgNumModal(null)
    setStatus((t) => t('appPgNumFormatSet'))
  }, [pgNumModal, sections, activeSection])

  const exportPdf = useCallback(
    (outPath?: string) => exportPdfImpl(fileCtxRef.current, outPath),
    [],
  )
  const exportHtml = useCallback(
    (outPath?: string) => exportHtmlImpl(fileCtxRef.current, outPath),
    [],
  )
  const exportMarkdown = useCallback(
    (outPath?: string) => exportMarkdownImpl(fileCtxRef.current, outPath),
    [],
  )
  const exportImages = useCallback(() => exportImagesImpl(fileCtxRef.current), [])
  const printDoc = useCallback(() => printDocImpl(fileCtxRef.current), [])
  const showPreview = useCallback(() => openPagePreview(fileCtxRef.current), [])

  const outputRun = useRef<AbortController | null>(null)
  const [outputProgress, setOutputProgress] = useState<{
    intent: DocsOutputIntent
    progress: DocsOutputProgress
  } | null>(null)
  const [pdfPreview, setPdfPreview] = useState<{ bytes: Uint8Array; generation: number }>()
  useEffect(() => () => outputRun.current?.abort(), [])

  const runOutput = useCallback(
    async (intent: DocsOutputIntent): Promise<boolean> => {
      const ctx = fileCtxRef.current
      if (getDocsDocumentHost()?.capabilities?.export === false) return false
      const document = ctx.doc
      if (!document || !canOutputDocument(ctx) || outputRun.current) return false
      const host = getDocsOutputHost()
      const generation = currentDocGeneration()
      const controller = new AbortController()
      const { signal } = controller
      outputRun.current = controller
      try {
        if (intent === 'previewPdf' && !embedded) {
          if (isPhasedContentPending())
            setOutputProgress({ intent, progress: { stage: 'prepare' } })
          return await openPagePreview(ctx)
        }
        if (!host || (host.supports && !(await host.supports(intent)))) {
          if (intent === 'previewPdf') {
            showToast(t('appPreviewUnavailable'), 'error')
            return false
          }
          return await {
            pdf: exportPdf,
            html: exportHtml,
            md: exportMarkdown,
            images: exportImages,
          }[intent]()
        }
        if (generation !== currentDocGeneration()) return false
        signal.throwIfAborted()
        const format = intent === 'previewPdf' ? 'pdf' : intent
        const selection = { format, name: document.fileName }
        const target = intent === 'previewPdf' ? undefined : await host.select(selection)
        if (target === null || generation !== currentDocGeneration()) return false
        signal.throwIfAborted()
        setPdfPreview(undefined)
        setShowPagePreview(false)
        let pageCount = 0
        const report = (progress: DocsOutputProgress) => {
          if (progress.total !== undefined) pageCount = progress.total
          if (!signal.aborted) setOutputProgress({ intent, progress })
        }
        report({ stage: 'prepare' })
        await waitForFullContent()
        signal.throwIfAborted()
        const live = fileCtxRef.current
        if (generation !== currentDocGeneration() || !canOutputDocument(live)) return false
        let snapshot: ReturnType<typeof buildDocBytes> | undefined
        const capture = () => {
          window.dispatchEvent(new Event('ai-docs-commit-tables'))
          snapshot = buildDocBytes(fileCtxRef.current, undefined, signal)
        }
        if (live.commitDocumentState) live.commitDocumentState(capture)
        else capture()
        const bytes = await snapshot
        signal.throwIfAborted()
        if (!bytes || generation !== currentDocGeneration()) return false
        const data = bytes.buffer.slice(
          bytes.byteOffset,
          bytes.byteOffset + bytes.byteLength,
        ) as ArrayBuffer
        const result = await host.run(
          {
            ...selection,
            id: crypto.randomUUID(),
            target,
            document: data,
            revisionDisplay,
          },
          report,
          signal,
        )
        if (signal.aborted || generation !== currentDocGeneration()) return false
        if (!result.ok) throw new Error(result.error ?? t('appPreviewUnavailable'))
        if (intent === 'previewPdf') {
          if (!result.previewPresented) {
            if (!result.preview?.byteLength) throw new Error(t('appPreviewUnavailable'))
            setPdfPreview({ bytes: result.preview, generation })
          }
        } else {
          const path = result.path ?? ''
          const key = {
            pdf: 'appExportedPdf',
            md: 'appExportedMarkdown',
            html: 'appExportedHtml',
          } as const
          const message =
            format === 'images'
              ? t('appExportImagesDone', { count: result.pages ?? pageCount, dir: path })
              : t(key[format], { path })
          const missingMedia = result.imagesDropped
            ? ` ${t('appExportMarkdownImagesDropped', { count: result.imagesDropped })}`
            : ''
          showToast(message + missingMedia)
        }
        return true
      } catch (error) {
        if (!signal.aborted) {
          const key = (
            {
              pdf: 'appExportPdfFailed',
              previewPdf: 'appExportPdfFailed',
              images: 'appExportImagesFailed',
              md: 'appExportMarkdownFailed',
              html: 'appExportHtmlFailed',
            } as const
          )[intent]
          showToast(
            t(key, { error: error instanceof Error ? error.message : String(error) }),
            'error',
          )
        }
        return false
      } finally {
        outputRun.current = null
        if (!signal.aborted) setOutputProgress(null)
      }
    },
    [
      embedded,
      exportHtml,
      exportImages,
      exportMarkdown,
      exportPdf,
      revisionDisplay,
      setShowPagePreview,
    ],
  )

  // for real-device verification: trigger export directly via CDP (same as __pageDebug)
  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__exportPdf = exportPdf
    ;(window as unknown as Record<string, unknown>).__exportImages = exportImages
    ;(window as unknown as Record<string, unknown>).__openPagePreview = showPreview
    ;(window as unknown as Record<string, unknown>).__setRevisionDisplay = (
      mode: RevisionDisplayMode,
    ) => setRevisionDisplay(mode)
  }, [exportPdf, exportImages, showPreview])

  // Headless export mode (--headless-export): this renderer lives in a hidden
  // window which renders the captured document to the destination supplied by its host.
  const headlessExportStartedRef = useRef(false)
  useEffect(() => {
    if (headlessExportStartedRef.current) return
    headlessExportStartedRef.current = true
    void (async () => {
      const target = await getDocsHost().consumeHeadlessExport()
      if (!target) return
      if (target.revisionDisplay) setRevisionDisplay(target.revisionDisplay)
      getDocsHost().reportDocumentOutputProgress?.({ stage: 'prepare' })
      const pagedOutput = target.format === 'pdf' || target.format === 'images'
      let imagesDropped: number | undefined
      const report = await runHeadlessDocumentExport(
        target.outPath,
        // A failed open falls back to an untitled blank document (filePath
        // null); exporting that would hand the CLI a blank PDF and call it
        // success, so only a document that came from disk counts as ready.
        () => {
          const doc = fileCtxRef.current.doc
          return {
            opened: typeof doc?.filePath === 'string' && !doc.parsed.extras.openingSections,
            failed: doc?.filePath === null,
            pageCutSignature: pagedOutput
              ? pageCutSignature(pageLayoutRef.current?.cuts ?? [])
              : undefined,
          }
        },
        (outPath) => {
          const ctx: FileActionContext = {
            ...fileCtxRef.current,
            isolatedOutput: true,
            reportDroppedOutputImages: (count) => {
              imagesDropped = count
            },
          }
          if (target.format === 'images') return exportImagesImpl(ctx)
          if (target.format === 'html') return exportHtmlImpl(ctx, outPath)
          if (target.format === 'md') return exportMarkdownImpl(ctx, outPath)
          return exportPdfImpl(ctx, outPath)
        },
      )
      getDocsHost().headlessExportDone({ ...report, imagesDropped })
    })()
  }, [exportPdf, exportHtml, exportImages, exportMarkdown])

  useEffect(() => {
    const pending = pendingMixedExportRef.current
    if (pending === false) return
    if (!showPagePreview) {
      // preview dismissed while the export was parked: settle as canceled
      pendingMixedExportRef.current = false
      pending.resolve(false)
      setStatus((t) => t('appExportPdfCanceled'))
      return
    }
    // Large output bodies can still be waiting for their fonts or images.
    // Resume only after React has committed the complete set of preview sheets.
    if (!previewReady) return
    pendingMixedExportRef.current = false
    void pending.resume().then((ok) => {
      if (pending.closePreview && !showPrintDialogRef.current) setShowPagePreview(false)
      pending.resolve(ok)
    })
  }, [showPagePreview, previewReady, pendingExportTick, setShowPagePreview])

  const previewFailed = (error: unknown) => {
    const pending = pendingMixedExportRef.current
    pendingMixedExportRef.current = false
    if (pending) pending.resolve(false)
    printAutoOpenedPreviewRef.current = false
    setShowPrintDialog(false)
    setShowPagePreview(false)
    setStatus((t) => t(pending ? 'appExportPdfFailed' : 'appPrintFailed', { error: String(error) }))
  }

  const closePrintDialog = useCallback(() => {
    if (activePrintCapture()) return
    setShowPrintDialog(false)
    if (printAutoOpenedPreviewRef.current) {
      printAutoOpenedPreviewRef.current = false
      setShowPagePreview(false)
    }
  }, [setShowPagePreview])

  // ---- References: footnotes / endnotes ----

  const [notePrompt, setNotePrompt] = useState<NotePrompt | null>(null)

  /** App state bundle for the extracted review actions (review-actions.ts); refreshed every render. */
  const reviewCtxRef = useRef<ReviewContext>(null as unknown as ReviewContext)
  reviewCtxRef.current = {
    editor,
    doc,
    dirtyRef,
    setStatus,
    notePrompt,
    setNotePrompt,
    footnotes,
    endnotes,
    setFootnotes,
    setEndnotes,
    setNotesDirty,
    // a getter into the live mirror, not a render-time reference: AI tool
    // calls run several review actions between renders, and each one must
    // see the previous write (setComments replaces the array)
    get comments() {
      return commentsLiveRef.current
    },
    setComments,
    setCommentsDirty,
    setCommentComposing,
    setShowComments,
    setCommentFocus,
    setInkAnnotations,
    setInksDirty,
    setCompareResult,
    get revisionFilter() {
      return revisionFilterRef.current
    },
    showRevision: (target) => showRevision(target),
    storyRevisions: () => storyRevisionsRef.current,
    applyStoryRevisions: (targets, mode, all) => applyStoryRevisions(targets, mode, all),
    currentStoryRevision: () =>
      storyRevisionsRef.current.find((r) => r.story.id === lastStoryRef.current) ?? null,
  }

  const insertNote = useCallback((kind: 'footnote' | 'endnote') => {
    setNotePrompt({ kind })
  }, [])

  const editNote = useCallback((kind: 'footnote' | 'endnote', id: string) => {
    setNotePrompt({ kind, id })
  }, [])

  const submitNote = useCallback((text: string) => submitNoteImpl(reviewCtxRef.current, text), [])

  const deleteNote = useCallback(
    (kind: 'footnote' | 'endnote', id: string) => deleteNoteImpl(reviewCtxRef.current, kind, id),
    [],
  )

  // Word: body shading of resolved threads is hidden
  useEffect(() => {
    if (!editor) return
    const done = new Set(comments.filter((c) => c.done).map((c) => c.id))
    editor.view.dispatch(editor.state.tr.setMeta(resolvedCommentsPluginKey, done))
  }, [editor, comments])

  const cancelNewComment = useCallback(() => cancelNewCommentImpl(reviewCtxRef.current), [])
  const startNewComment = useCallback(() => startNewCommentImpl(reviewCtxRef.current), [])
  /**
   * Capture the range now, while the menu still knows what was selected: the
   * dialog takes seconds to answer and a click elsewhere would otherwise move
   * the span the reader asked to withhold.
   */
  const startRedaction = useCallback(() => {
    if (!editor) return
    const { from, to } = editor.state.selection
    if (from === to) return
    setRedactTarget({
      from,
      to,
      seed: editor.state.doc.textBetween(from, to, ' ').trim().slice(0, 24),
    })
  }, [editor])

  /**
   * Stop withholding whatever the selection carries.
   *
   * The command reads the selection itself and clears the mark across it, so
   * the same selection the menu decided on is the one that gets cleaned: the
   * menu closes before this runs, but closing a menu does not move a caret.
   * No dialog, because there is nothing to ask — the words were never replaced,
   * so there is no label to revise and nothing to confirm.
   */
  const clearRedaction = useCallback(() => {
    if (!editor) return
    editor.commands.unsetRedaction()
  }, [editor])

  const submitNewComment = useCallback(
    (text: string, image?: CommentImage) => submitNewCommentImpl(reviewCtxRef.current, text, image),
    [],
  )
  const replyToComment = useCallback(
    (parentId: string, text: string) => replyToCommentImpl(reviewCtxRef.current, parentId, text),
    [],
  )
  const editComment = useCallback(
    (id: string, text: string) => editCommentImpl(reviewCtxRef.current, id, text),
    [],
  )
  const resolveComment = useCallback(
    (id: string, done: boolean) => resolveCommentImpl(reviewCtxRef.current, id, done),
    [],
  )
  const deleteComment = useCallback((id: string) => deleteCommentImpl(reviewCtxRef.current, id), [])
  const handleRevision = useCallback(
    (action: 'accept' | 'reject', scope: RevisionScope) =>
      handleRevisionImpl(reviewCtxRef.current, action, scope),
    [],
  )
  const handleRevisionRange = useCallback(
    (action: 'accept' | 'reject', target: RevisionRange) =>
      handleRevisionRangeImpl(reviewCtxRef.current, action, target),
    [],
  )
  // Word: navigating onto a change hidden by the current view shows All
  // Markup; the view switch must commit before the scroll can find the text
  const showRevision = useCallback(
    (target: RevisionRange) => {
      if (!editor) return
      const show = target.story
        ? () => showStoryRevisionRef.current(target as StoryRevision)
        : () => {
            setActiveStoryId(null)
            selectRevision(editor, target)
          }
      if (revisionHiddenIn(revisionDisplayRef.current, target)) {
        setRevisionDisplay('all')
        window.setTimeout(show, 0)
      } else show()
    },
    [editor],
  )
  /** the change outside the body Next / Previous last opened: the pane highlights it, Accept Next takes it */
  const [activeStoryId, setActiveStoryIdState] = useState<string | null>(null)
  const lastStoryRef = useRef<string | null>(null)
  const setActiveStoryId = (id: string | null) => {
    lastStoryRef.current = id
    setActiveStoryIdState(id)
  }
  // Word opens the story the change lives in: the note's reference is selected and
  // its entry flashed, the header / footer strip opens for editing, a textbox's
  // anchor paragraph is selected (the box is drawn beside it)
  const showStoryRevision = (target: StoryRevision) => {
    if (!editor) return
    const { story } = target
    if (story.hf) {
      const { section: si, kind } = story.hf
      // the edge areas are the first section's first-page header and the last
      // section's last-page footer; any other strip sits in a page gap
      const last = Math.max(0, hfStateRef.current.sections.length - 1)
      const edge = kind === 'header' ? si === 0 : si === last
      const strip = edge
        ? null
        : document.querySelector<HTMLElement>(
            `.page-gap-hf.page-hf-${kind}[data-hf-section="${si}"]`,
          )
      if (strip) startGapHfEditRef.current(strip)
      else if (edge) openHfEditorRef.current(kind)
      setActiveStoryId(story.id)
      return
    }
    if (target.from >= 0 && target.from <= editor.state.doc.content.size) {
      const tr = editor.state.tr
      tr.setSelection(TextSelection.near(tr.doc.resolve(target.from), 1))
      tr.scrollIntoView()
      tr.setMeta(TRACK_IGNORE, true)
      editor.view.dispatch(tr)
      editor.view.focus()
    }
    // after the dispatch: the selection listener clears the cursor on body moves
    setActiveStoryId(story.id)
    if (story.noteId) {
      window.setTimeout(() => {
        const row = document.querySelector<HTMLElement>(
          `.page-gap-note[data-note-id="${CSS.escape(story.noteId!)}"]`,
        )
        if (!row) return
        row.scrollIntoView({ block: 'nearest' })
        row.classList.add('rev-target')
        window.setTimeout(() => row.classList.remove('rev-target'), 1500)
      }, 50)
    }
  }
  const showStoryRevisionRef = useRef(showStoryRevision)
  showStoryRevisionRef.current = showStoryRevision
  const addInk = useCallback(
    (annotation: InkAnnotation) => addInkImpl(reviewCtxRef.current, annotation),
    [],
  )
  const removeInks = useCallback((ids: string[]) => removeInksImpl(reviewCtxRef.current, ids), [])
  const clearInks = useCallback(() => clearInksImpl(reviewCtxRef.current), [])
  const compareWithFile = useCallback(() => compareWithFileImpl(reviewCtxRef.current), [])

  // the ribbon's revision badge walks every block: paced with the word count below
  const [revisionRanges, setRevisionRanges] = useState<RevisionRange[]>([])
  // open comment threads add the markup column right of the paper: width-fit
  // zoom must count it or the canvas overflows the pane
  // (Simple Markup collapses threads to glyphs inside the page margin: no column)
  // body revision balloons keep the column even while the Comments panel hosts the threads
  const markupExtra = useMemo(() => {
    if (revisionDisplay === 'simple') return 0
    const commentCards = commentsUi.cards && comments.some((c) => !c.parentId && !c.done)
    const revKinds = balloonsActive ? balloonRevKinds(balloonMode) : null
    const revBalloons =
      !!revKinds &&
      revisionRanges.some((r) => {
        const k = balloonKindOf(r.kind)
        return k != null && revKinds.has(k)
      })
    return (revBalloons ? tcOptions.balloonWidth : 0) + (commentCards ? COMMENT_AREA_W : 0)
  }, [
    comments,
    revisionRanges,
    commentsUi.cards,
    revisionDisplay,
    balloonMode,
    balloonsActive,
    tcOptions.balloonWidth,
  ])
  // inline comment tags ([initials N]) read the thread list through the decoration state
  useLayoutEffect(() => {
    setInlineComments(comments)
    if (editor && balloonMode === 'inline')
      editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false))
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [comments])
  const layoutComments = balloonMode === 'inline' ? comments : undefined

  /** Uncapped width-fit ratio (%) from the scroller's measured size */
  const rawFitWidth = useCallback(() => {
    if (!section) return null
    const scroller = document.querySelector('.editor-scroll')
    if (!scroller) return null
    return ((scroller.clientWidth - 48) / (twipsToPx(section.pageWidth) + markupExtra)) * 100
  }, [section, markupExtra])

  /** Last auto-fit: if current zoom still equals its value → "fit mode", re-fit on size changes */
  const lastFitRef = useRef<{ mode: ZoomFitMode; value: number } | null>(null)
  const zoomLiveRef = useRef(zoom)
  useEffect(() => {
    zoomLiveRef.current = zoom
  }, [zoom])

  /** Word's page-width / text-width / whole-page zoom: the zoom ratio for the current window size */
  const fitZoomFor = useCallback(
    (mode: ZoomFitMode): number | null => {
      if (!section) return null
      const scroller = document.querySelector('.editor-scroll')
      if (!scroller) return null
      const pad = 48
      const wFit =
        ((scroller.clientWidth - pad) / (twipsToPx(section.pageWidth) + markupExtra)) * 100
      const hFit = ((scroller.clientHeight - pad) / twipsToPx(section.pageHeight)) * 100
      const textW = twipsToPx(section.pageWidth - section.marginLeft - section.marginRight)
      const tFit = ((scroller.clientWidth - pad) / (textW + markupExtra)) * 100
      if (mode === 'multi') {
        // Word: a whole page tall and as many across as fit, never fewer than two
        const slotW = twipsToPx(section.pageWidth) + markupExtra
        const byHeight = clampDocsZoom(Math.floor(hFit))
        if (multipageColumns(scroller.clientWidth, slotW, byHeight) >= 2) return byHeight
        return clampDocsZoom(Math.floor(multipageZoomForColumns(scroller.clientWidth, slotW, 2)))
      }
      // whole page = the entire page visible, so it must fit both dimensions;
      // floor, not round: rounding up would push the page past the pane edge
      const next = mode === 'width' ? wFit : mode === 'text' ? tFit : Math.min(wFit, hFit)
      return clampDocsZoom(Math.floor(next))
    },
    [section, markupExtra],
  )
  // Word: Multiple Pages turns the side-by-side arrangement on and it stays
  // through later zooming (a manual zoom-out alone keeps the single column);
  // One Page / Page Width / Text Width turn it off
  const [multipageMode, setMultipageMode] = useState(false)
  /** fit without touching the arrangement: the resize follow-up / overflow clamp below */
  const refitZoom = useCallback(
    (mode: ZoomFitMode) => {
      const applied = fitZoomFor(mode)
      if (applied == null) return
      lastFitRef.current = { mode, value: applied }
      setZoom(applied)
    },
    [fitZoomFor],
  )
  const zoomFit = useCallback(
    (mode: ZoomFitMode) => {
      setMultipageMode(mode === 'multi')
      refitZoom(mode)
    },
    [refitZoom],
  )

  // On scroller size changes (window/AI-dock/nav-pane toggles): follow with a
  // re-fit while in fit mode, and clamp any manual zoom back down to width-fit
  // whenever the page no longer fits horizontally — the canvas must never
  // overflow the pane on a resize (same contract as the slides stage). A manual
  // zoom smaller than fit is left alone.
  useEffect(() => {
    const el = document.querySelector('.editor-scroll')
    if (!doc || !el) return
    let lastWidth = -1
    const ro = new ResizeObserver(() => {
      const raw = rawFitWidth()
      if (raw == null) return
      const widthChanged = el.clientWidth !== lastWidth
      lastWidth = el.clientWidth
      const lf = lastFitRef.current
      if (lf != null && Math.abs(zoomLiveRef.current - lf.value) <= 0.5) {
        refitZoom(lf.mode) // fit mode: follow the container in the user's chosen fit
        return
      }
      // The overflow test uses the uncapped ratio: a manual zoom that still
      // fits (or is smaller than fit) is the user's choice and must be kept.
      // A height-only change (a classic horizontal scrollbar appearing for the
      // zoomed-in page) must not clamp a zoom the user just chose.
      if (!widthChanged || zoomLiveRef.current <= raw + 0.5) return
      refitZoom('width')
    })
    ro.observe(el)
    return () => ro.disconnect()
  }, [doc, refitZoom, rawFitWidth])

  // markup column appearing/disappearing changes the canvas width without a
  // pane resize: apply the same follow/clamp rules as the ResizeObserver above
  useEffect(() => {
    if (!doc) return
    const raw = rawFitWidth()
    if (raw == null) return
    const lf = lastFitRef.current
    if (lf != null && Math.abs(zoomLiveRef.current - lf.value) <= 0.5) refitZoom(lf.mode)
    else if (zoomLiveRef.current > raw + 0.5) refitZoom('width')
  }, [doc, markupExtra, rawFitWidth, refitZoom])

  // Read Mode opens at 1:1 — the same page size as the Page Preview — and the
  // user's zoom / fit mode is restored on exit (wheel zoom still works inside).
  // Layout effect: it must snapshot/restore before the ResizeObserver reacts to
  // the .read-mode chrome toggling (RO callbacks fire at layout time, after
  // layout effects but before passive effects), or zoomFit would rewrite
  // lastFitRef first; zoomLiveRef is synced here for the same reason.
  const preReadZoomRef = useRef<{
    zoom: number
    fit: { mode: ZoomFitMode; value: number } | null
  } | null>(null)
  useLayoutEffect(() => {
    if (readMode) {
      preReadZoomRef.current = { zoom: zoomLiveRef.current, fit: lastFitRef.current }
      lastFitRef.current = null
      zoomLiveRef.current = 100
      setZoom(100)
    } else if (preReadZoomRef.current) {
      const prev = preReadZoomRef.current
      preReadZoomRef.current = null
      lastFitRef.current = prev.fit
      zoomLiveRef.current = prev.zoom
      setZoom(prev.zoom)
    }
  }, [readMode])

  // note paragraph metrics per pStyle + direct spacing (notes without either use Normal/docDefaults)
  const noteStyleOf = useMemo(() => {
    const cache = new Map<string, ReturnType<typeof resolveNoteStyle>>()
    return (note?: Pick<NoteInfo, 'styleId' | 'spacing' | 'richParas'>) => {
      const runStyle = noteRunStyle(note?.richParas)
      const key = `${note?.styleId ?? ''}|${JSON.stringify(note?.spacing ?? null)}|${runStyle.fontFamily ?? ''}|${runStyle.sizeHalfPoints ?? ''}`
      let v = cache.get(key)
      if (!v) {
        v = doc
          ? { ...resolveNoteStyle(doc.parsed, note?.styleId, note?.spacing), ...runStyle }
          : {}
        cache.set(key, v)
      }
      return v
    }
  }, [doc])

  // per-note render metrics: resolved style line height/size plus the entry's
  // height at the renderers' exact styles (DOM wrap truth; the char-width
  // estimate stays as the DOM-less fallback and the parity runner's model)
  const noteRenderInfoOf = useMemo(() => {
    const cache = new Map<
      string,
      { height: number; lineHeightPx: number; fontSizePt: number; fontFamily?: string }
    >()
    return (
      fn: NoteInfo | undefined,
      no: number,
      sec: SectionSettings,
      kind: NoteKind,
    ): { height: number; lineHeightPx: number; fontSizePt: number; fontFamily?: string } => {
      const contentW = twipsToPx(sec.pageWidth - sec.marginLeft - sec.marginRight)
      const key = `${kind}|${fn?.id ?? ''}|${no}|${Math.round(contentW)}|${fn?.styleId ?? ''}|${fn?.text ?? ''}|${revisionDisplay}`
      let v = cache.get(key)
      if (!v) {
        const style = noteStyleOf(fn)
        const { lineHeightPx, fontSizePt, fontFamily } = noteRowMetrics(style, sec.docGrid)
        const richParas = noteRunsInView(revisionDisplay, fn?.richParas)
        const height =
          measureNoteHeightDom(
            {
              no,
              text: fn?.text ?? '',
              ...(richParas ? { richParas } : {}),
              ...(fn?.noRefMark ? { noRefMark: true as const } : {}),
            },
            kind,
            contentW,
            lineHeightPx,
            fontSizePt,
            fontFamily,
          ) ??
          estimateFootnoteHeight(fn?.text ?? '', contentW, sec.docGrid, undefined, style, richParas)
        v = { height, lineHeightPx, fontSizePt, ...(fontFamily ? { fontFamily } : {}) }
        cache.set(key, v)
      }
      return v
    }
    // note-list deps only reset the cache (keys carry the note text, but
    // formatting-only edits keep it — a fresh map re-measures them)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [footnotes, endnotes, noteStyleOf, revisionDisplay])

  // the numbers the body shows right now: inserting or deleting a note renumbers
  // its in-text marks in document order, and the note areas must say the same
  const noteMarkNumbers = useMemo(() => {
    const out = new Map<string, number>()
    editorRef.current?.state.doc.descendants((node) => {
      if (node.type.name !== 'docNoteRef') return true
      const key = `${node.attrs.kind}:${node.attrs.id}`
      if (!out.has(key)) out.set(key, Number(node.attrs.num))
      return false
    })
    return out
    // the lists change whenever marks are added or removed
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [footnotes, endnotes, doc])

  // display number of a note: the mark in the body, else the engine's body-order
  // numbering (numStart / eachSect applied), else the list position
  const noteNo = useCallback(
    (kind: 'footnote' | 'endnote', id: string, index: number): number =>
      noteMarkNumbers.get(`${kind}:${id}`) ??
      doc?.parsed.noteNumbers?.[`${kind}:${id}`] ??
      index + 1,
    [noteMarkNumbers, doc],
  )

  // page-bottom heights (px) reserved for footnote references inside a block, one per
  // reference in run order, measured with the marker the page will draw
  const footnoteBandsOf = useCallback(
    (b: Block): Array<{ heightPx: number }> => {
      const runs = blockNoteScanRuns(b)
      if (runs.length === 0 || footnotes.length === 0) return []
      const noOf = new Map(footnotes.map((f, i) => [f.id, noteNo('footnote', f.id, i)]))
      const bands: Array<{ heightPx: number }> = []
      for (const run of runs) {
        if (run.noteRef?.kind !== 'footnote') continue
        const sec =
          sections.find((s) => (b.docxIndex ?? 0) <= s.lastBlockIndex)?.settings ?? section
        if (!sec) continue
        const fn = footnotes.find((f) => f.id === run.noteRef!.id)
        bands.push({
          heightPx: noteRenderInfoOf(fn, noOf.get(run.noteRef!.id) ?? 0, sec, 'footnote').height,
        })
      }
      // the once-per-page separator is charged by the pagination engine, not per block
      return bands
    },
    [footnotes, sections, section, noteRenderInfoOf, noteNo],
  )

  // typed w:docGrid line pitch (pt) when every section shares one; null = no snapping
  const gridPitchPt = useMemo(() => docGridPitchPt(sections), [sections])
  // mixed grids: .doc-page keeps the first typed pitch as the inheritance
  // fallback (floats/notes/web view); print blocks get per-section overrides
  // via sectionGridPitchSpecs on the layout channel
  const mixedGridPitchPt = useMemo(() => {
    if (gridPitchPt != null) return null
    for (const s of sections) {
      const p = sectionGridPitchPt(s)
      if (p != null) return p
    }
    return null
  }, [sections, gridPitchPt])

  // w:docGrid charSpace character grid: uniform per-character letter-spacing
  // delta (pt); mixed docs deliver it per block via sectionCharSpaceSpecs
  const charSpacePt = useMemo(() => docCharSpacePt(sections), [sections])
  // balanceSingleByteDoubleByteWidth: single-byte characters get half the delta
  const balancedGrid = doc?.parsed.balanceDbcsSpacing === true

  // page color: Word lays out one extra blank Normal paragraph under section 1's header
  const hfPhantom = useMemo(
    () => (doc && pageColor ? hfPhantomSpec(doc.parsed) : null),
    [doc, pageColor],
  )

  // compatibilityMode < 15: header wrapTopAndBottom bands clamp to the page top (hfStripGeom)
  const legacyBands = (doc?.parsed.compatibilityMode ?? 0) < 15
  // single-section header/footer push-down: body top = max(marginTop, headerDist + header height)
  const singleHfPx = useMemo((): SectionHfHeights => {
    if (!section) return { headerPx: 0, footerPx: 0 }
    const contentW = twipsToPx(section.pageWidth - section.marginLeft - section.marginRight)
    // live titlePg: the first page draws the live first-page variant (pageHfOf),
    // so its reserved heights track the live state, not the parsed parts
    return hfVariantHeightsPx(
      (kind, variant) => hfLayoutResolved(kind, hfResolveAt(0, kind, variant), hfPhantom),
      () => contentW,
      hfStripGeom(section, legacyBands),
      titlePg,
      evenOddHf,
    )
    // hfMeasureEpoch: re-measure once the doc-scoped styles have committed
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [section, hfResolveAt, hfPhantom, titlePg, evenOddHf, legacyBands, hfMeasureEpoch])
  const effTopSingle = section ? effectiveTopPx(section, singleHfPx.headerPx) : 0
  const effBottomSingle = section ? effectiveBottomPx(section, singleHfPx.footerPx) : 0
  const canvasSection = sections[0]?.settings ?? section
  const canvasBox = canvasSection ? sectionPageBox(canvasSection) : null
  // the canvas's first page draws the variant pageHfOf picks for it (titlePg
  // first page, else the even variant when its number is even): its body
  // starts under that strip, as the preview slicer already assumes
  const firstPageHeaderPx = useMemo(
    (): number =>
      hfVariantReservedPx(
        singleHfPx,
        hfVariantOf(titlePg, true, evenOddHf, sections[0]?.pageNumberStart ?? 1),
      ).headerPx,
    [singleHfPx, titlePg, evenOddHf, sections],
  )
  const canvasTop = section ? canvasContentTopPx(sections, section, firstPageHeaderPx) : 0
  // trailing paper padding belongs to the last page, which draws the default footer
  const canvasBottom = canvasSection ? effectiveBottomPx(canvasSection, singleHfPx.footerPx) : 0

  const singleVariantGeom = useMemo(
    () => ({
      ...(section ? singleVariantGeomOf(section, singleHfPx) : {}),
      ...(sections[0]?.pageNumberStart !== undefined
        ? { pageNumberStart: sections[0].pageNumberStart }
        : {}),
    }),
    [section, singleHfPx, sections],
  )

  // multi-section: estimated heights of each section's header/footer variants (capacity per section)
  const hfHeightsOf = useCallback(
    (secs: SectionInfo[]): SectionHfHeights[] => {
      // pending section breaks make `secs` differ from the saved list: resolve against them
      const liveState: HfSectionState = { ...hfState, sections: secs }
      return sectionHfHeights(
        secs,
        (i, kind, variant) =>
          hfLayoutResolved(kind, resolveHf(liveState, i, kind, variant), hfPhantom),
        { titlePg, evenOddHf, legacyBands },
      )
    },
    // hfMeasureEpoch: re-measure once the doc-scoped styles have committed
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [hfState, hfPhantom, titlePg, evenOddHf, legacyBands, hfMeasureEpoch],
  )

  // paragraphs without w:pStyle take the default paragraph style's constraints (widowControl off in Normal)
  const defaultParaStyle = useMemo(
    () =>
      doc
        ? [...doc.parsed.styles.values()].find((s) => s.type === 'paragraph' && s.isDefault)
        : undefined,
    [doc],
  )
  // pagination-constraint injection: docxIndex → parse-layer semantics (keepNext/keepLines/widow/table-row flags).
  // DOM measurement only has geometry; these constraints decide page cut points (no orphan headings / unbreakable lines / repeated table headers).
  const blockByDocxIndex = useMemo(() => {
    const m = new Map<number, Block>()
    for (const b of doc?.parsed.blocks ?? [])
      if (b.docxIndex !== null && !m.has(b.docxIndex)) m.set(b.docxIndex, b)
    return m
  }, [doc])
  const blockMetaOf = useCallback(
    (docxIndex: number): BlockMeta | undefined => {
      const b = blockByDocxIndex.get(docxIndex)
      if (!b) return undefined
      if (b.type === 'table') {
        // notes referenced inside cells reserve their page-bottom area like a
        // paragraph's: the slicer charges them to the rows holding the marks
        const fnBands = footnoteBandsOf(b)
        const fnExtra = fnBands.reduce((s, band) => s + band.heightPx, 0)
        const styleKeepNext = (id: string) => doc?.parsed.styles.get(id)?.display?.keepNext === true
        const xml = b.originalXml ?? ''
        const flagged =
          /tblHeader|cantSplit|keepNext|<w:trHeight\b/.test(xml) ||
          [...xml.matchAll(/<w:pStyle w:val="([^"]+)"/g)].some((m) => styleKeepNext(m[1]))
        const modern = (doc?.parsed.compatibilityMode ?? 0) >= 15
        if (!flagged && fnExtra === 0 && !modern) return undefined
        const cellWidowOff =
          modern &&
          tableWidowOff(
            xml,
            defaultParaStyle?.display?.widowControl ?? doc?.parsed.docDefaults?.widowControl,
            (id) => doc?.parsed.styles.get(id)?.display?.widowControl,
          )
        return {
          ...(flagged ? { tableRowFlags: tableRowFlags(xml, styleKeepNext) } : {}),
          ...(modern ? { modernTableHeaders: true } : {}),
          ...(cellWidowOff ? { cellWidowOff: true } : {}),
          ...(fnExtra > 0 ? { footnoteExtraPx: fnExtra, footnoteBands: fnBands } : {}),
        }
      }
      const styleOf = (id: string | undefined) =>
        (id ? doc?.parsed.styles.get(id) : defaultParaStyle)?.display
      const flags = b.format
        ? paraPaginationMeta(b.format)
        : imageParaPaginationMeta(b.originalXml, styleOf, doc?.parsed.docDefaults)
      const fnBands = footnoteBandsOf(b)
      const fnExtra = fnBands.reduce((s, band) => s + band.heightPx, 0)
      const modern = (doc?.parsed.compatibilityMode ?? 0) >= 15
      if (!flags && fnExtra === 0 && !modern) return undefined
      return {
        ...flags,
        ...(modern ? { modernAnchorFloats: true } : {}),
        ...(fnExtra > 0 ? { footnoteExtraPx: fnExtra, footnoteBands: fnBands } : {}),
      }
    },
    [doc, blockByDocxIndex, defaultParaStyle, footnoteBandsOf],
  )
  // shadow BlockPlan inputs (I9): the model-side twin of the measureBlocks scrape
  const planProps = useMemo(
    () => (doc ? planPropsOf(doc.parsed, sections, revisionDisplay === 'original') : null),
    [doc, sections, revisionDisplay],
  )
  // the BlockPlan of the current editor state keyed by rendered element; built
  // per measure so a transaction between passes cannot leave it stale
  const blockPlans = useCallback(
    (view = editor?.view): PlanOf | undefined =>
      view && planProps
        ? planByElement(view.state.doc, view, planProps, floatShiftsOf(view.state))
        : undefined,
    [editor, planProps],
  )

  // per-page footnote collection: the page of the referencing block → that page's footnote entries (number/text/estimated height)
  const pageFootnotesOf = useCallback(
    (blocks: BlockBox[], slices: PageSlice[]): PageNoteItem[][] => {
      const out: PageNoteItem[][] = slices.map(() => [])
      if (!doc || footnotes.length === 0 || !section) return out
      const noOf = new Map(footnotes.map((f, i) => [f.id, noteNo('footnote', f.id, i)]))
      for (const b of blocks) {
        if (b.docxIndex === undefined) continue
        const pb = blockByDocxIndex.get(b.docxIndex)
        if (!pb) continue
        const ids = blockNoteScanRuns(pb)
          .filter((r) => r.noteRef?.kind === 'footnote')
          .map((r) => r.noteRef!.id)
        if (ids.length === 0) continue
        const blockPage = pageOfY(slices, b.top)
        const sec = sections.find((s) => b.docxIndex! <= s.lastBlockIndex)?.settings ?? section
        for (let ri = 0; ri < ids.length; ri++) {
          const id = ids[ri]
          const fn = footnotes.find((f) => f.id === id)
          if (!fn) continue
          // notes go to the page holding their reference line (a split
          // paragraph spreads its notes like Word); marker offsets were
          // resolved into noteBands (run order) by applyBlockMeta
          const band = b.noteBands?.length === ids.length ? b.noteBands[ri] : undefined
          const page = band
            ? pageOfY(slices, b.top + (b.spaceBeforePx ?? 0) + band.offset)
            : blockPage
          const info = noteRenderInfoOf(fn, noOf.get(id) ?? 0, sec, 'footnote')
          const richParas = noteRunsInView(revisionDisplay, fn.richParas)
          out[page]?.push({
            no: noOf.get(id) ?? 0,
            id,
            text: fn.text,
            ...(richParas ? { richParas } : {}),
            ...(fn.noRefMark ? { noRefMark: true as const } : {}),
            height: info.height,
            lineHeightPx: info.lineHeightPx,
            fontSizePt: info.fontSizePt,
            ...(info.fontFamily ? { fontFamily: info.fontFamily } : {}),
          })
        }
      }
      return out
    },
    [
      doc,
      blockByDocxIndex,
      footnotes,
      sections,
      section,
      noteRenderInfoOf,
      noteNo,
      revisionDisplay,
    ],
  )

  // endnote-area entries (placed together at the document end, shared by pagination preview and page slicing): height measured with the final section's content width
  const endnoteItems = useMemo<PageNoteItem[]>(() => {
    if (!section || endnotes.length === 0) return []
    const sec = sections[sections.length - 1]?.settings ?? section
    return endnotes.map((n, i) => {
      const no = noteNo('endnote', n.id, i)
      const info = noteRenderInfoOf(n, no, sec, 'endnote')
      const richParas = noteRunsInView(revisionDisplay, n.richParas)
      return {
        no,
        id: n.id,
        text: n.text,
        ...(richParas ? { richParas } : {}),
        ...(n.noRefMark ? { noRefMark: true as const } : {}),
        height: info.height,
        lineHeightPx: info.lineHeightPx,
        fontSizePt: info.fontSizePt,
        ...(info.fontFamily ? { fontFamily: info.fontFamily } : {}),
      }
    })
  }, [endnotes, sections, section, noteRenderInfoOf, noteNo, revisionDisplay])

  // canvas column mode:
  //  - 'uniform': every section shares one equal-width multi-column spec (and is LTR) —
  //    whole-page CSS multicol renders it (browser splits paragraphs across columns natively)
  //  - 'mixed': some multi-column section coexists with other specs (or RTL columns) —
  //    per-block column-layout decorations paint the engine's regions (block granularity)
  //  - 'none': no multi-column sections.
  // equalWidth="0" (unequal local layout columns) is not modeled, matching the engine's scope
  const colMode = useMemo<'none' | 'uniform' | 'mixed'>(() => {
    if (sections.length === 0) return 'none'
    if (!sections.some((s) => sectionColumns(s) > 1)) return 'none'
    const g0 = sectionColGeom(sections[0])
    const uniform =
      !sections.some(sectionBidi) &&
      // a same-count nextColumn boundary advances a column and a continuous one
      // balances the closed columns mid-page — whole-page CSS multicol can't
      // paint either, so such documents go through mixed mode
      !sections.some(
        (s, i) => i > 0 && (s.startType === 'nextColumn' || s.startType === 'continuous'),
      ) &&
      sections.every((s) => {
        const g = sectionColGeom(s)
        return (
          g.cols === g0.cols &&
          g.cols > 1 &&
          g.equalWidth &&
          Math.abs(g.colWidthPx - g0.colWidthPx) < 0.5 &&
          Math.abs(g.gapPx - g0.gapPx) < 0.5
        )
      })
    return uniform ? 'uniform' : 'mixed'
  }, [sections])

  // uniform-mode geometry for the whole-page CSS multicol path / measuring width swap
  const colFlow = useMemo(
    () => (colMode === 'uniform' ? sectionColGeom(sections[0]) : null),
    [colMode, sections],
  )

  // sectPr w:vAlign pages carry visual block translates (vAlignShiftSpecs), so
  // measurement must neutralize them exactly like mixed-column translates
  const hasVAlign = useMemo(
    () => sections.some((s) => s.settings.vAlign === 'center' || s.settings.vAlign === 'bottom'),
    [sections],
  )
  // vertical-text sections (verticalTextSpecs) ride the same translate channel
  const hasVertical = useMemo(() => sections.some((s) => sectionVertical(s.settings)), [sections])

  // single-flow measuring state for the columned canvas: uniform mode temporarily drops
  // the CSS columns and sets the width to the column width; mixed mode neutralizes the
  // per-block translates/gap compression (widths stay — line boxes must reflect column
  // wrapping). Either way DOM measurement yields 1-D coordinates matching the engine's
  // column flow (synchronous layout round-trip, no visible flicker)
  const measureSingleFlow = useCallback(
    function run<T>(pm: HTMLElement, fn: () => T): T {
      if (
        (colMode === 'none' && !hasVAlign && !hasVertical && !mirrorMargins) ||
        viewMode !== 'print'
      )
        return fn()
      pm.classList.add('measuring-columns')
      try {
        return fn()
      } finally {
        pm.classList.remove('measuring-columns')
      }
    },
    [colMode, hasVAlign, hasVertical, mirrorMargins, viewMode],
  )

  // column-flow geometry gate: when the canvas column layout is inactive, measure as full-width single flow; the geometry must drop cols to match
  const colGeomsFor = useCallback(
    (geoms: SectionGeom[]): SectionGeom[] => {
      if (colMode !== 'none' && viewMode === 'print') return geoms
      for (const g of geoms) if (g.cols) g.cols = undefined
      return geoms
    },
    [colMode, viewMode],
  )

  useLayoutEffect(
    () => () => {
      modelSession.current?.destroy()
      modelSession.current = null
      pageLayoutRef.current = null
    },
    [modelOwner],
  )
  const modelPresentation = useMemo(() => {
    if (!editor) return
    const { nodeViews, markViews } = editor.extensionManager
    return { nodeViews, markViews }
  }, [editor])
  useLayoutEffect(() => {
    const host = modelHost.current
    const scroller = scrollContainerRef.current
    const sourceEditor = editor
    htmlFlow.current = undefined
    htmlFirstPageFloats.current = undefined
    if (!sourceEditor || !scroller || !doc || !section || !planProps) return
    const paperGeometry = () => {
      const hfHeights = hfSections.length ? hfHeightsOf(hfSections) : [singleHfPx]
      const geoms = hfSections.length
        ? colGeomsFor(sectionGeoms(hfSections, hfHeights, evenOddHf))
        : [
            {
              contentHeight: twipsToPx(section.pageHeight) - effTopSingle - effBottomSingle,
              forceBreak: false,
              ...singleVariantGeom,
            },
          ]
      return { hfHeights, geoms }
    }
    const blockFacts = new Map<number, ReturnType<typeof blockMetaOf>>()
    const measuredMeta = (index: number) => {
      if (!blockFacts.has(index)) blockFacts.set(index, blockMetaOf(index))
      return blockFacts.get(index)
    }
    const buildSourceData = (state: EditorState) => ({
      doc: state.doc,
      plans: buildBlockPlan(state.doc, planProps, floatShiftsOf(state)),
      marginTopPx: canvasTop,
      hasVertical,
      metaOf: measuredMeta,
    })
    const revisionData = new WeakMap<EditorState, ReturnType<typeof buildSourceData>>()
    type SourceData = Omit<ReturnType<typeof buildSourceData>, 'plans'> & {
      plans: Pick<ReadonlyMap<EditorState['doc'], BlockPlan>, 'get'>
    }
    const revisedGridPlans = new WeakMap<EditorState['doc'], BlockPlan>()
    const plansByDocument = new WeakMap<EditorState['doc'], SourceData>()
    const sourceData = (state: EditorState, grid?: TableGridEdit) => {
      const existing = revisionData.get(state)
      if (existing) return existing
      const base = grid && plansByDocument.get(grid.previous)
      const before = grid && base?.plans.get(grid.previous.child(grid.index))
      if (grid && base && before) {
        const node = state.doc.child(grid.index)
        revisedGridPlans.set(node, { ...before, node })
        const data = { ...base, doc: state.doc }
        plansByDocument.set(state.doc, data)
        return data
      }
      const data = buildSourceData(state)
      revisionData.set(state, data)
      plansByDocument.set(state.doc, {
        ...data,
        plans: {
          get: (node: EditorState['doc']) => data.plans.get(node) ?? revisedGridPlans.get(node),
        },
      })
      return data
    }
    const pageLanguage = doc.parsed.autoHyphenation && doc.parsed.docDefaults?.lang
    const attributes = { class: 'doc-page', ...(pageLanguage ? { lang: pageLanguage } : {}) }
    const makeFlow =
      (geoms: SectionGeom[]): HtmlFlowFactory =>
      (state, measureHost, signal, purpose) => {
        const data = sourceData(state)
        const window = createModelMeasureWindow(
          measureHost,
          purpose === 'html-typography' || (purpose === 'output' && !modelOwner)
            ? withoutScreenTypography(state)
            : state,
          { attributes, ...modelPresentation },
        )
        const prepare = createModelMeasurePreparation({
          source: state,
          sections: hfSections,
          geoms,
          plans: data.plans,
          balanced: doc.parsed.balanceDbcsSpacing === true,
          modernLayout: (doc.parsed.compatibilityMode ?? 0) >= 15,
          layoutOnlyImages: purpose ? 'output' : false,
          signal,
        })
        return { ...data, signal, prepare, window }
      }
    const firstPageFloats = () => {
      if (viewMode !== 'print' || readMode) return []
      const first = hfSections[0]
      const set = first?.settings ?? section
      const pageNo = first?.pageNumberStart ?? 1
      const variant = hfVariantOf(
        hfSections.length > 1 ? first?.titlePg : titlePg,
        true,
        evenOddHf,
        pageNo,
      )
      const images = hfResolveAt(0, 'header', variant).images
      const floats = storyFloatImages(images, watermarkDirty, pendingWatermarkImage)
      const margins = pageMargins(set, pageNo, mirrorMargins)
      const hf = hfVariantReservedPx(
        hfSections.length ? hfHeightsOf(hfSections)[0] : singleHfPx,
        variant,
      )
      const box = sectionPageBox(set)
      return floats.map((image) =>
        makeHfFloatImgEl(
          image,
          {
            pageW: box.width,
            pageH: box.height,
            marginLeft: twipsToPx(margins.left),
            marginRight: twipsToPx(margins.right),
            marginTop: effectiveTopPx(set, hf.headerPx),
            marginBottom: effectiveBottomPx(set, hf.footerPx),
            headerDist: box.headerDist,
            sectMarginTop: twipsToPx(set.marginTop),
            sectMarginBottom: twipsToPx(set.marginBottom),
            paperX: pageLeftPx(set, paperWidthPx(hfSections, set)),
            hostLeft: twipsToPx(set.marginLeft),
          },
          'lead',
        ),
      )
    }
    htmlFirstPageFloats.current = firstPageFloats
    if (!modelOwner || !host || modelOwner.editor.nativeMounted) {
      htmlFlow.current = (...args) => makeFlow(paperGeometry().geoms)(...args)
      return
    }
    const { hfHeights, geoms } = paperGeometry()
    const flow = makeFlow(geoms)
    htmlFlow.current = flow
    const last = hfSections.at(-1)?.settings ?? section
    const settings: ModelPageSettings = {
      openingOnly: !!openingSectionCatalog,
      sections: hfSections,
      geoms,
      hfHeights,
      endnotes: endnoteItems,
      noteSeparatorHeight: FOOTNOTE_SEPARATOR_H,
      bottomOverhang: geoms.at(-1)?.marginBottomPx ?? twipsToPx(last.marginBottom),
      cuts: {
        evenOddHf,
        titlePgOf: (i) => (hfSections.length > 1 ? hfSections[i]?.titlePg : titlePg),
        pageNumberFmtOf: (i) => hfSections[i]?.pageNumberFmt,
      },
    }
    let frames: readonly { top: number; height: number }[] = []
    const locate = () => {
      if (!frames.length) return
      const scale = displayedCanvasScale(host.closest<HTMLElement>('.doc-zoom'))
      const pane = scroller.getBoundingClientRect()
      const y = ((pane.top + pane.bottom) / 2 - host.getBoundingClientRect().top) / scale
      let first = 0
      let end = frames.length
      while (first < end) {
        const mid = (first + end) >>> 1
        if (frames[mid].top + frames[mid].height <= y) first = mid + 1
        else end = mid
      }
      const current = Math.min(frames.length, first + 1)
      setPageInfo((prev) =>
        prev.current === current && prev.total === frames.length
          ? prev
          : { current, total: frames.length },
      )
    }
    const options: ModelViewportOptions = {
      tocSource: doc.parsed.blocks,
      firstPageFloats,
      isolated:
        !embedded && useIsolatedLayout
          ? {
              environment: modelLayoutEnvironment(doc.parsed, {
                mode: revisionDisplay,
                balloons: balloonMode,
                balloonsActive,
                comments: layoutComments,
              }),
              attributes,
              source: sourceData,
            }
          : undefined,
      paintPaper: (page, cut, total, sectionPages) =>
        modelPageStories({
          page,
          cut,
          total,
          sectionPages,
          sections: hfSections,
          mirrorMargins,
          legacyBands,
          resolve: hfResolveAt,
          watermarkDirty,
          pendingWatermark: pendingWatermarkImage,
        }),
      owner: modelOwner,
      host,
      scroller,
      fallback: section,
      mirrorMargins,
      settings: () => settings,
      layoutContext: [
        doc,
        planProps,
        blockMetaOf,
        canvasTop,
        hasVertical,
        docCss,
        liveLineFactor,
        themeFonts,
        themeColors,
        revisionDisplay,
        balloonMode,
        balloonsActive,
        layoutComments,
        legacyBands,
        hfResolveAt,
        watermarkDirty,
        pendingWatermarkImage,
        viewMode,
        readMode,
      ],
      source: flow,
      onPages: (pages) => {
        frames = pages
        locate()
      },
      onLayout: (layout, pages) => {
        const { state } = modelOwner.read()
        if (layout.document !== state.doc) return
        // The bounded page painter cannot reproduce the companion line of a
        // side-wrapped picture. Keep native placement for these documents
        // even when the picture starts on an offscreen page.
        if (state.doc.content.content.some(floatingPictureAnchorLine)) {
          performance.mark('open-v2:native:unavailable:side-wrapped-picture-anchor-line')
          showNativeBody()
          return
        }
        if (
          dirtyRef.current &&
          state.doc.content.content.some((node) => node.attrs.fieldDisplay?.kind === 'tocLine')
        ) {
          requestAnimationFrame(() => {
            const { state: current } = modelOwner.read()
            if (current.doc !== layout.document || modelOwner.editor.isDestroyed) return
            const { headings, displays } = measuredHeadingPages(
              current.doc,
              layout,
              modelOwner.editor.storage.listNumbering?.styles,
            )
            const tr = current.tr
            if (
              applyTocPageDisplays(
                current.doc,
                tr,
                headings,
                displays,
                tocBookmarkPages(doc.parsed.blocks, layout),
              )
            ) {
              modelOwner.dispatch(tr.setMeta('addToHistory', false))
            }
          })
        }
        const positions = new Map<number, number>()
        for (const { cutIndex } of pages) {
          const lead = layout.cuts[cutIndex].lead
          if (lead.kind === 'block') {
            const pos = layout.blocks[lead.block]?.sourcePos
            if (pos !== undefined) positions.set(cutIndex, pos)
          }
        }
        pageLayoutRef.current = {
          blocks: layout.blocks,
          slices: layout.slices,
          cuts: layout.cuts,
          sections: hfSections,
          geoms,
          hfHeights,
          rowSplits: layout.out.rowSplits ?? [],
          carries: [],
          pageStarts: {
            document: layout.document,
            positions: physicalPagePositions(layout.slices, positions),
          },
        }
        setModelPending(false)
        setLayoutRev((value) => value + 1)
      },
      onUnavailable: (page, reason, reveal) => {
        performance.mark('open-v2:native:unavailable:' + page + ':' + reason)
        showNativeBody(reveal)
      },
      onError: (error) => {
        performance.mark('open-v2:native:error:' + String(error))
        setStatus((t) => t('appOpenFailed', { error: String(error) }))
        showNativeBody()
      },
    }
    if (modelSession.current) {
      if (modelSession.current.reconfigure(options)) {
        pageLayoutRef.current = null
        setModelPending(true)
      }
    } else modelSession.current = startModelViewport(options, initialLayout)
    scroller.addEventListener('scroll', locate, { passive: true })
    return () => scroller.removeEventListener('scroll', locate)
  }, [
    modelPresentation,
    modelOwner,
    initialLayout,
    openingSectionCatalog,
    editor,
    showNativeBody,
    embedded,
    useIsolatedLayout,
    doc,
    section,
    planProps,
    hfSections,
    hfHeightsOf,
    singleHfPx,
    colGeomsFor,
    evenOddHf,
    effTopSingle,
    effBottomSingle,
    singleVariantGeom,
    endnoteItems,
    titlePg,
    mirrorMargins,
    canvasTop,
    hasVertical,
    blockMetaOf,
    docCss,
    liveLineFactor,
    themeFonts,
    themeColors,
    revisionDisplay,
    balloonMode,
    balloonsActive,
    layoutComments,
    legacyBands,
    hfResolveAt,
    watermarkDirty,
    pendingWatermarkImage,
    viewMode,
    readMode,
  ])

  useLayoutEffect(() => {
    if (
      modelOwner &&
      (inkAnnotations.length ||
        inkTool !== 'select' ||
        isProtected ||
        readMode ||
        viewMode !== 'print' ||
        multipageMode ||
        hfAreaEditRequest ||
        footnotes.length ||
        endnotes.length ||
        hasVertical ||
        colMode !== 'none')
    )
      showNativeBody()
  }, [
    modelOwner,
    inkAnnotations,
    inkTool,
    isProtected,
    readMode,
    viewMode,
    multipageMode,
    hfAreaEditRequest,
    footnotes,
    endnotes,
    hasVertical,
    colMode,
    showNativeBody,
  ])

  // real TOC page-number backfill: each heading's (docHeading) page from the
  // current pass's PageCut list. Returns page numbers matching docHeadings in
  // document order 1:1; null when not computable (page numbers left blank).
  const headingPages = useCallback((): Array<number | undefined> | null => {
    if (!editor || !section) return null
    const layout = layoutNow()
    if (!layout || layout.cuts.length === 0) return null
    if (modelOwner && layout.pageStarts?.document !== editor.state.doc) return null
    const { pages, misses } = headingPagesOf(
      layout.blocks,
      layout.cuts,
      collectHeadings(editor.state.doc, editor.storage.listNumbering?.styles).map((h) =>
        modelOwner ? h.pos : (editor.view.nodeDOM(h.pos) as HTMLElement | null),
      ),
    )
    const dbg = (window as unknown as { __pageDebug?: Record<string, unknown> }).__pageDebug
    if (dbg) dbg.headingPageMisses = ((dbg.headingPageMisses as number) ?? 0) + misses
    return pages
  }, [editor, section, layoutNow, modelOwner])

  // status-bar page number: real page slicing (same algorithm as the pagination preview). Edits remeasure with debounce; scrolling only relocates
  useEffect(() => {
    if (parkedCanvasFonts.current?.doc !== doc) parkedCanvasFonts.current = null
    if (modelOwner) return
    if (!doc || !section) {
      setPageInfo({ current: 1, total: 1 })
      setLastPageNo(null)
      setEdgeSectionPages(null)
      pageLayoutRef.current = null
      return
    }
    const scroller = document.querySelector('.editor-scroll')
    if (!scroller) return
    const appRoot = scroller.closest('.app')
    const canvasParked = () => appRoot?.hasAttribute('data-pv-exporting')
    let pendingPass = false
    // Stored page geometry uses document pixels. The paragraph layout of printed
    // paper is stable at every display scale. Read full page cuts in document
    // coordinates and locate scroll/caret positions in painted coordinates.
    let factor = zoom / 100
    const mTopPx = canvasTop
    // shared paper = the widest section's page; narrower pages are centered on it
    const paperWPx = paperWidthPx(sections, sections[0]?.settings ?? section)
    const pageLeftOf = (set: SectionSettings) => pageLeftPx(set, paperWPx)
    const mixedPaper = sections.some((s) => pageLeftOf(s.settings) > 0.5)
    const contentH = twipsToPx(section.pageHeight) - effTopSingle - effBottomSingle
    let slices: PageSlice[] = []
    let timer: number | null = null
    // passes a pass schedules for itself (widths / suppression applied late);
    // a document whose column widths never settle must not paginate forever
    const chain = new FollowUpChain()
    let selfScheduled = false
    // set by the cleanup: document.fonts.ready and other promise callbacks of
    // this run can still fire after the effect was re-created (zoom change)
    // and would schedule a pass of this stale closure next to the live one
    let disposed = false
    let retrigger: string[] = []
    // several reasons in one pass debounce into one follow-up; decoration-only
    // re-decisions (justify shrink, float flow) arrive after a pass and re-run
    // it from the changed block, through the same chain
    const followUpAt = (why: string, dirtyIndex: number | null) => {
      retrigger.push(why)
      if (chain.request(why, dirtyIndex) !== 'run') return
      selfScheduled = true
      onUpdate(null, dirtyIndex, true)
    }
    const followUp = (why: string) => followUpAt(why, null)
    let secWidthSig = ''
    let charSpaceSig = ''
    const colWidthPass = newWidthPassState()
    const pmEl = () => {
      const view = editor?.view
      return view && 'dom' in view && scroller.contains(view.dom) ? view.dom : null
    }
    const locate = () => {
      const pm = pmEl()
      if (!pm || slices.length === 0) return
      const pmRect = pm.getBoundingClientRect()
      const scrollRect = scroller.getBoundingClientRect()
      const origin = pmRect.top + mTopPx * factor
      // Multiple Pages: the active page is the one under the live window, probe its
      // first content line instead of the viewport middle
      const mpIdx = multipageActiveRef.current
      const mpFrame = mpIdx == null ? null : mpFramesRef.current[mpIdx]
      const wrapTop = pm.closest('.page-wrap')?.getBoundingClientRect().top ?? pmRect.top
      const midScreen = mpFrame
        ? wrapTop + (mpFrame.top + mTopPx + 1) * factor
        : Math.min(scrollRect.top + scrollRect.height / 2, pmRect.bottom)
      // slices use gapless virtual coordinates; subtract the page-gap height above the midpoint
      // (including mid-paragraph inline gaps and repeated-header clone rows, which carry
      // page-repeat-header but not page-gap)
      // page-turn gaps only, like the page frames: a split floating table's
      // in-table gaps count (they are page turns) while its carry spacer does
      // not — the two sums agree past the spacer, and inside the float's pages
      // only the former maps the midpoint onto the page shown there. Its
      // repeated-header clones are float content (the carry covers only the
      // gap bands; the continuation's page starts at the gap's bottom)
      const fromDom = () => {
        let gapAbove = 0
        // mixed-column pages pull their gap (and everything below) up over the
        // vacated stacked space: add that back to land in the gapless coordinates
        let pullUpAbove = 0
        for (const gap of pm.querySelectorAll<HTMLElement>(
          `${PAGE_TURN_SEL}, .page-repeat-header`,
        )) {
          if (gap.classList.contains('page-repeat-header') && insideFloatTable(gap)) continue
          const r = gap.getBoundingClientRect()
          if (r.top < midScreen) {
            gapAbove += Math.min(r.height, midScreen - r.top)
            pullUpAbove += Math.max(0, -parseFloat(gap.style.marginTop) || 0)
          }
        }
        return pageAt(slices, (midScreen - origin - gapAbove) / factor + pullUpAbove)
      }
      // the page whose gap box starts at or above the midpoint (inside a gap band
      // the page below it is current, where the DOM sum lands too)
      const fromCuts = () => {
        let page = 1
        for (const e of pagePaperEdges(pageCuts, mTopPx)) {
          if (pmRect.top + e.gapTop * factor > midScreen) break
          page = e.page + 1
        }
        return page
      }
      // without gap widgets (web / read mode) the pages follow the flow Y alone
      const shadowPage = pageReaderShadow.enabled ? fromDom() : null
      const page = pageCuts.some((c) => c.gap) ? fromCuts() : fromDom()
      if (shadowPage !== null && shadowPage !== page)
        pageReaderShadow.report('locate', shadowPage, page)
      // visible-page numbering so the status bar and F9 NUMPAGES agree with the gap widgets
      const current = visiblePageCount(slices, page)
      const total = visiblePageCount(slices)
      setPageInfo((prev) =>
        prev.current === current && prev.total === total ? prev : { current, total },
      )
    }
    let lastPassAt = 0
    let lastPassMs = 0
    const pendingSectionClears = new Set<HTMLElement>()
    const releaseSectionClears = () => {
      for (const opener of pendingSectionClears) opener.classList.remove('doc-sect-page-start')
      pendingSectionClears.clear()
    }
    let lastBlocks: BlockBox[] = []
    let lastPre: PageSlice[] = []
    let lastOut: SliceOutputs | null = null
    let lastSecSig = ''
    /** top-level child count at the last pass: a streaming pass whose only
     *  trigger is the appended tail (dirty ≥ this) may carry the prefix's
     *  line/row samples; any user edit below the frontier (dirty < this)
     *  disables the carry — a same-height edit would otherwise keep stale
     *  line boxes that the height gate cannot see */
    let lastPassChildCount = 0
    let carriedSamples = 0
    /** first top-level index a transaction touched since the last pass; null once a trigger needs the whole document */
    let dirtyFrom: number | null = null
    let resumePasses = 0
    let resumeReject = ''
    let resumePage = -1
    let resumeDiag: Record<string, unknown> = {}
    /** top-level indices edited since the last pass; null once any other trigger disqualified the fast path */
    let fastEdits: Set<number> | null = new Set()
    let fastPasses = 0
    let fastReject = ''
    let gapBoundaryMismatch = 0
    // I11 shadow: PageCut facts vs what the gap builder re-derives from the DOM
    let pageCutMismatch = 0
    const pageCutDiag: string[] = []
    let pageCuts: PageCut[] = []
    let planDiff: PlanDiff[] = []
    const sameBox = (a: BlockBox, b: BlockBox) =>
      a.el === b.el &&
      Math.abs(a.top - b.top) < 0.01 &&
      Math.abs(a.height - b.height) < 0.01 &&
      a.section === b.section &&
      a.docxIndex === b.docxIndex &&
      !!a.floated === !!b.floated &&
      !!a.emptyPara === !!b.emptyPara &&
      (a.spaceBeforePx ?? 0) === (b.spaceBeforePx ?? 0)
    // pages above the first changed block paginate as before: slice again from
    // the page before the one holding that block (keep-with-next and widow
    // rules reach back at most one page), provided that page opens on a block top
    const resumeFor = (
      blocks: BlockBox[],
      secSig: string,
      dirty: number | null,
    ): PassResume | null => {
      const reject = (why: string) => {
        resumeReject = why
        return null
      }
      if (dirty === null) return reject('trigger')
      if (!editor || !lastOut || lastPre.length < 2 || lastBlocks.length === 0)
        return reject('state')
      if (secSig !== lastSecSig) return reject('sections')
      if (viewMode === 'print' && hasVertical) return reject('layout')
      const n = Math.min(blocks.length, lastBlocks.length)
      let d = 0
      while (d < n && sameBox(blocks[d], lastBlocks[d])) d++
      const geomDiff = d
      const { doc: pmDoc } = editor.state
      let trBlock = -1
      if (dirty < pmDoc.childCount) {
        let pos = 0
        for (let i = 0; i < dirty; i++) pos += pmDoc.child(i).nodeSize
        const el = editor.view.nodeDOM(pos)
        const bi = blocks.findIndex((b) => b.el === el)
        if (bi < 0) return reject('block')
        trBlock = bi
        d = Math.min(d, bi)
      }
      const a = blocks[geomDiff]
      const b = lastBlocks[geomDiff]
      resumeDiag = {
        dirty,
        trBlock,
        geomDiff,
        geomField:
          a && b
            ? (
                [
                  'el',
                  'top',
                  'height',
                  'section',
                  'docxIndex',
                  'floated',
                  'emptyPara',
                  'spaceBeforePx',
                ] as const
              ).find((f) =>
                f === 'top' || f === 'height'
                  ? Math.abs((a[f] ?? 0) - (b[f] ?? 0)) >= 0.01
                  : (a[f] ?? null) !== (b[f] ?? null),
              )
            : 'length',
        counts: [blocks.length, lastBlocks.length],
      }
      if (d <= 0) return reject('top')
      if (d >= blocks.length) d = blocks.length - 1
      const dirtyPage = pageOfY(lastPre, blocks[d].top)
      for (let p = dirtyPage - 1; p > 0; p--) {
        if (!isResumePage(lastPre, p)) continue
        const page = lastPre[p]
        let k = -1
        for (let i = 0; i < d; i++) {
          if (Math.abs(blocks[i].top - page.start) < 0.5) {
            k = i
            break
          }
        }
        if (k < 0 || blocks[k].floated) continue
        // line samples and row boxes of the blocks above are geometry of the
        // unchanged pages: carry them over instead of sampling the DOM again
        for (let i = 0; i < k; i++) {
          const prev = lastBlocks[i]
          if (prev.lineBoxes) blocks[i].lineBoxes = prev.lineBoxes
          if (prev.lineLeadPx !== undefined) blocks[i].lineLeadPx = prev.lineLeadPx
          if (prev.tableRows) blocks[i].tableRows = prev.tableRows
          if (prev.colWraps) blocks[i].colWraps = prev.colWraps
          if (prev.oversizeLineH !== undefined) blocks[i].oversizeLineH = prev.oversizeLineH
        }
        resumePage = p
        return { prevSlices: lastPre, page: p, block: k, prevOut: lastOut }
      }
      return reject('page')
    }
    // a keystroke that leaves its paragraph the same height moves no page
    // boundary: keep the previous slicing instead of re-measuring the document
    const tryFastPass = (edited: Set<number>): boolean => {
      const reject = (why: string) => {
        fastReject = why
        return false
      }
      if (!editor || isPhasedContentPending() || lastBlocks.length === 0) return reject('state')
      // column/vAlign placement only translates blocks (heights compare as
      // measured); vertical-text blocks are shown as writing-mode boxes
      if (viewMode === 'print' && hasVertical) return reject('layout')
      const { doc: pmDoc } = editor.state
      const items: FastPassBlock[] = []
      let pos = 0
      let i = 0
      for (const idx of [...edited].sort((a, b) => a - b)) {
        if (idx >= pmDoc.childCount) return reject('index')
        for (; i < idx; i++) pos += pmDoc.child(i).nodeSize
        const el = editor.view.nodeDOM(pos) as HTMLElement | null
        const prev = el ? lastBlocks.find((b) => b.el === el) : undefined
        if (!el || !prev) return reject('block')
        if (
          el.classList.contains('doc-para-join-head') ||
          el.classList.contains('doc-para-join-tail')
        )
          return reject('join')
        items.push({ el, prev })
      }
      return blocksKeepSlicing(items, slices, factor) || reject('geometry')
    }
    let geometryCommitQueued = false
    let geometryPaper: GeometryPaperAnchor | undefined
    const settleGeometry = (paper?: GeometryPaperAnchor) => {
      geometryPaper = paper ?? geometryPaper
      if (geometryCommitQueued) return
      geometryCommitQueued = true
      queueMicrotask(() => {
        geometryCommitQueued = false
        const paper = geometryPaper
        geometryPaper = undefined
        if (disposed) return
        if (timer !== null) window.clearTimeout(timer)
        fastEdits = null
        selfScheduled = false
        remeasure(false, paper)
      })
    }
    const remeasure = (force = false, paperAnchor?: GeometryPaperAnchor) => {
      if (disposed) return
      timer = null
      // Only a finished print snapshot parks the live canvas. Keep edit/flow
      // invalidations intact until the canvas returns or a reader asks for it.
      pendingPass = !force && !!canvasParked()
      if (pendingPass) return
      invalidateImagePageLayout(editor)
      const measuredDoc = editor.state.doc
      lastPassAt = performance.now()
      const edited = fastEdits
      fastEdits = new Set()
      const dirty = dirtyFrom
      dirtyFrom = Infinity
      try {
        const zoomEl = scroller.querySelector<HTMLElement>('.doc-zoom')
        // the canvas zoom as applied, not this closure's: a pass reaching the
        // DOM through a late async callback must never read a zoomed canvas at
        // factor 1 (split-row fills then land in zoomed px and rows overlap)
        const liveZoom = canvasZoomOf(zoomEl, zoom / 100)
        const scaleProperty = zoomEl?.style.scale ? 'scale' : 'zoom'
        const swapZoom = zoomEl !== null && Math.abs(liveZoom - 1) > 0.0001
        const scrollTop = scroller.scrollTop
        const scrollLeft = scroller.scrollLeft
        if (swapZoom) {
          zoomEl.style[scaleProperty] = '1'
          factor = 1
        }
        let fast = false
        try {
          fast = Boolean(edited && edited.size > 0 && tryFastPass(edited))
          if (!fast) {
            if (!edited) fastReject = 'trigger'
            else if (edited.size === 0) fastReject = 'none'
            remeasurePass(dirty)
          }
        } finally {
          if (swapZoom) {
            zoomEl.style[scaleProperty] = String(liveZoom)
            factor = liveZoom
          }
          // Natural measurement temporarily hides page gaps at every zoom,
          // which can clamp the viewport even when no zoom swap was needed.
          scroller.scrollTop = scrollTop
          scroller.scrollLeft = scrollLeft
        }
        // Measure screen anchors and page capacity only in that final display
        // state, including fast passes that keep the existing pagination.
        const pm = pmEl()
        const wrap = pm?.closest<HTMLElement>('.page-wrap')
        if (wrap && paperAnchor) {
          // Reflow can move a whole paper when the old anchor line leaves the
          // preceding page. Keep the destination paper under the release point.
          const frame = pageFramesFromGaps(
            wrap,
            liveZoom,
            annotationFirstPageRef.current,
            pageCuts,
          )[paperAnchor.index]
          if (frame) {
            const origin = wrap.getBoundingClientRect()
            scroller.scrollLeft += origin.left + frame.left * liveZoom - paperAnchor.left
            scroller.scrollTop += origin.top + frame.top * liveZoom - paperAnchor.top
          }
        }
        if (pm) {
          syncMarginAnnotations(
            (pm.closest('.page-wrap') as HTMLElement) ?? pm,
            pm,
            comments,
            liveZoom,
            doc.parsed.blocks,
            editor.view,
            marginHandlersRef.current,
            pageLayoutRef.current?.cuts,
            annotationFirstPageRef.current,
          )
        }
        if (
          wrap &&
          pm === editor.view.dom &&
          viewMode === 'print' &&
          !readMode &&
          slices.length > 0 &&
          timer === null &&
          !isPhasedContentPending() &&
          measuredDoc === editor.state.doc
        ) {
          publishImagePageLayout(editor, wrap, liveZoom, annotationFirstPageRef.current, pageCuts)
        }
        if (fast) {
          fastPasses++
          const dbg = (window as unknown as Record<string, Record<string, unknown>>).__pageDebug
          if (dbg) dbg.fastPasses = fastPasses
        }
        locate()
        const retained = retainedNativePaint.current
        if (retained && retained.owner === openedOwner && pm && timer === null) {
          // Both papers use the same source. Exchange them only after the
          // native publisher has installed the geometry for this revision.
          retained.ready = true
          setLayoutRev((value) => value + 1)
        }
      } finally {
        lastPassMs = performance.now() - lastPassAt
        releaseSectionClears()
        // a pass that threw between the add and the pre-setPageGaps remove
        // must not leave the gap widgets hidden
        pmEl()?.classList.remove('measuring-natural')
      }
    }
    const remeasurePass = (dirty: number | null) => {
      const pm = pmEl()
      if (!pm) return
      if (selfScheduled) chain.beginPass()
      else chain.reset()
      layoutHealth.beginPass(!selfScheduled)
      selfScheduled = false
      retrigger = []
      const tStart = performance.now()
      let tMeasure = 0
      let tSlice = 0
      let sliceIters = 0
      let sliceSplit = ''
      // later blocks were read before this pass's writes landed: one more
      // pass settles the chain (FollowUpChain refuses a repeating cause)
      const measuredDocument = editor?.state.doc
      const planOf = blockPlans()
      const obstacleShadow = newObstacleShadow()
      pageReaderShadow.enabled =
        import.meta.env.DEV ||
        (window as unknown as { __pageReaderShadow?: boolean }).__pageReaderShadow === true
      // the previous pass's block leads: where its gap widgets stand in the DOM
      const prevLayout = pageLayoutRef.current
      const pageLeads = prevLayout
        ? new Map<Element, number>(
            prevLayout.cuts.flatMap((c, i) => {
              const el =
                c.gap?.kind === 'block' && c.lead.kind === 'block'
                  ? prevLayout.blocks[c.lead.block]?.el
                  : undefined
              return el ? [[el, i] as const] : []
            }),
          )
        : undefined
      // header drawings reaching into the body of each page of the previous
      // pass (its cuts name the variant and section a page shows)
      const headerObstacleCache = new Map<number, ReturnType<typeof hfBodyObstacles>>()
      const headerObstaclesOf = (pageIdx: number) => {
        const hit = headerObstacleCache.get(pageIdx)
        if (hit) return hit
        const cut = prevLayout?.cuts[pageIdx]
        const prevSecs = lastSecListRef.current
        const si = prevSecs ? Math.min(cut?.section ?? 0, prevSecs.length - 1) : 0
        const set = prevSecs ? prevSecs[si]?.settings : section
        let out: ReturnType<typeof hfBodyObstacles> = []
        if (cut && set) {
          const end = prevSecs?.[si]?.lastBlockIndex
          const hsi = end === undefined ? -1 : hfSections.findIndex((s) => s.lastBlockIndex === end)
          const images = hfResolveAt(hsi >= 0 ? hsi : si, 'header', cut.hf.variant).images
          out = hfBodyObstacles(
            images,
            hfStripGeom(set, legacyBands),
            effectiveTopPx(set, cut.hf.headerPx),
          )
        }
        headerObstacleCache.set(pageIdx, out)
        return out
      }
      let obstaclesChanged = false
      const startFullMeasurement = () => {
        // A section's first measurement must already clear the preceding floats.
        // The column layout commit takes ownership of these classes afterwards.
        if (viewMode === 'print' && !readMode && hfSections.length > 1) {
          for (const part of hfSections.slice(1)) {
            if (part.startType === 'continuous' || part.startType === 'nextColumn') continue
            const opener = pm.querySelector<HTMLElement>(
              `:scope > [data-idx="${part.firstBlockIndex}"]`,
            )
            if (opener && !opener.classList.contains('doc-sect-page-start')) {
              opener.classList.add('doc-sect-page-start')
              pendingSectionClears.add(opener)
            }
          }
        }
        syncAnchorBands(pm, factor, (doc?.parsed.compatibilityMode ?? 0) >= 15)
        const syncObstacles = () =>
          syncWrapObstacles(
            pm,
            factor,
            editor.view,
            planOf,
            obstacleShadow,
            pageLeads,
            headerObstaclesOf,
          )
        obstaclesChanged = syncObstacles()
        // Turning a float into an overlay changes the flow positions of the
        // following paragraphs. Resolve that dependency before slicing pages.
        if (obstaclesChanged) {
          obstacleShadow.diffs.length = 0
          obstacleShadow.wrappers = 0
          obstacleShadow.boxes = 0
          syncObstacles()
        }
        // natural-flow measuring state: in-paragraph gap widgets force a line break
        // at the PREVIOUS pass's cut, so measuring with them in layout re-confirms
        // that cut even after decoration-only reflows (justify space-shrink) moved
        // the natural wrap points — a justified page-last line then stayed
        // stretched sparse until an at-boundary edit (r177). Hidden, sampling AND
        // cut-anchor resolution below see the natural wrap; removed before
        // setPageGaps so widget building and later display-state reads (strip
        // alignment, cut overlays, locate) run against the real layout.
        pm.classList.add('measuring-natural')
        // joined paragraphs align against the natural flow (gap widgets hidden)
        alignJoinedParagraphs(pm, factor, editor.view)
      }
      // a columned canvas measures + slices in the single-flow measuring state (fillLineBoxes
      // also reads the DOM for line sampling, so it must share the state); display-state DOM
      // reads like gap positioning happen outside the measuring state
      const measureAndSlice = () => {
        const t0 = performance.now()
        const { blocks, totalHeight, floats } = measureBlocks(
          pm,
          pm.getBoundingClientRect().top + mTopPx * factor,
          factor,
          planOf,
          true,
          floatCarriesOf(editor.state),
        )
        if (hasVertical)
          for (const b of blocks) if (b.el && !b.floated) b.inlineExtraPx = blockInlineExtraPx(b.el)
        planDiff = planOf
          ? [
              ...shadowPlanDiff(planOf, blocks, blockMetaOf),
              ...obstaclePlanDiffs(obstacleShadow.diffs, blocks, planOf),
            ]
          : []
        carriedSamples += carryStreamedSamples(blocks, lastBlocks, {
          pending: isPhasedContentPending(),
          dirty,
          lastPassChildCount,
        })
        tMeasure = performance.now() - t0
        // Source order and the current layout's effective section boundaries
        // determine the paper geometry. A generated draft break saves in the DOCX.
        const secList = hfSections.length > 0 ? hfSections : null
        if (secList) {
          const ownership = documentSectionPositions(editor.state.doc, secList)
          assignSections(blocks, secList, 0, (pos) => ownership.get(pos))
        }
        // the endnote area takes part in page slicing (placed together at the document end; overflows continue on later pages)
        // floating boxes below the flow end still need pages to land on; boxes
        // reaching only into the last page's bottom margin stay there (Word
        // draws anchored objects over the margin instead of opening a page)
        const hfHs = secList ? hfHeightsOf(secList) : null
        const geoms: SectionGeom[] = secList
          ? colGeomsFor(sectionGeoms(secList, hfHs!, evenOddHf))
          : [{ contentHeight: contentH, forceBreak: false, ...singleVariantGeom }]
        const lastSec = secList?.[secList.length - 1]?.settings ?? section
        const spillOverhangPx =
          geoms[geoms.length - 1]?.marginBottomPx ?? (lastSec ? twipsToPx(lastSec.marginBottom) : 0)
        const extent = documentFlowExtent(
          blocks,
          totalHeight,
          floats,
          endnoteItems,
          FOOTNOTE_SEPARATOR_H,
          spillOverhangPx,
        )
        const secSig = secList
          ? secList
              .map((s) => `${s.firstBlockIndex}:${s.lastBlockIndex}:${s.startType ?? ''}`)
              .join('|')
          : ''
        const resume = resumeFor(blocks, secSig, dirty)
        if (resume) resumePasses++
        const t1 = performance.now()
        // rowSplits enables the per-cell row split; the canvas only needs the
        // matching row heights (the preview applies the cell shifts)
        const sliceOut: SliceOutputs = {
          rowFills: [],
          rowSplits: [],
          floatVShifts: [],
          floatPullUps: [],
          floatCarries: [],
          floatFlows: [],
          floatSplits: [],
          oversizeClips: [],
        }
        let s = sliceWithLineSplit(
          blocks,
          geoms,
          extent.height,
          factor,
          blockMetaOf,
          sliceOut,
          resume ?? undefined,
        )
        const reducedHeight = extent.afterFirstSlice(sliceOut)
        if (reducedHeight !== undefined) {
          s = sliceWithLineSplit(blocks, geoms, reducedHeight, factor, blockMetaOf, sliceOut)
          extent.pull(sliceOut)
        }
        tSlice = performance.now() - t1
        const cuts = buildPageCuts(blocks, s, geoms, hfHs ?? [singleHfPx], {
          evenOddHf,
          // a lone section follows the live Different First Page toggle (pageHfOf, hfHeightsOf)
          titlePgOf:
            secList && secList.length > 1
              ? (si) => secList[Math.min(si, secList.length - 1)].titlePg
              : () => titlePg,
          pageNumberFmtOf: secList
            ? (si) => secList[Math.min(si, secList.length - 1)]?.pageNumberFmt
            : undefined,
          floatSplits: sliceOut.floatSplits,
        })
        sliceIters = sliceOut.iterations ?? 0
        sliceSplit = `${Math.round(sliceOut.fillMs ?? 0)}+${Math.round(sliceOut.sliceRunMs ?? 0)}`
        return {
          blocks,
          totalHeight,
          out: sliceOut,
          secSig,
          secList,
          hfHs,
          s,
          cuts,
          geoms,
          floats,
          rowSplits: sliceOut.rowSplits ?? [],
          rowFills: sliceOut.rowFills ?? [],
          floatVShifts: sliceOut.floatVShifts ?? [],
          floatPullUps: sliceOut.floatPullUps ?? [],
          floatCarries: sliceOut.floatCarries ?? [],
          floatFlows: sliceOut.floatFlows ?? [],
          floatSplits: sliceOut.floatSplits ?? [],
          oversizeClips: sliceOut.oversizeClips ?? [],
        }
      }
      startFullMeasurement()
      const measured = measureSingleFlow(pm, measureAndSlice)
      lastSecListRef.current = measured.secList
      lastOut = measured.out
      lastPre = measured.out.preParity ?? []
      lastSecSig = measured.secSig
      const {
        blocks,
        secList,
        hfHs,
        floats,
        rowFills,
        floatVShifts,
        floatPullUps,
        floatCarries,
        floatFlows,
        floatSplits,
        oversizeClips,
        cuts,
      } = measured
      slices = measured.s
      pageCuts = cuts
      lastBlocks = blocks
      lastPassChildCount = editor?.state.doc.childCount ?? lastPassChildCount
      pageLayoutRef.current = {
        blocks,
        slices,
        sections: secList ?? [],
        cuts,
        geoms: measured.geoms,
        hfHeights: hfHs ?? [singleHfPx],
        rowSplits: measured.rowSplits,
        carries: [],
      }
      if (mirrorMargins) locateCaretPageRef.current()
      const blockIndex = new BlockIndex(blocks)
      // document-end footer shows the last page's displayed number, not the physical count
      if (slices.length > 0) {
        const lastIdx = slices.length - 1
        const num = secList ? pageNumbers(slices, secList)[lastIdx] : slices.length
        setLastPageNo({
          num,
          text: secList
            ? formatPageNumber(
                num,
                secList[Math.min(slices[lastIdx].section, secList.length - 1)]?.pageNumberFmt,
              )
            : String(num),
        })
        const counts = sectionPageCounts(slices)
        const first = counts[0]
        const last = counts[lastIdx]
        setEdgeSectionPages((prev) =>
          prev?.first === first && prev.last === last ? prev : { first, last },
        )
      }
      // Auto-refresh TOC page numbers from the fresh slicing, like Word's field
      // update. Gated on dirtyRef — our pagination approximates Word's, so a
      // pristine open keeps the file's numbers. History-exempt: a field result
      // change is not an edit to undo.
      let tocUpdate: Transaction | undefined
      if (editor && dirtyRef.current && slices.length > 0) {
        const nums = secList ? pageNumbers(slices, secList) : slices.map((_, n) => n + 1)
        const byEl = new Map(blocks.filter((b) => b.el).map((b) => [b.el as HTMLElement, b.top]))
        const headings = collectHeadings(editor.state.doc, editor.storage.listNumbering?.styles)
        // formatted with the owning section's pgNumType, like the header/footer numbers
        const displays = headings.map((h) => {
          const dom = editor.view.nodeDOM(h.pos) as HTMLElement | null
          const top = dom ? byEl.get(dom) : undefined
          if (top === undefined) return undefined
          const idx = Math.min(Math.max(pageOfY(slices, top) + 1, 1), nums.length)
          const fmt =
            secList?.[Math.min(slices[idx - 1].section, secList.length - 1)]?.pageNumberFmt
          return formatPageNumber(nums[idx - 1] ?? idx, fmt)
        })
        const tr = editor.state.tr
        const pageOfBookmark = tocBookmarkPages(doc?.parsed.blocks ?? [], { blocks, cuts })
        if (applyTocPageDisplays(editor.state.doc, tr, headings, displays, pageOfBookmark))
          tocUpdate = tr
      }
      // M4 always-on pagination in the canvas: render page gaps before page-leading blocks
      // (print view only; gaps don't count as content — measureBlocks subtracts them, so
      // slice results are gap-independent and refresh is idempotent)
      let tGapsBuild: number | undefined
      let tSetGaps: number | undefined
      let tCommit: number | undefined
      const tGaps0 = performance.now()
      if (editor) {
        const gaps: PageGapSpec[] = []
        const splitBands: SplitRowBand[] = []
        // in-table gap height per split floating table (its anchor paragraph
        // skips the same distance to start beside the last portion)
        const carryGaps = new Map<number, number>()
        const overlayCutAnchors: LineAnchor[] = []
        const overlayPages: number[] = []
        const carries: FlowCarry[] = []
        const lineRectsOf = createLineRectsCache()
        const gapIds = new Set<string>()
        let firstPageFloats: { els: HTMLElement[]; key: string } | undefined
        if (viewMode === 'print' && !readMode) {
          const pmRect = pm.getBoundingClientRect()
          const pageNotes = pageFootnotesOf(blocks, slices)
          // per-page header/footer for the gaps (previous page's footer + next page's
          // header), variant-selected like the pagination preview (first page / odd-even /
          // per-section references), with real page numbers for the '#' marker
          // floating shapes (watermarks) must not stack into the strip (mirrors
          // PaginationPreview); they render separately as per-page behind-text images
          // measured and document-derived section lists agree except mid-transition:
          // bridge them by the break paragraph so the strip matches what an edit targets
          const resolveLive = (si: number, kind: 'header' | 'footer', variant: HfView) => {
            const end = secList?.[si]?.lastBlockIndex
            const hsi =
              end === undefined ? -1 : hfSections.findIndex((s) => s.lastBlockIndex === end)
            return hfResolveAt(hsi >= 0 ? hsi : si, kind, variant)
          }
          const pageHfOf = (
            pageIdx: number,
            kind: 'header' | 'footer',
          ): {
            value: HeaderFooter | null
            images?: HfImage[]
            floats: HfImage[]
            section: number
            variant: HfView
            owner: number
          } => {
            // row-anchored logos render inside the strip (off their anchor row), not on the float layer
            const split = (imgs?: HfImage[] | null) => ({
              images: imgs?.filter((img) => !img.floating || hfImageHangsOnPara(img)),
              floats: storyFloatImages(
                imgs,
                watermarkDirty,
                kind === 'header' ? pendingWatermarkImage : null,
              ),
            })
            const si = secList ? Math.min(slices[pageIdx].section, secList.length - 1) : 0
            const variant: HfView = cuts[pageIdx].hf.variant
            const resolved = resolveLive(si, kind, variant)
            return {
              value: resolved.value,
              ...split(resolved.images),
              section: si,
              variant,
              owner: resolved.owner,
            }
          }
          /** reserved strip heights of the variant a page shows (capacity and gap band agree) */
          const hfOfPage = (idx: number): { headerPx: number; footerPx: number } => cuts[idx].hf
          /** width a strip is laid out at: the declaring section's column (hfPartWidthPx) */
          const stripColumnW = (hf: ReturnType<typeof pageHfOf>, kind: 'header' | 'footer') =>
            secList
              ? { columnW: hfPartWidthPx(secList, hf.section, kind, hf.variant, hf.owner) }
              : {}
          // Like Word there is no variant switcher: a header/footer part is edited on a
          // page that shows it. The edge areas cover page 1's header and the last page's
          // footer; a gap strip for any other (section, variant) pair is kept even while
          // the part is empty so it still has a double-click target (an empty even-page
          // header, a first-page footer on a multi-page document, ...)
          const edgeHeaderHf = slices.length > 0 ? pageHfOf(0, 'header') : null
          const edgeFooterHf = slices.length > 0 ? pageHfOf(slices.length - 1, 'footer') : null
          const gapStripNeeded = (
            gap: ReturnType<typeof pageHfOf>,
            edge: ReturnType<typeof pageHfOf> | null,
          ) =>
            hfHasVisibleContent(gap.value, gap.images) ||
            gap.variant !== edge?.variant ||
            gap.section !== edge.section
          /** page geometry a page's floating header images position against */
          const floatBoxOf = (pageIdx: number): HfFloatBox => {
            const s = secList?.[slices[pageIdx].section]?.settings ?? section
            const hfH = hfOfPage(pageIdx)
            const side = pageMargins(s, cuts[pageIdx].pageNo, mirrorMargins)
            return {
              pageW: twipsToPx(s.pageWidth),
              pageH: twipsToPx(s.pageHeight),
              marginLeft: twipsToPx(side.left),
              marginRight: twipsToPx(side.right),
              marginTop: effectiveTopPx(s, hfH.headerPx),
              marginBottom: effectiveBottomPx(s, hfH.footerPx),
              headerDist: twipsToPx(s.headerDist ?? 720),
              sectMarginTop: twipsToPx(s.marginTop),
              sectMarginBottom: twipsToPx(s.marginBottom),
              paperX: pageLeftOf(s),
              hostLeft: twipsToPx(s.marginLeft),
            }
          }
          const pageNoTextOf = (pageIdx: number) => cuts[pageIdx].display
          const hfSig = (v: HeaderFooter | null | undefined) =>
            v ? `${v.text}·${v.pageNumber ? 1 : 0}·${v.paras?.length ?? 0}` : ''
          // identity + placement of floating header images: widget keys must change
          // when the watermark image or its position changes, not just its count
          // (dataUrl hashed over the edges only — enough to tell images apart
          // without walking megabytes of base64 per page per rebuild)
          const floatSig = (imgs: HfImage[]) =>
            imgs
              .map(
                (f) =>
                  `${f.dataUrl.length}:${hashStr(f.dataUrl.slice(0, 1024) + f.dataUrl.slice(-1024))}:${f.posXPx ?? f.posH ?? ''}:${f.posYPx ?? f.posV ?? ''}:${f.posHRel ?? ''}${f.posVRel ?? ''}:${f.widthPx ?? ''}x${f.heightPx ?? ''}${f.washout ? ':w' : ''}${f.rotationDeg ? `:r${f.rotationDeg}` : ''}${f.wordArt ? `:t${JSON.stringify(f.wordArt)}` : ''}`,
              )
              .join('|')
          const visiblePages = visiblePageCount(slices)
          const sectionPages = sectionPageCounts(slices)
          const canvasPaperW = pmRect.width / factor
          const canvasSet = secList?.[0]?.settings ?? section
          const canvasContentWPx = canvasSet
            ? twipsToPx(canvasSet.pageWidth - canvasSet.marginLeft - canvasSet.marginRight)
            : 0
          // mirrored documents pin the strips too: even pages read the swapped margins
          const alignHfToBody =
            mixedPaper ||
            mirrorMargins ||
            (canvasSet != null &&
              (secList ?? []).some(
                ({ settings: s }) =>
                  Math.abs(
                    twipsToPx(s.pageWidth - s.marginLeft - s.marginRight) - canvasContentWPx,
                  ) > 0.5 || Math.abs(twipsToPx(s.marginLeft - canvasSet.marginLeft)) > 0.5,
              ))
          // Uniform sections keep the stylesheet's centered strip. Otherwise
          // each strip carries its own page's body inset on the shared canvas.
          const sizeGapHf = (el: HTMLElement, box: { contentWidth: number }, bodyLeft: number) => {
            if (alignHfToBody) {
              el.style.width = `${box.contentWidth}px`
              el.style.setProperty('--hf-ml', `${bodyLeft}px`)
              el.style.left = '0px'
              el.style.transform = 'none'
            } else {
              el.style.width = `${Math.min(box.contentWidth, canvasPaperW)}px`
            }
          }
          // page x of a gap strip's left edge, mirroring sizeGapHf (centered, or on the body's left margin)
          const gapStripLeft = (
            set: SectionSettings,
            box: { contentWidth: number },
            pageIdx: number,
          ) =>
            alignHfToBody
              ? twipsToPx(pageMargins(set, cuts[pageIdx].pageNo, mirrorMargins).left)
              : (canvasPaperW - Math.min(box.contentWidth, canvasPaperW)) / 2
          // paper x of a page's body left edge: its section's page offset plus the
          // page's own (mirrored) left margin
          const bodyLeftOf = (set: SectionSettings, pageIdx: number) =>
            pageLeftOf(set) + twipsToPx(pageMargins(set, cuts[pageIdx].pageNo, mirrorMargins).left)
          // strip geometry baked in at creation (sizeGapHf, --hf-ml): the gap key's
          // mKey carries the NEXT section's side margins only, while the footer strip
          // is sized and inset by the PREVIOUS section — a left-margin edit on that
          // section alone must not reuse the old footer widget at its stale inset
          const stripGeomSig = (set: typeof canvasSet, pageIdx: number) => {
            if (!set) return ''
            const b = sectionPageBox(set)
            return [bodyLeftOf(set, pageIdx), b.contentWidth, b.headerDist, b.footerDist]
              .map((v) => v.toFixed(1))
              .join(',')
          }
          slices.slice(1).forEach((slice, k) => {
            // a same-start predecessor that is zero-height is a deliberate blank page
            // (leading/double w:br, even/odd parity): it needs its own gap band so the
            // blank sheet paints (pad below covers its full paper height); other
            // same-start duplicates draw only one band
            if (!sliceStartsVisiblePage(slice, slices[k])) return
            // gap = previous page's (its section's) bottom margin + inter-page band + this page's (its section's) top margin
            const prevSec = secList?.[slices[k].section]?.settings ?? section
            const nextSec = secList?.[slice.section]?.settings ?? section
            // effective margins after header/footer push-down (an over-tall header pushes
            // the body down); a titlePg section's first page uses the first-page variant's
            // heights so the gap band matches the slice capacity (firstContentHeight)
            const nextHf = hfOfPage(k + 1)
            const prevHf = hfOfPage(k)
            const metrics = {
              marginTop: effectiveTopPx(nextSec, nextHf.headerPx),
              marginBottom: effectiveBottomPx(prevSec, prevHf.footerPx),
              marginLeft: twipsToPx(nextSec.marginLeft),
              marginRight: twipsToPx(nextSec.marginRight),
              // header/footer strip inset on the paper (alignGapHfStrips): survives
              // the inline/in-cell gaps below overriding marginLeft/Right with the host
              // block's paper offset (which folds in paragraph indents and cell positions)
              ...(mirrorMargins ||
              prevSec.marginLeft !== nextSec.marginLeft ||
              prevSec.marginRight !== nextSec.marginRight
                ? {
                    cropSides: {
                      previousLeft: twipsToPx(
                        pageMargins(prevSec, cuts[k].pageNo, mirrorMargins).left,
                      ),
                      previousRight: twipsToPx(
                        pageMargins(prevSec, cuts[k].pageNo, mirrorMargins).right,
                      ),
                      nextRight: twipsToPx(
                        pageMargins(nextSec, cuts[k + 1].pageNo, mirrorMargins).right,
                      ),
                    },
                  }
                : {}),
              sectionMarginLeft: bodyLeftOf(nextSec, k + 1),
              sectionMarginRight: twipsToPx(nextSec.marginRight),
              sectionMarginTop: twipsToPx(nextSec.marginTop),
              ...(mixedPaper
                ? { pageLeft: pageLeftOf(nextSec), pageWidth: twipsToPx(nextSec.pageWidth) }
                : {}),
            }
            // a page ended early (explicit break / section break / keepNext) leaves unused
            // content height (PageCut.padPx); pad the gap so the canvas paints the full paper
            // height and the footer stays at the paper bottom. Uniform multi-column pages span
            // columns × height with the browser compressing the flow, skip; mixed-column pages
            // use the engine's physical height and pull the gap up over the vacated stacked space.
            const prevCut = cuts[k]
            const cut = cuts[k + 1]
            const stacked = !slices[k].regions || colMode === 'mixed'
            const items = pageNotes[k] ?? []
            const fnH =
              items.length > 0 ? items.reduce((s, n) => s + n.height, 0) + FOOTNOTE_SEPARATOR_H : 0
            const remaining = stacked ? prevCut.padPx : 0
            const pullUp = stacked ? Math.max(0, prevCut.usedPx - prevCut.physUsedPx) : 0
            // used excludes the reserved footnote height (footnoteExtraPx inflates capacity
            // bookkeeping, not DOM coordinates), and the notes area already extends the gap
            // by fnH: pad covers only the rest of the shortfall
            const pad = Math.max(0, Math.round(remaining - fnH))
            // previous page's footer (bottom-margin band) + next page's header (top-margin
            // band), so the canvas shows headers/footers on every page like Word
            const gapFooter = pageHfOf(k, 'footer')
            const gapHeader = pageHfOf(k + 1, 'header')
            const hfEls: HTMLElement[] = []
            if (gapStripNeeded(gapFooter, edgeFooterHf)) {
              const box = sectionPageBox(prevSec)
              const el = makeGapHfEl({
                kind: 'footer',
                value: gapFooter.value ?? { text: '' },
                images: gapFooter.images,
                pageNo: pageNoTextOf(k),
                pageTotal: visiblePages,
                sectionPages: sectionPages[k],
                geom: {
                  ...hfStripGeom(prevSec, legacyBands),
                  stripLeft: gapStripLeft(prevSec, box, k),
                  ...stripColumnW(gapFooter, 'footer'),
                },
              })
              Object.assign(el.dataset, {
                hfKind: 'footer',
                hfSection: String(gapFooter.section),
                hfVariant: gapFooter.variant,
                hfPageIdx: String(k),
                hfPage: pageNoTextOf(k),
                hfTotal: String(visiblePages),
                hfSectionPages: String(sectionPages[k]),
              })
              el.style.top = 'auto'
              el.style.bottom = `${GAP_BAND + metrics.marginTop + box.footerDist}px`
              sizeGapHf(el, box, bodyLeftOf(prevSec, k))
              hfEls.push(el)
            }
            if (gapStripNeeded(gapHeader, edgeHeaderHf)) {
              const box = sectionPageBox(nextSec)
              const el = makeGapHfEl({
                kind: 'header',
                value: gapHeader.value ?? { text: '' },
                images: gapHeader.images,
                pageNo: pageNoTextOf(k + 1),
                pageTotal: visiblePages,
                sectionPages: sectionPages[k + 1],
                geom: {
                  ...hfStripGeom(nextSec, legacyBands),
                  stripLeft: gapStripLeft(nextSec, box, k + 1),
                  ...stripColumnW(gapHeader, 'header'),
                },
              })
              Object.assign(el.dataset, {
                hfKind: 'header',
                hfSection: String(gapHeader.section),
                hfVariant: gapHeader.variant,
                hfPageIdx: String(k + 1),
                hfPage: pageNoTextOf(k + 1),
                hfTotal: String(visiblePages),
                hfSectionPages: String(sectionPages[k + 1]),
              })
              el.style.bottom = 'auto'
              // the strip sits at w:headerDist even under a fixed top margin above it: Word lets
              // the body overprint the header there (probe 2026-10-30), as the first page draws it
              el.style.top = `calc(100% + ${box.headerDist - metrics.marginTop}px)`
              sizeGapHf(el, box, bodyLeftOf(nextSec, k + 1))
              hfEls.push(el)
            }
            // next page's floating header images (picture watermarks): behind-text,
            // positioned from that page's origin (the gap's bottom edge is marginTop
            // above it), like PaginationPreview's per-page watermark layer
            for (const img of gapHeader.floats) {
              hfEls.push(
                tagHfFloatEl(makeHfFloatImgEl(img, floatBoxOf(k + 1), 'gap'), gapHeader, k + 1),
              )
            }
            const hfProps =
              hfEls.length > 0
                ? {
                    hfEls,
                    // key must cover everything baked into the widgets (both pages'
                    // formatted numbers + total count, both sections' strip geometry,
                    // and the (section, variant) each strip edits — a Different First
                    // Page / Odd & Even toggle can swap the variant behind identical
                    // text), or stale PAGE/NUMPAGES / strip insets / edit targets
                    // survive reuse
                    hfKey: `${pageNoTextOf(k)}·${pageNoTextOf(k + 1)}·${visiblePages}·${sectionPages[k]}/${sectionPages[k + 1]}·${gapFooter.section}${gapFooter.variant[0]}·${gapHeader.section}${gapHeader.variant[0]}·${hfSig(gapFooter.value)}·${hfSig(gapHeader.value)}·f${floatSig(gapHeader.floats)}·g${alignHfToBody ? 1 : 0}:${stripGeomSig(prevSec, k)}:${stripGeomSig(nextSec, k + 1)}`,
                  }
                : {}
            // previous page's footnotes: rendered into the top of the gap (page-bottom area), with the gap enlarged by the reserved height.
            // in-table gaps carry no footnote area (absolute positioning inside a table-row is unreliable); footnotes stay in the end-of-document list
            let notes: HTMLElement | undefined
            let notesKey: string | undefined
            // the page's text area (footnotes excluded): dropped pictures fit above its bottom
            const prevContentH =
              twipsToPx(prevSec.pageHeight) -
              effectiveTopPx(prevSec, prevHf.headerPx) -
              metrics.marginBottom
            let notesMetrics: GapMetrics = { ...metrics, bodyHeight: prevContentH - fnH }
            if (items.length > 0) {
              const contentW = twipsToPx(
                prevSec.pageWidth - prevSec.marginLeft - prevSec.marginRight,
              )
              const notesLeft = bodyLeftOf(prevSec, k)
              notes = makeGapNotesEl(
                items,
                notesLeft,
                contentW,
                fnH,
                footnoteLineHeightPx(prevSec.docGrid),
                (id) => editNote('footnote', id),
              )
              notesKey = `${Math.round(fnH)}:${notesLeft.toFixed(1)}:${items.map((n) => `${n.no}${n.text}`).join('|')}`
              notesMetrics = {
                ...notesMetrics,
                marginBottom: metrics.marginBottom + fnH,
                bodyMarginBottom: metrics.marginBottom,
              }
            }
            const markShown = () => items.forEach((n) => gapIds.add(n.id))
            // the page lead comes from the PageCut (I11); the DOM only resolves the
            // ProseMirror position / element behind it. A lead the DOM cannot honour
            // counts as a pageCutMismatch (and the dropped gap as a boundary mismatch)
            const lead = cut.lead
            const missCut = (why: string) => {
              pageCutMismatch++
              if (pageCutDiag.length < 20) pageCutDiag.push(`page ${k + 2}: ${why}`)
            }
            if (lead.kind === 'block') {
              const el = blocks[lead.block]?.el
              if (!el) {
                missCut('block lead without element')
                return
              }
              // footnotes sit at the paper bottom (Word): shift past the padding
              if (notes && pad > 0) notes.style.top = `${5 + pad}px`
              gaps.push({
                el,
                page: k + 1,
                metrics:
                  pad > 0
                    ? {
                        ...notesMetrics,
                        marginBottom: notesMetrics.marginBottom + pad,
                        bodyPad: pad,
                        bodyMarginBottom: metrics.marginBottom,
                      }
                    : notesMetrics,
                ...(pullUp > 0.5 ? { pullUp } : {}),
                ...(cut.leadDropsSpaceBefore ? { suppressLeadMt: true } : {}),
                ...(cut.leadMtPx !== undefined ? { leadMtPx: cut.leadMtPx } : {}),
                ...(notes ? { notes, notesKey } : {}),
                ...hfProps,
              })
              markShown()
              return
            }
            if (lead.kind === 'tail') {
              // deliberate trailing blank page (document ends with a page break): no
              // anchor block exists — hang the gap at the document end so the blank
              // sheet paints (min-height extension below covers its paper height)
              if (k + 2 === slices.length) {
                gaps.push({
                  pos: editor.state.doc.content.size,
                  kind: 'inline',
                  page: k + 1,
                  metrics:
                    pad > 0
                      ? {
                          ...notesMetrics,
                          marginBottom: notesMetrics.marginBottom + pad,
                          bodyPad: pad,
                          bodyMarginBottom: metrics.marginBottom,
                        }
                      : notesMetrics,
                  ...(pullUp > 0.5 ? { pullUp } : {}),
                  ...hfProps,
                })
                markShown()
              }
              return
            }
            const b = blocks[lead.block]
            if (!b?.el) {
              missCut(`${lead.kind} lead without element`)
              return
            }
            const located = locatePageLead(editor.view, b.el, lead, factor, lineRectsOf)
            if (lead.kind === 'row' || lead.kind === 'cell') {
              if (lead.kind === 'row') {
                const tr = located.row
                if (!tr) {
                  missCut(`row ${lead.row} beyond ${located.rowCount ?? 0} DOM rows`)
                  return
                }
                if (located.pos === undefined) {
                  missCut(`row ${lead.row} has no ProseMirror position`)
                  return
                }
                // the I11 shadow of the row sampler: the measured row top must still be
                // where the DOM row sits (a tr's offset includes in-table gaps above it)
                const gapRects = Array.from(b.el.querySelectorAll('.page-gap-inline')).map((g) =>
                  g.getBoundingClientRect(),
                )
                const trTop = tr.getBoundingClientRect().top
                const gapsAbove = gapRects.reduce((s, g) => (g.top <= trTop ? s + g.height : s), 0)
                const off = (trTop - b.el.getBoundingClientRect().top - gapsAbove) / factor
                const rowTop = (b.tableRows ?? [])
                  .slice(0, lead.row)
                  .reduce((s, r) => s + r.height, 0)
                if (Math.abs(off - rowTop) >= LEAD_ROW_TOL_PX)
                  missCut(`row ${lead.row} DOM offset ${off.toFixed(1)} vs ${rowTop.toFixed(1)}`)
                // split floating table: the boundary is one of its row cuts, so the
                // page turn is an in-table gap of the float; the anchor paragraph
                // below it skips the same distance (carryGaps)
                const fsplit = floatSplits.find((f) =>
                  f.cutYs.some((y) => Math.abs(y - slice.start) < 0.5),
                )
                // w:tblHeader repetition: the engine reserved slice.repeatHeader.height
                // at the top of this page's column, so cloning the source header rows
                // below the gap fills exactly that space. Clones are decorations —
                // page-gap-inline keeps them out of the virtual coordinates.
                let repeatHeaderEls: HTMLElement[] | undefined
                let repeatHeaderPx = 0
                if (slice.repeatHeader) {
                  const tableEl = tr.closest('table')
                  const srcRows = tableEl
                    ? (Array.from(tableEl.querySelectorAll(':scope > tbody > tr')).filter(
                        (r) =>
                          !r.classList.contains('page-gap') &&
                          !r.classList.contains('page-repeat-header'),
                      ) as HTMLElement[])
                    : []
                  const els: HTMLElement[] = []
                  let acc = 0
                  for (const row of srcRows) {
                    if (acc >= slice.repeatHeader.height - 1.5) break
                    const clone = row.cloneNode(true) as HTMLElement
                    clone.classList.add('page-gap-inline', 'page-repeat-header')
                    clone.setAttribute('contenteditable', 'false')
                    els.push(clone)
                    acc += row.getBoundingClientRect().height / factor
                  }
                  if (els.length > 0) {
                    repeatHeaderEls = els
                    repeatHeaderPx = acc
                  }
                }
                // the spanning gap cell must cover exactly the table's column
                // grid: a wider colSpan adds phantom columns, which collapses
                // colgroup-less fixed-layout tables to ~1px columns (makeGapEl)
                const gridCols = Math.max(
                  1,
                  ...Array.from(
                    tr
                      .closest('table')
                      ?.querySelectorAll<HTMLTableRowElement>(':scope > tbody > tr') ?? [],
                  )
                    .filter(
                      (r) =>
                        !r.classList.contains('page-gap') &&
                        !r.classList.contains('page-repeat-header'),
                    )
                    .map((r) => Array.from(r.cells).reduce((s, c) => s + c.colSpan, 0)),
                )
                // no notes area in table gaps: pad the full remainder
                const tablePad = Math.round(remaining)
                gaps.push({
                  pos: located.pos,
                  kind: 'table',
                  cols: gridCols,
                  page: k + 1,
                  ...(fsplit ? { floatGap: true } : {}),
                  ...(repeatHeaderPx > 0 ? { repeatHeaderPx } : {}),
                  metrics:
                    tablePad > 0
                      ? {
                          ...metrics,
                          marginBottom: metrics.marginBottom + tablePad,
                          bodyMarginBottom: metrics.marginBottom,
                        }
                      : metrics,
                  ...hfProps,
                  ...(repeatHeaderEls
                    ? {
                        repeatHeaderEls,
                        // content signature: header edits with unchanged height
                        // must still rebuild the widgets (same rule as hfKey)
                        repeatHeaderKey: `${repeatHeaderEls.length}-${Math.round(slice.repeatHeader!.height)}-${hashStr(repeatHeaderEls.map((e) => e.innerHTML).join('§'))}`,
                      }
                    : {}),
                })
                if (fsplit) {
                  const gapH = metrics.marginBottom + tablePad + GAP_BAND + metrics.marginTop
                  carryGaps.set(fsplit.blockTop, (carryGaps.get(fsplit.blockTop) ?? 0) + gapH)
                }
                return
              }
              // in-row cut point (page break between a cell's lines): anchor at the first line after it
              const cutRow = located.row ?? null
              const anchor = located.anchor
              if (anchor == null) {
                missCut(`no line anchor after the cut in row ${lead.row}`)
                return
              }
              // anchors inside the read-only nested-table NodeView have no distinct PM
              // position (posAtDOM collapses them all to the node start): overlay markers
              if (located.overlay) {
                overlayCutAnchors.push(anchor)
                overlayPages.push(k + 1)
                return
              }
              const pos = located.pos
              if (pos == null) {
                missCut(`cell lead has no ProseMirror position`)
                return
              }
              const split = measured.rowSplits.find(
                (patch) => patch.blockTop === b.top && patch.row === lead.row,
              )
              // A planned multi-cell row owns all its fragments, even after a
              // shorter column ends partway through a three-page row.
              const cutCell =
                split && cutRow instanceof HTMLTableRowElement && cutRow.cells.length > 1
                  ? null
                  : singleCutCell(cutRow, anchor, factor)
              if (cutCell) {
                // single-column row: insert a real inline gap band; bleed to the paper
                // edges from the anchor's block (the widget's containing block)
                const r = (
                  anchorElement(anchor)?.closest('td > *, th > *') ?? cutCell
                ).getBoundingClientRect()
                gaps.push({
                  pos,
                  kind: 'cell',
                  page: k + 1,
                  metrics: {
                    ...metrics,
                    // rect offsets from the paper edge already include the page margins
                    marginLeft: (r.left - pmRect.left) / factor - pageLeftOf(nextSec),
                    marginRight: (pmRect.right - r.right) / factor - pageLeftOf(nextSec),
                  },
                  ...(pullUp > 0.5 ? { pullUp } : {}),
                  ...hfProps,
                })
              } else {
                const band =
                  cutRow instanceof HTMLTableRowElement
                    ? splitRowBand(
                        editor.view,
                        cutRow,
                        b.el.getBoundingClientRect().top + (lead.lineOffset ?? 0) * factor,
                        metrics.marginTop + GAP_BAND + metrics.marginBottom + pad,
                        factor,
                        split,
                        slices,
                        k,
                        rowFills.find((fill) => fill.blockTop === b.top && fill.row === lead.row),
                      )
                    : undefined
                if (band) {
                  splitBands.push(band)
                  gaps.push({
                    pos,
                    kind: 'cell',
                    page: k + 1,
                    metrics: {
                      ...metrics,
                      marginBottom: metrics.marginBottom + pad,
                      bodyMarginBottom: metrics.marginBottom,
                    },
                    splitBand: band,
                    ...hfProps,
                  })
                } else gaps.push({ pos, kind: 'cut', page: k + 1, metrics })
              }
              return
            }
            // mid-paragraph page break (line-level cut point): insert an inline gap at the
            // broken line. Fallback: font-load reflow can leave lineStartAnchor's exact-offset
            // match just outside tolerance; the first line after the cut still gets the gap
            const pos = located.pos
            if (pos == null) {
              console.warn('[pagination] no line anchor at page boundary', slice.start)
              missCut('no line anchor at the cut')
              return
            }
            // fold the block's offset from the paper edge (page margin + indent) into negative margins so the gap spans exactly the paper width
            const elRect = b.el.getBoundingClientRect()
            gaps.push({
              pos,
              page: k + 1,
              metrics: {
                ...notesMetrics,
                marginLeft: (elRect.left - pmRect.left) / factor - pageLeftOf(nextSec),
                marginRight: (pmRect.right - elRect.right) / factor - pageLeftOf(nextSec),
              },
              ...(pullUp > 0.5 ? { pullUp } : {}),
              ...(notes ? { notes, notesKey } : {}),
              ...hfProps,
            })
            markShown()
          })
          // first page has no gap widget; its floating header images ride a
          // dedicated zero-height widget at the document start
          if (slices.length > 0) {
            const firstHeader = pageHfOf(0, 'header')
            const floats = firstHeader.floats
            if (floats.length > 0) {
              const box = floatBoxOf(0)
              firstPageFloats = {
                els: floats.map((img) =>
                  tagHfFloatEl(makeHfFloatImgEl(img, box, 'lead'), firstHeader, 0),
                ),
                key: `${floatSig(floats)}·${Math.round(box.pageW)}x${Math.round(box.pageH)}·${Math.round(box.marginLeft)}·${Math.round(box.hostLeft ?? 0)}·${Math.round(box.marginTop)}·${Math.round(box.sectMarginTop)}·${Math.round(box.paperX ?? 0)}`,
              }
            }
          }
          // silently dropped boundaries merge two pages into one giant page — surface them
          const boundaries = slices.slice(1).filter((s, k) => s.start !== slices[k].start).length
          if (gaps.length + overlayCutAnchors.length !== boundaries) {
            gapBoundaryMismatch++
            console.warn(
              `[pagination] ${gaps.length + overlayCutAnchors.length} page gaps built for ${boundaries} boundaries`,
            )
          }
        }
        tGapsBuild = performance.now() - tGaps0
        const tSet0 = performance.now()
        const syncMs: Array<[string, number]> = []
        let tStage = tSet0
        const stage = (name: string) => {
          const now = performance.now()
          syncMs.push([name, Math.round(now - tStage)])
          tStage = now
        }
        const layoutBatch = new LayoutBatch(editor.view)
        // split declared-height rows: resolve the engine's target heights to tr elements
        const rowFillEls: RowFillTarget[] = []
        for (const f of rowFills) {
          const b = blocks[blockIndex.firstAtTop(f.blockTop, (bb) => !!bb.tableRows)]
          if (!b?.el) continue
          const tr = outerTableRows(b.el)[f.row]
          if (tr) rowFillEls.push({ el: tr, ...f })
        }
        const rowFillsChanged = setRowFills(editor.view, rowFillEls, layoutBatch)
        stage('rowFills')
        // oversized single-line blocks: resolve the engine's page-bottom clips to their elements
        const oversizeEls: Array<{ el: HTMLElement; clipPx: number }> = []
        for (const c of oversizeClips) {
          const b =
            blocks[blockIndex.firstAtTop(c.blockTop, (bb) => bb.oversizeLineH !== undefined)]
          if (b?.el) oversizeEls.push({ el: b.el, clipPx: c.clipPx })
        }
        setOversizeClips(editor.view, oversizeEls)
        stage('oversize')
        // page/margin-anchored floated tables: resolve the engine's Y shifts to table elements
        const floatVEls: Array<{
          el: Element
          dyPx: number
          flow?: boolean
          carryPx?: number
          pull?: boolean
        }> = []
        // blocks by rounded top: a scan per shift was floats × blocks on picture-heavy
        // documents; the first match in document order wins, as the scan did
        const blockAtTop = (pred: (b: BlockBox) => boolean) => {
          const byTop = new Map<number, Array<{ i: number; bb: BlockBox }>>()
          blocks.forEach((bb, i) => {
            if (!pred(bb)) return
            const k = Math.round(bb.top)
            const list = byTop.get(k)
            if (list) list.push({ i, bb })
            else byTop.set(k, [{ i, bb }])
          })
          return (top: number): BlockBox | undefined => {
            const k = Math.round(top)
            let hit: { i: number; bb: BlockBox } | undefined
            for (const kk of [k - 1, k, k + 1]) {
              const c = byTop.get(kk)?.find((e) => Math.abs(e.bb.top - top) < 0.5)
              if (c && (!hit || c.i < hit.i)) hit = c
            }
            return hit?.bb
          }
        }
        const pageRelBlockAt = blockAtTop((bb) => bb.pageRelVyPx !== undefined)
        let pictureShiftsChanged = false
        for (const f of floatVShifts) {
          const picture = f.el?.parentElement === pm ? f.el : undefined
          const el = picture ?? pageRelBlockAt(f.blockTop)?.el
          if (el) floatVEls.push({ el, dyPx: f.dyPx })
          if (picture && Math.abs((Number(picture.dataset.tblpDy) || 0) - f.dyPx) >= 0.5)
            pictureShiftsChanged = true
        }
        const pictureAt = blockAtTop((bb) => !!bb.floatPicture)
        for (const f of floatPullUps) {
          const b = pictureAt(f.blockTop)
          if (b?.el) floatVEls.push({ el: b.el, dyPx: f.dyPx, pull: true })
        }
        for (const f of floatCarries) {
          const b = blocks.find(
            (bb) =>
              !!bb.el &&
              !bb.floated &&
              Math.abs(bb.top - (bb.carryAppliedPx ?? 0) - f.blockTop) < 0.5,
          )
          if (b?.el && f.carryPx > 0.5) floatVEls.push({ el: b.el, dyPx: 0, carryPx: f.carryPx })
        }
        const floatTableAt = blockAtTop((bb) => Boolean(bb.floatTable))
        for (const f of floatFlows) {
          const b = floatTableAt(f.blockTop)
          if (b?.el) floatVEls.push({ el: b.el, dyPx: 0, flow: true })
        }
        // split floating table: its anchor paragraph (the next block) starts
        // beside the last portion — a flow spacer carries it past the earlier
        // portions, a gap-sized spacer past the table's in-table gaps
        for (const f of floatSplits) {
          const bi = blockIndex.firstAtTop(f.blockTop, (bb) => !!bb.el && !!bb.floatTable)
          const anchor = bi >= 0 ? blocks[bi + 1] : undefined
          if (!anchor?.el || anchor.floated) continue
          const carry = f.blockTop + f.carryPx - (anchor.top - (anchor.carryAppliedPx ?? 0))
          if (carry > 0.5) floatVEls.push({ el: anchor.el, dyPx: 0, carryPx: carry })
          const gapPx = carryGaps.get(f.blockTop) ?? 0
          if (gapPx > 0.5) {
            gaps.push({
              el: anchor.el,
              carryPx: gapPx,
              metrics: { marginTop: 0, marginBottom: 0, marginLeft: 0, marginRight: 0 },
            })
            carries.push({ y: anchor.top, px: Math.round(gapPx) })
          }
        }
        // the cuts learn the gap widgets' geometry: every page reader below
        // (float shifts, cell boxes, frames, status bar, thumbnails) reads them
        applyGapLedger(cuts, gapLedgerOf(gaps, overlayPages))
        if (pageLayoutRef.current) pageLayoutRef.current.carries = carries
        // no gap widgets (web / read mode, one page): the flow is the page
        const ledgered = cuts.some((c) => c.gap)
        setFloatVShifts(editor.view, floatVEls, layoutBatch)
        stage('floatV')
        const splitDecorations = splitRowDecorations(editor.view, splitBands, factor, lineRectsOf)
        const positionsByCut = setPageGaps(
          editor.view,
          gaps,
          firstPageFloats,
          layoutBatch,
          splitDecorations,
        )
        stage('pageGaps')
        // mixed-column canvas: paint the engine's regions via per-block width/translate decorations
        const colSpecs =
          viewMode === 'print' && !readMode && colMode === 'mixed' && secList
            ? columnLayoutSpecs(blocks, slices, secList)
            : []
        // unequal columns: a block's width follows the column it lands in,
        // which follows its measured height — one more pass per change, and a
        // block ping-ponging between columns is pinned to its narrower width
        const colGranted = widthPassGate(colWidthPass, colSpecs)
        // sectPr w:vAlign pages ride the same visual-translate channel
        const vaSpecs =
          viewMode === 'print' && !readMode && secList && hfHs
            ? vAlignShiftSpecs(blocks, slices, secList, sectionGeoms(secList, hfHs))
            : []
        // sections whose content width differs from the canvas section: per-block wrap widths
        const secWSpecs =
          viewMode === 'print' && !readMode && secList && hfHs
            ? sectionWidthSpecs(blocks, secList, sectionGeoms(secList, hfHs), paperWPx)
            : []
        // sections disagreeing on the typed docGrid pitch: per-block pitch vars
        const gridSpecs =
          viewMode === 'print' && !readMode && secList ? sectionGridPitchSpecs(blocks, secList) : []
        // sections disagreeing on the docGrid charSpace delta: per-block letter-spacing vars
        const charSpecs =
          viewMode === 'print' && !readMode && secList
            ? sectionCharSpaceSpecs(blocks, secList, doc.parsed.balanceDbcsSpacing === true)
            : []
        // sections disagreeing on the top margin: per-block --doc-margin-top for page-relative anchors
        const topSpecs =
          viewMode === 'print' && !readMode && secList ? sectionTopMarginSpecs(blocks, secList) : []
        // page-opening sections clear the previous section's page-bottom floats
        const sectStartSpecs =
          viewMode === 'print' && !readMode && secList ? sectionPageStartSpecs(blocks, secList) : []
        // w:mirrorMargins: even pages translate onto the swapped text column
        const mirrorSpecs =
          viewMode === 'print' && !readMode && mirrorMargins
            ? mirrorMarginSpecs(
                blocks,
                slices,
                secList ?? [],
                section,
                secList ? pageNumbers(slices, secList) : slices.map((_, n) => n + 1),
              )
            : []
        // sectPr w:textDirection sections: writing-mode boxes placed sideways (width wins)
        const vertSpecs =
          viewMode === 'print' && !readMode && secList && hfHs
            ? verticalTextSpecs(blocks, slices, secList, sectionGeoms(secList, hfHs))
            : []
        // one spec per block: mixed-column placement wins the width, translates add up
        const specLists = [
          gridSpecs,
          charSpecs,
          topSpecs,
          sectStartSpecs,
          secWSpecs,
          mirrorSpecs,
          colSpecs,
          vaSpecs,
          vertSpecs,
        ].filter((l) => l.length > 0)
        let layoutSpecs = specLists.flat()
        if (specLists.length > 1) {
          const mergedSpecs = new Map<HTMLElement, ColumnBlockPlacement>()
          for (const s of layoutSpecs) {
            const prev = mergedSpecs.get(s.el)
            mergedSpecs.set(
              s.el,
              prev ? { ...prev, ...s, dx: prev.dx + s.dx, dy: prev.dy + s.dy } : s,
            )
          }
          layoutSpecs = [...mergedSpecs.values()]
        }
        setColumnLayout(editor.view, layoutSpecs, layoutBatch)
        stage('columnLayout')
        const tCommit0 = performance.now()
        // Read column widths and indents in the same layout as the cuts. Restore
        // the displayed gaps together with their replacements in this commit.
        pm.classList.remove('measuring-natural')
        releaseSectionClears()
        layoutBatch.commit(tocUpdate)
        if (tocUpdate) carryDocSeen(editor, tocUpdate.before)
        // The commit may replace a TOC NodeView. Apply bookmark displays to
        // the mounted field, keeping the file's cached result on pristine open.
        if (viewMode === 'print' && !readMode && slices.length > 0) {
          const lines = pm.querySelectorAll<HTMLElement>('.doc-toc-line[data-toc-anchor]')
          if (lines.length)
            backfillTocAnchors(lines, doc.parsed.blocks, { blocks, cuts }, dirtyRef.current)
        }
        if (
          viewMode === 'print' &&
          !readMode &&
          (tocUpdate?.doc ?? measuredDocument) === editor.state.doc &&
          pageLayoutRef.current?.cuts === cuts
        ) {
          pageLayoutRef.current.pageStarts = {
            document: editor.state.doc,
            positions: physicalPagePositions(slices, positionsByCut),
          }
        }
        tCommit = performance.now() - tCommit0
        stage('commit')
        // in-table gap bands live in the spanning cell's coordinate space:
        // re-anchor them to the paper before the strips are measured/aligned
        alignTableGapFills(pm, factor)
        alignSplitRowContent(editor.view, splitBands, factor)
        stage('tableGapFills')
        if ((secWSpecs.length > 0 || mirrorMargins) && section) {
          const cSet = secList?.[0]?.settings ?? section
          alignGapHfStrips(pm, pageLeftOf(cSet) + twipsToPx(cSet.marginLeft), factor)
        }
        stage('hfStrips')
        // after setPageGaps: widget insertion is synchronous, so anchor rects are final
        if (ledgered)
          stampGapFlowTops(pm, cuts, pm.getBoundingClientRect().top + mTopPx * factor, factor)
        syncFloatShifts(
          pm,
          floats,
          pm.getBoundingClientRect().top + mTopPx * factor,
          factor,
          mTopPx - twipsToPx((sections[0]?.settings ?? section)?.marginTop ?? 0),
          ledgered ? { cuts, carries } : undefined,
        )
        stage('floatShifts')
        // Word keeps anchored objects on the page: cell boxes lifted past the
        // paper top by a negative anchor offset are pushed back down
        clampCellBoxTops(pm, pm.getBoundingClientRect().top, factor)
        clampCellImageTops(pm, factor)
        pinCellBoxesToPage(pm, factor, cuts)
        pinPageRelXPictures(pm, factor, cuts)
        pinParagraphRelVPictures(
          pm,
          planOf,
          new Set(gaps.flatMap((g) => ('el' in g && g.suppressLeadMt ? [g.el] : []))),
        )
        stage('clampCells')
        syncCutOverlays((pm.closest('.page-wrap') as HTMLElement) ?? pm, overlayCutAnchors, factor)
        stage('cutOverlays')
        {
          // page border (w:pgBorders): per-page overlay boxes (w:display can
          // exclude pages; the border must not run through the page gaps)
          const pbSec = secList?.[0]?.settings ?? section
          const borderStyle = pbSec ? pageBorderStyleOf(pbSec) : null
          const wrapEl = (pm.closest('.page-wrap') as HTMLElement) ?? pm
          const firstFrame = pbSec
            ? { left: pageLeftOf(pbSec), width: twipsToPx(pbSec.pageWidth) }
            : undefined
          annotationFirstPageRef.current = firstFrame
          syncPageBorders(wrapEl, borderStyle, factor, firstFrame, cuts)
          stage('pageBorders')
          syncLineNumbers(wrapEl, pm, blocks, secList ?? [], factor, blockMetaOf, firstFrame, cuts)
          stage('lineNumbers')
          // differing-width documents paint one sheet per page (the shared paper is transparent)
          syncPageSheets(
            wrapEl,
            factor,
            mixedPaper && viewMode === 'print' && !readMode ? (firstFrame ?? null) : null,
            cuts,
            (cut) => {
              const set = secList?.[cut.section]?.settings ?? pbSec!
              const sides = pageMargins(set, cut.pageNo, mirrorMargins)
              return {
                top: effectiveTopPx(set, cut.hf.headerPx),
                bottom: effectiveBottomPx(set, cut.hf.footerPx),
                left: twipsToPx(sides.left),
                right: twipsToPx(sides.right),
              }
            },
          )
        }
        stage('sheets')
        tSetGaps = performance.now() - tSet0
        if (obstaclesChanged) followUp('obstacles')
        // Moving an earlier picture changes the natural CSS slots of later
        // floats even if the editor's total height did not change.
        if (pictureShiftsChanged) followUp('side-picture-shifts')
        // A row moving down the page does not change its fill. Only new row
        // heights invalidate the slices measured before the commit.
        if (rowFillsChanged) followUp('rowFills')
        // freshly applied wrap widths (section widths, unequal column widths,
        // vertical-text line lengths) change line breaks: one follow-up remeasure with them in the DOM
        const wSig = wrapWidthSig([...secWSpecs, ...colSpecs, ...vertSpecs, ...sectStartSpecs])
        let wrapWidthsChanged = false
        if (wSig !== secWidthSig) {
          secWidthSig = wSig
          wrapWidthsChanged = true
          followUp('width')
        }
        if (colGranted) {
          wrapWidthsChanged = true
          followUp('columns')
        }
        // freshly applied per-block letter-spacing changes line breaks the same way
        const cSig =
          charSpecs.length === 0
            ? ''
            : `${charSpecs.length}:${[...new Set(charSpecs.map((s) => s.charSpacePt))].join(',')}`
        if (cSig !== charSpaceSig) {
          charSpaceSig = cSig
          wrapWidthsChanged = true
          followUp('charSpace')
        }
        // the shrink loops measured line breaks the new widths just moved;
        // their re-decision rides the follow-up pass already scheduled
        if (wrapWidthsChanged) document.dispatchEvent(new Event(WRAP_WIDTHS_COMMITTED_EVENT))
        // the last page paints as a full sheet like the ones above it:
        // extend the canvas to that page's paper bottom, measured from the last gap
        const bands = pagePaperEdges(cuts, mTopPx).filter((e) => e.gap.kind !== 'cut')
        const lastBand = bands[bands.length - 1]
        if (lastBand && slices.length > 1) {
          const last = slices[slices.length - 1]
          const lastSec = secList?.[last.section]?.settings ?? section
          const lastHf = hfHs?.[last.section] ?? singleHfPx
          const paperTop = lastBand.gapBottom - effectiveTopPx(lastSec, lastHf.headerPx)
          if (pageReaderShadow.enabled) {
            const gapEls = pm.querySelectorAll(PAGE_TURN_SEL)
            const lastGapEl = gapEls[gapEls.length - 1]
            const domTop = lastGapEl
              ? (lastGapEl.getBoundingClientRect().bottom - pm.getBoundingClientRect().top) /
                  factor -
                effectiveTopPx(lastSec, lastHf.headerPx)
              : NaN
            if (!(Math.abs(domTop - paperTop) <= 1))
              pageReaderShadow.report('lastPaper', domTop.toFixed(1), paperTop.toFixed(1))
          }
          const paperH = Math.round(paperTop + twipsToPx(lastSec.pageHeight))
          pm.style.minHeight = `${paperH}px`
          // a mixed-column last page keeps its columns stacked in the flow with no
          // following gap to pull up over the vacated space: pin the box to the
          // paper bottom (the stacked tail below holds nothing visible)
          const stackedTail = last.regions && colMode === 'mixed' && (last.physHeight ?? 0) > 0
          if (stackedTail) pm.style.height = `${paperH}px`
          else pm.style.removeProperty('height')
        } else {
          pm.style.removeProperty('min-height')
          pm.style.removeProperty('height')
        }
        // endnote area: Word puts it right after the last body line, not at the page
        // bottom — anchor it to the flow end measured in the final display state
        setEndnotesAreaTop(
          endnoteItems.length > 0
            ? endnotesAnchorY(
                pm,
                (pm.closest('.page-wrap') ?? pm).getBoundingClientRect().top,
                factor,
              )
            : null,
        )
        // for real-device verification/troubleshooting: current slices and block geometry (read-only snapshot, no functional dependency)
        ;(window as unknown as Record<string, unknown>).__pageDebug = {
          slices,
          fastPasses,
          fastReject,
          gapBoundaryMismatch,
          pageCutMismatch,
          pageCutDiag,
          get pageReaderMismatch() {
            return pageReaderShadow.count
          },
          get pageReaderDiag() {
            return pageReaderShadow.diag
          },
          pageReaderShadowed: pageReaderShadow.enabled,
          pageCuts,
          floatSplits,
          pageCutSig: pageCutSignature(pageCuts),
          planDiff,
          planDiffHistogram: planDiffHistogram(planDiff),
          obstacleShadow: { wrappers: obstacleShadow.wrappers, boxes: obstacleShadow.boxes },
          layoutHealth: layoutHealth.snapshot(),
          carriedSamples,
          resumePasses,
          resumeReject,
          resumePage,
          resumeDiag,
          colMode,
          retrigger,
          retriggerLog: chain.log,
          followUps: chain.passes,
          // live: a refusal after the last pass must be visible too
          get loopStops() {
            return chain.stops
          },
          get tabFreezes() {
            return tabLayoutDiag.freezes
          },
          sliceIterationsCapped: lastOut?.iterationsCapped ?? false,
          sliceRunaway: lastOut?.runaway ?? false,
          rowSplitOverflows: lastOut?.rowSplitOverflows ?? 0,
          colSpecs: colSpecs.map((s) => ({
            w: s.widthPx === undefined ? null : Math.round(s.widthPx),
            dx: Math.round(s.dx),
            dy: Math.round(s.dy),
            cls: s.el.className.slice(0, 30),
          })),
          secs: secList?.map((s, i) => ({
            startType: s.startType,
            cols: sectionColumns(s),
            first: s.firstBlockIndex,
            last: s.lastBlockIndex,
            contentH: hfHs
              ? Math.round(sectionGeoms(secList, hfHs)[i]?.contentHeight ?? -1)
              : undefined,
          })),
          blocks: blocks.map((b) => ({
            top: b.top,
            height: b.height,
            docxIndex: b.docxIndex,
            section: b.section,
            empty: b.emptyPara,
            nLines: b.lineBoxes?.length,
            oversize: b.oversizeLineH,
          })),
          tableRows: blocks
            .filter((b) => b.tableRows)
            .map((b) => ({
              top: b.top,
              rows: b.tableRows!.map((r) => ({
                h: Math.round(r.height),
                cb: r.contentBottom === undefined ? null : Math.round(r.contentBottom),
                cuts: r.cutYs?.map((c) => Math.round(c)) ?? null,
              })),
            })),
          remeasureMs: performance.now() - tStart,
          measureMs: tMeasure,
          sliceMs: tSlice,
          sliceIters,
          sliceSplit,
          commitMs: tCommit,
          syncMs,
          gapsBuildMs: tGapsBuild,
          setGapsMs: tSetGaps,
        }
        requestAnimationFrame(() => {
          const tf = performance.now()
          requestAnimationFrame(() => {
            const dbg = (window as unknown as Record<string, Record<string, unknown>>).__pageDebug
            if (dbg) dbg.frameMs = performance.now() - tf
          })
        })
        setGapNoteIds((prev) => {
          if (prev.size === gapIds.size && [...gapIds].every((id) => prev.has(id))) return prev
          return gapIds
        })
      }
      setLayoutRev((v) => v + 1)
    }
    const onUpdate = (
      fastIndex: number | null = null,
      dirtyIndex: number | null = fastIndex,
      isFollowUp = false,
    ) => {
      if (disposed) return
      invalidateImagePageLayout(editor)
      if (fastIndex === null) fastEdits = null
      else fastEdits?.add(fastIndex)
      dirtyFrom = dirtyIndex === null || dirtyFrom === null ? null : Math.min(dirtyFrom, dirtyIndex)
      // while the tail streams, chunks land every few frames: a plain debounce
      // would either never fire (dense chunks) or pay a whole-document pass
      // per chunk (sparse ones); keep the pass already due and pace new ones
      if (isPhasedContentPending()) {
        if (timer) return
        // a whole-document pass grows with the streamed content; keep it to a
        // fraction of the streaming time so the tail lands sooner
        const gap = Math.min(
          STREAMING_PASS_GAP_MAX_MS,
          Math.max(STREAMING_PASS_GAP_MS, lastPassMs * STREAMING_PASS_DUTY),
        )
        const delay = Math.max(300, gap - (performance.now() - lastPassAt))
        timer = window.setTimeout(remeasure, delay)
        return
      }
      if (timer) window.clearTimeout(timer)
      // a whole-document pass after every pause blocks typing on long
      // documents: wait longer when the last pass was slow (Word paginates in
      // the background too); short documents keep the 300 ms feel. A typed
      // edit arriving after a follow-up re-arms the timer with the edit delay.
      timer = window.setTimeout(
        remeasure,
        isFollowUp
          ? FOLLOW_UP_PASS_DELAY_MS
          : Math.min(EDIT_PASS_DEBOUNCE_MAX_MS, Math.max(300, lastPassMs * EDIT_PASS_DUTY)),
      )
    }
    // while a phased open streams its tail, this effect re-runs as the section
    // state fills in: a synchronous whole-document pass per run made a long
    // open quadratic, so the paced scheduler takes it (the last chunk's update
    // still lands a full pass once the tail has settled)
    if (isPhasedContentPending()) onUpdate()
    else remeasure()
    // async @font-face loading triggers a full reflow (line-break points change); pagination
    // must be remeasured, and cached line samples invalidated (block heights may not change)
    // header/footer strips probed under a fallback face re-measure too
    // (debounced: loadingdone fires per face, thousands of times on CJK documents)
    let hfTimer: number | undefined
    const applyFontChange = (reprobeHf: boolean) => {
      bumpLineSampleFontEpoch()
      // strut metrics measured under a fallback face before a bundled font loaded
      if (takeSettledMetricFaces()) {
        const parsed = fileCtxRef.current.doc?.parsed
        const live = liveStylesRef.current
        if (parsed) {
          setDocCss(
            docStyleCss(live?.parsed === parsed ? { ...parsed, styles: live.styles } : parsed),
          )
        }
      }
      if (reprobeHf) {
        bumpHfProbeFontEpoch()
        if (hfTimer) window.clearTimeout(hfTimer)
        hfTimer = window.setTimeout(() => setHfMeasureEpoch((e) => e + 1), 300)
      }
      onUpdate()
    }
    const flushParkedFonts = () => {
      const change = parkedCanvasFonts.current
      if (change?.doc !== doc) return
      parkedCanvasFonts.current = null
      applyFontChange(change.reprobeHf)
    }
    const onFontsChanged = (reprobeHf: boolean) => {
      if (disposed) return
      if (canvasParked()) {
        // Chromium activates fonts on each switch to print media. Both the
        // ready promise and loadingdone can settle while the canvas is hidden.
        parkedCanvasFonts.current = {
          doc,
          reprobeHf: reprobeHf || !!parkedCanvasFonts.current?.reprobeHf,
        }
        return
      }
      applyFontChange(reprobeHf)
    }
    const resumeCanvas = () => {
      flushParkedFonts()
      if (pendingPass && timer === null) onUpdate()
    }
    appRoot?.addEventListener(PRINT_CANVAS_RESUMED, resumeCanvas)
    flushPaginationRef.current = () => {
      flushParkedFonts()
      if (!pendingPass && timer === null) return
      if (timer !== null) window.clearTimeout(timer)
      remeasure(true)
    }
    // the epoch bump re-runs this effect; an already-settled ready promise must not re-probe
    const fontsLoading = document.fonts.status === 'loading'
    document.fonts.ready.then(() => onFontsChanged(fontsLoading)).catch(() => {})
    const onLoadingDone = () => onFontsChanged(true)
    document.fonts.addEventListener('loadingdone', onLoadingDone)
    scroller.addEventListener('scroll', locate, { passive: true })
    const onDocUpdate = ({ transaction }: { transaction: Transaction }) => {
      resetWidthPassHistory(colWidthPass)
      onUpdate(singleInlineEditIndex(transaction), firstChangedTopLevelIndex(transaction))
      const geometry = transaction.getMeta(COMMIT_GEOMETRY) as
        true | GeometryPaperAnchor | undefined
      if (viewMode === 'print' && !readMode && (geometry || changesTableGrid(transaction))) {
        settleGeometry(typeof geometry === 'object' ? geometry : undefined)
      }
    }
    editor?.on('update', onDocUpdate)
    // justify-shrink re-decides via decoration-only transactions that move the
    // wrap points of justified paragraphs; tiptap 'update' fires only on doc
    // changes, so without this the inline gap widgets keep their pre-shrink cut
    // positions and force a stretched-sparse page-last line (r177). The stale
    // block re-samples via the shrink fingerprint in lineSampleSig.
    // the shrink list covers every justified paragraph; only the entries that
    // differ from the last list moved a wrap point, so the pass resumes there
    let shrinkSig = new Map<number, string>()
    const onShrinkTr = (props: { transaction: Transaction }) => {
      const decos = props.transaction.getMeta(justifyShrinkPluginKey) as
        Array<{ from: number; to: number; type?: { attrs?: { style?: string } } }> | undefined
      if (decos && editor) {
        const next = new Map<number, string>()
        // guard: DecorationSet.create nulls out consumed entries of the array
        // it is handed — a plugin seeing this meta first must not crash us
        for (const d of decos) if (d) next.set(d.from, `${d.to}:${d.type?.attrs?.style ?? ''}`)
        let minPos = Infinity
        for (const [from, sig] of next)
          if (shrinkSig.get(from) !== sig) minPos = Math.min(minPos, from)
        for (const from of shrinkSig.keys()) if (!next.has(from)) minPos = Math.min(minPos, from)
        shrinkSig = next
        if (minPos === Infinity) return
        const { doc: pmDoc } = editor.state
        followUpAt('justify-shrink', pmDoc.resolve(Math.min(minPos, pmDoc.content.size)).index(0))
        return
      }
      if (props.transaction.getMeta(floatFlowChangedMeta)) followUp('float-flow')
      const tabFrom = props.transaction.getMeta(tabReflowMeta) as number | undefined
      if (tabFrom !== undefined && editor) {
        const { doc: pmDoc } = editor.state
        followUpAt('tab-wrap', pmDoc.resolve(Math.min(tabFrom, pmDoc.content.size)).index(0))
      }
    }
    editor?.on('transaction', onShrinkTr)
    return () => {
      disposed = true
      invalidateImagePageLayout(editor)
      flushPaginationRef.current = () => {}
      if (timer) window.clearTimeout(timer)
      if (hfTimer) window.clearTimeout(hfTimer)
      appRoot?.removeEventListener(PRINT_CANVAS_RESUMED, resumeCanvas)
      document.fonts.removeEventListener('loadingdone', onLoadingDone)
      scroller.removeEventListener('scroll', locate)
      editor?.off('update', onDocUpdate)
      editor?.off('transaction', onShrinkTr)
    }
  }, [
    doc,
    section,
    sections,
    zoom,
    editor,
    modelOwner,
    openedOwner,
    viewMode,
    readMode,
    blockMetaOf,
    blockPlans,
    pageFootnotesOf,
    endnoteItems,
    editNote,
    canvasTop,
    effTopSingle,
    effBottomSingle,
    singleVariantGeom,
    singleHfPx,
    hfHeightsOf,
    measureSingleFlow,
    colMode,
    hasVertical,
    watermarkDirty,
    colGeomsFor,
    header,
    footer,
    hfVariants,
    titlePg,
    evenOddHf,
    mirrorMargins,
    hfState,
    hfSections,
    hfResolveAt,
    legacyBands,
    comments,
    commentsUi.cards,
    commentsUi.panel,
    // display-mode toggles reflow the text (No Markup hides deletions) and gate
    // the change bars, but dispatch no doc change: remeasure must follow them
    // (revisions-in-balloons lifts deletions out of the flow the same way)
    revisionDisplay,
    balloonMode,
    delSectBreaks,
    pendingWatermarkImage,
  ])

  // section at the cursor: the target the Layout tab acts on
  useEffect(() => {
    if (!editor || sections.length === 0) {
      setActiveSection(0)
      return
    }
    const locateSection = () => {
      const selection = editor.state.selection
      const $head = selection instanceof NodeSelection ? selection.$from : selection.$head
      const topIndex = $head.index(0)
      const live = liveSectionsForDocument(sections, editor.state.doc, delSectBreaks)
      const owner = live[sectionIndexAtBlock(editor.state.doc, live, topIndex)]
      setActiveSection(Math.max(0, sourceSectionIndex(sections, owner)))
      if (!mirrorMargins) return
      const layout = pageLayoutRef.current
      const el = $head.depth > 0 ? editor.view.nodeDOM($head.before(1)) : null
      // a fresh layout decoration redraws the node, so the measured element may be
      // the block's previous DOM: fall back to its data-idx identity
      const idx = el instanceof HTMLElement ? el.dataset.idx : undefined
      const block =
        layout && el
          ? layout.blocks.find(
              (b) => b.el === el || (idx !== undefined && String(b.docxIndex) === idx),
            )
          : undefined
      setCaretPageNo(
        block && layout
          ? (pageNumbers(layout.slices, layout.sections as SectionInfo[])[
              pageOfY(layout.slices, block.top)
            ] ?? 1)
          : 1,
      )
    }
    locateCaretPageRef.current = locateSection
    locateSection()
    editor.on('selectionUpdate', locateSection)
    return () => {
      editor.off('selectionUpdate', locateSection)
    }
  }, [editor, sections, mirrorMargins, delSectBreaks, docVersion])

  // Word count and review ranges share the status refresh. A trailing throttle
  // still delivers updates when typing or phased opening continues.
  const [wordCount, setWordCount] = useState(0)
  // Word's "selected/total" pair; 0 means no selection, so the bar falls back
  // to the plain total. Cheap enough (a text range, not a document walk) to
  // follow the selection directly rather than ride the throttle above.
  const [selectionWordCount, setSelectionWordCount] = useState(0)
  const [selectionHead, setSelectionHead] = useState(0)
  // changes outside the body: notes and header / footer parts follow their models,
  // textboxes and note anchors the document (revisionRanges refreshes with it)
  const storyRevisions = useMemo<StoryRevision[]>(() => {
    if (!editor || !doc) return []
    const pmDoc = editor.state.doc
    return [
      ...collectHfRevisions(hfState),
      ...collectTextboxRevisions(pmDoc),
      ...collectNoteRevisions(pmDoc, 'footnote', footnotes),
      ...collectNoteRevisions(pmDoc, 'endnote', endnotes),
    ]
    // revisionRanges: the throttled document-change trigger
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, doc, hfState, footnotes, endnotes, revisionRanges])
  storyRevisionsRef.current = storyRevisions
  const allRevisions = useMemo(
    () => (storyRevisions.length ? [...revisionRanges, ...storyRevisions] : revisionRanges),
    [revisionRanges, storyRevisions],
  )
  const revisionCount = allRevisions.length
  const shownRevisions = useMemo(
    () => filterRevisions(allRevisions, revisionFilter),
    [allRevisions, revisionFilter],
  )
  const reviewAuthors = useMemo(() => revisionAuthors(allRevisions), [allRevisions])
  const reviewEntries = useMemo(
    () => (editor ? buildReviewEntries(editor.state.doc, shownRevisions, reviewAuthors) : []),
    [editor, shownRevisions, reviewAuthors],
  )
  const revisionAuthorStyle = useMemo(
    () => revisionAuthorCss(reviewAuthors, revisionFilter.hiddenAuthors, movesByAuthor(tcOptions)),
    [reviewAuthors, revisionFilter.hiddenAuthors, tcOptions],
  )
  const isActiveEntry = (e: ReviewEntry) =>
    e.rev.story
      ? e.rev.story.id === activeStoryId
      : activeStoryId === null && selectionHead >= e.rev.from && selectionHead <= e.rev.to
  const activeReviewIndex = useMemo(
    () => reviewEntries.findIndex(isActiveEntry),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [reviewEntries, selectionHead, activeStoryId],
  )
  // the AI panel list counts every pending change, untouched by the Show Markup filters
  const allReviewEntries = useMemo(
    () => (editor ? buildReviewEntries(editor.state.doc, allRevisions, reviewAuthors) : []),
    [editor, allRevisions, reviewAuthors],
  )
  const activeAllReviewIndex = useMemo(
    () => allReviewEntries.findIndex(isActiveEntry),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [allReviewEntries, selectionHead, activeStoryId],
  )
  useEffect(() => {
    if (!editor) return
    const refreshSelection = () => {
      setSelectionWordCount(selectedWordCount(editor.state.doc, editor.state.selection))
      setSelectionHead(editor.state.selection.head)
      // a caret move in the body ends the stop on a change outside it
      if (lastStoryRef.current !== null) setActiveStoryId(null)
    }
    refreshSelection()
    editor.on('selectionUpdate', refreshSelection)
    return () => {
      editor.off('selectionUpdate', refreshSelection)
    }
  }, [editor])
  useEffect(() => {
    if (!editor) return
    let timer = 0
    const refresh = () => {
      timer = 0
      setWordCount(documentWordCount(editor.state.doc))
      setRevisionRanges(doc ? revisionsOfDoc(editor.state.doc) : [])
      setSelectionWordCount(selectedWordCount(editor.state.doc, editor.state.selection))
    }
    const onUpdate = () => {
      if (!timer) timer = window.setTimeout(refresh, WORD_COUNT_THROTTLE_MS)
    }
    refresh()
    editor.on('update', onUpdate)
    return () => {
      window.clearTimeout(timer)
      editor.off('update', onUpdate)
    }
  }, [editor, doc, docLoading])

  /** Word word-count dialog: pages/lines estimated from the current layout */
  const openStats = useCallback(() => {
    if (!editor) return
    const text = documentTextForWordCount(editor.state.doc)
    const pm = document.querySelector('.ProseMirror')
    const zoomFactor = zoom / 100
    let lines = 0
    if (pm) {
      for (const el of Array.from(pm.children) as HTMLElement[]) {
        const cs = getComputedStyle(el)
        let lh = parseFloat(cs.lineHeight)
        if (!Number.isFinite(lh) || lh <= 0) lh = (parseFloat(cs.fontSize) || 15) * 1.2
        lines += Math.max(1, Math.round(el.getBoundingClientRect().height / zoomFactor / lh))
      }
    }
    // Word's paragraph figure counts non-empty paragraphs, including those
    // inside table cells (descendants, not just top-level children)
    let paragraphs = 0
    editor.state.doc.descendants((node) => {
      if (node.isTextblock && documentTextForWordCount(node).trim() !== '') paragraphs++
      return true
    })
    setStats({
      pages: pageInfo.total,
      words: countWords(text),
      asianChars: asianCharCount(text),
      nonAsianWords: nonAsianWordCount(text),
      charsNoSpace: text.replace(/\s/g, '').length,
      charsWithSpace: text.replace(/\n/g, '').length,
      paragraphs,
      lines,
    })
  }, [editor, zoom, pageInfo.total])

  // Review > Editor, the Tools menu and Word's F7 all run the same AI proofread
  // behind the one-time whole-document-rewrite acknowledgement
  const runAiProofread = useCallback(() => {
    if (
      localStorage.getItem(AI_REWRITE_ACK_KEY) !== '1' &&
      !window.confirm(t('ribbonAiRewriteConfirm'))
    )
      return
    localStorage.setItem(AI_REWRITE_ACK_KEY, '1')
    requestAgentAction('edit', t('ribbonEditorPrompt'), {
      operationId: 'proofread_document',
      parameters: {},
    })
  }, [requestAgentAction])

  // "has unsaved changes" check shared by the close guard and autosave; refreshed on every
  // render (all edit paths forceRender), so the guard's query reads the latest value
  const anyDirtyRef = useRef(false)
  const hasUnsavedChanges = isDocDirty(fileCtxRef.current)
  anyDirtyRef.current = hasUnsavedChanges

  useEffect(() => {
    if (doc?.parsed.extras.openingSections) queueOpeningRecovery(fileCtxRef.current)
  })

  useEffect(() => {
    const queue = () => queueOpeningRecovery(fileCtxRef.current)
    document.addEventListener(STREAMING_TAIL_INPUT_EVENT, queue)
    return () => document.removeEventListener(STREAMING_TAIL_INPUT_EVENT, queue)
  }, [])

  // close guard: the main process queries dirty state before closing a tab/window; choosing "Save" runs a full save and reports back
  useEffect(() => {
    const offCheck = getDocsHost().onCloseCheck?.(() => {
      const opened = fileCtxRef.current.doc
      getDocsHost().reportCloseCheck({
        dirty:
          !!opened &&
          (anyDirtyRef.current || dirtyRef.current || hasQueuedOpeningInput(fileCtxRef.current)),
        autoSave: autoSave && !!(doc?.filePath || doc?.hosted),
        filePath: opened?.filePath ?? null,
        opening: openingRecoveryStatus(fileCtxRef.current),
      })
    })
    const offSave = getDocsHost().onCloseSaveRequest?.((recovery) => {
      if (recovery) {
        const ctx = fileCtxRef.current
        void (
          isDocDirty(ctx) || hasQueuedOpeningInput(ctx)
            ? writeRecoveryCopyImpl(ctx)
            : Promise.resolve(true)
        ).then(
          (ok) => getDocsHost().reportCloseSaveResult(ok),
          () => getDocsHost().reportCloseSaveResult(false),
        )
        return
      }
      // Closing must not report success while edits are still unpersisted, so a
      // save that raced with typing is retried until the file catches up.
      // save(false) never prompts — a pathless first save lands silently in the
      // default folder — so retrying is always safe; reporting "persisted" just
      // because the snapshot had no path yet would close over mid-save edits.
      void saveUntilPersisted({
        save: () => save(false),
        wasIncomplete: () => saveIncompleteRef.current,
        hasPath: () => true,
      }).then(
        (ok) => getDocsHost().reportCloseSaveResult(ok === true),
        () => getDocsHost().reportCloseSaveResult(false),
      )
    })
    return () => {
      offCheck?.()
      offSave?.()
    }
  }, [doc, save, autoSave])

  // autosave: every 30s and on window blur, silently persist pending changes
  useEffect(() => {
    const policy = getDocsDocumentHost()?.autoSave
    if (tornDown || !autoSave || !doc || (!doc.filePath && !doc.hosted) || doc.hosted?.readOnly)
      return
    const tick = () => {
      if (!isDocDirty(fileCtxRef.current)) return
      if (editor?.view.composing) return // don't interrupt IME input
      const active = document.activeElement as HTMLElement | null
      if (active?.closest('td[contenteditable], .doc-textbox')) return // mid in-place edit
      void save(false, true)
    }
    const id = window.setInterval(tick, Math.max(1000, policy?.intervalMs ?? 30_000))
    if (policy?.onBlur !== false) window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      window.removeEventListener('blur', tick)
    }
  }, [tornDown, autoSave, doc, editor, save])

  // After an AI run finishes on a never-saved document, silently save it once: the
  // first save derives the file name from the first heading (see deriveAutoFileName
  // in file-actions), which also renames the shell tab — mirrors slides, where AI
  // generation names and persists the draft deck.
  useEffect(() => {
    const handler = () => {
      const cur = fileCtxRef.current
      if (getDocsDocumentHost()) return
      if (!cur.doc || cur.doc.filePath || !anyDirtyRef.current) return
      if (editor?.view.composing) return
      void save(false, true)
    }
    window.addEventListener('ai-docs-run-done', handler)
    return () => window.removeEventListener('ai-docs-run-done', handler)
  }, [editor, save])

  useEffect(() => {
    // editing shortcuts only fire when focus is in an editor surface (main
    // ProseMirror, textbox sub-editor, in-place table cell) or nowhere at all —
    // never while typing in the find box, AI input or other form fields
    const focusInEditor = () => {
      const el = document.activeElement
      if (!el || el === document.body) return true
      return !!(el as HTMLElement).closest('.ProseMirror, td[contenteditable]')
    }
    const handler = (e: KeyboardEvent) => {
      const canEdit = !!editor?.isEditable && focusInEditor()
      if (
        !embedded &&
        editor &&
        canEdit &&
        !e.defaultPrevented &&
        !e.isComposing &&
        (IS_MAC ? e.metaKey && !e.ctrlKey : e.ctrlKey && !e.metaKey) &&
        !e.altKey &&
        e.key.toLowerCase() === 'z'
      ) {
        // The authored editor owns history even when focus is parked on the
        // document body between viewport surfaces.
        e.preventDefault()
        if (e.shiftKey) editor.chain().focus().redo().run()
        else editor.chain().focus().undo().run()
        return
      }
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
        e.preventDefault()
        void save(e.shiftKey)
      }
      if ((e.metaKey || e.ctrlKey) && e.key === 'o') {
        e.preventDefault()
        void openFile()
      }
      if ((e.metaKey || e.ctrlKey) && e.key === 'f') {
        e.preventDefault()
        if (doc) {
          // bump even when the panel is already open: focus returns to the find box
          setShowFind(true)
          setFindFocusInput((n) => n + 1)
        }
      }
      // Word's replace: Ctrl+H everywhere (macOS Cmd+H is the system hide role,
      // which never reaches the renderer, so this branch is Ctrl+H there too)
      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && e.key === 'h') {
        e.preventDefault()
        if (doc) {
          setShowFind(true)
          setFindFocusReplace((n) => n + 1)
        }
      }
      // Go To: ⌥⌘G on the Mac (Word for Mac), Ctrl+G elsewhere (⇧⌘G stays Word Count)
      if (
        (e.metaKey || e.ctrlKey) &&
        !e.shiftKey &&
        e.altKey === IS_MAC &&
        e.code === 'KeyG' &&
        doc
      ) {
        e.preventDefault()
        setShowFind(true)
        setFindFocusGoTo((n) => n + 1)
      }
      // Word dialog shortcuts: Font ⌘D / Paragraph ⌥⌘M / Hyperlink ⌘K
      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && e.key === 'd' && doc && canEdit) {
        e.preventDefault()
        setShowFontDialog(true)
      }
      if ((e.metaKey || e.ctrlKey) && e.altKey && e.code === 'KeyM' && doc && canEdit) {
        e.preventDefault()
        setShowParaDialog(true)
      }
      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && e.key === 'k' && doc && canEdit) {
        e.preventDefault()
        setShowLinkModal(true)
      }
      if (e.key === 'F9' && e.altKey && doc && editor) {
        e.preventDefault()
        toggleAllFieldCodes(editor.view)
      } else if (e.key === 'F9' && doc && editor?.isEditable) {
        e.preventDefault()
        updateFields()
      }
      // Word alignment shortcuts
      const ALIGN_KEYS: Record<string, 'left' | 'center' | 'right' | 'justify'> = {
        l: 'left',
        e: 'center',
        r: 'right',
        j: 'justify',
      }
      if (
        (e.metaKey || e.ctrlKey) &&
        !e.shiftKey &&
        !e.altKey &&
        e.key in ALIGN_KEYS &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        // route into a focused textbox sub-editor, like the ribbon does
        const target = getActiveSubEditor() ?? editor
        setSelectionAlign(target, ALIGN_KEYS[e.key])
      }
      // Word line-spacing shortcuts ⌘1 / ⌘2 / ⌘5; e.code because shifted-digit
      // layouts (AZERTY) make e.key unreliable
      const SPACING_KEYS: Record<string, number> = { Digit1: 1, Digit2: 2, Digit5: 1.5 }
      if (
        (e.metaKey || e.ctrlKey) &&
        !e.shiftKey &&
        !e.altKey &&
        e.code in SPACING_KEYS &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        const attrs = { lineSpacing: SPACING_KEYS[e.code], lineRule: null, lineRawTwips: null }
        setParaAttrs(getActiveSubEditor() ?? editor, attrs)
      }
      // Paragraph styles ⌥⌘0 Normal / ⌥⌘1..3 headings (Ctrl+Shift+N is taken by New Window)
      const STYLE_KEYS: Record<string, 'p' | 'h1' | 'h2' | 'h3'> = {
        Digit0: 'p',
        Digit1: 'h1',
        Digit2: 'h2',
        Digit3: 'h3',
      }
      if (
        (e.metaKey || e.ctrlKey) &&
        e.altKey &&
        !e.shiftKey &&
        e.code in STYLE_KEYS &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        // textboxes have no heading nodes — same gate as the ribbon style gallery
        if (!getActiveSubEditor())
          applyParagraphStyle(editor, STYLE_KEYS[e.code], ribbonStylesRef.current)
      }
      // Word grow/shrink font ⇧⌘. / ⇧⌘, — via the ribbon closure so bursts stay coalesced
      if (
        (e.metaKey || e.ctrlKey) &&
        e.shiftKey &&
        !e.altKey &&
        (e.code === 'Period' || e.code === 'Comma') &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        ribbonActionsRef.current.stepFontSize?.(e.code === 'Period' ? 1 : -1)
      }
      // Word's one-point nudge ⌘] / ⌘[
      if (
        (e.metaKey || e.ctrlKey) &&
        !e.shiftKey &&
        !e.altKey &&
        (e.code === 'BracketRight' || e.code === 'BracketLeft') &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        ribbonActionsRef.current.nudgeFontSize?.(e.code === 'BracketRight' ? 1 : -1)
      }
      // Superscript / subscript. Word's own ⌘= / ⇧⌘= collide with the zoom
      // accelerators for the "=" half only, so the unshifted pair is on ⌘. / ⌘,
      // (the same keys the shifted grow/shrink pair uses).
      const vertAlign = e.shiftKey
        ? e.code === 'Equal'
          ? 'superscript'
          : null
        : e.code === 'Period'
          ? 'superscript'
          : e.code === 'Comma'
            ? 'subscript'
            : null
      if ((e.metaKey || e.ctrlKey) && !e.altKey && vertAlign && editor && canEdit) {
        e.preventDefault()
        const target = getActiveSubEditor() ?? editor
        const current = target.getAttributes('docTextStyle').vertAlign
        target
          .chain()
          .focus()
          .setMark('docTextStyle', { vertAlign: current === vertAlign ? null : vertAlign })
          .run()
      }
      // Word's Shift+F3 case ring
      if (e.shiftKey && e.key === 'F3' && editor && canEdit) {
        e.preventDefault()
        const target = getActiveSubEditor() ?? editor
        applyCase(target, nextCaseMode(selectionText(target)))
      }
      // Clear character formatting ⌃␣ (Word uses Ctrl+Space on both platforms)
      if (e.ctrlKey && !e.metaKey && !e.shiftKey && !e.altKey && e.code === 'Space' && canEdit) {
        e.preventDefault()
        ;(getActiveSubEditor() ?? editor)?.chain().focus().unsetAllMarks().run()
      }
      // Indent ⌃M / outdent ⌃⇧M and hanging indent ⌘T / ⇧⌘T. Ctrl-only on both
      // platforms: ⌘M minimizes the window, and indenting a paragraph on the way
      // out would be a silent edit.
      if (e.ctrlKey && !e.metaKey && !e.altKey && e.code === 'KeyM' && editor && canEdit) {
        e.preventDefault()
        if (!getActiveSubEditor()) stepParagraphIndent(editor, e.shiftKey ? -1 : 1)
      }
      if ((e.metaKey || e.ctrlKey) && !e.altKey && e.code === 'KeyT' && editor && canEdit) {
        e.preventDefault()
        if (!getActiveSubEditor()) stepHangingIndent(editor, e.shiftKey ? -1 : 1)
      }
      // Clear paragraph formatting — Word's Ctrl+Q (⌘Q quits on macOS)
      if (e.ctrlKey && !e.metaKey && !e.shiftKey && !e.altKey && e.code === 'KeyQ' && canEdit) {
        e.preventDefault()
        if (editor && !getActiveSubEditor()) clearParagraphFormatting(editor)
      }
      // Formatting marks: ⌘8 in Word for Mac, Ctrl+Shift+8 on Windows
      if ((e.metaKey || e.ctrlKey) && !e.altKey && e.code === 'Digit8' && doc) {
        e.preventDefault()
        setShowMarks((v) => !v)
      }
      // Track changes ⇧⌘E; forced by an editing restriction it cannot be turned off
      if ((e.metaKey || e.ctrlKey) && e.shiftKey && !e.altKey && e.code === 'KeyE' && doc) {
        e.preventDefault()
        if (!isProtected && !trackChangesForced) toggleTrackChangesByUser()
      }
      // Word count ⇧⌘G
      if ((e.metaKey || e.ctrlKey) && e.shiftKey && !e.altKey && e.code === 'KeyG' && doc) {
        e.preventDefault()
        openStats()
      }
      // New comment ⌥⌘A (Word for Mac; Windows Word's Ctrl+Alt+M stays on the
      // Paragraph dialog here)
      if ((e.metaKey || e.ctrlKey) && e.altKey && e.code === 'KeyA' && doc && canEdit) {
        e.preventDefault()
        setShowComments(true)
        startNewComment()
      }
      // Footnote ⌥⌘F, endnote ⌥⌘E on the Mac / Ctrl+Alt+D on Windows. The
      // endnote key is platform-exclusive: ⌥⌘D belongs to the macOS Dock.
      if ((e.metaKey || e.ctrlKey) && e.altKey && doc && canEdit) {
        const endnoteCode = IS_MAC ? 'KeyE' : 'KeyD'
        const note = e.code === 'KeyF' ? 'footnote' : e.code === endnoteCode ? 'endnote' : null
        if (note) {
          e.preventDefault()
          insertNote(note)
        }
      }
      // Date / time fields ⌥⇧D / ⌥⇧T
      if (e.altKey && e.shiftKey && !e.metaKey && !e.ctrlKey && doc && canEdit) {
        const instr = e.code === 'KeyD' ? 'DATE' : e.code === 'KeyT' ? 'TIME' : null
        if (instr) {
          e.preventDefault()
          insertField(instr)
        }
      }
      // Proofread F7 (Word's spelling & grammar check)
      if (e.key === 'F7' && !e.shiftKey && doc) {
        e.preventDefault()
        runAiProofread()
      }
    }
    window.addEventListener('keydown', handler)
    return () => window.removeEventListener('keydown', handler)
  }, [
    save,
    openFile,
    embedded,
    editor,
    doc,
    updateFields,
    openStats,
    startNewComment,
    insertNote,
    insertField,
    runAiProofread,
    toggleAgentPanel,
    trackChangesForced,
    isProtected,
    toggleTrackChangesByUser,
  ])

  // double-click an inline equation / click an equation block's edit button (ones with LaTeX source) → reopen the equation dialog for editing
  useEffect(() => {
    const handler = (e: Event) => {
      const detail = (e as CustomEvent<MathEditTarget>).detail
      if (editor && doc && detail) setEqEditTarget(detail)
    }
    window.addEventListener('ai-docs-edit-inline-math', handler)
    return () => window.removeEventListener('ai-docs-edit-inline-math', handler)
  }, [editor, doc])

  // native application menu → renderer commands
  useEffect(() => {
    return getDocsHost().onMenuCommand((command, payload) => {
      const align = (value: 'left' | 'center' | 'right' | 'justify') =>
        editor && setSelectionAlign(editor, value)
      switch (command) {
        case 'new':
          void newFile()
          break
        case 'open':
          void openFile()
          break
        case 'open-path':
          if (payload) void openRecent(payload)
          break
        case 'save':
          void save(false)
          break
        case 'save-as':
          void save(true)
          break
        case 'name-with-ai':
          void nameWithAi()
          break
        case 'undo':
          editor?.chain().focus().undo().run()
          break
        case 'redo':
          editor?.chain().focus().redo().run()
          break
        case 'zoom-in':
          setZoom((z) => stepDocsZoom(z, 1))
          break
        case 'zoom-out':
          setZoom((z) => stepDocsZoom(z, -1))
          break
        case 'zoom-100':
          setZoom(100)
          break
        case 'zoom-set':
          if (payload) setZoom(clampDocsZoom(Number(payload)))
          break
        case 'zoom-page-width':
          zoomFit('width')
          break
        case 'zoom-whole-page':
          zoomFit('page')
          break
        case 'zoom-multi-page':
          zoomFit('multi')
          break
        case 'toggle-ai':
          toggleAgentPanel()
          break
        case 'toggle-dark':
          updateDarkPage(!darkPageRef.current)
          break
        case 'insert-table':
          // Word semantics: the menu opens the Insert Table dialog (custom rows/cols)
          if (editor && doc) setShowTableModal(true)
          break
        case 'insert-image':
          if (editor && doc) void insertImageViaDialog(editor)
          break
        case 'insert-page-break':
          if (editor && doc) insertPageBreakAt(editor)
          break
        case 'insert-link':
          if (editor && doc) setShowLinkModal(true)
          break
        case 'insert-equation':
          if (editor && doc) setShowEquationModal(true)
          break
        // Menu parity with the shortcuts and the right-click menu
        case 'insert-comment':
          if (editor && doc) {
            setShowComments(true)
            startNewComment()
          }
          break
        case 'font-dialog':
          if (doc) setShowFontDialog(true)
          break
        case 'paragraph-dialog':
          if (doc) setShowParaDialog(true)
          break
        case 'word-count':
          if (doc) openStats()
          break
        case 'ai-proofread':
          if (doc) runAiProofread()
          break
        case 'shortcuts':
          setShowShortcuts(true)
          break
        case 'autocorrect-options':
          setShowAutoCorrect(true)
          break
        case 'preferences':
          setShowPreferences(true)
          break
        case 'table-gridlines':
          toggleTableGridlines()
          break
        case 'table-insert-cells':
        case 'table-delete-cells':
        case 'table-split-cells':
        case 'table-properties':
          if (!editor || !doc || !editableOrToast(editor)) break
          if (!ensureCaretInTable(editor.state, editor.view.dispatch)) {
            showToast(t('ribbonNotInTable'), 'error')
            break
          }
          setTableDialog(
            command === 'table-insert-cells'
              ? 'insertCells'
              : command === 'table-delete-cells'
                ? 'deleteCells'
                : command === 'table-split-cells'
                  ? 'splitCells'
                  : 'properties',
          )
          break
        default:
          if (command.startsWith('table-')) {
            if (!editor || !doc) break
            // selecting is fine on a read-only document; everything else edits
            if (!command.startsWith('table-select-') && !editableOrToast(editor)) break
            if (!ensureCaretInTable(editor.state, editor.view.dispatch)) {
              showToast(t('ribbonNotInTable'), 'error')
              break
            }
            editor.view.focus()
            const cmd = TABLE_MENU_COMMANDS[command]?.(tableSectionWidthPx)
            if (command === 'table-distribute-rows') distributeRowsEvenly(editor.view)
            else if (cmd) cmd(editor.state, editor.view.dispatch)
          }
          break
        // menu accelerators reach the strip / textbox editor that has focus, like the ribbon
        case 'bold':
          ;(getActiveSubEditor() ?? editor)?.chain().focus().toggleMark('bold').run()
          break
        case 'italic':
          ;(getActiveSubEditor() ?? editor)?.chain().focus().toggleMark('italic').run()
          break
        case 'underline':
          ;(getActiveSubEditor() ?? editor)?.chain().focus().toggleMark('underline').run()
          break
        case 'align-left':
          align('left')
          break
        case 'align-center':
          align('center')
          break
        case 'align-right':
          align('right')
          break
        case 'align-justify':
          align('justify')
          break
        case 'page-setup':
          setRibbonTabRequest({ tab: 'layout', nonce: Date.now() })
          break
        case 'find':
          if (doc) {
            setShowFind(true)
            setFindFocusInput((n) => n + 1)
          }
          break
        case 'replace':
          if (doc) {
            setShowFind(true)
            setFindFocusReplace((n) => n + 1)
          }
          break
        case 'goto':
          if (doc) {
            setShowFind(true)
            setFindFocusGoTo((n) => n + 1)
          }
          break
        case 'preview-pdf':
          void runOutput('previewPdf')
          break
        case 'export-pdf':
          void runOutput('pdf')
          break
        case 'export-html':
          void runOutput('html')
          break
        case 'export-markdown':
          void runOutput('md')
          break
        case 'export-images':
          void runOutput('images')
          break
        case 'print':
          if (doc) void printDoc()
          break
      }
    })
  }, [
    editor,
    doc,
    newFile,
    openFile,
    openRecent,
    save,
    runOutput,
    nameWithAi,
    exportPdf,
    exportHtml,
    exportMarkdown,
    exportImages,
    printDoc,
    zoomFit,
    openStats,
    startNewComment,
    runAiProofread,
    toggleAgentPanel,
    toggleTableGridlines,
    tableSectionWidthPx,
    updateDarkPage,
  ])

  // Resolve the bookmark anchor against the original block XML, fall back to
  // matching the heading text of a TOC entry.
  const jumpToAnchor = useCallback(
    (anchor: string, tocTitle = '') => {
      let target: Element | null = null
      if (anchor && doc) {
        const block = doc.parsed.blocks.find((b) => b.originalXml?.includes(`w:name="${anchor}"`))
        if (block && block.docxIndex !== null) {
          target = document.querySelector(`.ProseMirror [data-idx="${block.docxIndex}"]`)
        }
      }
      const title = tocTitle.replace(/\s+/g, '')
      if (!target && title) {
        target =
          [
            ...document.querySelectorAll(
              '.ProseMirror h1, .ProseMirror h2, .ProseMirror h3, .ProseMirror h4, .ProseMirror h5, .ProseMirror h6',
            ),
          ].find((h) => (h.textContent ?? '').replace(/\s+/g, '') === title) ?? null
      }
      target?.scrollIntoView({ behavior: 'smooth', block: 'start' })
    },
    [doc],
  )

  /** ⌘-click / Open Hyperlink: browser for http(s) (main-process openExternal), in-document jump for #bookmark */
  const openLink = useCallback(
    (href: string, tocTitle = '') => {
      const target = linkTarget(href)
      if (target?.kind === 'external') window.open(target.url)
      else if (target?.kind === 'anchor' || tocTitle) {
        jumpToAnchor(target?.kind === 'anchor' ? target.name : '', tocTitle)
      }
    },
    [jumpToAnchor],
  )

  // Word: links and TOC entries jump on ⌘/Ctrl+click only; a plain click just
  // places the caret.
  const onDocClick = useCallback(
    (e: ReactMouseEvent) => {
      const tag = (e.target as HTMLElement).closest('.doc-comment-marker') as HTMLElement | null
      if (tag?.dataset.commentId) {
        setShowComments(true)
        setCommentFocus({ id: tag.dataset.commentId, nonce: Date.now() })
        return
      }
      const commentSpan = (e.target as HTMLElement).closest('.doc-comment') as HTMLElement | null
      if (commentSpan) {
        const ids = (commentSpan.dataset.commentIds ?? '').split(' ')
        const hit = comments.find((c) => !c.done && !c.parentId && ids.includes(c.id))
        if (hit) {
          setShowComments(true)
          setCommentFocus({ id: hit.id, nonce: Date.now() })
        }
      }
      const mod = e.metaKey || e.ctrlKey
      // read-only display anchors are outside contenteditable and would navigate
      // the renderer in place
      const a = (e.target as HTMLElement).closest('a[href]') as HTMLAnchorElement | null
      if (a) {
        e.preventDefault()
        if (mod) openLink(a.getAttribute('href') ?? '')
        return
      }
      if (!mod) return
      const line = (e.target as HTMLElement).closest('.doc-toc-line') as HTMLElement | null
      if (line) jumpToAnchor(line.dataset.tocAnchor ?? '', line.dataset.tocTitle ?? '')
    },
    [comments, openLink, jumpToAnchor],
  )

  /** Editor right-click menu, only inside the document body */
  const onDocContextMenu = useCallback(
    (e: ReactMouseEvent) => {
      if (readMode || (isProtected && !commentsAllowed)) return
      const bubble = (e.target as HTMLElement).closest(
        '.comment-bubble, .comment-balloon, .doc-del-marker',
      ) as HTMLElement | null
      if (!bubble && !(e.target as HTMLElement).closest('.doc-page')) return
      // no preventDefault: Blink must still request a context menu so the main
      // process receives the misspelling data it relays to this menu
      const seq = ++ctxSeq.current
      getDocsHost().claimContextMenu?.(seq)
      // keyboard-invoked (Shift+F10 / menu key): no pointer, open at the caret
      const fromKeyboard = e.clientX === 0 && e.clientY === 0
      let x = e.clientX
      let y = e.clientY
      let pos: number | null = null
      if (fromKeyboard && editor) {
        pos = editor.state.selection.head
        const c = editor.view.coordsAtPos(pos)
        x = c.left
        y = c.bottom
      }
      let imageSrc: string | null = null
      if (bubble && editor) {
        // a balloon stands for its anchor: the menu acts on that change or thread
        const commentId = bubble.dataset.commentId ?? null
        const at = commentId
          ? commentAnchors(editor.state.doc).find((a) => a.id === commentId)?.from
          : bubble.classList.contains('doc-del-marker')
            ? editor.view.posAtDOM(bubble, 0)
            : Number(bubble.dataset.pos)
        if (at != null && Number.isFinite(at)) {
          const size = editor.state.doc.content.size
          pos = Math.min(at, size)
          // Word selects the whole change so New Comment anchors on it
          const end = Math.min(Number(bubble.dataset.end), size)
          const doc = editor.state.doc
          // between() snaps ends that fall outside a textblock (deleted paragraph marks, tables)
          const sel =
            Number.isFinite(end) && end > pos
              ? TextSelection.between(doc.resolve(pos), doc.resolve(end))
              : TextSelection.near(doc.resolve(pos), 1)
          editor.view.dispatch(editor.state.tr.setSelection(sel))
        }
        setCtxMenu({ x, y, seq, pos, imageSrc, link: null, commentId, balloon: true })
        return
      }
      // Word behavior: right-clicking outside the selection moves the cursor there first (menu items act on the clicked block)
      if (editor) {
        // Right-clicking directly on an image / floating object selects it as a
        // node (Word shows Wrap Text / Position on a plain right-click), so the
        // context menu can offer wrap + z-order without a prior left-click.
        let protectedEl = (e.target as HTMLElement).closest(
          ".doc-protected[data-doc-protected='image'], .doc-protected.doc-img-float",
        ) as HTMLElement | null
        // behind-text pictures live under the text layer's hit box: when the
        // press hits no glyph, fall through to the picture painted below
        // (Word selects it there too)
        if (!protectedEl && !fromKeyboard) {
          const under = findFloatImageAt(x, y)
          if (under) protectedEl = under.closest('.doc-protected') as HTMLElement | null
        }
        const img = (e.target as HTMLElement).closest('img') ?? protectedEl?.querySelector('img')
        imageSrc = img?.getAttribute('src') || null
        let selectedNode = false
        // a floating run picture is its own node, outside any .doc-protected block
        const runPic =
          !protectedEl && !fromKeyboard ? runPictureAtEvent(editor.view, e.target, x, y) : null
        if (runPic) {
          editor.view.dispatch(
            editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, runPic.pos)),
          )
          imageSrc = runPic.img.getAttribute('src') || imageSrc
          selectedNode = true
        } else if (protectedEl) {
          const dom = editor.view.nodeDOM.bind(editor.view)
          let nodePos = -1
          editor.state.doc.descendants((node, pos) => {
            if (nodePos !== -1) return false
            if (node.type.name === 'docProtected' && dom(pos) === protectedEl) nodePos = pos
            return nodePos === -1
          })
          if (nodePos !== -1) {
            const tr = editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, nodePos))
            editor.view.dispatch(tr)
            selectedNode = true
          }
        }
        if (!selectedNode && !fromKeyboard) {
          const hit = editor.view.posAtCoords({ left: x, top: y })
          if (hit) {
            pos = hit.pos
            const { from, to } = editor.state.selection
            if (hit.pos < from || hit.pos > to) {
              editor.commands.setTextSelection(hit.pos)
            }
          }
        }
      }
      const anchorEl = (e.target as HTMLElement).closest('a[href]') as HTMLAnchorElement | null
      const tocLine = (e.target as HTMLElement).closest('.doc-toc-line') as HTMLElement | null
      const link = anchorEl
        ? { href: anchorEl.getAttribute('href') ?? '' }
        : tocLine
          ? {
              href: `#${tocLine.dataset.tocAnchor ?? ''}`,
              toc: true,
              tocTitle: tocLine.dataset.tocTitle ?? '',
            }
          : null
      setCtxMenu({ x, y, seq, pos, imageSrc, link })
    },
    [readMode, isProtected, commentsAllowed, editor],
  )

  /** double-click on a page-gap strip: edit that page's header/footer in place */
  const startGapHfEdit = (el: HTMLElement) => {
    if (readMode || isProtected || hfEditorRef.current) return
    const kind = el.dataset.hfKind as 'header' | 'footer' | undefined
    if (!kind) return
    const si = Number(el.dataset.hfSection ?? 0)
    const variant = (el.dataset.hfVariant as HfView | undefined) ?? 'default'
    const pageIdx = Number(el.dataset.hfPageIdx ?? 0)
    const page = el.dataset.hfPage ?? '1'
    const resolved = hfResolveAt(si, kind, variant)
    const value = resolved.value ?? { text: '' }
    let host = el
    let saved = Array.from(el.childNodes)
    el.replaceChildren()
    el.classList.add('page-hf-editing')
    let committed = false
    const handle = mountHfEditor(el, {
      value,
      owner: editor ?? undefined,
      pageNo: page,
      pageTotal: el.dataset.hfTotal ?? '1',
      sectionPages: el.dataset.hfSectionPages,
      spellcheck: spellcheckActive,
      onCommit: (next) => {
        // the ribbon may have unlinked the section since the editor opened
        committed = commitHfAtRef.current(si, kind, variant, next, resolved.owner)
      },
      onExit: () => {
        host.classList.remove('page-hf-editing')
        const restored = restoreModelStoryDisplay(host)
        if (!restored && !committed) host.replaceChildren(...saved)
        if (hfEditorRef.current === handle) hfEditorRef.current = null
        setHfEditing(null)
      },
    })
    hfEditorRef.current = handle
    setHfEditing({ kind, section: si, variant, pageIdx, owner: resolved.owner })
    // a re-pagination (Link to Previous, distance, another strip's commit) rebuilds the
    // gap widgets: the open editor moves into the strip's new element instead of dying
    const selector = `.page-gap-hf.page-hf-${kind}[data-hf-page-idx="${pageIdx}"]`
    const watch = () => {
      if (hfEditorRef.current !== handle) return
      if (!host.isConnected) {
        const next = document.querySelector<HTMLElement>(selector)
        if (!next) {
          handle.exit()
          return
        }
        saved = Array.from(next.childNodes)
        next.replaceChildren(handle.editor.view.dom)
        next.classList.add('page-hf-editing')
        host = next
        // detaching dropped the focus with the old widget
        handle.editor.view.focus()
      }
      requestAnimationFrame(watch)
    }
    requestAnimationFrame(watch)
  }
  const startGapHfEditRef = useRef(startGapHfEdit)
  startGapHfEditRef.current = startGapHfEdit
  const applyStoryRevisionsRef = useRef(applyStoryRevisions)
  applyStoryRevisionsRef.current = applyStoryRevisions
  const commitHfAtRef = useRef(commitHfAt)
  commitHfAtRef.current = commitHfAt
  const firstPageNoText = formatPageNumber(
    sections[0]?.pageNumberStart ?? 1,
    sections[0]?.pageNumberFmt,
  )
  const lastPageNoText = lastPageNo?.text ?? String(pageInfo.total)
  const lastPageIdx = Math.max(0, pageInfo.total - 1)
  /** open the strip editor for `kind` on page `pageIdx` (default: the document's first header / last footer) */
  const nativeStoryRequest = useRef<{
    owner: AuthoredDocument
    kind: 'header' | 'footer'
    pageIdx?: number
  } | null>(null)
  const openHfEditor = (kind: 'header' | 'footer', pageIdx?: number) => {
    if (modelOwner) {
      const index = pageIdx ?? (kind === 'header' ? 0 : lastPageIdx)
      const strip = modelHost.current?.querySelector<HTMLElement>(
        `.page-gap-hf.page-hf-${kind}[data-hf-page-idx="${index}"]`,
      )
      if (strip) {
        hfEditorRef.current?.exit()
        startGapHfEdit(strip)
        return
      }
      nativeStoryRequest.current = { owner: modelOwner, kind, pageIdx }
      showNativeBody()
      return
    }
    hfEditorRef.current?.exit()
    const edge =
      pageIdx === undefined || (kind === 'header' ? pageIdx === 0 : pageIdx === lastPageIdx)
    const el = edge
      ? null
      : document.querySelector<HTMLElement>(
          `.page-gap-hf.page-hf-${kind}[data-hf-page-idx="${pageIdx}"]`,
        )
    if (el) startGapHfEdit(el)
    else setHfAreaEditRequest({ kind, nonce: Date.now() })
  }
  const openHfEditorRef = useRef(openHfEditor)
  openHfEditorRef.current = openHfEditor
  useLayoutEffect(() => {
    const request = nativeStoryRequest.current
    if (!request || modelOwner) return
    if (request.owner !== openedOwner) {
      nativeStoryRequest.current = null
      return
    }
    const { kind, pageIdx } = request
    const edge =
      pageIdx === undefined || (kind === 'header' ? pageIdx === 0 : pageIdx === lastPageIdx)
    if (
      !edge &&
      !modelHost.current?.querySelector(
        `.page-gap-hf.page-hf-${kind}[data-hf-page-idx="${pageIdx}"]`,
      )
    )
      return
    nativeStoryRequest.current = null
    openHfEditorRef.current(kind, pageIdx)
  }, [openedOwner, modelOwner, lastPageIdx, layoutRev])
  // floating header pictures: moved and resized in header editing, reached from
  // the body by a double-click (Word)
  const hfFloatEditRef = useRef({ open: openHfEditor, commit: commitHfPictureAt, editable: false })
  hfFloatEditRef.current = {
    open: openHfEditor,
    commit: commitHfPictureAt,
    editable: !readMode && !isProtected,
  }
  useEffect(() => {
    const root = scrollContainerRef.current
    if (!root) return
    return installHfFloatEdit({
      root,
      editing: () => hfEditingRef.current != null,
      editable: () => hfFloatEditRef.current.editable,
      documentGeneration: currentDocGeneration,
      open: (pageIdx) => hfFloatEditRef.current.open('header', pageIdx),
      commit: (t, edit) =>
        hfFloatEditRef.current.commit(t.section, 'header', t.variant, t.drawing, edit),
    })
  }, [])
  const toggleEvenOddHf = (on: boolean) => {
    hfEditorRef.current?.exit()
    setEvenOddHf(on)
    setEvenOddHfDirty(true)
    setStatus((t) => (on ? t('appEvenOddOn') : t('appEvenOddOff')))
  }
  const onHfAction = (action: HfAction) => {
    const cur = hfEditing
    const sub = hfEditorRef.current?.editor
    // the ribbon button took the focus; Word keeps the caret in the strip
    const refocus = () => {
      if (hfEditorRef.current) sub?.commands.focus()
    }
    const sectionOf = (kind: 'header' | 'footer') =>
      cur?.section ?? (kind === 'header' ? 0 : lastSectionIdx)
    const variant = cur?.variant ?? 'default'
    switch (action.type) {
      case 'close':
        hfEditorRef.current?.exit()
        break
      case 'goto':
      case 'edit':
        openHfEditor(action.kind, cur?.pageIdx)
        break
      case 'remove':
        hfEditorRef.current?.exit()
        commitHfAt(sectionOf(action.kind), action.kind, variant, { text: '' })
        break
      case 'pageNumber':
        hfEditorRef.current?.exit()
        commitHfAt(sectionOf(action.kind), action.kind, variant, hfPageNumberOnly(action.align))
        break
      case 'pageNumberHere':
        if (sub) insertHfField(sub, 'PAGE')
        break
      case 'numPages':
        if (sub) insertHfField(sub, 'NUMPAGES')
        break
      case 'pageNumberFormat':
        openPgNumModal()
        break
      case 'removePageNumbers':
        hfEditorRef.current?.exit()
        for (const kind of ['header', 'footer'] as const) {
          const v = hfValueAt(sectionOf(kind), kind, variant)
          if (hfHasPageField(v)) commitHfAt(sectionOf(kind), kind, variant, hfWithoutPageMarks(v!))
        }
        break
      case 'field':
        if (sub) insertHfInstrField(sub, action.instr, fieldValue(action.instr))
        break
      case 'picture':
        if (sub) {
          void (async () => {
            const picked = await getDocsHost().pickImage()
            if (!picked || !hfEditorRef.current) return
            const dataUrl = `data:${picked.mime};base64,${picked.base64}`
            const natural = await imageSizeOf(dataUrl)
            insertHfPicture(sub, { dataUrl, widthPx: natural.width, heightPx: natural.height })
          })()
        }
        break
      case 'linkToPrevious':
        if (cur) setHfLink(cur.section, cur.kind, cur.variant, action.on)
        if (!action.on) refocus()
        break
      case 'distance':
        setHfDistance(cur?.section ?? activeSection, action.kind, action.twips)
        refocus()
        break
      case 'titlePg':
        toggleTitlePg(action.on)
        refocus()
        break
      case 'evenOddHf':
        toggleEvenOddHf(action.on)
        refocus()
        break
    }
  }
  const hfEditingInfo: HfEditingInfo | null = hfEditing
    ? {
        kind: hfEditing.kind,
        section: hfEditing.section,
        sectionCount: hfSections.length,
        variant: hfEditing.variant,
        linked: hfLinkedAt(hfEditing.section, hfEditing.kind, hfEditing.variant),
        headerDistTwips: (hfSections[hfEditing.section]?.settings ?? section)?.headerDist ?? 720,
        footerDistTwips: (hfSections[hfEditing.section]?.settings ?? section)?.footerDist ?? 720,
        titlePg,
        evenOddHf,
      }
    : null
  const hfSectionLabel = (kind: 'header' | 'footer', si: number) =>
    hfSections.length > 1
      ? t(kind === 'header' ? 'appHfHeaderSectionTag' : 'appHfFooterSectionTag', { n: si + 1 })
      : null

  // Word: double-clicking a picture only selects it (the press already did);
  // the image viewer stays on the context menu
  const onDocDoubleClick = useCallback((e: ReactMouseEvent) => {
    const target = e.target as HTMLElement
    if (!target.closest('.doc-page, [data-model-viewport]')) return
    const gap = target.closest('.page-gap-hf') as HTMLElement | null
    if (gap) startGapHfEditRef.current(gap)
  }, [])

  // genoffice CLI (`open --block`, `selection`): the shell evaluates this hook
  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__genofficeControl = (req: ControlRequest) =>
      handleDocsControl(req, editor, doc !== null)
  })

  useEffect(
    () => (editor && !modelOwner ? installSelectionBar(editor) : undefined),
    [editor, modelOwner],
  )

  // e2e/automation hook: lets tests drive open/edit/save without native dialogs
  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__aidocs = {
      editor,
      openPath: (path: string) => openRecent(path),
      save: () => save(false),
      getStatus: () => status,
      pageLayout: () => pageLayoutRef.current,
      revealPage: (index: number) => modelSession.current?.pageOverview()?.reveal(index, false),
      exportPdfTo: (path: string) => exportPdf(path),
      exportHtmlTo: (path: string) => exportHtml(path),
      exportMarkdownTo: (path: string) => exportMarkdown(path),
      subEditor: () => getActiveSubEditor(),
    }
  }, [editor, openRecent, save, status, exportPdf, exportHtml, exportMarkdown])

  // Pending style definitions (Styles pane / AI define_style) show before the
  // save writes them: styles.xml is re-resolved with the patches applied and
  // the live map feeds the gallery, the pane, the format state and the doc CSS.
  const [liveStyles, setLiveStyles] = useState<{
    parsed: ParsedDocFull
    styles: Map<string, StyleInfo>
  } | null>(null)
  useEffect(() => {
    const parsed = doc?.parsed
    const upserts = Object.values(styleUpserts)
    if (!parsed || upserts.length === 0) {
      liveStylesRef.current = null
      setLiveStyles(null)
      return
    }
    let cancelled = false
    previewFontSettings(parsed, upserts, defaultFonts)
      .then((r) => {
        // a document switch or a save re-parse while resolving: their open path already set fresh styles
        if (cancelled || fileCtxRef.current.doc?.parsed !== parsed) return
        liveStylesRef.current = { parsed, styles: r.styles }
        setLiveStyles({ parsed, styles: r.styles })
        editor.storage.listNumbering.styles = r.styles
        setDocCss(docStyleCss({ ...parsed, styles: r.styles }))
      })
      .catch(() => {})
    return () => {
      cancelled = true
    }
  }, [doc, styleUpserts, defaultFonts, editor])
  // shallow-stable snapshot of every editor read the ribbon displays: caret moves
  // that change none of it keep the reference, so the memoized Ribbon skips
  const formatState = useShallowStable(
    computeFormatState(
      editor,
      liveStyles?.parsed === doc?.parsed ? liveStyles?.styles : doc?.parsed.styles,
      doc?.parsed.docDefaults,
    ),
  )

  const ribbonStyles = useMemo(
    () =>
      doc
        ? liveStyles?.parsed === doc.parsed
          ? liveStyles.styles
          : new Map(doc.parsed.styles)
        : undefined,
    [doc, liveStyles],
  )
  const ribbonStylesRef = useRef(ribbonStyles)
  ribbonStylesRef.current = ribbonStyles

  /** every function prop of the memoized Ribbon, with stable identities (dispatches into the latest render's closures) */
  // ---- selection-scoped AI edit queue ----
  const getQueueItem = useCallback(
    (qid: string) => editQueueRef.current.find((item) => item.qid === qid),
    [],
  )
  const queueAdd = (instruction: string): void => {
    const { from, to, empty } = editor.state.selection
    if (empty || editQueueRef.current.length >= EDIT_QUEUE_MAX) return
    const qid = `q${++queueSeqRef.current}`
    addQueueAnchor(editor, qid, from, to)
    const capturedText = editor.state.doc
      .textBetween(from, to, ' ', ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 80)
    setEditQueue((queue) => [...queue, { qid, instruction, capturedText }])
  }
  const queueUpdate = (qid: string, instruction: string): void =>
    setEditQueue((queue) => queue.map((i) => (i.qid === qid ? { ...i, instruction } : i)))
  const queueRemove = (qid: string): void => {
    removeQueueAnchors(editor, [qid])
    setEditQueue((queue) => queue.filter((i) => i.qid !== qid))
  }
  const queueClear = (): void => {
    clearQueueAnchors(editor)
    setEditQueue([])
  }
  /** a submission hands its items to the run and drops them from the queue */
  const queueConsume = (qids: string[]): void => {
    removeQueueAnchors(editor, qids)
    setEditQueue((queue) => queue.filter((i) => !qids.includes(i.qid)))
  }
  const queueFocus = (qid: string): void => {
    const selection = selectionForAnchor(editor, qid)
    if (!selection) return
    editor.view.dispatch(editor.state.tr.setSelection(selection).scrollIntoView())
    editor.view.focus()
  }
  const askSendNow = (text: string): void => {
    requestAgentAction('edit', text)
  }

  // AI comment tools run the same review-actions code paths as the comments pane
  const aiCommentsAccess = useMemo<AiCommentsAccess>(
    () => ({
      list: () => reviewCtxRef.current.comments,
      reply: (parentId, text) =>
        replyToCommentImpl(reviewCtxRef.current, parentId, text, aiRevisionAuthor()),
      resolve: (id) => {
        const ctx = reviewCtxRef.current
        if (!ctx.comments.some((c) => c.id === id)) return false
        resolveCommentImpl(ctx, id, true)
        return true
      },
      add: (range, text, meta) =>
        addCommentAtImpl(
          reviewCtxRef.current,
          range,
          text,
          meta.author ?? aiRevisionAuthor(),
          meta.initials,
        ),
      remove: (id) => {
        const ctx = reviewCtxRef.current
        if (!ctx.comments.some((c) => c.id === id)) return false
        deleteCommentImpl(ctx, id)
        return true
      },
    }),
    [],
  )

  // AI note tools: the lists mirror this render's writes so two inserts in one
  // agent batch mint distinct ids before React state catches up
  const aiNotesMirror = useRef<Record<'footnote' | 'endnote', NoteInfo[] | null>>({
    footnote: null,
    endnote: null,
  })
  useEffect(() => {
    aiNotesMirror.current = { footnote: null, endnote: null }
  }, [footnotes, endnotes])
  const aiNotesAccess = useMemo<AiNotesAccess>(() => {
    const list = (kind: 'footnote' | 'endnote') =>
      aiNotesMirror.current[kind] ??
      (kind === 'footnote' ? reviewCtxRef.current.footnotes : reviewCtxRef.current.endnotes)
    const commit = (kind: 'footnote' | 'endnote', next: NoteInfo[]) => {
      aiNotesMirror.current[kind] = next
      ;(kind === 'footnote' ? reviewCtxRef.current.setFootnotes : reviewCtxRef.current.setEndnotes)(
        next,
      )
      reviewCtxRef.current.setNotesDirty(true)
    }
    return {
      list,
      add: (kind, text) => {
        const id = nextNoteId(list(kind))
        commit(kind, [...list(kind), { id, text }])
        return id
      },
      remove: (kind, id) => {
        const current = list(kind)
        if (!current.some((n) => n.id === id)) return false
        commit(
          kind,
          current.filter((n) => n.id !== id),
        )
        return true
      },
      replace: (kind, id, next) => {
        const current = list(kind)
        if (!current.some((n) => n.id === id)) return false
        commit(
          kind,
          current.map((n) => (n.id === id ? next : n)),
        )
        return true
      },
      protectedMarkBlock: (kind, id) => {
        const { editor, doc } = reviewCtxRef.current
        if (!editor || !doc) return null
        return protectedNoteMarkBlock(
          editor.state.doc,
          (block) =>
            typeof block.attrs.genXml === 'string'
              ? block.attrs.genXml
              : typeof block.attrs.docxIndex === 'number'
                ? (doc.parsed.blocks[block.attrs.docxIndex]?.originalXml ?? '')
                : '',
          kind,
          id,
        )
      },
    }
  }, [])

  // AI style / watermark tools read and write the same pending stores the save path drains.
  // The upserts ref mirrors the state synchronously: an agent turn runs several style tools
  // between renders, so a define_style followed by applyStyle must see the pending entry.
  const aiStyleUpsertsRef = useRef(styleUpserts)
  aiStyleUpsertsRef.current = styleUpserts
  /** queue a style definition for the next save; shared by the AI tools and the Styles pane */
  const upsertStyleDef = useCallback((up: StyleUpsert): string | null => {
    const ctx = fileCtxRef.current
    if (!ctx.doc) return 'no document is open'
    const prev = aiStyleUpsertsRef.current[up.styleId]
    const next = {
      ...aiStyleUpsertsRef.current,
      [up.styleId]: prev
        ? {
            ...prev,
            ...up,
            pPr: up.pPr || prev.pPr ? { ...prev.pPr, ...up.pPr } : undefined,
            rPr: up.rPr || prev.rPr ? { ...prev.rPr, ...up.rPr } : undefined,
          }
        : up,
    }
    aiStyleUpsertsRef.current = next
    ctx.setStyleUpserts(next)
    return null
  }, [])
  const aiDocExtras = useMemo<AiDocExtras>(
    () => ({
      styles: {
        list: () => {
          const ctx = fileCtxRef.current
          const out = new Map<string, AiStyleInfo>()
          for (const s of ctx.doc?.parsed.styles.values() ?? []) {
            if (s.linkedCharShell) continue
            out.set(s.styleId, {
              styleId: s.styleId,
              name: s.name,
              type: s.type,
              ...(s.basedOn ? { basedOn: s.basedOn } : {}),
              ...(s.headingLevel ? { headingLevel: s.headingLevel } : {}),
            })
          }
          const upserts = aiStyleUpsertsRef.current
          const parsed = (id: string) => ctx.doc?.parsed.styles.get(id)
          for (const up of Object.values(upserts)) {
            const cur = out.get(up.styleId)
            const headingLevel = pendingHeadingLevel(up.styleId, (id) => upserts[id], parsed)
            out.set(up.styleId, {
              styleId: up.styleId,
              name: up.name ?? cur?.name ?? up.styleId,
              type: cur?.type ?? up.type ?? 'paragraph',
              ...(up.basedOn === undefined
                ? cur?.basedOn
                  ? { basedOn: cur.basedOn }
                  : {}
                : up.basedOn
                  ? { basedOn: up.basedOn }
                  : {}),
              ...(headingLevel ? { headingLevel } : {}),
              pending: true,
            })
          }
          return [...out.values()]
        },
        upsert: upsertStyleDef,
      },
      watermark: {
        current: () => fileCtxRef.current.watermark,
        set: (spec) => {
          if (!fileCtxRef.current.doc) return 'no document is open'
          applyWatermark(spec)
          return null
        },
      },
      revisionsLocked: isProtected || trackChangesForced,
      storyRevisions: {
        list: () => storyRevisionsRef.current,
        apply: (targets, mode, all) => applyStoryRevisionsRef.current(targets, mode, all),
      },
    }),
    [upsertStyleDef, applyWatermark, isProtected, trackChangesForced],
  )

  const aiPageSetupRef = useRef<{ access: AiPageSetupAccess; sections: SectionInfo[] } | null>(null)
  const aiHfFlagsRef = useRef({
    evenOddHf,
    locked: isProtected || readMode,
    deletedBreaks: trackedDeletedSectBreaks,
  })
  aiHfFlagsRef.current = {
    evenOddHf,
    locked: isProtected || readMode,
    deletedBreaks: trackedDeletedSectBreaks,
  }
  const aiHfAccess = useMemo<AiHeaderFooterAccess>(
    () =>
      createHeaderFooterAccess({
        current: () => {
          const state = hfStateRef.current
          const active = editorRef.current
          const source = aiPageSetupRef.current?.sections ?? state.sections
          return active
            ? {
                ...state,
                sections: liveSectionsForDocument(
                  source,
                  active.state.doc,
                  aiHfFlagsRef.current.deletedBreaks,
                ),
              }
            : state
        },
        locked: () => aiHfFlagsRef.current.locked,
        evenOdd: () => aiHfFlagsRef.current.evenOddHf,
        enableEven: () => {
          setEvenOddHf(true)
          setEvenOddHfDirty(true)
          aiHfFlagsRef.current.evenOddHf = true
        },
        enableFirst: (index) => {
          const pageSetup = aiPageSetupRef.current
          const section = pageSetup?.access.current(index)
          if (!section) return 'the section is unavailable'
          return pageSetup!.access.set(index, { settings: section.settings, titlePg: true })
        },
        commit: (state) => {
          hfStateRef.current = state
          setSectionHfEdits(state.edits)
          setHfLinks(state.links)
        },
      }),
    [],
  )

  // Shared page-setup access for native tools and Layout controls. The mirror
  // lets a batch of operations between renders see its own writes: `sections` as they
  // stand after each call and the sectPr each would save to.
  const aiPageCtx = {
    sections: sections.map((s) => ({ ...s })),
    effective: sections.map((_s, i) => effectiveSectPrXml(i) ?? ''),
    locked: isProtected || readMode,
    isBlank: !doc,
  }
  const aiPageCtxRef = useRef(aiPageCtx)
  aiPageCtxRef.current = aiPageCtx
  const aiPageSetupAccess = useMemo<AiPageSetupAccess>(
    () => ({
      list: () => {
        const ctx = aiPageCtxRef.current
        if (!editor || ctx.isBlank || ctx.sections.length === 0) return []
        const pmDoc = editor.state.doc
        const live = liveSectionsForDocument(
          ctx.sections,
          pmDoc,
          aiHfFlagsRef.current.deletedBreaks,
        )
        const ranges = live.map(() => ({ first: -1, last: -1 }))
        const ownership = documentSectionPositions(pmDoc, live)
        pmDoc.forEach((_node, pos, i) => {
          const r = ranges[ownership.get(pos) ?? 0]!
          if (r.first < 0) r.first = i
          r.last = i
        })
        return live.map((sec, i) =>
          describeSection(sec, i, Math.max(ranges[i]!.first, 0), Math.max(ranges[i]!.last, 0)),
        )
      },
      current: (index) =>
        editor
          ? liveSectionsForDocument(
              aiPageCtxRef.current.sections,
              editor.state.doc,
              aiHfFlagsRef.current.deletedBreaks,
            )[index]
          : undefined,
      set: (index, resolved) => {
        const ctx = aiPageCtxRef.current
        if (ctx.locked) return 'the document is read-only; the page setup cannot be changed'
        const live = editor
          ? liveSectionsForDocument(
              ctx.sections,
              editor.state.doc,
              aiHfFlagsRef.current.deletedBreaks,
            )
          : []
        const target = live[index]
        index = sourceSectionIndex(ctx.sections, target)
        const sec = ctx.sections[index]
        if (!sec || !editor) return `section ${index} does not exist`
        const nextXml = applyResolvedPageSetup(ctx.effective[index] ?? sec.sectPrXml, resolved)
        const next: SectionInfo = {
          ...sec,
          settings: resolved.settings,
          titlePg: resolved.titlePg ?? sec.titlePg,
          ...(resolved.pgNum
            ? { pageNumberStart: resolved.pgNum.start, pageNumberFmt: resolved.pgNum.fmt }
            : {}),
        }
        if (sec.pendingBreak) {
          if (!patchPendingSectPr(editor, ctx.sections, index, nextXml))
            return `section ${index} was removed from the document`
          next.sectPrXml = nextXml
        }
        ctx.sections[index] = next
        ctx.effective[index] = nextXml
        setSections((prev) => prev.map((s, i) => (i === index ? next : s)))
        if (sec.pendingBreak) return null
        if (ctx.sections.length <= 1 || index === ctx.sections.length - 1) {
          setSection(resolved.settings)
          setSectionDirty(true)
          if (resolved.titlePg !== undefined) {
            setTitlePg(resolved.titlePg)
            setTitlePgDirty(true)
          }
          if (resolved.pgNum) setPgNumEdit(resolved.pgNum)
        } else {
          setSectionsDirty((d) => (d.includes(index) ? d : [...d, index]))
          if (resolved.pgNum) setPgNumDirtySections((d) => (d.includes(index) ? d : [...d, index]))
        }
        return null
      },
      insertBreak: (type, afterBlockIndex) => {
        const ctx = aiPageCtxRef.current
        if (ctx.locked) return 'the document is read-only; a section break cannot be inserted'
        if (!editor || ctx.isBlank) return 'no document is open'
        const pmDoc = editor.state.doc
        const live = liveSectionsForDocument(
          ctx.sections,
          pmDoc,
          aiHfFlagsRef.current.deletedBreaks,
        )
        const ownerSection = live[sectionIndexAtBlock(pmDoc, live, Math.max(afterBlockIndex, 0))]
        const ownerIdx = sourceSectionIndex(ctx.sections, ownerSection)
        const owner = ctx.sections[ownerIdx]
        const copyXml = ctx.effective[ownerIdx]
        const pendingBreakId = insertSectionBreakRef.current(
          type,
          afterBlockIndex,
          copyXml ? { sectPr: copyXml, sections: ctx.sections } : undefined,
        )
        if (!pendingBreakId) return 'the section break could not be inserted'
        if (!owner || !copyXml) return null
        // until the save re-reads the file, the new section is modelled here: it
        // owns the blocks up to the break (by docxIndex), the owner keeps the rest
        let lastDocx: number | null = null
        for (let i = Math.min(afterBlockIndex, pmDoc.childCount - 1); i >= 0; i--) {
          const di = pmDoc.child(i).attrs?.docxIndex as number | null | undefined
          if (di !== null && di !== undefined) {
            lastDocx = di
            break
          }
        }
        const created: SectionInfo = {
          ...owner,
          pendingBreak: true,
          pendingBreakId,
          sectPrXml: copyXml,
          lastBlockIndex: lastDocx ?? owner.firstBlockIndex - 1,
        }
        // the remainder starts with the chosen type; a pending owner's sectPr was
        // patched in place by insertSectionBreak, the others get it written on save
        const remainderXml = applySectionStartType(copyXml, type)
        const ownerNext: SectionInfo = {
          ...owner,
          firstBlockIndex: created.lastBlockIndex + 1,
          startType: type,
          ...(owner.pendingBreak ? { sectPrXml: remainderXml } : {}),
        }
        ctx.sections.splice(ownerIdx, 0, created)
        ctx.sections[ownerIdx + 1] = ownerNext
        ctx.effective.splice(ownerIdx, 0, copyXml)
        ctx.effective[ownerIdx + 1] = remainderXml
        setSections((prev) => {
          const next = [...prev]
          next.splice(ownerIdx, 0, created)
          if (next[ownerIdx + 1]) {
            next[ownerIdx + 1] = {
              ...next[ownerIdx + 1]!,
              firstBlockIndex: ownerNext.firstBlockIndex,
              startType: type,
            }
          }
          return next
        })
        const shift = (d: number[]) => d.map((i) => (i >= ownerIdx ? i + 1 : i))
        setSectionsDirty(shift)
        setPgNumDirtySections(shift)
        return null
      },
    }),
    [editor],
  )

  aiPageSetupRef.current = {
    access: aiPageSetupAccess,
    get sections() {
      return aiPageCtxRef.current.sections
    },
  }

  const hostedId = doc?.hosted?.id
  const runtimeIdentity = useMemo(
    () => ({ generation: aiPanelKey, hostedId }),
    [aiPanelKey, hostedId],
  )
  const sideState = fileCtxRef.current
  const authoredStores = [
    sideState.comments,
    sideState.footnotes,
    sideState.endnotes,
    sideState.hfVariants,
    sideState.sectionHfEdits,
    sideState.hfLinks,
    sideState.sections,
    sideState.styleUpserts,
    sideState.pendingNumbering,
    sideState.defaultFonts,
    sideState.pageColor,
    sideState.titlePg,
    sideState.evenOddHf,
    sideState.mirrorMargins,
    sideState.trackChanges,
    sideState.protection,
    sideState.writeProtection,
    sideState.removePersonalInfo,
    sideState.inkAnnotations,
    sideState.watermark,
    sideState.watermarkPicture,
    sideState.watermarkStyle,
    sideState.sources,
    sideState.zoteroDocumentData,
    sideState.themeFonts,
    sideState.themeColors,
    sideState.section,
    sideState.pgNumEdit,
    sideState.trailingStartType,
  ]
  const authoredStoresRef = useRef(authoredStores)
  if (!authoredStores.every((value, index) => value === authoredStoresRef.current[index]))
    authoredStoresRef.current = authoredStores
  const runtimeStateVersion = authoredStoresRef.current
  // The body is captured independently. A directory picker can stay open while
  // host commands change a story, its page geometry or the print presentation.
  const outputLayoutVersion = useRef<object>(null)
  outputLayoutVersion.current = useMemo(
    () => ({}),
    [
      runtimeStateVersion,
      doc?.parsed,
      header,
      footer,
      watermarkDirty,
      docCss,
      liveLineFactor,
      revisionDisplay,
      revisionFilter,
      balloonMode,
      commentsUi.cards,
      tcOptions.balloonLines,
      viewMode,
      readMode,
    ],
  )
  fileCtxRef.current.getOutputLayoutVersion = () => outputLayoutVersion.current
  const runtimeDocumentRef = useRef<RuntimeDocument | null>(null)
  runtimeDocumentRef.current =
    editor && doc && !tornDown
      ? {
          editor,
          identity: runtimeIdentity,
          ...(doc.filePath
            ? {
                file: {
                  path: doc.filePath,
                  dirty: isDocDirty(fileCtxRef.current),
                  savedHash: doc.hosted?.fileHash,
                },
              }
            : {}),
          stateVersion: runtimeStateVersion,
          numIds: {
            bullet:
              findNumId(doc.parsed.blocks, 'bullet') ?? (doc.isBlank ? BLANK_BULLET_NUM_ID : null),
            ordered:
              findNumId(doc.parsed.blocks, 'ordered') ??
              (doc.isBlank ? BLANK_ORDERED_NUM_ID : null),
          },
          track: trackChanges ? { author: aiRevisionAuthor() } : undefined,
          autoAcceptUntracked: true,
          comments: aiCommentsAccess,
          commentsAllowed: commentsAllowed && !readMode,
          headerFooter: aiHfAccess,
          pageSetup: aiPageSetupAccess,
          extras: aiDocExtras,
          notes: aiNotesAccess,
        }
      : null
  fileCtxRef.current.getDocumentStateVersion = () => runtimeDocumentRef.current?.stateVersion
  fileCtxRef.current.getTargetStateVersion = () => {
    const stores = authoredStoresRef.current
    const sections = fileCtxRef.current.sections
    if (sections.length !== 1) return stores
    // A one-section document has no internal boundary. Reload may renumber
    // the sole section's source range even though it still covers the same body.
    const { firstBlockIndex: _first, lastBlockIndex: _last, ...section } = sections[0]
    return stores.map((store) => (store === sections ? [section] : store))
  }
  const docsRuntime = useMemo(
    () =>
      createDocsRuntime({
        current: () => runtimeDocumentRef.current,
        resources: getDocsResources,
        apply<T>(operation: () => T): T {
          let result!: T
          flushSync(() => {
            result = operation()
          })
          return result
        },
        save: (options) => saveExplicit(fileCtxRef.current, options),
      }),
    [],
  )
  const docsCommands = useMemo(() => createDocsCommandRouter(docsRuntime), [docsRuntime])
  const hasRuntimeDocument = !!doc
  useLayoutEffect(
    () => () => docsCommands.releaseAll(),
    [runtimeIdentity, editor, hasRuntimeDocument, tornDown, docsCommands],
  )
  const fileMenuBindings = useRef<Parameters<typeof createDocsFileMenu>[0]>({
    current: () => ({ generation: 0, document: null }),
    canExecute: () => false,
    execute: () => undefined,
  })
  fileMenuBindings.current.current = () => {
    const current = fileCtxRef.current.doc
    return {
      generation: currentDocGeneration(),
      document: current
        ? {
            id: current.hosted?.id ?? current.filePath ?? '',
            name: current.hosted?.name ?? current.fileName,
            path: current.filePath,
            ...(current.hosted?.fileHash ? { fileHash: current.hosted.fileHash } : {}),
            dirty: isDocDirty(fileCtxRef.current),
            readOnly: !editor || readMode || isProtected,
          }
        : null,
    }
  }
  fileMenuBindings.current.canExecute = (command) => {
    const operation = command.startsWith('export') || command === 'previewPdf' ? 'export' : command
    if (
      getDocsDocumentHost()?.capabilities?.[
        operation as import('../shared/document-host').DocsDocumentOperation
      ] === false
    )
      return false
    if (command === 'new' || command === 'open') return !!editor && !docLoading
    if (command === 'previewPdf' && embedded && !getDocsOutputHost()) return false
    if (!fileCtxRef.current.doc || !editor || docLoading) return false
    if (hasActiveDocumentDraft(editor)) return false
    if (operation === 'export') return !outputRun.current
    return !fileCtxRef.current.doc.hosted?.readOnly
  }
  fileMenuBindings.current.execute = (command) => {
    switch (command) {
      case 'new':
        return newFile()
      case 'open':
        return openFile()
      case 'save':
        return save(false)
      case 'saveAs':
        return save(true)
      case 'previewPdf':
        return runOutput('previewPdf')
      case 'exportPdf':
        return runOutput('pdf')
      case 'exportHtml':
        return runOutput('html')
      case 'exportMarkdown':
        return runOutput('md')
      case 'exportImages':
        return runOutput('images')
    }
  }
  const docsFileMenu = useMemo(
    () =>
      createDocsFileMenu({
        current: () => fileMenuBindings.current.current(),
        canExecute: (command) => fileMenuBindings.current.canExecute(command),
        execute: (command) => fileMenuBindings.current.execute(command),
      }),
    [],
  )
  const fileMenuItems = useSyncExternalStore(docsFileMenu.subscribe, docsFileMenu.snapshot)
  const docsRibbon = useMemo(() => createDocsRibbon(docsFileMenu.documentState), [docsFileMenu])
  const ribbonConfiguration = useSyncExternalStore(docsRibbon.subscribe, docsRibbon.snapshot)
  useLayoutEffect(() => {
    docsFileMenu.refresh()
    docsRibbon.refresh()
  })
  useEffect(() => () => docsFileMenu.dispose(), [docsFileMenu])
  useEffect(() => () => docsRibbon.dispose(), [docsRibbon])
  const docsUi = useMemo<DocsEditorUi>(
    () => ({
      ribbon: {
        set: docsRibbon.set,
        reset: docsRibbon.reset,
        onAction: docsRibbon.onAction,
      },
      fileMenu: {
        set: docsFileMenu.set,
        reset: docsFileMenu.reset,
        onAction: docsFileMenu.onAction,
      },
    }),
    [docsFileMenu, docsRibbon],
  )
  const docsDocuments = useMemo<DocsDocumentCommands>(
    () => ({
      async new() {
        const before = currentDocGeneration()
        await newFile()
        return currentDocGeneration() !== before
      },
      async open(id) {
        const before = currentDocGeneration()
        await (id === undefined ? openFile() : openRecent(id))
        return currentDocGeneration() !== before
      },
      save: (saveAs = false) => save(saveAs),
      state: docsFileMenu.documentState,
      subscribe: docsFileMenu.onDocumentStateChanged,
    }),
    [newFile, openFile, openRecent, save, docsFileMenu],
  )
  const docsInspection = useMemo(() => createDocsInspection(() => runtimeDocumentRef.current), [])
  const docsAnnotations = useMemo(
    () => createDocsAnnotations(() => runtimeDocumentRef.current, docsInspection),
    [docsInspection],
  )
  if (runtimeDocumentRef.current) runtimeDocumentRef.current.annotations = docsAnnotations
  fileCtxRef.current.beforeDocumentReplace = (prepared) => {
    setShowPagePreview(false)
    setShowPrintDialog(false)
    printAutoOpenedPreviewRef.current = false
    docsCommands.releaseAll()
    docsAnnotations.reset()
    if (!prepared && openedOwner && nativeEditor) {
      setAuthoredBody(null)
      return nativeEditor
    }
  }
  useEffect(() => {
    if (runtimeDocumentRef.current) {
      docsAnnotations.activate()
      for (const [source, checker] of Object.entries(getDocsCheckers()))
        docsAnnotations.registerChecker(source, checker)
    }
  }, [runtimeIdentity, docsAnnotations, editor])
  useEffect(
    () => () => {
      docsAnnotations.dispose()
      docsInspection.dispose()
    },
    [docsAnnotations, docsInspection],
  )
  externalActionRef.current = (kind, instruction, operation) =>
    submitDocsEditorAction(
      {
        runtime: docsRuntime,
        commands: docsCommands,
        current: () => runtimeDocumentRef.current,
        harness: getDocsHarness,
      },
      kind,
      instruction,
      operation,
    )
  useEffect(() => () => docsRuntime.dispose(), [docsRuntime])
  useEffect(() => () => docsCommands.dispose(), [docsCommands])
  const runtimeReady = !!editor && (!!doc || (bootComplete && !!getDocsDocumentHost())) && !tornDown
  useEffect(() => {
    if (!runtimeReady) return
    onRuntime?.({
      runtime: docsRuntime,
      commands: docsCommands,
      inspection: docsInspection,
      annotations: docsAnnotations,
      documents: docsDocuments,
      ui: docsUi,
    })
    return () => onRuntime?.(null)
  }, [
    runtimeReady,
    docsRuntime,
    docsCommands,
    docsInspection,
    docsAnnotations,
    docsDocuments,
    docsUi,
    onRuntime,
  ])
  useEffect(() => {
    if (tornDown || !editor) return
    return installMcpBridge({
      getCtx: () => fileCtxRef.current,
      getRuntime: () => docsRuntime,
      router: docsCommands,
    })
  }, [tornDown, editor, docsRuntime, docsCommands])

  const ribbonActions = useStableCallbacks({
    allocateNumId: (kind: 'bullet' | 'ordered') => allocateListNumId(kind),
    createListDef: (levels: CustomNumberingLevel[]) => {
      setListRecentsEpoch((n) => n + 1)
      return createCustomListDef(levels)
    },
    onListDialog: (kind: ListDialogKind) => setListDialog(kind),
    onParagraphDialog: () => setShowParaDialog(true),
    onPasteDefaults: () => setShowAutoCorrect(true),
    onTableDialog: (kind: TableDialogKind) => {
      if (
        editor &&
        editableOrToast(editor) &&
        ensureCaretInTable(editor.state, editor.view.dispatch)
      )
        setTableDialog(kind)
    },
    onToggleTableGridlines: toggleTableGridlines,
    onOpen: () => void openFile(),
    onSave: () => void save(false),
    onSaveAs: () => void save(true),
    onConvert: (format: ConvertFormat) => void runOutput(format),
    onNameWithAi: () => void nameWithAi(),
    onToggleAi: toggleAgentPanel,
    onSection: (next: SectionSettings) => {
      if (!editor) return
      const ctx = aiPageCtxRef.current
      const live = liveSectionsForDocument(ctx.sections, editor.state.doc, delSectBreaks)
      const index = sourceSectionIndex(live, ctx.sections[activeSection])
      const error = aiPageSetupAccess.set(index, { settings: next })
      if (error) setStatus(error)
    },
    onPageBorderAll: (props: SectionSettings['pageBorderProps'] | null) => {
      const bordered = ({ pageBorderProps: _drop, ...s }: SectionSettings): SectionSettings =>
        props ? { ...s, pageBorder: true, pageBorderProps: props } : { ...s, pageBorder: false }
      for (const { index } of aiPageSetupAccess.list()) {
        const current = aiPageSetupAccess.current(index)
        if (!current) continue
        const error = aiPageSetupAccess.set(index, { settings: bordered(current.settings) })
        if (error) {
          setStatus(error)
          return
        }
      }
    },
    onPaperSizeAll: (
      portraitW: number,
      portraitH: number,
      orientation: SectionSettings['orientation'],
    ) => {
      const sized = (s: SectionSettings): SectionSettings =>
        orientation === 'landscape'
          ? { ...s, orientation, pageWidth: portraitH, pageHeight: portraitW }
          : { ...s, orientation, pageWidth: portraitW, pageHeight: portraitH }
      for (const { index } of aiPageSetupAccess.list()) {
        const current = aiPageSetupAccess.current(index)
        if (!current) continue
        const error = aiPageSetupAccess.set(index, { settings: sized(current.settings) })
        if (error) {
          setStatus(error)
          return
        }
      }
    },
    onMirrorMargins: (on: boolean) => {
      if (on === mirrorMargins) return
      setMirrorMargins(on)
      setMirrorMarginsDirty(true)
    },
    onInsertSectionBreak: (type: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage') => {
      if (!editor) return
      const { $head } = editor.state.selection
      const position = $head.depth > 0 ? $head.after(1) : $head.pos
      const afterBlockIndex = editor.state.doc.resolve(position).index(0) - 1
      const error = aiPageSetupAccess.insertBreak(type, afterBlockIndex)
      if (error) setStatus(error)
    },
    onPageColor: (next: string | null) => {
      setPageColor(next)
      setPageColorDirty(true)
    },
    onWatermark: (next: Watermark | null) => {
      applyWatermark(next)
      const text = typeof next === 'string' ? next : next && 'text' in next ? next.text : null
      setStatus((t) =>
        next
          ? t('appWatermarkSet', { text: text ?? t('ribbonWatermarkPicture') })
          : t('appWatermarkRemoved'),
      )
    },
    onThemeFonts: (fonts: ThemeFonts) => {
      setThemeFonts(fonts)
      setThemeFontsDirty(true)
      setStatus((t) => t('appThemeFontsChanged'))
    },
    onThemeColors: (colors: ThemeColors) => {
      setThemeColors(colors)
      setThemeColorsDirty(true)
      setStatus((t) => t('appThemeColorsApplied', { name: colors.name ?? '' }))
    },
    onInkTool: setInkTool,
    onInkPresets: setInkPresets,
    onInkActivate: setInkActiveId,
    onInkClearAll: clearInks,
    onInsertNote: insertNote,
    onAddSource: (source: SourceInfo) => {
      setSources((prev) => [...prev, source])
      setSourcesDirty(true)
      setStatus((t) => t('appSourceAdded', { title: source.title }))
    },
    headingPages,
    onZoom: setZoom,
    onZoomFit: zoomFit,
    onZoomDialog: () => setShowZoomDialog(true),
    onDarkPage: updateDarkPage,
    onAiPreset: (text: string, operation: DocsAiOperation) => {
      // Word's Editor / Translate start working as soon as they're clicked
      requestAgentAction('edit', text, operation)
    },
    onHeader: (next: HeaderFooter) => commitHfAt(0, 'header', headerAreaView, next),
    onPageNumFormat: openPgNumModal,
    onInsertField: insertField,
    onPickMergeDataSource: () => void pickMergeDataSource(),
    onMergeMailings: mergeMailings,
    onFooter: (next: HeaderFooter) => commitHfAt(lastSectionIdx, 'footer', footerAreaView, next),
    onHfAction: (action: HfAction) => onHfAction(action),
    onHfEdit: (kind: 'header' | 'footer') => openHfEditor(kind),
    onShowMarks: setShowMarks,
    onShowRuler: setShowRuler,
    onShowNav: setShowNav,
    onShowComments: () => toggleShowComments(),
    onToggleComments: () => toggleShowComments(),
    onNewComment: startNewComment,
    onDeleteComment: () => deleteCommentAtCaretImpl(reviewCtxRef.current),
    onDeleteAllComments: (resolvedOnly: boolean) =>
      deleteAllCommentsImpl(reviewCtxRef.current, resolvedOnly),
    onGotoComment: (dir: 1 | -1) => gotoCommentImpl(reviewCtxRef.current, dir),
    onTrackChanges: setTrackChangesByUser,
    onSpellcheck: (on: boolean) => {
      if (largeDocSpellOff) setLargeDocSpellOff(false)
      setSpellcheck(on)
    },
    onRevisionDisplay: (mode: RevisionDisplayMode) => setRevisionDisplay(mode),
    onAcceptRevision: (scope: RevisionScope) => handleRevision('accept', scope),
    onRejectRevision: (scope: RevisionScope) => handleRevision('reject', scope),
    onRevisionFilter: setRevisionFilter,
    onToggleReviewPane: () => setShowReviewPane((v) => !v),
    onGotoRevision: (dir: 1 | -1) => {
      if (!editor) return
      const body = filterRevisions(collectRevisions(editor.state.doc), revisionFilterRef.current)
      const stories = filterRevisions(storyRevisionsRef.current, revisionFilterRef.current)
      const ranges: RevisionRange[] = [...body, ...stories]
      if (ranges.length === 0) return
      // after a stop outside the body the walk continues from that entry
      const at = ranges.findIndex((r) => r.story && r.story.id === lastStoryRef.current)
      setActiveStoryId(null)
      let target: RevisionRange | undefined
      if (at >= 0) target = ranges[(at + dir + ranges.length) % ranges.length]
      else {
        const anchor = editor.state.selection.from
        target =
          dir === 1
            ? (body.find((r) => r.from > anchor) ?? stories[0] ?? body[0])
            : ([...body].reverse().find((r) => r.from < anchor) ?? ranges[ranges.length - 1])
      }
      if (target) showRevision(target)
    },
    onProtectDoc: () => setShowProtectDialog(true),
    onCompare: () => void compareWithFile(),
    onViewMode: setViewMode,
    onReadMode: setReadMode,
    onShowGrid: setShowGrid,
    onSplitView: setSplitView,
    onPagePreview: showPreview,
  })

  // the panel closes; Contextual cards stay unless the panel was the List view itself
  const closeCommentsPanel = useCallback(() => {
    setCommentPanelOpen(false)
    setCommentFocus(null)
    cancelNewComment()
    if (commentsMode === 'list') setShowComments(false)
  }, [cancelNewComment, commentsMode])
  const toggleShowComments = useCallback(() => {
    if (showComments) {
      setCommentPanelOpen(false)
      setCommentFocus(null)
      setCommentPopup(null)
      cancelNewComment()
    }
    setShowComments(!showComments)
  }, [showComments, cancelNewComment])

  // the popped-up thread closes on Escape or a click outside it and its icon
  useEffect(() => {
    if (!commentPopup) return
    const onDown = (e: PointerEvent) => {
      const el = e.target as Element | null
      if (!el?.closest('.comment-bubble.comment-popup, .comment-balloon')) setCommentPopup(null)
    }
    const onKey = (e: globalThis.KeyboardEvent) => {
      if (e.key === 'Escape') setCommentPopup(null)
    }
    document.addEventListener('pointerdown', onDown, true)
    document.addEventListener('keydown', onKey, true)
    return () => {
      document.removeEventListener('pointerdown', onDown, true)
      document.removeEventListener('keydown', onKey, true)
    }
  }, [commentPopup])
  useEffect(() => {
    setCommentPopup(null)
  }, [commentsUi.cards, commentsUi.panel])

  // selection / popup changes only restyle the margin layer: redraw it without a pagination pass
  useLayoutEffect(() => {
    if (!modelOwner || !doc) return
    if (!comments.length && !revisionRanges.length) {
      modelSession.current?.setMarginPainter(undefined)
      return
    }
    modelSession.current?.setMarginPainter((paper, index, surface, drafts) => {
      const view = surface.view
      if (!view) return
      syncMarginAnnotations(
        paper,
        view.dom,
        comments,
        zoom / 100,
        doc.parsed.blocks,
        view,
        marginHandlersRef.current,
        undefined,
        undefined,
        {
          index,
          drafts,
          clipBounds: surface.clipBounds,
          endpoints: sourceCommentEndpoints(modelOwner.read().state),
          toLocal: surface.toLocal,
          toSource: surface.toSource,
        },
      )
    })
  }, [
    modelOwner,
    doc,
    comments,
    zoom,
    commentFocus?.id,
    commentPopup,
    commentsUi.cards,
    revisionDisplay,
    revisionRanges,
    revisionFilter,
    balloonMode,
    tcOptions,
  ])
  useEffect(() => {
    if (!editor || !doc || modelOwner) return
    const pm = document.querySelector('.editor-scroll .ProseMirror') as HTMLElement | null
    const wrap = pm?.closest('.page-wrap') as HTMLElement | null
    if (!pm || !wrap) return
    syncMarginAnnotations(
      wrap,
      pm,
      comments,
      zoom / 100,
      doc.parsed.blocks,
      editor.view,
      marginHandlersRef.current,
      pageLayoutRef.current?.cuts,
      annotationFirstPageRef.current,
    )
    // only the flags on the root matter here; the pagination pass owns every other input
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [commentFocus?.id, commentPopup])

  // Simple Markup overlay callbacks (the overlay is rebuilt per pagination
  // frame; a stable object keeps the DOM listeners on the current editor)
  const marginHandlersRef = useRef<MarginHandlers>({})
  marginHandlersRef.current = {
    onChangeBar: (pos) => {
      setRevisionDisplay('all')
      if (!editor) return
      // the bar sits on the change's own line, so it is already in view: just
      // select it; row / cell bars carry a node position, so snap to the nearest text
      const { doc, tr } = editor.state
      const $pos = doc.resolve(Math.min(pos, doc.content.size))
      editor.view.dispatch(tr.setSelection(TextSelection.near($pos, 1)).setMeta(TRACK_IGNORE, true))
    },
    onCommentBalloon: (id) => {
      if (iconClickTarget(commentsUi) === 'focus') setCommentFocus({ id, nonce: Date.now() })
      else setCommentPopup(id)
    },
    onCommentSelect: (id) => setCommentFocus({ id, nonce: Date.now() }),
    onCommentCollapse: (id) => {
      setCommentFocus((focus) => (focus?.id === id ? null : focus))
      setCommentPopup((popup) => (popup === id ? null : popup))
    },
    onCommentReply: (id, text) => replyToComment(id, text),
    onCommentResolve: resolveComment,
    onCommentEdit: editComment,
    onCommentDelete: deleteComment,
  }

  const hasDoc = !!doc
  // a balloon names the change starting at its anchor; a caret may sit on a boundary shared by two
  const revisionsAtCtx = (all: RevisionRange[], pos: number, balloon: boolean) => {
    const hits = revisionsInSelection(all, pos, pos)
    if (!balloon) return hits
    const own = hits.filter((r) => r.from <= pos && pos < r.to)
    return own.length ? own : hits
  }
  const ctxCommentId = useMemo(() => {
    if (!ctxMenu || !editor) return null
    const ids = ctxMenu.commentId
      ? [ctxMenu.commentId]
      : commentIdsAt(editor.state, ctxMenu.pos ?? editor.state.selection.from)
    const open = ids
      .map((id) => comments.find((c) => c.id === id))
      .filter((c): c is CommentInfo => !!c && !c.done)
    const root = open.find((c) => !c.parentId) ?? open[0]
    return root ? (root.parentId ?? root.id) : null
  }, [ctxMenu, editor, comments])
  // the context menu acts on the document as it is now, not the throttled pane snapshot
  const liveRevisions = useMemo(
    () => (ctxMenu && editor ? collectRevisions(editor.state.doc) : []),
    [ctxMenu, editor],
  )
  // Undo/redo availability: refreshed on every transaction so the QAT buttons grey out when empty
  const [histState, setHistState] = useState({ canUndo: false, canRedo: false })
  useEffect(() => {
    if (!editor) return
    const refresh = ({ transaction }: { transaction?: { docChanged: boolean } } = {}) => {
      setHistState({ canUndo: editor.can().undo(), canRedo: editor.can().redo() })
      if (transaction?.docChanged) setDocVersion((v) => v + 1)
    }
    refresh()
    editor.on('transaction', refresh)
    return () => {
      editor.off('transaction', refresh)
    }
  }, [editor])
  const quickActions = useMemo(
    () => (
      <>
        <button
          className="qa-btn"
          data-tip={t('appSaveShortcutTip')}
          aria-label={t('appSaveShortcutTip')}
          disabled={!hasDoc || !hasUnsavedChanges}
          onClick={() => void save(false)}
        >
          <IconSave size={QUICK_ACCESS_ICON_SIZE} />
        </button>
        <button
          className="qa-btn"
          data-tip={t('appUndo')}
          aria-label={t('appUndo')}
          disabled={!hasDoc || !histState.canUndo}
          onClick={() => editor?.chain().focus().undo().run()}
        >
          <IconUndo size={QUICK_ACCESS_ICON_SIZE} />
        </button>
        <button
          className="qa-btn"
          data-tip={t('appRedo')}
          aria-label={t('appRedo')}
          disabled={!hasDoc || !histState.canRedo}
          onClick={() => editor?.chain().focus().redo().run()}
        >
          <IconRedo size={QUICK_ACCESS_ICON_SIZE} />
        </button>
        <label className={`autosave-toggle ${autoSave ? 'on' : ''}`} data-tip={t('appAutoSaveTip')}>
          <span className="autosave-knob" />
          <span className="autosave-text">{t('appAutoSave')}</span>
          <input
            type="checkbox"
            checked={autoSave}
            disabled={!canToggleAutoSave}
            aria-label={t('appAutoSave')}
            onChange={(e) => setAutoSave(e.target.checked)}
          />
        </label>
        <span className="qa-sep" aria-hidden="true" />
      </>
    ),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [
      hasDoc,
      hasUnsavedChanges,
      autoSave,
      canToggleAutoSave,
      setAutoSave,
      editor,
      save,
      lang,
      histState,
    ],
  )

  // ---- Multiple Pages: the grid is a function of zoom × pane width ----
  const [paneW, setPaneW] = useState(0)
  useEffect(() => {
    const el = scrollContainerRef.current
    if (!doc || !el) return
    const ro = new ResizeObserver(() => setPaneW(el.clientWidth))
    ro.observe(el)
    setPaneW(el.clientWidth)
    return () => ro.disconnect()
  }, [doc])
  const mpPaperW = canvasBox ? paperWidthPx(sections, canvasSection) : 0
  const mpSlotW = mpPaperW + markupExtra
  // differing paper widths keep the single column (their sheets are drawn per page)
  const mpUniform = !sections.some((s) => pageLeftPx(s.settings, mpPaperW) > 0.5)
  const mpCols =
    doc && !modelOwner && viewMode === 'print' && !readMode && mpUniform && multipageMode
      ? multipageColumns(paneW, mpSlotW, zoom)
      : 1
  const mpWanted = mpCols >= 2
  const [mpFrames, setMpFrames] = useState<PageFrame[]>([])
  const canvasPageH = canvasBox?.height ?? 0
  useEffect(() => {
    if (!mpWanted) {
      setMpFrames((prev) => (prev.length ? [] : prev))
      return
    }
    const wrap = editor?.view.dom.closest<HTMLElement>('.page-wrap')
    if (!wrap) return
    const frames = pageFramesFromGaps(wrap, zoom / 100, undefined, pageLayoutRef.current?.cuts)
    // the canvas ends where the content ends; the grid shows the last sheet whole
    const last = frames[frames.length - 1]
    if (last && last.bottom - last.top < canvasPageH) last.bottom = last.top + canvasPageH
    setMpFrames(frames)
  }, [doc, editor, mpWanted, zoom, layoutRev, canvasPageH])
  const multipage = mpWanted && mpFrames.length >= 2
  const mpLayout = useMemo(
    () =>
      multipage
        ? // every slot is a full sheet: a mid-paragraph cut leaves its canvas frame a
          // few px short of the paper, and Word's grid is equal-height
          layoutMultipage(
            mpFrames.map((f) => Math.max(canvasPageH, f.bottom - f.top)),
            mpCols,
            mpSlotW,
          )
        : null,
    [multipage, mpFrames, mpCols, mpSlotW, canvasPageH],
  )
  const [mpActive, setMpActive] = useState(0)
  const mpActiveIdx = Math.max(0, Math.min(mpActive, mpFrames.length - 1))
  multipageActiveRef.current = multipage ? mpActiveIdx : null
  mpFramesRef.current = mpFrames

  const [mpSnap, setMpSnap] = useState<CanvasSnapshot | null>(null)
  useEffect(() => {
    if (!multipage) {
      setMpSnap(null)
      return
    }
    const wrap = editor?.view.dom.closest<HTMLElement>('.page-wrap')
    if (!wrap) return
    const raf = requestAnimationFrame(() => setMpSnap(snapshotCanvas(wrap, zoom / 100)))
    return () => cancelAnimationFrame(raf)
  }, [multipage, editor, zoom, layoutRev, mpFrames, mpActiveIdx])

  /** the page under the caret, so the live window follows selection moves and page turns */
  const mpFollowCaret = useCallback(() => {
    if (!editor || multipageActiveRef.current == null) return
    const frames = mpFramesRef.current
    const wrap = editor.view.dom.closest<HTMLElement>('.page-wrap')
    if (!wrap || frames.length === 0) return
    let y: number
    try {
      y = editor.view.coordsAtPos(editor.state.selection.head).top
    } catch {
      return
    }
    const canvasY = (y - wrap.getBoundingClientRect().top) / (zoomLiveRef.current / 100)
    let idx = 0
    for (let i = 1; i < frames.length; i++) if (frames[i].top <= canvasY + 0.5) idx = i
    setMpActive(idx)
  }, [editor])
  useEffect(() => {
    if (!editor || !multipage) return
    const onTr = ({ transaction }: { transaction: Transaction }) => {
      // a typed change settles on its page after the next pagination pass
      if (!transaction.docChanged && transaction.selectionSet) mpFollowCaret()
    }
    editor.on('transaction', onTr)
    return () => {
      editor.off('transaction', onTr)
    }
  }, [editor, multipage, mpFollowCaret])
  useEffect(() => {
    if (multipage) mpFollowCaret()
  }, [multipage, mpFrames, mpFollowCaret])

  /** a click on a painted page moves the live editor there and lands the caret under the pointer */
  const mpPickRef = useRef<{ x: number; y: number } | null>(null)
  const onMpPick = useCallback((index: number, x: number, y: number) => {
    mpPickRef.current = { x, y }
    setMpActive(index)
  }, [])
  useLayoutEffect(() => {
    const pick = mpPickRef.current
    if (!pick || !editor) return
    mpPickRef.current = null
    const view = editor.view
    const wrap = view.dom.closest<HTMLElement>('.page-wrap')
    const frames = mpFramesRef.current
    const frame = frames[mpActiveIdx]
    if (!wrap || !frame) return
    const z = zoomLiveRef.current / 100
    const wrapTop = wrap.getBoundingClientRect().top
    const pageOf = (pos: number): number => {
      const y = (view.coordsAtPos(pos).top - wrapTop) / z
      let idx = 0
      for (let i = 1; i < frames.length; i++) if (frames[i].top <= y + 0.5) idx = i
      return idx
    }
    let pos = view.posAtCoords({ left: pick.x, top: pick.y })?.pos ?? null
    if (pos != null && pageOf(pos) !== mpActiveIdx) pos = null
    if (pos == null) {
      // the pointer is on blank paper whose nearest caret slot is another
      // page's: take the picked page's block nearest to the pointer instead
      const canvasY = (pick.y - wrapTop) / z
      let best: { el: HTMLElement; d: number; r: DOMRect } | null = null
      for (const el of Array.from(view.dom.children) as HTMLElement[]) {
        if (el.classList.contains('ProseMirror-widget')) continue
        const r = el.getBoundingClientRect()
        const top = (r.top - wrapTop) / z
        const bottom = (r.bottom - wrapTop) / z
        if (bottom <= frame.top || top >= frame.bottom) continue
        const d = canvasY < top ? top - canvasY : canvasY > bottom ? canvasY - bottom : 0
        if (!best || d < best.d) best = { el, d, r }
      }
      if (best) {
        const x = Math.min(Math.max(pick.x, best.r.left + 1), best.r.right - 1)
        const y = Math.min(Math.max(pick.y, best.r.top + 1), best.r.bottom - 1)
        pos = view.posAtCoords({ left: x, top: y })?.pos ?? null
      }
    }
    if (pos != null) {
      const sel = TextSelection.near(view.state.doc.resolve(pos), 1)
      view.dispatch(view.state.tr.setSelection(sel))
    }
    view.focus()
  }, [mpActiveIdx, editor])

  /** scroller offset of the active slot's top edge (CSS px) */
  const mpActiveSlotTop = useCallback((): number | null => {
    const scroller = scrollContainerRef.current
    const grid = scroller?.querySelector<HTMLElement>('.doc-zoom')
    const slot = mpLayout?.slots[mpActiveIdx]
    if (!scroller || !grid || !slot) return null
    const gridTop =
      grid.getBoundingClientRect().top - scroller.getBoundingClientRect().top + scroller.scrollTop
    return gridTop + slot.top * (zoom / 100)
  }, [mpLayout, mpActiveIdx, zoom])
  // a caret-driven page turn may land on a slot outside the viewport (zoom
  // changes keep their own anchoring below)
  const mpSeenActiveRef = useRef<number | null>(null)
  useLayoutEffect(() => {
    const scroller = scrollContainerRef.current
    const seen = mpSeenActiveRef.current
    mpSeenActiveRef.current = multipage ? mpActiveIdx : null
    if (!multipage || !scroller || !mpLayout || seen === mpActiveIdx) return
    const top = mpActiveSlotTop()
    if (top == null) return
    const slot = mpLayout.slots[mpActiveIdx]
    const bottom = top + slot.height * (zoom / 100)
    const viewTop = scroller.scrollTop
    const viewBottom = viewTop + scroller.clientHeight
    if (bottom > viewTop && top < viewBottom) return
    scroller.scrollTop = Math.max(0, top - 26)
    scrollPosRef.current = { left: scroller.scrollLeft, top: scroller.scrollTop }
  }, [multipage, mpActiveIdx, mpLayout, mpActiveSlotTop, zoom])

  const multipagePrevRef = useRef({ on: false, cols: 1 })
  useLayoutEffect(() => {
    const prevZoom = prevZoomRef.current
    prevZoomRef.current = zoom
    const anchor = zoomAnchorRef.current
    zoomAnchorRef.current = null
    const container = scrollContainerRef.current
    const page = container?.querySelector<HTMLElement>('.doc-zoom')
    if (!container || !page) return
    // the Multiple Pages grid re-flows when its column count changes: keep
    // the active page in view instead of a point that no longer exists
    const prevMp = multipagePrevRef.current
    const colsNow = multipage ? mpCols : 1
    multipagePrevRef.current = { on: multipage, cols: colsNow }
    if (multipage !== prevMp.on || colsNow !== prevMp.cols) {
      let top = mpActiveSlotTop()
      if (top == null && editor) {
        // grid collapsed: the caret's page in the single column
        try {
          const c = editor.view.coordsAtPos(editor.state.selection.head)
          top = c.top - container.getBoundingClientRect().top + container.scrollTop - 120
        } catch {
          top = null
        }
      }
      if (top != null) {
        container.scrollTop = Math.max(0, top - 26)
        scrollPosRef.current = { left: container.scrollLeft, top: container.scrollTop }
      }
      return
    }
    if (prevZoom === zoom) return

    const ratio = zoom / prevZoom
    const vx = anchor ? anchor.vx : container.clientWidth / 2
    const vy = anchor ? anchor.vy : container.clientHeight / 2
    const cs = getComputedStyle(container)
    const padLeft = parseFloat(cs.paddingLeft) || 0
    const innerWidth = container.clientWidth - padLeft - (parseFloat(cs.paddingRight) || 0)
    const containerRect = container.getBoundingClientRect()
    const pageRect = page.getBoundingClientRect()
    const pageLeft = pageRect.left - containerRect.left + container.scrollLeft
    const pageTop = pageRect.top - containerRect.top + container.scrollTop
    const prevPageLeft = padLeft + Math.max(0, (innerWidth - pageRect.width / ratio) / 2)
    const prev = scrollPosRef.current

    const docX = Math.max(0, prev.left + vx - prevPageLeft)
    const docY = Math.max(0, prev.top + vy - pageTop)
    container.scrollLeft = pageLeft + docX * ratio - vx
    container.scrollTop = pageTop + docY * ratio - vy
    scrollPosRef.current = { left: container.scrollLeft, top: container.scrollTop }
  }, [zoom, multipage, mpCols, mpActiveSlotTop, editor])

  useEffect(() => {
    if (!editor) return
    editor.view.dispatch(
      editor.state.tr
        .setMeta(formattingMarksPluginKey, { on: showMarks, breaks: sectionBreakMap(sections) })
        .setMeta('addToHistory', false),
    )
  }, [editor, showMarks, sections, lang])

  // Revision and comment selectors inherit from the app root, including on
  // frozen paper. Keep their presentation until the final batch releases it.
  const appRootRef = useRef<HTMLDivElement>(null)
  const appClasses = `app ${readMode ? 'read-mode' : ''}${commentsUi.panel ? ' comments-pane-open' : ''}${revisionDisplay !== 'all' ? ` rev-display-${revisionDisplay}` : ''}${balloonsActive && balloonMode === 'revisions' ? ' rev-balloon' : ''}${revisionFilter.insDel ? '' : ' rev-hide-insdel'}${revisionFilter.format ? '' : ' rev-hide-format'}${tcOptions.balloonLines ? '' : ' markup-no-lines'}`
  const balloons = balloonsActive ? balloonMode : undefined
  const reviewPresentation = useMemo(
    () => ({
      className: appClasses,
      balloons,
      cards: commentsUi.cards,
      authorStyle: revisionAuthorStyle,
      optionsStyle: tcOptionsStyle,
    }),
    [appClasses, balloons, commentsUi.cards, revisionAuthorStyle, tcOptionsStyle],
  )
  const [printedReview, setPrintedReview] = useState<typeof reviewPresentation | null>(null)
  useLayoutEffect(() => {
    const root = appRootRef.current
    if (!editor || !root) return
    const park = () => setPrintedReview(reviewPresentation)
    const resume = () => setPrintedReview(null)
    root.addEventListener(PRINT_CANVAS_PARKED, park)
    root.addEventListener(PRINT_CANVAS_RESUMED, resume)
    return () => {
      root.removeEventListener(PRINT_CANVAS_PARKED, park)
      root.removeEventListener(PRINT_CANVAS_RESUMED, resume)
    }
  }, [reviewPresentation, editor])
  const presentation = printedReview ?? reviewPresentation

  if (!editor) return null

  // canvas geometry is anchored to the first section (stable across cursor moves);
  // sections with a different content width carry per-block width decorations
  // the shared paper must cover the widest section or its content lays out past
  // the paper edge onto the editor background (a white band down the right side);
  // narrower pages are centered on it (pageLeftPx) and paint their own sheets
  const paperW = canvasBox ? paperWidthPx(sections, canvasSection) : 0
  const pageLeftOf = (set: SectionSettings) => pageLeftPx(set, paperW)
  const mixedPaper =
    viewMode === 'print' && !readMode && sections.some((s) => pageLeftOf(s.settings) > 0.5)
  // the trailing footer strip belongs to the LAST page, which is always in the
  // last section; on differing-width docs the stylesheet centering (50% of the
  // first-section paper) puts it at the wrong x, so pin it to its own section
  const lastSection = sections[sections.length - 1]?.settings ?? section
  const lastBox = lastSection ? sectionPageBox(lastSection) : null
  // pin whenever the shared paper is wider than the footer's own section (a wider
  // middle section widens the paper too) or the strip width differs from the
  // first-section default
  // mirrored documents pin the first/last page's strips to that page's own (parity)
  // margin: inside/outside differ, so the stylesheet's centering would miss the body
  const firstPageMargins = canvasSection
    ? pageMargins(canvasSection, sections[0]?.pageNumberStart ?? 1, mirrorMargins)
    : null
  const lastPageMargins = lastSection
    ? pageMargins(lastSection, lastPageNo?.num ?? 1, mirrorMargins)
    : null
  const edgeFooterStyle =
    lastBox &&
    canvasBox &&
    lastPageMargins &&
    (paperW - lastBox.width > 0.5 ||
      Math.abs(lastBox.contentWidth - canvasBox.contentWidth) > 0.5 ||
      mirrorMargins)
      ? {
          width: `${lastBox.contentWidth}px`,
          left: `${pageLeftOf(lastSection!) + twipsToPx(lastPageMargins.left)}px`,
          transform: 'none',
          bottom: `${lastBox.footerDist}px`,
        }
      : undefined
  // symmetric pin for the leading header (it belongs to the first section): the
  // widened shared paper would otherwise re-center it at the wrong x
  const edgeHeaderStyle =
    canvasBox &&
    canvasSection &&
    firstPageMargins &&
    (paperW - canvasBox.width > 0.5 || mirrorMargins)
      ? {
          width: `${canvasBox.contentWidth}px`,
          left: `${pageLeftOf(canvasSection) + twipsToPx(firstPageMargins.left)}px`,
          transform: 'none',
        }
      : undefined
  const rulerBase = sections[activeSection]?.settings ?? section
  const rulerSwap = mirrorMargins && caretPageNo % 2 === 0
  const rulerSection =
    rulerBase && rulerSwap
      ? { ...rulerBase, marginLeft: rulerBase.marginRight, marginRight: rulerBase.marginLeft }
      : rulerBase
  const docZoomStyle = {
    zoom: zoom / 100,
    '--page-w': canvasBox ? `${paperW}px` : undefined,
    '--page-h': canvasBox ? `${canvasBox.height}px` : undefined,
    '--section-content-w': canvasBox ? `${canvasBox.contentWidth}px` : undefined,
    '--page-pad': canvasSection
      ? `${canvasTop}px ${twipsToPx(canvasSection.marginRight)}px ${canvasBottom}px ${twipsToPx(canvasSection.marginLeft)}px`
      : undefined,
    '--page-mt': canvasSection ? `${canvasTop}px` : undefined,
    '--page-mb': canvasSection ? `${canvasBottom}px` : undefined,
    '--page-ml': canvasSection ? `${twipsToPx(canvasSection.marginLeft)}px` : undefined,
    '--page-mr': canvasSection ? `${twipsToPx(canvasSection.marginRight)}px` : undefined,
    '--header-dist': canvasBox ? `${canvasBox.headerDist}px` : undefined,
    '--footer-dist': canvasBox ? `${canvasBox.footerDist}px` : undefined,
    '--page-bg': pageColor ? `#${pageColor}` : undefined,
    '--page-cols': colFlow && viewMode === 'print' ? colFlow.cols : undefined,
    // end-of-document footnote area sits on the last page's sheet
    '--crop-first-ml': firstPageMargins ? `${twipsToPx(firstPageMargins.left)}px` : undefined,
    '--crop-first-mr': firstPageMargins ? `${twipsToPx(firstPageMargins.right)}px` : undefined,
    '--crop-last-ml': lastPageMargins ? `${twipsToPx(lastPageMargins.left)}px` : undefined,
    '--crop-last-mr': lastPageMargins ? `${twipsToPx(lastPageMargins.right)}px` : undefined,
    '--crop-last-mb': lastSection
      ? `${effectiveBottomPx(lastSection, pageLayoutRef.current?.cuts.at(-1)?.hf.footerPx ?? singleHfPx.footerPx)}px`
      : undefined,
    '--last-page-w': mixedPaper && lastBox ? `${lastBox.width}px` : undefined,
    '--last-page-x': mixedPaper && lastSection ? `${pageLeftOf(lastSection)}px` : undefined,
  } as CSSProperties

  // page-dark: dark paper + remapped colors (styles.css @media screen block); a
  // document with its own page color keeps it, Word-style. workspace-dark: the
  // gray canvas band around the dark paper when the chrome itself is light.
  const workspaceClass = [
    'workspace',
    darkPage && !pageColor ? 'page-dark' : '',
    darkPage && !themeDark ? 'workspace-dark' : '',
  ]
    .filter(Boolean)
    .join(' ')

  const docZoomClass = [
    'doc-zoom',
    multipage ? 'multipage' : '',
    showMarks ? 'show-marks' : '',
    `view-${viewMode}`,
    showGrid ? 'show-grid' : '',
    tableGridlines ? 'show-table-gridlines' : '',
  ].join(' ')

  const paperSettings: OutputPaperSettings | null =
    doc && section
      ? {
          section,
          canvasTop,
          blockPlans,
          sections,
          delSectBreaks,
          hfParts: doc.parsed.hfParts ?? {},
          legacyBands,
          colFlow: viewMode === 'print' ? colFlow : null,
          colMode: viewMode === 'print' ? colMode : 'none',
          blockMetaOf,
          endnoteItems,
          hf: {
            header: hfPhantom ? hfWithPhantom(header, hfPhantom, doc.parsed.headerImages) : header,
            footer: hfPhantom ? hfFooterLine(footer, hfPhantom) : footer,
            ...hfVariants,
            ...(hfPhantom
              ? {
                  footerFirst: hfFooterLine(hfVariants.footerFirst, hfPhantom),
                  footerEven: hfFooterLine(hfVariants.footerEven, hfPhantom),
                  headerFirst: hfWithPhantom(
                    hfVariants.headerFirst,
                    hfPhantom,
                    doc.parsed.headerFirst?.images,
                  ),
                  headerEven: hfWithPhantom(
                    hfVariants.headerEven,
                    hfPhantom,
                    doc.parsed.headerEven?.images,
                  ),
                }
              : {}),
            titlePg,
            evenOddHf,
            images: {
              header: doc.parsed.headerImages ?? undefined,
              footer: doc.parsed.footerImages ?? undefined,
              headerFirst: doc.parsed.headerFirst?.images,
              footerFirst: doc.parsed.footerFirst?.images,
              headerEven: doc.parsed.headerEven?.images,
              footerEven: doc.parsed.footerEven?.images,
            },
          },
          resolveHf: (secs, si, kind, variant) =>
            hfLayoutResolved(
              kind,
              resolveHf({ ...hfState, sections: secs }, si, kind, variant),
              hfPhantom,
            ),
        }
      : null
  htmlPaperSettings.current = paperSettings

  return (
    <div
      ref={appRootRef}
      className={presentation.className}
      data-balloons={presentation.balloons}
      data-comment-cards={presentation.cards ? '' : undefined}
      data-comment-focus={commentFocus?.id}
      data-comment-popup={commentPopup ?? undefined}
    >
      <ToastHost />
      {pdfPreview?.generation === currentDocGeneration() && (
        <PdfOutputPreview
          bytes={pdfPreview.bytes}
          close={() => setPdfPreview(undefined)}
          onExport={() => void runOutput('pdf')}
        />
      )}
      {docCss && <style data-doc-css="">{docCss}</style>}
      {presentation.authorStyle && <style data-rev-authors="">{presentation.authorStyle}</style>}
      {presentation.optionsStyle && <style data-rev-options="">{presentation.optionsStyle}</style>}
      {liveLineFactor != null && (
        <style data-doc-css="">{`.doc-page { --doc-line-factor:${liveLineFactor} }`}</style>
      )}
      {doc && (gridPitchPt ?? mixedGridPitchPt) != null && (
        // typed w:docGrid: line-height round(up) expressions snap to this pitch
        <style>{`.doc-page { --doc-grid-pitch:${gridPitchPt ?? mixedGridPitchPt}pt }`}</style>
      )}
      {doc && charSpacePt != null && (
        // w:docGrid charSpace: every character advances natural width + this delta
        <style>{`.doc-page { --doc-char-space:${Math.round(charSpacePt * 10000) / 10000}pt${
          balancedGrid
            ? `; --doc-char-space-sb:${Math.round(singleByteCharSpacePt(charSpacePt, true) * 10000) / 10000}pt`
            : ''
        } }`}</style>
      )}
      {doc && balancedGrid && (
        // full-width spans take the whole delta back (halfwidth kana stay single-byte);
        // an inline run letter-spacing still wins
        <style>{`.doc-page .doc-east-asian-font:not(.doc-east-asian-halfwidth, [style*='letter-spacing'] .doc-east-asian-font, .page-gap-hf *) { letter-spacing: var(--doc-char-space, normal) }`}</style>
      )}
      {doc && section && (
        // over-wide tables may spill into the margins (Word/LO), capped at the paper edge
        <style>{`.doc-page { --doc-margin-left:${twipsToPx(section.marginLeft)}px; --doc-margin-right:${twipsToPx(section.marginRight)}px; --doc-margin-top:${twipsToPx((canvasSection ?? section).marginTop)}px }`}</style>
      )}
      {/* Theme CSS comes from live state, so a Design ▸ Themes/Fonts/Colors pick shows
          on the page immediately instead of only in the saved file */}
      {doc && (
        <style data-doc-css="">
          {docThemeCss(themeFonts, themeColors, !!docBodyFont(doc.parsed))}
        </style>
      )}
      {colFlow && viewMode === 'print' && (
        // columns (sectPr w:cols): column gap follows the document's w:space; measuring-columns
        // is the single-flow measuring state (columns removed, content-box width = column width,
        // toggled instantaneously for measurement, invisible).
        // .doc-page is border-box, so the measured width must add back the left/right margin padding
        <style>{`.editor-scroll .doc-page { column-count: ${colFlow.cols}; column-gap: ${colFlow.gapPx}px; column-fill: balance; }
.editor-scroll .doc-page.measuring-columns { column-count: auto; width: ${colFlow.colWidthPx + twipsToPx(canvasSection?.marginLeft ?? section?.marginLeft ?? 0) + twipsToPx(canvasSection?.marginRight ?? section?.marginRight ?? 0)}px; }`}</style>
      )}
      <Ribbon
        embedded={embedded}
        ribbonConfiguration={ribbonConfiguration}
        onRibbonAction={(id, rendered) => {
          try {
            docsRibbon.activate(id, rendered)
          } catch (error) {
            setStatus(String(error))
          }
        }}
        fileMenuItems={fileMenuItems}
        fileMenuToken={docsFileMenu.currentToken()}
        canExecuteFileCommand={docsFileMenu.isEnabled}
        onFileMenuAction={(id, token) => {
          void docsFileMenu.activate(id, token).catch((error: unknown) => setStatus(String(error)))
        }}
        actionsRef={ribbonActionsRef}
        quickActions={quickActions}
        mergeSource={mergeSource}
        editor={editor}
        formatState={formatState}
        hasDoc={!!doc}
        onFind={() => {
          setShowFind(true)
          setFindFocusInput((n) => n + 1)
        }}
        onReplace={() => {
          setShowFind(true)
          setFindFocusReplace((n) => n + 1)
        }}
        blocks={doc?.parsed.blocks ?? EMPTY_BLOCKS}
        styles={ribbonStyles}
        docDefaults={doc?.parsed.docDefaults}
        documentListPresets={documentLists}
        recentListPresets={recentLists}
        showAi={showAi}
        section={sections[activeSection]?.settings ?? section}
        tableGridlines={tableGridlines}
        activeSection={sections.length > 1 ? activeSection : null}
        mirrorMargins={mirrorMargins}
        pageColor={pageColor}
        watermark={watermark}
        watermarkStyle={watermarkStyle}
        watermarkPicture={watermarkPicture}
        watermarkDocImage={
          watermarkDirty
            ? null
            : (doc?.parsed.headerImages?.find((img) => img.wordArt || img.watermark) ?? null)
        }
        themeFonts={themeFonts}
        themeColors={themeColors}
        inkTool={inkTool}
        inkPresets={inkPresets}
        inkActiveId={inkActiveId}
        inkCount={inkAnnotations.length}
        sources={sources}
        zoteroNoteFields={
          footnotes.some((note) => note.zoteroField) || endnotes.some((note) => note.zoteroField)
        }
        zoom={Math.round(zoom)}
        darkPage={darkPage}
        tabRequest={ribbonTabRequest}
        header={shownHeader}
        footer={shownFooter}
        hfEditing={hfEditingInfo}
        showMarks={showMarks}
        showRuler={showRuler}
        showNav={showNav}
        showStylesPane={showStylesPane}
        onShowStylesPane={setShowStylesPane}
        commentCount={comments.length}
        showComments={showComments}
        commentsMode={commentsMode}
        onCommentsMode={setCommentsMode}
        openCommentCount={comments.filter((c) => !c.parentId && c.done !== true).length}
        resolvedCommentCount={comments.filter((c) => !c.parentId && c.done === true).length}
        commentAtCaret={commentThreadAtCaretImpl(reviewCtxRef.current) !== null}
        canComment={!editor.state.selection.empty || wordRangeAtCaret(editor) !== null}
        trackChanges={trackChanges}
        spellcheck={spellcheckActive}
        revisionDisplay={revisionDisplay}
        balloonMode={balloonMode}
        onBalloonMode={setBalloonMode}
        onTrackChangesOptions={() => setShowTcOptions(true)}
        revisionCount={revisionCount}
        revisionFilter={revisionFilter}
        revisionAuthors={reviewAuthors}
        showReviewPane={showReviewPane}
        isProtected={isProtected}
        commentsAllowed={commentsAllowed}
        trackChangesForced={trackChangesForced}
        protectActive={
          isProtected || trackChangesForced || (doc?.encrypted ?? false) || !!writeProtection?.hash
        }
        filePath={doc?.filePath ?? null}
        viewMode={viewMode}
        readMode={readMode}
        showGrid={showGrid}
        splitView={splitView}
        {...ribbonActions}
      />

      <div className="app-main">
        {doc && AgentPanel && (
          <div
            className={`ai-dock${showAi ? '' : ' collapsed'}${
              !aiSidebarEnabled && !showAi ? ' ai-dock-off' : ''
            }`}
          >
            {/* always mounted: collapse must not drop state or in-flight runs */}
            <AgentPanel
              key={aiPanelKey}
              runtime={docsRuntime}
              editor={editor}
              blocks={doc.parsed.blocks}
              docEmpty={wordCount === 0}
              numIdFallback={
                doc.isBlank ? { bullet: BLANK_BULLET_NUM_ID, ordered: BLANK_ORDERED_NUM_ID } : null
              }
              preset={aiPreset}
              open={showAi}
              hideRail={!aiSidebarEnabled}
              onExpand={() => setShowAi(true)}
              onCollapse={() => setShowAi(false)}
              filePath={doc?.filePath ?? null}
              editQueue={editQueue}
              onQueueEditInstruction={queueUpdate}
              onQueueRemove={queueRemove}
              onQueueClear={queueClear}
              onQueueFocus={queueFocus}
              onQueueConsume={queueConsume}
              commentsAccess={aiCommentsAccess}
              hfAccess={aiHfAccess}
              pageSetupAccess={aiPageSetupAccess}
              docExtras={aiDocExtras}
              notesAccess={aiNotesAccess}
              trackChanges={trackChanges}
              trackChangesLocked={isProtected || trackChangesForced}
              onTrackChangesToggle={() => setTrackChanges((v) => !v)}
              revisionCount={revisionCount}
              onRevisions={(action) => {
                if (!isProtected && !trackChangesForced) handleRevision(action, 'all')
              }}
              reviewEntries={allReviewEntries}
              activeReviewIndex={activeAllReviewIndex}
              onRevisionSelect={showRevision}
              onRevisionRange={(action, rev) => {
                if (!isProtected && !trackChangesForced) handleRevisionRange(action, rev)
              }}
            />
          </div>
        )}
        <div className="app-content">
          <div className={workspaceClass}>
            {doc && showFind && (
              <FindPanel
                editor={editor}
                onClose={() => {
                  setShowFind(false)
                  // else the next plain ⌘F remount would still see a truthy nonce
                  // and land focus on the replace / go-to field
                  setFindFocusReplace(0)
                  setFindFocusGoTo(0)
                }}
                focusFindNonce={findFocusInput}
                focusReplaceNonce={findFocusReplace}
                focusGoToNonce={findFocusGoTo}
                layout={() => pageLayoutRef.current}
                modelPages={
                  modelOwner ? () => modelSession.current?.pageOverview() ?? null : undefined
                }
                currentPage={pageInfo.current}
              />
            )}
            {doc && showNav && (
              <NavPane
                editor={editor}
                doc={editor.state.doc}
                zoom={zoom / 100}
                pageInfo={pageInfo}
                onClose={closeNav}
                cuts={cutsNow}
                modelPages={modelOwner ? (modelSession.current?.pageOverview() ?? null) : undefined}
              />
            )}
            {doc && (
              <AiAskPopover
                key={aiPanelKey}
                queueEnabled={nativeAgentEnabled}
                editor={editor}
                queueFull={editQueue.length >= EDIT_QUEUE_MAX}
                getItem={getQueueItem}
                onSendNow={askSendNow}
                onQueueAdd={queueAdd}
                onQueueUpdate={queueUpdate}
                onQueueRemove={queueRemove}
              />
            )}
            {doc && <PasteOptionsChip editor={editor} />}
            <div className="editor-area">
              <main
                className={`editor-scroll${imageDragOver ? ' image-drop-target' : ''}${doc ? '' : ' start-screen-host'}`}
                ref={scrollContainerRef}
                onScroll={(e) => {
                  scrollPosRef.current = {
                    left: e.currentTarget.scrollLeft,
                    top: e.currentTarget.scrollTop,
                  }
                }}
                onDragOver={(e) => {
                  if (!editor?.isEditable || !isImageFileDrag(e.dataTransfer)) return
                  e.preventDefault()
                  if (!imageDragOver) setImageDragOver(true)
                }}
                onDragLeave={(e) => {
                  const next = e.relatedTarget as Node | null
                  if (!next || !e.currentTarget.contains(next)) setImageDragOver(false)
                }}
                onDrop={(e) => {
                  setImageDragOver(false)
                  const files = imageFilesFromDataTransfer(e.dataTransfer)
                  if (files.length === 0) return
                  // a drop the editor's own handler did not take (read-only
                  // islands, the page margin) still must not navigate the window
                  const handledByEditor = e.isDefaultPrevented()
                  e.preventDefault()
                  if (handledByEditor || !editor) return
                  if (editor.view.dom.contains(e.target as Node)) {
                    insertImageFilesAtCoords(editor, files, { left: e.clientX, top: e.clientY })
                  }
                }}
              >
                {doc ? (
                  <DocumentCanvas
                    paperScale={viewMode === 'print' ? zoom / 100 : undefined}
                    className={docZoomClass}
                    onClick={onDocClick}
                    onContextMenu={onDocContextMenu}
                    onDoubleClick={onDocDoubleClick}
                    style={
                      multipage && mpLayout
                        ? { ...docZoomStyle, width: mpLayout.width, height: mpLayout.height }
                        : docZoomStyle
                    }
                  >
                    <div
                      className="doc-live"
                      style={
                        multipage && mpLayout
                          ? {
                              left: mpLayout.slots[mpActiveIdx].left,
                              top: mpLayout.slots[mpActiveIdx].top,
                              width: mpLayout.slots[mpActiveIdx].width,
                              height: mpLayout.slots[mpActiveIdx].height,
                            }
                          : undefined
                      }
                    >
                      {showRuler && rulerSection && !multipage && (
                        <Ruler
                          section={rulerSection}
                          editor={editor}
                          onTabStopsChange={(stops) => {
                            if (!editor) return
                            setParaAttrs(editor, { tabStops: stops ? JSON.stringify(stops) : null })
                          }}
                          onIndentsChange={(attrs) => {
                            if (editor) setParaAttrs(editor, { ...attrs })
                          }}
                          onMarginsChange={({ left, right }) => {
                            const sec = sections[activeSection]?.settings ?? section
                            ribbonActions.onSection({
                              ...sec,
                              marginLeft: rulerSwap ? right : left,
                              marginRight: rulerSwap ? left : right,
                            })
                          }}
                        />
                      )}
                      <div
                        ref={modelHost}
                        data-model-viewport={modelOwner ? '' : undefined}
                        aria-busy={modelOwner ? modelPending : undefined}
                        className={`${mixedPaper ? 'page-wrap paper-mixed' : 'page-wrap'}${hfEditing ? ' hf-editing' : ''}${modelOwner && markupExtra ? ` has-markup-area${tcOptions.balloonMargin === 'left' ? ' markup-left' : ''}` : ''}`}
                        style={
                          multipage
                            ? {
                                marginTop: -mpFrames[mpActiveIdx].top,
                                clipPath: `inset(${mpFrames[mpActiveIdx].top}px 0 calc(100% - ${mpFrames[mpActiveIdx].bottom}px) 0)`,
                              }
                            : modelOwner && markupExtra
                              ? ({ '--markup-w': `${markupExtra}px` } as CSSProperties)
                              : undefined
                        }
                      >
                        {/* Boolean(): a trailing 0 (empty non-floating image list) must not render as a literal "0" text node */}
                        {!modelOwner &&
                          Boolean(
                            multiHf ||
                            headerAreaView !== 'default' ||
                            hfAreaEditRequest?.kind === 'header' ||
                            hfHasVisibleContent(shownHeader, hfImagesOf('header')),
                          ) && (
                            <HeaderFooterArea
                              kind="header"
                              owner={editor ?? undefined}
                              value={shownHeader ?? { text: '' }}
                              images={hfImagesOf('header')}
                              readOnly={isProtected || readMode}
                              onCommit={(next) => {
                                const target = edgeHfTarget('header', headerAreaView)
                                commitHfAt(0, 'header', target.variant, next, target.owner)
                              }}
                              pageNo={firstPageNoText}
                              pageTotal={pageInfo.total}
                              sectionPages={edgeSectionPages?.first}
                              sectionLabel={hfSectionLabel('header', 0)}
                              editRequest={
                                hfAreaEditRequest?.kind === 'header'
                                  ? hfAreaEditRequest.nonce
                                  : null
                              }
                              onEditingChange={(editing, handle) => {
                                hfEditorRef.current = editing ? handle : null
                                if (!editing) setHfAreaEditRequest(null)
                                setHfEditing(
                                  editing
                                    ? {
                                        kind: 'header',
                                        section: 0,
                                        variant: headerAreaView,
                                        pageIdx: 0,
                                        owner: hfResolveAt(0, 'header', headerAreaView).owner,
                                      }
                                    : null,
                                )
                              }}
                              style={edgeHeaderStyle}
                              boxGeom={
                                canvasSection && canvasBox
                                  ? {
                                      ...hfStripGeom(canvasSection, legacyBands),
                                      stripLeft: edgeHeaderStyle
                                        ? twipsToPx(firstPageMargins!.left)
                                        : (paperW - canvasBox.contentWidth) / 2,
                                    }
                                  : undefined
                              }
                            />
                          )}
                        {!modelOwner && <EditorContent editor={editor} />}
                        {/* footnotes already shown per page in page gaps aren't repeated at the end (last page's footnotes still live here) */}
                        {!modelOwner && (
                          <PageFootnotes
                            notes={footnotes}
                            skipIds={gapNoteIds}
                            numberOf={(n, i) => noteNo('footnote', n.id, i)}
                            onEdit={(id) => editNote('footnote', id)}
                            onDelete={(id) => deleteNote('footnote', id)}
                          />
                        )}
                        {!modelOwner && (
                          <PageEndnotes
                            notes={endnotes}
                            top={endnotesAreaTop}
                            numberOf={(n, i) => noteNo('endnote', n.id, i)}
                            onEdit={(id) => editNote('endnote', id)}
                            onDelete={(id) => deleteNote('endnote', id)}
                          />
                        )}
                        {!modelOwner &&
                          Boolean(
                            multiHf ||
                            footerAreaView !== 'default' ||
                            hfAreaEditRequest?.kind === 'footer' ||
                            hfHasVisibleContent(shownFooter, hfImagesOf('footer')),
                          ) && (
                            <HeaderFooterArea
                              kind="footer"
                              owner={editor ?? undefined}
                              value={shownFooter ?? { text: '' }}
                              images={hfImagesOf('footer')}
                              readOnly={isProtected || readMode}
                              onCommit={(next) => {
                                const target = edgeHfTarget('footer', footerAreaView)
                                commitHfAt(
                                  lastSectionIdx,
                                  'footer',
                                  target.variant,
                                  next,
                                  target.owner,
                                )
                              }}
                              pageNo={lastPageNoText}
                              pageTotal={pageInfo.total}
                              sectionPages={edgeSectionPages?.last}
                              linked={hfLinkedAt(lastSectionIdx, 'footer', footerAreaView)}
                              sectionLabel={hfSectionLabel('footer', lastSectionIdx)}
                              editRequest={
                                hfAreaEditRequest?.kind === 'footer'
                                  ? hfAreaEditRequest.nonce
                                  : null
                              }
                              onEditingChange={(editing, handle) => {
                                hfEditorRef.current = editing ? handle : null
                                if (!editing) setHfAreaEditRequest(null)
                                setHfEditing(
                                  editing
                                    ? {
                                        kind: 'footer',
                                        section: lastSectionIdx,
                                        variant: footerAreaView,
                                        pageIdx: lastPageIdx,
                                        owner: hfResolveAt(lastSectionIdx, 'footer', footerAreaView)
                                          .owner,
                                      }
                                    : null,
                                )
                              }}
                              style={edgeFooterStyle}
                              boxGeom={
                                lastSection && lastBox
                                  ? {
                                      ...hfStripGeom(lastSection, legacyBands),
                                      stripLeft: edgeFooterStyle
                                        ? twipsToPx(lastPageMargins!.left)
                                        : (paperW - lastBox.contentWidth) / 2,
                                    }
                                  : undefined
                              }
                            />
                          )}
                        {!modelOwner &&
                          (inkAnnotations.length > 0 || inkTool !== 'select') &&
                          !readMode && (
                            <InkOverlay
                              tool={isProtected ? 'select' : inkTool}
                              color={inkActive.color}
                              width={inkActive.width}
                              zoom={zoom}
                              annotations={inkAnnotations}
                              onAdd={addInk}
                              onRemove={removeInks}
                            />
                          )}
                      </div>
                    </div>
                    {/* after the live editor in DOM order: first-match lookups of
                        .ProseMirror / .doc-page / .page-wrap must find the editor */}
                    {multipage && mpLayout && (
                      <MultipageGrid
                        frames={mpFrames}
                        layout={mpLayout}
                        active={mpActiveIdx}
                        snap={mpSnap}
                        scroller={scrollContainerRef.current}
                        onPick={onMpPick}
                      />
                    )}
                  </DocumentCanvas>
                ) : (
                  <div className="start-screen start-booting">{t('appStartOpening')}</div>
                )}
              </main>
              {doc && splitView && (
                <div className="split-pane">
                  <div className="split-pane-bar">
                    <span>{t('appSplitPaneLabel')}</span>
                    <button
                      className="split-pane-close"
                      data-tip={t('appRemoveSplit')}
                      aria-label={t('appRemoveSplit')}
                      onClick={() => setSplitView(false)}
                    >
                      ×
                    </button>
                  </div>
                  <div className="split-pane-scroll">
                    <DocumentCanvas
                      paperScale={viewMode === 'print' ? zoom / 100 : undefined}
                      className={docZoomClass.replace(' multipage', '')}
                      style={docZoomStyle}
                    >
                      <div className="page-wrap">
                        <div
                          className="doc-page ProseMirror split-doc"
                          dangerouslySetInnerHTML={{ __html: splitHtml }}
                        />
                      </div>
                    </DocumentCanvas>
                  </div>
                </div>
              )}
            </div>
            {readMode && (
              <button className="read-exit" onClick={() => setReadMode(false)}>
                {t('appExitReadMode')}
              </button>
            )}
            {doc && commentsUi.panel && (
              <CommentsPanel
                comments={comments}
                docNode={editor.state.doc}
                composing={commentComposing}
                onSubmitNew={submitNewComment}
                onReply={replyToComment}
                onEdit={editComment}
                onResolve={resolveComment}
                onCancelNew={cancelNewComment}
                onDelete={deleteComment}
                onClose={closeCommentsPanel}
                focus={commentFocus}
              />
            )}
            {doc && showStylesPane && (
              <StylesPane
                editor={editor}
                styles={ribbonStyles}
                docDefaults={doc.parsed.docDefaults}
                fs={formatState}
                canEdit={formatState.editable}
                pending={styleUpserts}
                onUpsert={upsertStyleDef}
                onNotice={setStatus}
                onClose={() => setShowStylesPane(false)}
              />
            )}
            {doc && compareResult && (
              <ComparePanel
                otherName={compareResult.otherName}
                entries={compareResult.entries}
                onClose={() => setCompareResult(null)}
              />
            )}
            {doc && showReviewPane && (
              <ReviewingPane
                entries={reviewEntries}
                hiddenCount={allRevisions.length - shownRevisions.length}
                authors={reviewAuthors.map((name) => ({
                  name,
                  inkIndex: authorInkIndex(reviewAuthors, name),
                }))}
                openComments={comments.filter((c) => !c.parentId && !c.done).length}
                activeIndex={activeReviewIndex}
                canEdit={!isProtected && !trackChangesForced}
                onSelect={showRevision}
                onAccept={(rev) => handleRevisionRange('accept', rev)}
                onReject={(rev) => handleRevisionRange('reject', rev)}
                onClose={() => setShowReviewPane(false)}
              />
            )}
          </div>

          <footer className="status-bar">
            <div className="status-left">
              {doc && (
                <>
                  <button
                    className="status-item status-btn status-page"
                    data-tip={t('appGoToTitle')}
                    onClick={() => {
                      setShowFind(true)
                      setFindFocusGoTo((n) => n + 1)
                    }}
                  >
                    {t('appPageOf', {
                      current: pageInfo.current,
                      total: modelOwner && modelPending ? '…' : pageInfo.total,
                    })}
                  </button>
                  <button
                    className="status-item status-btn status-wordcount"
                    data-tip={t('appWordCountTitle')}
                    onClick={openStats}
                  >
                    {selectionWordCount > 0
                      ? t('appWordCountSelection', {
                          selected: selectionWordCount,
                          total: wordCount,
                        })
                      : t('appWordCountN', { n: wordCount })}
                  </button>
                  <button
                    className={`status-item status-btn status-track${trackChanges ? ' on' : ''}`}
                    data-tip={t('ribbonTrackChangesTip')}
                    aria-pressed={trackChanges}
                    disabled={isProtected || trackChangesForced}
                    onClick={toggleTrackChangesByUser}
                  >
                    {t(trackChanges ? 'appTrackChangesOn' : 'appTrackChangesOff')}
                  </button>
                </>
              )}
              {!doc && t('appReady')}
              {outputProgress && (
                <span className="doc-output-progress" role="status">
                  {t(
                    (
                      {
                        pdf: 'appExportingPdf',
                        images: 'appExportingImages',
                        md: 'appExportingMarkdown',
                        html: 'appExportingHtml',
                        previewPdf: 'appNavPagesPending',
                      } as const
                    )[outputProgress.intent],
                  )}
                  <progress
                    aria-label={t('appNavPagesPending')}
                    max={outputProgress.progress.total}
                    value={outputProgress.progress.completed}
                  />
                  {outputProgress.progress.total !== undefined &&
                    `${outputProgress.progress.completed ?? 0} / ${outputProgress.progress.total}`}
                </span>
              )}
              {status && <span className="status-msg"> — {status}</span>}
            </div>
            <div className="status-right">
              {doc && (
                <div className="status-views" role="group">
                  <button
                    className={`status-view-btn${viewMode === 'print' && !readMode ? ' on' : ''}`}
                    data-tip={t('ribbonPrintLayout')}
                    aria-label={t('ribbonPrintLayout')}
                    onClick={() => {
                      setViewMode('print')
                      setReadMode(false)
                    }}
                  >
                    <IconPrintLayout size={14} />
                  </button>
                  <button
                    className={`status-view-btn${viewMode === 'web' ? ' on' : ''}`}
                    data-tip={t('ribbonWebLayout')}
                    aria-label={t('ribbonWebLayout')}
                    onClick={() => setViewMode('web')}
                  >
                    <IconWebLayout size={14} />
                  </button>
                  <button
                    className={`status-view-btn${viewMode === 'outline' ? ' on' : ''}`}
                    data-tip={t('ribbonOutlineView')}
                    aria-label={t('ribbonOutlineView')}
                    onClick={() => setViewMode('outline')}
                  >
                    <IconOutlineView size={14} />
                  </button>
                  <button
                    className={`status-view-btn${readMode ? ' on' : ''}`}
                    data-tip={t('ribbonReadMode')}
                    aria-label={t('ribbonReadMode')}
                    onClick={() => setReadMode((v) => !v)}
                  >
                    <IconReadMode size={14} />
                  </button>
                </div>
              )}
              <button className="zoom-btn" onClick={() => setZoom((z) => stepDocsZoom(z, -1))}>
                −
              </button>
              <input
                className="zoom-slider"
                type="range"
                min={DOCS_ZOOM_MIN}
                max={DOCS_ZOOM_MAX}
                step={10}
                value={Math.round(zoom)}
                onChange={(e) => setZoom(Number(e.target.value))}
              />
              <button className="zoom-btn" onClick={() => setZoom((z) => stepDocsZoom(z, 1))}>
                +
              </button>
              <button
                className="zoom-value"
                data-tip={t('ribbonZoomDialog')}
                disabled={!doc}
                onClick={() => setShowZoomDialog(true)}
              >
                {Math.round(zoom)}%
              </button>
            </div>
          </footer>
        </div>
      </div>

      {showShortcuts && <ShortcutsDialog onClose={() => setShowShortcuts(false)} />}
      {showLinkModal && <LinkInsertModal editor={editor} onClose={() => setShowLinkModal(false)} />}
      {fieldEdit && (
        <FieldDialog
          instr={fieldEdit.instr}
          onClose={() => setFieldEdit(null)}
          onSubmit={(instr) => setFieldInstr(editor, fieldEdit, instr, fieldValue(instr))}
        />
      )}
      {showTableModal && (
        <TableInsertModal
          editor={editor}
          onClose={() => setShowTableModal(false)}
          onInserted={() => setRibbonTabRequest({ tab: 'tableDesign', nonce: Date.now() })}
        />
      )}
      {showZoomDialog && (
        <ZoomDialog
          zoom={zoom}
          fitValue={fitZoomFor}
          onApply={(target) => (typeof target === 'number' ? setZoom(target) : zoomFit(target))}
          onClose={() => setShowZoomDialog(false)}
        />
      )}
      {showTcOptions && (
        <TrackChangesOptionsDialog
          options={tcOptions}
          onApply={setTcOptions}
          onClose={() => setShowTcOptions(false)}
        />
      )}
      {showEquationModal && editor && (
        <EquationModal editor={editor} onClose={() => setShowEquationModal(false)} />
      )}
      {eqEditTarget && editor && (
        <EquationModal
          editor={editor}
          editTarget={eqEditTarget}
          onClose={() => setEqEditTarget(null)}
        />
      )}

      {doc && ctxMenu && (
        <EditorContextMenu
          editor={editor}
          menu={ctxMenu}
          onClose={() => setCtxMenu(null)}
          onFontDialog={() => setShowFontDialog(true)}
          onParagraphDialog={() => setShowParaDialog(true)}
          onLink={() => setShowLinkModal(true)}
          onNewComment={startNewComment}
          onRedact={startRedaction}
          onUnredact={clearRedaction}
          onViewImage={setViewImage}
          onSaveImageAs={saveImageAs}
          onAiPreset={(text, operation) => {
            requestAgentAction('edit', text, operation)
          }}
          onRestartNumbering={restartNumbering}
          onContinueNumbering={continueNumbering}
          onSetNumberingValue={() => setListDialog('value')}
          onAdjustListIndents={() => setListDialog('indents')}
          onChangeListLevel={changeListLevel}
          onUpdateFields={updateFields}
          onEditField={setFieldEdit}
          onOpenLink={(href) => openLink(href, ctxMenu.link?.tocTitle)}
          onRespell={() => requestAnimationFrame(() => setRespellNonce((n) => n + 1))}
          onTableDialog={ribbonActions.onTableDialog}
          sectionContentWidthPx={tableSectionWidthPx}
          revisions={
            isProtected || trackChangesForced
              ? null
              : {
                  at: revisionsAtCtx(
                    liveRevisions,
                    ctxMenu.pos ?? editor.state.selection.from,
                    !!ctxMenu.balloon,
                  ),
                  any: liveRevisions.length > 0,
                  onRange: handleRevisionRange,
                  onAll: (action) => handleRevision(action, 'all'),
                }
          }
          comment={{
            id: ctxCommentId,
            onReply: (id) => {
              setShowComments(true)
              setCommentFocus({ id, nonce: Date.now(), reply: true })
            },
            onDelete: deleteComment,
            onResolve: (id) => resolveComment(id, true),
          }}
          trackChanges={
            isProtected || trackChangesForced
              ? null
              : { on: trackChanges, onToggle: toggleTrackChangesByUser }
          }
        />
      )}
      {viewImage && (
        <ImageViewer
          src={viewImage}
          lang={lang}
          labels={{
            zoomIn: t('ribbonZoomIn'),
            zoomOut: t('ribbonZoomOut'),
            actualSize: t('appImgActualSize'),
            fitToWindow: t('appImgFitWindow'),
            save: t('appSaveImageAs'),
            close: t('appCloseEsc'),
          }}
          onClose={() => setViewImage(null)}
          onSave={() => saveImageAs(viewImage)}
        />
      )}
      {doc && showFontDialog && (
        <FontDialog editor={editor} onClose={() => setShowFontDialog(false)} />
      )}
      {doc && showParaDialog && (
        <ParagraphDialog
          editor={editor}
          styles={ribbonStyles}
          pageWidth={section?.pageWidth}
          onClose={() => setShowParaDialog(false)}
        />
      )}
      {doc && redactTarget && (
        <RedactDialog
          seed={redactTarget.seed}
          onCancel={() => setRedactTarget(null)}
          onSubmit={(label) => {
            // re-assert the captured range: the command marks the selection,
            // and the reader may have clicked somewhere while deciding
            if (editor)
              editor
                .chain()
                .setTextSelection({ from: redactTarget.from, to: redactTarget.to })
                .setRedaction(label)
                .run()
            setRedactTarget(null)
          }}
        />
      )}
      {doc && tableDialog === 'properties' && (
        <TablePropertiesDialog
          editor={editor}
          sectionContentWidthPx={tableSectionWidthPx}
          onClose={() => setTableDialog(null)}
        />
      )}
      {doc && tableDialog === 'splitCells' && (
        <SplitCellsDialog editor={editor} onClose={() => setTableDialog(null)} />
      )}
      {doc && tableDialog === 'insertCells' && (
        <InsertCellsDialog
          editor={editor}
          sectionContentWidthPx={tableSectionWidthPx}
          onClose={() => setTableDialog(null)}
        />
      )}
      {doc && tableDialog === 'deleteCells' && (
        <DeleteCellsDialog editor={editor} onClose={() => setTableDialog(null)} />
      )}
      {doc && tableDialog === 'cellMargins' && (
        <CellMarginsDialog
          editor={editor}
          sectionContentWidthPx={tableSectionWidthPx}
          onClose={() => setTableDialog(null)}
        />
      )}
      {doc && listDialog === 'bullet' && (
        <DefineBulletDialog
          ilvl={listTarget?.ilvl ?? 0}
          onApply={(levels, picture) => {
            if (picture) {
              const id = addPictureBullet(numberingCtxRef.current, picture)
              const at = listTarget?.ilvl ?? 0
              levels = levels.map((l, i) => (i === at ? { ...l, picBulletId: id } : l))
            }
            applyDefinedList(levels, 'bullets')
          }}
          onClose={() => setListDialog(null)}
        />
      )}
      {doc && listDialog === 'number' && (
        <DefineNumberFormatDialog
          ilvl={listTarget?.ilvl ?? 0}
          onApply={(levels) => applyDefinedList(levels, 'numbers')}
          onClose={() => setListDialog(null)}
        />
      )}
      {doc && listDialog === 'multi' && (
        <DefineMultilevelDialog
          styles={[...doc.parsed.styles.values()]}
          onApply={(levels) => applyDefinedList(levels, 'multi')}
          onClose={() => setListDialog(null)}
        />
      )}
      {doc && listDialog === 'value' && listTarget && (
        <SetNumberingValueDialog
          numFmt={listTarget.level?.numFmt ?? 'decimal'}
          lvlText={listTarget.level?.lvlText ?? '%1.'}
          currentValue={currentListValue(editor, listTarget.numId, listTarget.ilvl)}
          canContinue={hasPreviousList(editor, listTarget.numId)}
          onApply={(mode, value) => {
            setNumberingValueImpl(numberingCtxRef.current, { mode, value })
            setListDialog(null)
            editor?.commands.focus()
          }}
          onClose={() => setListDialog(null)}
        />
      )}
      {doc && listDialog === 'indents' && listTarget && (
        <AdjustListIndentsDialog
          level={
            listTarget.level
              ? customLevelFromNumberingLevel(listTarget.level)
              : { numFmt: 'decimal', lvlText: '%1.', indentLeft: 720, hanging: 360 }
          }
          onApply={(patch) => {
            editListLevelImpl(numberingCtxRef.current, patch)
            setListDialog(null)
            editor?.commands.focus()
          }}
          onClose={() => setListDialog(null)}
        />
      )}

      {doc && notePrompt && (
        <PromptModal
          title={
            notePrompt.id !== undefined
              ? notePrompt.kind === 'footnote'
                ? t('appEditFootnote')
                : t('appEditEndnote')
              : notePrompt.kind === 'footnote'
                ? t('appInsertFootnote')
                : t('appInsertEndnote')
          }
          placeholder={
            notePrompt.kind === 'footnote'
              ? t('appFootnotePlaceholder')
              : t('appEndnotePlaceholder')
          }
          initial={
            notePrompt.id !== undefined
              ? ((notePrompt.kind === 'footnote' ? footnotes : endnotes).find(
                  (n) => n.id === notePrompt.id,
                )?.text ?? '')
              : ''
          }
          multiline
          onSubmit={submitNote}
          onClose={() => setNotePrompt(null)}
        />
      )}

      {doc && editor && showPagePreview && paperSettings && (
        <PaginationPreview
          key={previewSource.key}
          backgroundOutput={previewSource.backgroundOutput}
          documentView={editor.view}
          captureOutputBody={
            modelOwner || previewSource.state
              ? (signal) =>
                  captureOutputBody(signal, previewSource.state, previewSource.dirty, 'paged')
              : undefined
          }
          onReady={onPreviewReady}
          onError={previewFailed}
          {...paperSettings}
          layout={modelOwner || previewSource.state ? undefined : layoutNow}
          mirrorMargins={mirrorMargins}
          watermarkDirty={watermarkDirty}
          pendingWatermark={pendingWatermarkImage}
          pageFootnotesOf={pageFootnotesOf}
          footnotesBeneathText={doc.parsed.footnoteProps?.pos === 'beneathText'}
          comments={commentsUi.cards ? comments : []}
          anchorBlocks={doc.parsed.blocks}
          revisionBalloons={balloonsActive && balloonMode !== 'inline'}
          balloonKinds={balloonRevKinds(balloonMode)}
          clearPageGaps={() => {
            if (modelOwner || previewSource.state) return
            // column-layout decorations stay: the preview measures with the block widths
            // (line boxes must keep column wrapping); transforms are neutralized by its
            // measuring-columns state. Row-fill heights stay too: a split declared-height
            // row keeps its stretched height as real layout for the preview measure.
            if (editor) setPageGaps(editor.view, [])
            const wrap = document.querySelector('.editor-scroll .page-wrap')
            if (wrap) {
              syncCutOverlays(wrap as HTMLElement, [], 1)
              syncPageBorders(wrap as HTMLElement, null, 1)
              syncLineNumbers(wrap as HTMLElement, wrap as HTMLElement, [], [], 1)
              syncPageSheets(wrap as HTMLElement, 1, null)
              clearMarginAnnotations(wrap as HTMLElement)
              clearFloatShifts(wrap as HTMLElement)
            }
          }}
          onExportPdf={() => void runOutput('pdf')}
          onClose={() => {
            if (previewExportState === 'cancelable') cancelGroupedPrint()
            else if (previewExportState === 'idle') setShowPagePreview(false)
          }}
          closeDisabled={previewExportState === 'locked'}
          suppressEscape={showPrintDialog || previewExportState === 'locked'}
        />
      )}

      {doc && showPrintDialog && (
        <PrintDialog
          key={`print-dialog-${previewSource?.key}`}
          currentPage={pageInfo.current}
          pageCount={previewReady ? readyPreview.count : 0}
          renderPages={previewReady ? previewPageRenderer.current : undefined}
          exportState={previewExportState}
          onClose={closePrintDialog}
          setStatus={setStatus}
          canPrint={() => previewExportState === 'idle' && canOutputDocument(fileCtxRef.current)}
        />
      )}

      {stats && <WordCountDialog stats={stats} onClose={() => setStats(null)} />}

      {showAutoCorrect && <AutoCorrectDialog onClose={() => setShowAutoCorrect(false)} />}
      {showPreferences && <PreferencesDialog onClose={() => setShowPreferences(false)} />}

      {docPwdPrompt && (
        <PasswordDialog
          title={t('appDocPwdTitle')}
          body={t('appDocPwdBody', { name: docPwdPrompt.name })}
          label={t('appDocPwdLabel')}
          placeholder={t('appDocPwdPlaceholder')}
          value={docPwdPrompt.value}
          error={docPwdPrompt.errorKey ? t(docPwdPrompt.errorKey) : ''}
          busy={docPwdPrompt.busy}
          submitLabel={docPwdPrompt.busy ? t('appStartOpening') : t('appOk')}
          cancelLabel={t('appCancel')}
          onChange={(value) => setDocPwdPrompt({ ...docPwdPrompt, value, errorKey: '' })}
          onSubmit={() => void submitDocPwd()}
          onCancel={cancelDocPwd}
        />
      )}

      {showProtectDialog && (
        <ProtectDialog
          encrypted={doc?.encrypted ?? false}
          writeProtection={writeProtection}
          protection={protection}
          removePersonalInfo={removePersonalInfo}
          onCancel={() => setShowProtectDialog(false)}
          onApply={(result) => void applyProtectDialog(result)}
        />
      )}

      {modifyPwdPrompt && doc && (
        <PasswordDialog
          title={t('appModifyPwdTitle')}
          body={t('appModifyPwdBody', { name: doc.fileName })}
          label={t('appDocPwdLabel')}
          placeholder={t('appModifyPwdPlaceholder')}
          value={modifyPwdPrompt.value}
          error={modifyPwdPrompt.errorKey ? t(modifyPwdPrompt.errorKey) : ''}
          submitLabel={t('appOk')}
          cancelLabel={t('appOpenReadOnly')}
          onChange={(value) => setModifyPwdPrompt({ value, errorKey: '' })}
          onSubmit={() => void submitModifyPwd()}
          onCancel={() => setModifyPwdPrompt(null)}
        />
      )}
      {pgNumModal && (
        <div
          className="modal-backdrop"
          onMouseDown={(e) => e.target === e.currentTarget && setPgNumModal(null)}
        >
          <div className="modal">
            <h2>{t('appPageNumFormatTitle')}</h2>
            <label className="pgnum-row">
              {t('appNumberFormat')}
              <Dropdown
                value={pgNumModal.fmt}
                ariaLabel={t('appNumberFormat')}
                options={[
                  { value: 'decimal', label: '1, 2, 3, …' },
                  { value: 'numberInDash', label: '- 1 -, - 2 -, - 3 -, …' },
                  { value: 'lowerLetter', label: 'a, b, c, …' },
                  { value: 'upperLetter', label: 'A, B, C, …' },
                  { value: 'lowerRoman', label: 'i, ii, iii, …' },
                  { value: 'upperRoman', label: 'I, II, III, …' },
                  { value: 'chineseCounting', label: '一, 二, 三, …' },
                ]}
                onPick={(v) => setPgNumModal({ ...pgNumModal, fmt: v })}
              />
            </label>
            <label className="pgnum-row">
              {t('appStartAt')}
              <input
                type="number"
                min={0}
                placeholder={t('appContinueFromPrev')}
                value={pgNumModal.start}
                onChange={(e) => setPgNumModal({ ...pgNumModal, start: e.target.value })}
              />
            </label>
            <p className="pgnum-hint">
              {t('appPgNumHintBlank')}
              {sections.length > 1
                ? t('appPgNumAppliesTo', { n: Math.min(activeSection, sections.length - 1) + 1 })
                : ''}
            </p>
            <div className="modal-actions">
              <button onClick={() => setPgNumModal(null)}>{t('appCancel')}</button>
              <button className="btn-primary" onClick={applyPgNumFormat}>
                {t('appOk')}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}
