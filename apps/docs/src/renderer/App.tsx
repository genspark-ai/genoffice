import { FloatWatch } from './editor/float-watch'
import { allSelectedRanges, multiSelectRanges } from './editor/multi-select'
import { attachCommentUndoSync, resetCommentUndoStore } from './editor/comment-undo-sync'
import { scriptFontHtml } from './editor/script-fonts'
import { storyEscLeavesView } from './editor/story-view'
import { loadStoryFace, saveStoryFace, storyFaceRule } from './story-font'
import { StoryFontPicker } from './components/StoryFontPicker'
import { carryDocSeen } from './ai/tools'
import {
  DOC_CSS_COMMITTED_EVENT,
  WRAP_WIDTHS_COMMITTED_EVENT,
  setKinsokuLevel,
  setSpacingControl,
  spacingControlOf,
  type SpacingControl,
} from './editor/cjk-punct-shrink'
import { runWhenInputIdle } from './input-idle'
import { JUSTIFY_CONVERGE_META, justifyShrinkPluginKey } from './editor/justify-shrink'
import { flushDeferredMeasures } from './editor/settled-measure'
import { setPaperBox } from './editor/paper-box'
import {
  docHyphenationSig,
  hyphenatesSomeText,
  hyphenationConfigOf,
  hyphenationLangOf,
  hyphenationReady,
  hyphenationRelayout,
  hyphenationSettingsOf,
  hyphenationZoneApplies,
  loadHyphenation,
  onDocHyphenationChange,
  setHyphenation,
  type HyphenationSettings,
} from './editor/hyphenation'
import { DEFAULT_TAB_STOP_CHANGED_EVENT, tabReflowMeta } from './editor/decoration-extensions'
import { deletedAnything, touchesNode, touchedText } from './editor/touched-blocks'
import {
  createElement,
  useCallback,
  useDeferredValue,
  useEffect,
  useLayoutEffect,
  useMemo,
  useReducer,
  useRef,
  useState,
} from 'react'
import { flushSync } from 'react-dom'
import type { CSSProperties, MouseEvent as ReactMouseEvent, SetStateAction } from 'react'
import { EditorContent, useEditor } from '@tiptap/react'
import type { Editor } from '@tiptap/core'
import { handleDocsControl, type ControlRequest } from './control'
import {
  DOMParser as PmDOMParser,
  type Mark as PmMark,
  type Node as PmNode,
  Slice as PmSlice,
} from '@tiptap/pm/model'
import { NodeSelection, TextSelection, type EditorState, type Transaction } from '@tiptap/pm/state'
import { CellSelection } from '@tiptap/pm/tables'
import {
  Dropdown,
  ImageViewer,
  NumberSpin,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  createZoomWheelClassifier,
  useAutoSavePref,
  useAiSidebarEnabled,
  isCommandKey,
} from '@genoffice/ui'
import { commentAnchors, commentIdsAt, wordRangeAtCaret } from './editor/comments'
import { onSelectedParagraphs, onSelectedText } from './editor/multi-select'
import { isCommandLetter } from './command-letter'
import { ModalBackdrop } from './components/ModalBackdrop'
import { isModalOpen, menuCommandRunner } from './modal-open'
import {
  PAGE_FIELD_INSTR,
  isFieldLocked,
  setFieldInstr,
  fieldRangeAt,
  toggleAllFieldCodes,
  toggleFieldCodes,
  type FieldRange,
} from './editor/field-codes'
import { refreshTableFormulas, setFormulaSourceBlocks } from './editor/table-formula'
import { linkTarget } from './editor/link-actions'
import {
  pictureLinkUnder,
  setStripPictureLinkSource,
  type PictureLinkTarget,
} from './editor/picture-link'
import { TOP_ANCHOR, anchorPos } from './editor/link-targets'
import { FieldDialog } from './components/FieldDialog'
import { createLabelSheet } from './mail-merge/label-sheet'
import { layoutSection } from './mail-merge/layout'
import { formatFieldNumber, formatFieldText } from './editor/field-switches'
import { markdownPasteHtml } from './editor/markdown-paste'
import { pasteTextSlice, singleCellPasteText } from './editor/paste-text'
import { pastedRunPictureAttrs } from './editor/run-picture-clipboard'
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
  armPlainPaste,
  beginForeignPaste,
  caretParaFormat,
  caretStyleMark,
  consumeForeignPaste,
  defaultPasteMode,
  lastForeignPasteMode,
  mergeFormattingFragment,
  stashPastePayload,
  takePlainPaste,
  takeTextReroute,
} from './editor/paste-options'
import { PasteOptionsChip } from './components/PasteOptionsChip'
import { ChartDataPopover } from './components/ChartDataPopover'
import {
  BLANK_BULLET_NUM_ID,
  BLANK_ORDERED_NUM_ID,
  DEFAULT_SECTION,
  applyPageNumType,
  customLevelFromNumberingLevel,
  applySectionSettings,
  defaultSectPrXml,
  applySectionStartType,
  applyTitlePg,
  readSections,
  verifyProtectionPassword,
  type Block,
  type CommentInfo,
  type CustomNumberingLevel,
  type NumberingDef,
  type PageNumberChapter,
  type DocProtection,
  type PropertyChanges,
  type WriteProtection,
  mergeFieldName,
  nextNoteId,
  placeholderText,
  type HeaderFooter,
  type HfPictureEdit,
  type HfImage,
  type NoteInfo,
  type NoteProps,
  type NoteSeparator,
  type TextboxDisplay,
  type ParsedDocFull,
  type SectionInfo,
  type SectionSettings,
  type CitationStyleId,
  type SourceInfo,
  pendingHeadingLevel,
  pictureWatermarkPreviewImage,
  textWatermarkPreviewImage,
  previewFontSettings,
  type ThemeEdit,
  type ThemeFormat,
  readDocxStylesXml,
  readDocxThemeXml,
  readDocxThemeFormat,
  customStyleSetUpserts,
  listStylesXml,
  styleRestoreUpserts,
  styleSetUpserts,
  builtInQuickStyleUpsert,
  builtInTableStyle,
  styleSetXmlOf,
  themeOfXml,
  themedDocxBytes,
  type StyleInfo,
  type StyleUpsert,
  type DefaultFonts,
  type ThemeColors,
  type ThemeFonts,
  type PictureWatermarkSpec,
  type Watermark,
  type WatermarkSpec,
  type CommentImage,
  type MathPr,
  DEFAULT_MATH_PR,
  type KinsokuCustom,
  type DrawingGrid,
} from '@genoffice/docx-engine'
import type {
  AiDocContent,
  AiSettings,
  MergeDataSource,
  MergeOutputMode,
  OpenDocxResult,
} from '../shared/ipc'
import { AI_PROVIDERS } from '../shared/ipc'
import type { AttachmentMeta } from '../shared/ipc'
import {
  buildMailMergeFiles,
  type MailMergeRequest,
  type MailMergeResponse,
} from './mail-merge/output'
import { ZoteroDocumentController } from './zotero/controller'
import { citeFromZotero, hasZoteroFields } from './zotero/quick-cite'
import {
  loadZoteroAutoRefresh,
  saveZoteroAutoRefresh,
  shouldAutoRefresh,
} from './zotero/auto-refresh'
import { AiPanel, aiRevisionAuthor } from './ai/AiPanel'
import type { AiCommentsAccess, AiDocExtras, AiHeaderFooterAccess } from './ai/tools'
import type { AiHfSlot, AiHfState } from './ai/protocol'
import type { AiStyleInfo } from './ai/style-ops'
import {
  applyResolvedPageSetup,
  describeSection,
  mergePendingPgNum,
  type AiPageSetupAccess,
} from './ai/page-setup'
import {
  breakStandsBetweenFileBlocks,
  dropRemovedPendingSections,
  patchPendingSectPr,
  pendingSectionAt,
  rewritePendingSectPrs,
  sectionIndexAtBlock,
} from './ai/pending-sections'
import {
  noteBlockSections,
  protectedNoteMarkBlock,
  renumber,
  type AiNotesAccess,
} from './ai/note-ops'
import { applyHfText, hfBlankPara, hfEditText, hfShownOnlyText } from './editor/hf-text'
import {
  insertHfField,
  liveHfFieldOf,
  insertHfInstrField,
  insertHfPicture,
  hfStoryDoc,
  mountHfEditor,
  type HfEditorHandle,
} from './editor/hf-editor'
import { misspellingAfterCaret, type ProofStory } from './editor/proof-stories'
import type { HfAction, HfEditingInfo } from './components/ribbon-hf-tab'
import {
  hfCommitTarget,
  hfLinked,
  hfTextCommit,
  ownHf,
  resolveHf,
  withHfLink,
  hfFieldLinkRows,
  hfPictureLinkRows,
  withHfPictureEdit,
  withHfPictureHyperlink,
  withHfFieldLink,
  withHfPictureLink,
  type HfSectionState,
  hfContents,
} from './hf-sections'
import {
  hfPictureAt,
  hfPictureFollowedAt,
  hfPictureTargetOf,
  installHfFloatEdit,
  tagHfFloatEl,
  type HfFloatPick,
} from './editor/hf-float-edit'
import { HF_MARGIN_SKIP, hfBandAt, pageMarginBands } from './editor/hf-margin-hit'
import { loadBuiltInQuickStyleInfos } from './editor/built-in-quick-style-infos'
import { loadBuiltInTableStyleInfos } from './editor/built-in-table-style-infos'
import { hfFooterLine, hfLayoutResolved, hfPhantomSpec, hfWithPhantom } from './hf-phantom'
import {
  firstPageNoOf,
  hfPageBodyObstacles,
  hfVariantHeightsPx,
  sectionHfHeights,
} from './hf-heights'
import { NoteMeasures } from './editor/note-measures'
import {
  makeGapNotesEl,
  measureNoteDom,
  noteContentOf,
  noteRowMetrics,
  type NoteView,
} from './editor/note-dom'
import { noteAreaPx, noteColumnLayout, noteColumnWidth, noteCutOf, noteLines } from './note-columns'
import type { NoteColumnsStats } from './pagination-note-columns'
import { AiAskPopover } from './components/AiAskPopover'
import { EDIT_QUEUE_MAX, selectionForAnchor, type DocsEditQueueItem } from './ai/edit-queue'
import { addQueueAnchor, clearQueueAnchors, removeQueueAnchors } from './editor/ai-queue-anchors'
import {
  asianCharCount,
  countWords,
  documentTextForWordCount,
  listLabelText,
  nonAsianWordCount,
  selectedWordCount,
  textStats,
} from './word-count'
import { CommentsPanel } from './components/CommentsPanel'
import { EquationModal, type MathEditTarget } from './components/EquationModal'
import { HeaderFooterArea } from './components/HeaderFooterArea'
import { PageFootnotes, PageEndnotes, type LastPageNotes } from './components/PageNoteAreas'
import {
  endnoteHomesOf,
  groupSectionEndnotes,
  setSectionEndnotes,
  type EndnoteHomes,
  type SectionEndnoteGroup,
} from './editor/section-endnotes'
import {
  footnotesRestartPerPage,
  noteMarkText,
  sectionNotePropsOf,
  setFootnotePages,
  setNoteProps,
  type NoteKind,
} from './note-format'
import { NotePageSettle } from './note-page-settle'
import { PaginationPreview } from './components/PaginationPreview'
import { imageParaPaginationMeta, paraPaginationMeta, tableWidowOff } from './editor/para-flags'
import {
  comparePlanToBlocks,
  planByElement,
  planDiffHistogram,
  planPropsOf,
  type PlanOf,
  type PlanDiff,
} from './pagination-plan'
import { PrintDialog } from './components/PrintDialog'
import {
  hfVariantOf,
  hfVariantReservedPx,
  bumpLineSampleFontEpoch,
  carryStreamedSamples,
  endnotesAnchorY,
  createLineRectsCache,
  anchorElement,
  lineStartAnchor,
  liveSections,
  nextLineAnchor,
  measureBlocks,
  type MeasureTrace,
  alignJoinedParagraphs,
  docGridPitchPt,
  type LineAnchor,
  hfPartWidthPx,
  headingPagesOf,
  pageCutSignature,
  pageLeadsOf,
  applyGapLedger,
  cutsAsDrawn,
  pageAtCanvasY,
  pagePaperEdges,
  pageReaderShadow,
  type FlowCarry,
  LEAD_ROW_TOL_PX,
  outerTableRows,
  type PageCut,
  pageNumbers,
  type SliceOutputs,
  tableRowFlags,
  type BlockBox,
  type BlockMeta,
  type PageNoteItem,
  pageAt,
  noteCarryAt,
  pageOfY,
  endnoteFlowTop,
  singleCutCell,
  splitRowAnchors,
  splitRowEdges,
  rowCellCutsAt,
  columnLayoutSpecs,
  widthPassGate,
  wrapKeys,
  changedWrapBlocks,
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
  mirrorIndentSpecs,
  mirrorMarginSpecs,
  paperWidthPx,
  pageLeftPx,
  sectionGridPitchPt,
  sectionGridPitchSpecs,
  docCharSpacePt,
  docCharCellPt,
  sectionCharCellSpecs,
  sectionRightIndentPt,
  sectionRightIndentSpecs,
  docRightIndentPt,
  sectionCharSpaceSpecs,
  singleByteCharSpacePt,
  type ColumnBlockPlacement,
  canvasColumnMode,
  readModeColumnFlow,
  sectionColumns,
  sectionGeoms,
  sectionPageBox,
  canvasContentTopPx,
  effectiveTopPx,
  bodyBottomPx,
  effectiveBottomPx,
  singleVariantGeomOf,
  formatPageNumber,
  sectionPageCounts,
  visiblePageCount,
  type SectionGeom,
  type SectionHfHeights,
  isResumePage,
  type PageSlice,
  type PassResume,
  blockGapRects,
} from './pagination'
import { prepareFlow, sliceFlow, type PassContext } from './pagination-pass'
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
  gapWidgetTops,
  stampGapFlowTops,
  droppedLeadSpacePx,
  canvasZoomOf,
  rowFillsSig,
  setRowFills,
  syncAnchorBands,
  syncCutOverlays,
  syncNestedTableGaps,
  nestedRowAtCut,
  nestedRowSplit,
  type NestedTableGap,
  NESTED_ROW_TOL_PX,
  tableGridCols,
  syncFloatShifts,
  syncPageBorders,
  syncPageSheets,
  clampCellBoxTops,
  clampCellImageTops,
  pinCellBoxesToPage,
  pinMarginStripPictures,
  pinPageRelXPictures,
  pinParagraphRelVPictures,
  pageBorderStyleOf,
  type PageGapSpec,
  type GapMetrics,
  LayoutBatch,
  pageFramesFromGaps,
  gapLedgerOf,
  PAGE_TURN_SEL,
  isPageTurn,
  type PageFrame,
} from './editor/pagination-gaps'
import {
  pageBoxObstacles,
  pageBoxObstaclesSig,
  syncWrapObstacles,
  type PageBoxObstacles,
} from './editor/wrap-obstacles'
import { newObstacleShadow, obstaclePlanDiffs } from './editor/obstacle-plan'
import { MultipageGrid, snapshotCanvas, type CanvasSnapshot } from './components/MultipageGrid'
import { layoutMultipage, multipageColumns, multipageZoomForColumns } from './multipage'
import {
  clearColumnFlowFixes,
  recordColumnFlowHeights,
  setColumnLayout,
  settleColumnFlowHeights,
  syncColumnTableFlow,
  turnGap,
} from './editor/column-layout'
import { pageMargins } from './page-margins'
import { measurePageBoxes, publishPageBoxes } from './editor/page-boxes'
import { syncLineNumbers } from './editor/line-numbers'
import { syncColumnRules } from './editor/column-rules'
import { formattingMarksPluginKey, sectionBreakMap } from './editor/formatting-marks'
import { draftAutoBreaks, syncDraftBreaks } from './editor/draft-view'
import { pageFrames } from './components/NavPageThumbs'
import {
  COMMENT_AREA_W,
  clearMarginAnnotations,
  startMarginCommentEdit,
  syncMarginAnnotations,
  type MarginHandlers,
} from './editor/margin-annotations'
import {
  bumpHfProbeFontEpoch,
  hfHasPageField,
  hfHasVisibleContent,
  hfPageNumberOnly,
  hfWithoutPageMarks,
  hfStripGeom,
  hfStripImages,
  hfPictureLines,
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
  noteSeparatorPx,
  noteSeparatorRow,
  setNoteSeparatorRows,
  takeSettledMetricFaces,
  textHasCjk,
} from './line-metrics'
import { saveUntilPersisted } from './save-until-persisted'
import { SPELLCHECK_KEY, spellcheckEnabled } from './spellcheck-pref'
import { grammarHidden, setGrammarHiddenPref } from './grammar-pref'
import {
  grammarState,
  resetIgnoredGrammar,
  setGrammarFindings,
  setGrammarHiddenEverywhere,
} from './editor/grammar-marks'
import {
  forgetStoryGrammar,
  keptGrammarIgnored,
  keptStoryGrammar,
  resetIgnoredGrammarInStories,
  setKeptStoryGrammar,
} from './editor/grammar-stories'
import { applySpellingSuggestion } from './editor/spell-replace'
import { refreshSpellMarks, setBoxSpellMarks, setSpellMarksActive } from './editor/spell-marks'
import { closedStorySpelling, type ClosedStoryCopy } from './editor/closed-story-spelling'
import { storyCopiesRebuilt } from './editor/story-copy-marks'
import {
  clearIgnoredOnce,
  forgetIgnoredWords,
  forgetKeptIgnoredOnce,
  keptIgnoredOnce,
  setWordAside,
  spellingDismissed,
  wordSetAside,
} from './editor/spell-menu'
import { cachedByDoc } from './doc-cache'
import { shallowEqual, useShallowStable, useStableCallbacks } from './use-stable'
import { FindPanel } from './components/FindPanel'
import { ZoomDialog } from './components/ZoomDialog'
import { TrackChangesOptionsDialog } from './components/TrackChangesOptionsDialog'
import { displayForPrint, HighlightChangesDialog } from './components/HighlightChangesDialog'
import { DocumentDialog, gutterMoved } from './components/DocumentDialog'
import {
  pageSetupChange,
  patchSections,
  recordPageSetupChange,
  replayedPageSetup,
  watermarkStateOf,
  type PageSetupPatch,
  type PageSetupState,
  type WatermarkSide,
  type WatermarkState,
} from './editor/page-setup-history'
import { ChangeCaseDialog } from './components/ChangeCaseDialog'
import { DateTimeDialog } from './components/DateTimeDialog'
import { ColumnsDialog } from './components/ColumnsDialog'
import { SymbolDialog } from './components/SymbolDialog'
import {
  FootnoteDialog,
  type NoteColumnCount,
  type NoteSettings,
} from './components/FootnoteDialog'
import { fontSymbolPayload } from './editor/font-symbol'
import { IconsDialog } from './components/IconsDialog'
import { prepareLibraryIcons } from './editor/insert-icons'
import { PageNumbersDialog } from './components/PageNumbersDialog'
import { TabsDialog } from './components/TabsDialog'
import { BulletsNumberingDialog } from './components/BulletsNumberingDialog'
import { NO_LIST_STYLE_ID, listStyleEdits, listStyleEntries } from './list-styles'
import {
  drawListStyleSide,
  modifyListStyleAsStep,
  replayedListStyles,
  withListStylePending,
  type ListStyleChange,
} from './editor/list-style-history'
import { TranslationLanguageDialog } from './components/TranslationLanguageDialog'
import { IndexTablesDialog } from './components/IndexTablesDialog'
import {
  captionLabels,
  INDEX_TABLES_COMMAND,
  indexBlockRanges,
  indexSectionEdges,
  indexTablesAtSelection,
  markCitation,
  tableSpecPayload,
  updateFieldTablesAtSelection,
} from './commands/reference-commands'
import { CITATION_CATEGORY_LABELS, MarkCitationDialog } from './components/MarkCitationDialog'
import { citationRunsOf } from './editor/citations'
import { MarkIndexEntryDialog } from './components/MarkIndexEntryDialog'
import { MarkTocEntryDialog } from './components/MarkTocEntryDialog'
import { collectBookmarks } from './editor/cross-reference'
import {
  indexEntrySwitches,
  indexEntryTerm,
  insertFieldMarks,
  markIndexEntries,
  markTocEntry,
  occurrenceEnds,
} from './editor/index-entry'
import { HyphenationDialog, ManualHyphenationDialog } from './components/HyphenationDialog'
import { refreshLimitDefaults } from './editor/equation'
import { mathDefaultsCss, setMathLimits } from './editor/math-defaults'
import { MATH_WRAP_CHANGED_EVENT, setMathWrapRules } from './editor/math-wrap'
import { RevealFormattingDialog, revealedStyleName } from './components/RevealFormattingDialog'
import { AutoTextDialog } from './components/AutoTextDialog'
import { LanguageDialog } from './components/LanguageDialog'
import { mergePreviewPrompts, setMergePreview } from './editor/merge-preview'
import { DEFAULT_CITATION_STYLE, nextFieldId } from './editor/source-citations'
import { closeFieldCodes, isFieldCodeOpen } from './editor/field-chars'
import { neighbourWindow } from './window-order'
import { StyleArea } from './components/StyleArea'
import { useStyleAreaTwips } from './use-measurement'
import type { MergePrompt } from './mail-merge/template'
import { SelectionPane } from './components/SelectionPane'
import { FormatPane } from './components/FormatPane'
import { turnTextPaneTo } from './components/TextFormatPane'
import { doubleClickedPicture, watchDoubleClickOnAskButton } from './editor/picture-double-click'
import { usePanelRoom, useSidePanel, type SidePanel } from './components/panel-room'
import { ZoteroLibraryPane } from './components/ZoteroLibraryPane'
import { ZoteroQuickCite } from './components/ZoteroQuickCite'
import { CitationsPane } from './components/CitationsPane'
import { insertNewChart, openChartData, openDataOfChart } from './editor/chart-data'
import {
  languageSlot,
  noProofOf,
  parseLangAttr,
  proofingLanguageOf,
  setProofingLanguage,
} from './editor/proofing-language'
import {
  autoTextEntries,
  deleteAutoText,
  documentAutoText,
  insertAutoText,
  insertDocumentAutoText,
  saveAutoText,
  selectionClip,
  selectionSnippet,
  type AutoTextEntry,
} from './editor/auto-text'
import { PhoneticGuideDialog } from './components/PhoneticGuideDialog'
import { EncloseCharactersDialog } from './components/EncloseCharactersDialog'
import { CombineCharactersDialog } from './components/CombineCharactersDialog'
import {
  applyEqLayout,
  eqLayoutFontOf,
  eqLayoutTargetOf,
  type EqLayoutKind,
  type EqLayoutTarget,
} from './editor/eq-layout'
import { FitTextDialog } from './components/FitTextDialog'
import { selectedTextWidth } from './editor/selected-text-width'
import { ShapeSizeDialog } from './components/ShapeSizeDialog'
import { TextEffectsDialog } from './components/TextEffectsDialog'
import { pickAndInsertFile, type InsertFileNotes } from './editor/insert-file'
import {
  insertLinkedFileBody,
  linkStatusKey,
  noteFieldLinks,
  partFieldLink,
  updateLinksAtSelection,
} from './editor/link-fields'
import {
  hfEditSwaps,
  recordHfEdit,
  replayedHfEdits,
  replayHfEditSwaps,
  type HfEditSwap,
  type HfFieldChange,
} from './editor/hf-link-history'
import { offerCopiesAsLinkSource } from './editor/paste-link'
import { LinksDialog, type HfLinkHost, type PartLinkHost } from './components/LinksDialog'
import { pickAndAutoMark } from './editor/index-automark'
import {
  applyShapeSize,
  fitRelativeShapes,
  pageGeometryKey,
  selectedShapeSize,
} from './editor/shape-size'
import { applyTextFx, textFillOf, textFillShownOf, textFxOf } from './editor/text-fx'
import { eaLayoutOf, fitTextOf, setEaLayout, setFitText, textStretch } from './editor/asian-layout'
import { syncReflections } from './editor/text-reflection'
import { syncVerticalCellBoxes } from './editor/vertical-cell-boxes'
import { HorizontalInVerticalDialog, TwoLinesInOneDialog } from './components/AsianLayoutDialogs'
import { applyRuby, rubyTargetOf, type RubyTarget } from './editor/phonetic-guide'
import { PropertiesDialog } from './components/PropertiesDialog'
import {
  BordersShadingDialog,
  FontSubstitutionDialog,
  sectionWithPageBorder,
} from './components/BordersShadingDialog'
import { RULE_FIELD_INSTR, ruleNeedsList, type MergeRule } from './mail-merge/rules'
import { checkMissingFonts, collectDocTextFonts, docFontsCoveredBy } from './font-check'
import { fontSubstituteOf, setFontSubstitute } from './font-substitutes'
import { convertFontsInEditor } from './editor/convert-fonts'
import {
  fontsBeingRestored,
  replayedFontConversions,
  withFontsConverted,
  withFontsReverted,
  type FontConversions,
} from './editor/font-conversion-history'
import {
  AltTextDialog,
  EquationOptionsDialog,
  LineNumbersDialog,
  NumberDialog,
  ParagraphSpacingDialog,
  SaveStyleSetDialog,
  ReduceFileSizeDialog,
  InsertFileRangeDialog,
  InsertPictureOptionsDialog,
  TemplateGalleryDialog,
  RenameDialog,
  SizePositionDialog,
  SortDialog,
  TextDirectionDialog,
  moveErrorKey,
} from './components/MenuDialogs'
import {
  applyPictureGeometry,
  selectedPictureAlt,
  selectedPictureGeometry,
  setSelectedPictureAlt,
} from './editor/picture-props'
import {
  saveDesignDefault,
  saveDrawingGridDefault,
  saveFontDefault,
  saveParagraphDefault,
  savePageDefault,
} from './design-default'
import type { StyleSetSource } from './style-set-previews'
import { charCellSpacingCss, gridBaseSizePt } from './char-grid'
import {
  gridlinesCss,
  setActiveDrawingGrid,
  setSnapsToGrid,
  showPageGrids,
  setSnapsToObjects,
  snapsToGrid,
  snapsToObjects,
} from './editor/drawing-grid'
import { sortScope, sortSelection, type SortRefusal } from './editor/sort-paragraphs'
import {
  FilterRecipientsDialog,
  FindRecipientDialog,
  RecipientsDialog,
  RuleDialog,
} from './components/RecipientDialogs'
import {
  EMPTY_RECIPIENT_QUERY,
  activeRecords,
  findRecipient,
  type RecipientQuery,
} from './mail-merge/recipients'
import { ribbonLangKey } from './components/translate-langs'
import { setTranslationLanguage, translationLanguage } from './translate-lang'
import { redactTextBetween, type RedactableNode } from './ai/redact-view'
import { parseTabStops, tabStopsAttr } from './components/tab-stops'
import { MailMergePanel } from './components/MailMergePanel'
import { MERGE_RANGE_ALL, type MergeRange } from './mail-merge/range'
import { DropCapDialog, dropCapValueOf } from './components/DropCapDialog'
import { dropCapFontOf } from './editor/drop-cap'
import {
  datePictureOf,
  formatDatePicture,
  toFullWidth,
  wantsFullWidth,
} from './editor/date-picture'
import { PasteSpecialDialog } from './components/PasteSpecialDialog'
import {
  loadTrackChangesOptions,
  movesByAuthor,
  saveTrackChangesOptions,
  trackChangesOptionsCss,
  trackChangesOptionsState,
  type TrackChangesOptions,
} from './editor/track-changes-options'
import type { PageLayout } from './editor/goto'
import { Ribbon } from './components/Ribbon'
import { BookmarkModal, CaptionModal, CrossRefModal } from './components/ReferenceDialogs'
import { fieldLinkBookmark, refreshNoteRefFields } from './editor/note-ref-fields'
import { refreshNumberRefs } from './editor/number-refs'
import { lockedTableLines, xmlOfNode } from './editor/toc-update'
import { TopLevelPositions } from './editor/top-level-pos'
import { setAutoCaptionBlocks } from './editor/auto-caption'
import { watermarkPresetsOf } from './components/ribbon-design-tab'
import {
  WatermarkDialog,
  watermarkOfDocImage,
  watermarkPageBoxOf,
} from './components/WatermarkDialog'
import { CropDialog, CutoutDialog } from './components/PictureDialogs'
import { setGroupFileBlocks } from './editor/object-group'
import { pastedMathBookmarks, setMathClipboardDocument } from './editor/math-clipboard'
import {
  replaceSelectedPictureBytes,
  selectSubEditorPicture,
  type PictureEditSource,
} from './editor/picture-bytes'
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
  customizeLibraryCard,
  listLibrary,
  recentListPresets,
  rememberListPreset,
} from './list-presets'
import { bordersShadingTarget, computeFormatState } from './components/ribbon-format-state'
import { IconRedo, IconSave, IconUndo } from './components/icons'
import { FL_STACK, FluentIcon } from './components/fluent-icon'
import { ToastHost } from './components/toast'
import {
  imageSizeOf,
  AI_REWRITE_ACK_KEY,
  LinkInsertModal,
  TableInsertModal,
  applyParagraphStyle,
  clearParagraphFormatting,
  applyGalleryStyle,
  clearAllFormatting,
  insertBlankPageAt,
  insertImageFromDataUrl,
  insertImageViaDialog,
  insertPageBreakAt,
  setParaAttrs,
  activeParaAttrs,
  insertTableAt,
  type RevisionDisplayMode,
  type ViewMode,
} from './components/ribbon-tabs'
import { CompareDocumentsDialog } from './components/CompareDocumentsDialog'
import {
  EditorContextMenu,
  FontDialog,
  ParagraphDialog,
  type ContextMenuState,
} from './components/ContextMenu'
import { RedactDialog } from './editor/RedactDialog'
import { redactLabelsInFile, redactionLabelIn } from './editor/redaction'
import {
  CellMarginsDialog,
  DeleteCellsDialog,
  InsertCellsDialog,
  SplitCellsDialog,
  type TableDialogKind,
} from './components/TableDialogs'
import {
  ConvertTableToTextDialog,
  ConvertTextToTableDialog,
  FormulaDialog,
} from './components/TableConvertDialogs'
import { TablePropertiesDialog } from './components/TablePropertiesDialog'
import { showToast } from './components/toast-bus'
import {
  editableOrToast,
  ensureCaretInTable,
  keepCaretAtPress,
  keepCellSelection,
} from './editor/table-ops'
import { PromptModal } from './components/PromptModal'
import { ShortcutsDialog } from './components/ShortcutsDialog'
import { CustomizeKeyboardDialog } from './components/CustomizeKeyboardDialog'
import { currentKeyOverrides, setDocumentKeysEditedListener, setKeyLayerRunner } from './key-layer'
import { chordFromEvent, windowKeyCommand } from './keybindings'
import { SpellingDialog } from './components/SpellingDialog'
import { WordCountDialog, type DocStats } from './components/WordCountDialog'
import { AutoCorrectDialog } from './components/AutoCorrectDialog'
import { PreferencesDialog } from './components/PreferencesDialog'
import { applyCase, nextCaseMode, selectionText } from './editor/case-transform'
import { stepHangingIndent, stepParagraphIndent } from './editor/indent'
import { focusedEditor } from './editor/caret-keys'
import { PasswordDialog } from './components/PasswordDialog'
import { ProtectDialog, type ProtectDialogResult } from './components/ProtectDialog'
import { t, useI18n, type StringKey } from './i18n/locale'
import { stripResizeChrome } from './editor/table-resize-cursor'
import {
  getActiveSubEditor,
  setActiveSubEditor,
  subscribeSubEditorState,
  textboxEditorsIn,
  textModeBoxAt,
} from './editor/active-editor'
import { installSelectionBar } from './editor/selection-bar'
import { collectHeadings } from './editor/headings'
import { headingCollapseKey } from './editor/heading-collapse'
import {
  applyTocPageDisplays,
  backfillTocPageDom,
  TOC_PAGE_REFRESH_META,
} from './editor/toc-refresh'
import {
  noteOfBookmark,
  numberingContextOf,
  refreshPageFields,
  renumberSeqFields,
  replaceFieldRuns,
  unreliableSeqLabelsOf,
  type PageFacts,
  type PageSource,
} from './editor/field-results'
import { alignSelectionOrTable } from './editor/direction'
import {
  firstListNumId,
  markupShown,
  runMenuCommand,
  canRepeatCommand,
  type CommandHost,
  type DesignHost,
  type ThemePick,
  type PictureDialogKind,
} from './commands/menu-commands'
import {
  FALLBACK_STYLES,
  defaultParagraphStyleId,
  headingStyleId,
  undefinedBuiltIns,
  type StyleMap,
} from './style-gallery'
import { NONE, type ActionCommandId, type CommandId } from '../shared/commands'
import { menuCommandState } from './commands/menu-state'
import { textDirectionContext } from './commands/text-direction'
import { useEditTarget } from './commands/edit-target'
import { onEditableChange, setEditorEditable } from './editor/editable'

import {
  editorExtensions,
  findFloatImageAt,
  runPictureAtEvent,
  resolvedCommentsPluginKey,
  revisionDisplayState,
} from './editor/extensions'
import { setPermRegionsEnabled } from './editor/perm-regions'
import { resolveDarkPage, writeDarkPagePref } from './dark-page-pref'
import { useDocThemeIsDark, useUiThemeIsDark } from './ui-theme'
import { type InkAnnotation, type InkTool } from './editor/ink'
import { loadInkPresets, saveInkPresets, type InkPreset } from './editor/ink-presets'
import { InkOverlay } from './components/InkOverlay'
import {
  TRACK_IGNORE,
  collectRevisions,
  selectRevision,
  revealSelectedRevision,
  type RevisionRange,
  type TrackChangesStorage,
} from './editor/revisions'
import { listsRead } from './editor/listed-positions'
import { retintThemeRuns } from './editor/theme-retint'
import { rethemeBody, type BodyReading } from './editor/theme-retheme'
import {
  partsReading,
  rethemedNotes,
  rethemedValue,
  type PartsReading,
} from './editor/theme-retheme-parts'
import { repainted } from './commands/repeat'
import {
  stepLabel,
  namedApply,
  trackUndoNames,
  undoNameKey,
  undoRedoNames,
  withStepName,
  type UndoName,
} from './commands/undo-names'
import {
  designChange,
  pendingDesign,
  recordDesignStep,
  waitingDesignSlot,
  replayedDesign,
  replaysDesign,
  withDesignSide,
  withDesignStep,
  withStyleUpsert,
  type DesignChange,
  type DesignSlot,
  type WaitingDesign,
  type DesignState,
} from './editor/design-history'
import {
  customStyleSets,
  deleteCustomStyleSet,
  saveCustomStyleSet,
  type CustomStyleSet,
} from './custom-style-sets'
import { loadSavedThemes, themePickOf, type SavedTheme } from './saved-themes'
import { parseDocxOffThread } from './parse-off-thread'
import {
  DEFAULT_REVISION_FILTER,
  authorInkIndex,
  buildReviewEntries,
  filterRevisions,
  revisionAuthorCss,
  revisionAuthors,
  revisionsInSelection,
  storyAuthorshipCss,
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
  noteHasRevisions,
  revisionHiddenIn,
  type BalloonMode,
} from './editor/revision-view'
import { setInlineComments } from './editor/balloon-markers'
import { NavPane, type NavTab } from './components/NavPane'
import { loadLeftPane, saveLeftPane, type LeftPane } from './components/pane-width'
import {
  commentsView,
  iconClickTarget,
  loadCommentsMode,
  saveCommentsMode,
  type CommentsMode,
} from './components/comments-mode'
import { StylesPane, type StylesPaneHandle } from './components/StylesPane'
import { StyleOrganizerDialog } from './components/StyleOrganizerDialog'
import { unstyleDocument } from './editor/style-delete'
import { useStoredFlag } from './stored-flag'
import { Ruler, rulerDims } from './components/Ruler'
import { RulerBar, RULER_BAR_UNIT } from './components/RulerBar'
import { VerticalRuler, VRULER_BAR_WIDTH } from './components/VerticalRuler'
import {
  docBodyFont,
  docHasCjk,
  docLineFactor,
  docStyleCss,
  docThemeCss,
  GRID_RIGHT_INDENT_RULE,
} from './doc-style-css'
import { fontAliasAnswers, onFontAliasesChanged } from './system-fonts'
import { onTableStyleFirstDrawn, tableStylesInUse } from './table-style-use'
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
  buildDocBytes as buildDocBytesImpl,
  currentDocGeneration,
  exportPdf as exportPdfImpl,
  exportHtml as exportHtmlImpl,
  exportMarkdown as exportMarkdownImpl,
  exportImages as exportImagesImpl,
  loadFile as loadFileImpl,
  saveAsTemplate as saveAsTemplateImpl,
  unparkPrintLayout,
  newFile as newFileImpl,
  printDoc as printDocImpl,
  save as saveImpl,
  suggestedSaveAsName,
  writeRecoveryCopy as writeRecoveryCopyImpl,
  type FileActionContext,
  type PendingPdfExport,
} from './file-actions'
import { reduceFileSize } from './reduce-file-size'
import { blocksToPmDoc, pmDocOptions } from './editor/convert'
import { selectedPictureSources } from './reduce-pictures'
import { BlockIndex, flowBottomOf } from './pagination-index'
import {
  isPhasedContentPending,
  phasedContentRemaining,
  waitForFullContent,
} from './phased-content'
import { sameSectionInfos } from './pagination-sections'
import {
  blocksKeepSlicing,
  changedTopLevelIndices,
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
/** early streaming passes only measure and slice; the DOM apply stages (gaps,
 *  isolates, annotations) wait until the tail is this close to done so they
 *  run once with the final widths instead of once per chunk */
const STREAMING_APPLY_REMAINING = 2048
/** after an edit, the pass waits this many times its own last duration (300 ms floor) */
const EDIT_PASS_DUTY = 3
const EDIT_PASS_DEBOUNCE_MAX_MS = 2000
/** Coalescing window for applying the canvas zoom: every CSS `zoom` change
 *  re-lays out the whole multi-hundred-page canvas in one go, so a slider
 *  drag or a wheel burst must not pay one full layout per event. The target
 *  state (and the % label) stays immediate; the canvas follows within this
 *  window and the final value always lands. */
const ZOOM_CANVAS_APPLY_MS = 120
/** Crash-recovery serialization yields to an edit cascade: the 30 s tick
 *  fires 1.5 s after typing — inside the pagination passes — and the copy
 *  blocks the page for ~0.7 s on a large document (probe 24o). A tick that
 *  lands within this window of a finished pass is skipped; the next one is
 *  at most 30 s away. */
const RECOVERY_PASS_QUIET_MS = 5000
/** a pass re-running for its own late-applied widths / suppression: nobody is
 *  typing, so it only waits for the previous pass's DOM writes to commit */
const FOLLOW_UP_PASS_DELAY_MS = 100
const EXPORT_PASS_RETRY_MS = 500
const WORD_COUNT_THROTTLE_MS = 400
/** the refresh makes two whole-document walks (text extraction + revision
 *  scan); past this duration the document is big enough that walking it
 *  every 400 ms stole real typing time (issue #2781), so the cadence
 *  stretches the way the pagination scheduler's does */
const WORD_COUNT_SLOW_WALK_MS = 25
const WORD_COUNT_SLOW_INTERVAL_MS = 2000
/** consecutive follow-up passes a pass may schedule for itself */
import { runHeadlessDocumentExport } from './headless-export'
import { installMcpBridge } from './mcp-bridge'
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
  changeListLevel as changeListLevelImpl,
  continueNumbering as continueNumberingImpl,
  currentListTarget as currentListTargetImpl,
  currentListValue,
  editListLevel as editListLevelImpl,
  hasPreviousList,
  setNumberingValue as setNumberingValueImpl,
  createCustomListDef as createCustomListDefImpl,
  listStyleNum as listStyleNumImpl,
  addListStyle as addListStyleImpl,
  modifyListStyle as modifyListStyleImpl,
  deleteListStyle as deleteListStyleImpl,
  listStylesInUse,
  listNumberingState,
  restartNumbering as restartNumberingImpl,
  type NumberingContext,
} from './numbering-actions'
import {
  addInk as addInkImpl,
  addCommentAt as addCommentAtImpl,
  cancelNewComment as cancelNewCommentImpl,
  clearInks as clearInksImpl,
  commentThreadAtCaret as commentThreadAtCaretImpl,
  deleteAllComments as deleteAllCommentsImpl,
  pickCompareFile,
  compareSideTracked,
  runCompare,
  deleteComment as deleteCommentImpl,
  deleteCommentAtCaret as deleteCommentAtCaretImpl,
  convertNotes as convertNotesImpl,
  deleteNote as deleteNoteImpl,
  editComment as editCommentImpl,
  gotoComment as gotoCommentImpl,
  handleRevision as handleRevisionImpl,
  handleRevisionRange as handleRevisionRangeImpl,
  handleRevisionRanges as handleRevisionRangesImpl,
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
const NO_ANSWERS: ReadonlyMap<string, string> = new Map()
const NO_SECT_ENDNOTES: SectionEndnoteGroup[] = []

const SORT_REFUSALS: Record<SortRefusal, StringKey> = {
  needsParagraphs: 'ribbonSortNeedsParagraphs',
  mergedCells: 'ribbonSortMergedCells',
}

const sortDialogScope = (state: EditorState) => {
  const scope = sortScope(state)
  return typeof scope === 'string' ? null : scope
}

// O(doc) derivations cached by PM doc reference: caret moves and unrelated
// state updates reuse the last result instead of re-walking the whole document
/** the status bar's words: the text plus the list numbers Word counts (listLabelText);
 *  cached by doc and numbering defs (an edit to either replaces the reference) */
const wordCountOfDoc = (() => {
  const cache = new WeakMap<PmNode, { defs: unknown; words: number }>()
  return (doc: PmNode, defs: Map<string, NumberingDef> | undefined): number => {
    const hit = cache.get(doc)
    if (hit && hit.defs === defs) return hit.words
    const words = countWords(documentTextForWordCount(doc)) + countWords(listLabelText(doc, defs))
    cache.set(doc, { defs, words })
    return words
  }
})()
/** the words of everything selected, the ranges added to the live selection included */
const selectedWordsOf = (editor: Editor): number =>
  selectedWordCount(
    editor.state.doc,
    editor.state.selection,
    editor.storage.listNumbering?.defs,
    allSelectedRanges(editor.state),
  )
const revisionsOfDoc = cachedByDoc((d) => collectRevisions(d))

/**
 * Document position of a measured line-start DOM anchor. posAtDOM works from the DOM
 * tree, unlike posAtCoords whose viewport hit-testing returns degenerate positions for
 * lines scrolled off-screen (which misplaced page-break markers into table bodies,
 * inflating the canvas table by a phantom anonymous row and skewing pagination).
 */
function posFromAnchor(view: Editor['view'], anchor: LineAnchor): number | undefined {
  try {
    // element anchors (picture-only lines): address the position before the
    // element via its parent + child index (offset semantics inside an atom
    // leaf's own DOM are undefined)
    const pos =
      anchor.node instanceof Element
        ? anchor.node.parentNode
          ? view.posAtDOM(
              anchor.node.parentNode,
              Array.prototype.indexOf.call(anchor.node.parentNode.childNodes, anchor.node),
            )
          : -1
        : view.posAtDOM(anchor.node, anchor.charOffset)
    return pos >= 0 ? pos : undefined
  } catch {
    return undefined
  }
}

/**
 * w:tblHeader repetition: clones of the table's leading rows that fill the
 * height the page plan reserved at the top of the page a table gap opens.
 */
function repeatHeaderClones(
  tr: Element,
  reservedPx: number | undefined,
  factor: number,
): { els: HTMLElement[]; px: number; key: string } | null {
  const tableEl = tr.closest('table')
  if (!tableEl || reservedPx === undefined) return null
  const srcRows = Array.from(tableEl.querySelectorAll<HTMLElement>(':scope > tbody > tr')).filter(
    (r) => !r.classList.contains('page-gap') && !r.classList.contains('page-repeat-header'),
  )
  const els: HTMLElement[] = []
  let px = 0
  for (const row of srcRows) {
    if (px >= reservedPx - 1.5) break
    const clone = row.cloneNode(true) as HTMLElement
    stripResizeChrome(clone)
    clone.classList.add('page-repeat-header')
    clone.setAttribute('contenteditable', 'false')
    els.push(clone)
    px += row.getBoundingClientRect().height / factor
  }
  if (els.length === 0) return null
  // content signature: header edits with unchanged height must still rebuild
  // the widgets (same rule as hfKey)
  const key = `${els.length}-${Math.round(reservedPx)}-${hashStr(els.map((e) => e.innerHTML).join('§'))}`
  return { els, px, key }
}

/**
 * Where the in-cell gap of a split row goes for a cell resuming at `pos`. A
 * gap at a paragraph's start would take its first line (indent, list marker),
 * so there it closes the paragraph before instead: `gapPx` is the paragraph
 * spacing that then follows the gap rather than leading it. Null when the
 * paragraph opens the cell and has an indent or marker to lose.
 */
function splitGapSite(
  view: Editor['view'],
  pos: number,
  block: Element,
  factor: number,
): { pos: number; host: Element; after?: true; gapPx: number } | null {
  const $p = view.state.doc.resolve(pos)
  if (!$p.parent.isTextblock || $p.parentOffset > 0) return { pos, host: block, gapPx: 0 }
  const para = view.nodeDOM($p.before())
  if (!(para instanceof HTMLElement)) return null
  const index = $p.index($p.depth - 1)
  const prev = index > 0 ? $p.node($p.depth - 1).child(index - 1) : null
  const prevEl = prev?.isTextblock ? view.nodeDOM($p.before() - prev.nodeSize) : null
  if (prevEl instanceof HTMLElement)
    return {
      pos: $p.before() - 1,
      host: prevEl,
      after: true,
      gapPx: (para.getBoundingClientRect().top - prevEl.getBoundingClientRect().bottom) / factor,
    }
  const indented = Math.abs(parseFloat(getComputedStyle(para).textIndent) || 0) > 0.5
  return indented || para.classList.contains('doc-li') ? null : { pos, host: block, gapPx: 0 }
}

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

const DEFAULT_SETTINGS: AiSettings = {
  provider: 'anthropic',
  providers: Object.fromEntries(
    AI_PROVIDERS.map((p) => [
      p.id,
      { apiKey: '', model: p.defaultModel, baseUrl: p.needsBaseUrl ? '' : undefined },
    ]),
  ) as AiSettings['providers'],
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

/** the language a new phonetic guide is tagged with, by UI language, when the document names none */
const RUBY_LANGS: Record<string, string> = {
  zh: 'zh-CN',
  'zh-TW': 'zh-TW',
  ja: 'ja-JP',
  ko: 'ko-KR',
}

/**
 * The widest zoom ratio at which `contentPx` (unzoomed) fits the view. The
 * side padding is read, not assumed: the vertical ruler's strip adds to the
 * left one.
 */
function fitRatio(scroller: Element, contentPx: number): number {
  const cs = getComputedStyle(scroller)
  const pad = parseFloat(cs.paddingLeft) + parseFloat(cs.paddingRight)
  return (scroller.clientWidth - (Number.isFinite(pad) ? pad : 48)) / contentPx
}

/** what Design changes outside the page background, as App carries it out */
type DesignActions = Omit<DesignHost, 'setPageColor' | 'setWatermark'>

type ThemeReading = BodyReading & { parts: PartsReading }

function bodyReading(editor: Editor, parsed: ParsedDocFull): ThemeReading {
  const json = blocksToPmDoc(parsed.blocks, readSections(parsed), pmDocOptions(parsed))
  return {
    blocks: parsed.blocks,
    doc: editor.schema.nodeFromJSON(json),
    parts: partsReading(parsed),
  }
}

/** a React-style ref ({ current }): its object never changes identity, and what
 *  it carries (the dirty flag) is not serialized content */
const isRefLike = (value: object): boolean => {
  const keys = Object.keys(value)
  return keys.length === 1 && keys[0] === 'current'
}

/**
 * Save-relevant snapshot of the file context for the serialization cache: the
 * document alone does not decide the bytes. Header/footer edits, page setup,
 * styles, fonts, watermark, comments... are context state that changes without
 * a ProseMirror transaction, so the cache compares the context values too (by
 * identity — React state keeps its reference until it changes).
 */
function serializationCtxSnapshot(ctx: FileActionContext): unknown[] {
  const out: unknown[] = []
  for (const [key, value] of Object.entries(ctx)) {
    if (typeof value === 'function') continue
    if (value && typeof value === 'object' && isRefLike(value)) continue
    out.push(key, value)
  }
  return out
}

function sameSnapshot(a: readonly unknown[], b: readonly unknown[]): boolean {
  if (a.length !== b.length) return false
  for (let i = 0; i < a.length; i++) if (!Object.is(a[i], b[i])) return false
  return true
}

// stable identity of a table row's applied fill across passes: Keyed by the
// table's DOM element, so a fill that moved with the content above it does
// not read as a change (blockTop moved, same row and target)
const rowFillTableIds = new WeakMap<Element, number>()
let rowFillTableSeq = 0
const rowFillTableId = (el: Element): number => {
  let id = rowFillTableIds.get(el)
  if (id === undefined) {
    id = ++rowFillTableSeq
    rowFillTableIds.set(el, id)
  }
  return id
}

export function App() {
  // subscribe to language switches for re-render; strings all go through module-level t, so memoized callbacks never capture stale closures
  const { lang } = useI18n()
  const [doc, setDoc] = useState<DocState | null>(null)
  const fileBlocks = doc?.parsed.blocks ?? EMPTY_BLOCKS
  useEffect(() => setGroupFileBlocks(fileBlocks), [fileBlocks])
  /** a phased open is still streaming the document tail: editor stays read-only */
  const [docLoading, setDocLoading] = useState(false)
  /** true until the pending-open / new-blank boot checks settle; the start screen stays hidden meanwhile */
  const bootPendingRef = useRef<Promise<[OpenDocxResult, boolean, AiDocContent | null]> | null>(
    null,
  )
  const bootHandledRef = useRef(false)
  /** password prompt for an ECMA-376 encrypted docx; submit retries via openDocxDecrypt */
  const [docPwdPrompt, setDocPwdPrompt] = useState<{
    path: string
    name: string
    template?: boolean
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
  const [settings, setSettings] = useState<AiSettings>(DEFAULT_SETTINGS)
  // Format Picture, and what steps aside for it in a narrow window
  const [showPicturePane, setShowPicturePane] = useState(false)
  /** the floating header picture selected in header editing */
  const [hfPicture, setHfPicture] = useState<HfFloatPick | null>(null)
  // the same as it was told, before the render that shows it: a menu opened by the press reads it
  const hfPictureRef = useRef<HfFloatPick | null>(null)
  const editorAreaRef = useRef<HTMLDivElement>(null)
  const openTextPane = (section?: string) => {
    turnTextPaneTo(section)
    setShowPicturePane(true)
  }
  const panelRoom = usePanelRoom(showPicturePane, editorAreaRef)
  const { room } = panelRoom
  const [showAi, setShowAi] = useSidePanel(
    'ai',
    () => aiPanelInitiallyOpen('aidocs.showAi'),
    false,
    panelRoom,
  )
  // Settings › "show the AI sidebar" off hides the panel and its rail the way Word
  // treats the Copilot pane: an explicit Ask-AI action (ribbon, context menu,
  // shortcut, preset) still opens the panel for this document, and closing it
  // returns to hidden. The dock stays mounted either way, so panel state and
  // in-flight runs survive; the hook closes it when the switch itself goes off.
  // the setting still closes the panel when turned off; collapsed, it leaves no rail either way
  useAiSidebarEnabled(setShowAi)
  const [spellcheck, setSpellcheck] = useState(spellcheckEnabled)
  const [largeDocSpellOff, setLargeDocSpellOff] = useState(false)
  const spellcheckActive = spellcheck && !largeDocSpellOff
  /** Increments on every open/new document: AiPanel remounts by key to reset the conversation and history (save path changes don't bump it, so the session continues) */
  const [aiPanelKey, setAiPanelKey] = useState(0)
  const [ribbonTabRequest, setRibbonTabRequest] = useState<{
    tab: string
    nonce: number
    dropdown?: string
  } | null>(null)
  const [status, setStatus] = useState('')
  const [zoom, setZoom] = useState(100)
  // the zoom actually applied to the canvas (see ZOOM_CANVAS_APPLY_MS): every
  // geometry read that scales with the canvas follows this value, not the
  // target one, so measurements never run against a stale canvas zoom
  const [canvasZoom, setCanvasZoom] = useState(zoom)
  useEffect(() => {
    if (canvasZoom === zoom) {
      // the target came back to the applied zoom (wheel there and back before
      // the apply): the recorded anchor has nothing left to apply
      zoomAnchorRef.current = null
      return
    }
    const t = window.setTimeout(() => setCanvasZoom(zoom), ZOOM_CANVAS_APPLY_MS)
    return () => window.clearTimeout(t)
  }, [zoom, canvasZoom])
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
  const pageSetupStateRef = useRef<PageSetupState | null>(null)
  /** a page setup command is running: the state it started from, and whether it also edited the document */
  const pageSetupUndoRef = useRef<{
    before: PageSetupState
    edited: boolean
    render: number
    /** the step waits while this is open, so what its OK puts in the document undoes with the change */
    held?: 'paragraph' | 'note'
    /** the command put an unsaved section break in: where its section stands in the list */
    madeBreak?: number
  } | null>(null)
  const pageSetupRenderRef = useRef(0)
  /** call before a command changes page setup: the change becomes one undo step once state settles */
  const armPageSetupUndo = useCallback((held?: 'paragraph') => {
    if (pageSetupUndoRef.current || !pageSetupStateRef.current) return
    pageSetupUndoRef.current = {
      before: pageSetupStateRef.current,
      edited: false,
      render: pageSetupRenderRef.current,
      held,
    }
    forceRender()
  }, [])
  const [autoHyphenation, setAutoHyphenation] = useState(false)
  const [autoHyphenationDirty, setAutoHyphenationDirty] = useState(false)
  const [hyphenationEdit, setHyphenationEdit] = useState<Partial<HyphenationSettings> | null>(null)
  /** a Manual… run is going through the document: the page shows where words would break */
  const [manualHyphenation, setManualHyphenation] = useState(false)
  const [showSpelling, setShowSpelling] = useState(false)
  const [spellingGrammarAt, setSpellingGrammarAt] = useState<string | null>(null)
  const [hideGrammar, setHideGrammar] = useState(grammarHidden)
  const [hideGrammarDirty, setHideGrammarDirty] = useState(false)
  const manualHyphenationRef = useRef(false)
  const [defaultTabStopEdit, setDefaultTabStopEdit] = useState<number | null>(null)
  /** settings.xml w:gutterAtTop as set in this session; null when untouched */
  const [gutterAtTopEdit, setGutterAtTopEdit] = useState<boolean | null>(null)
  /** Convert Permanently of Font Substitution: what the save has to write and what earlier saves wrote; null when untouched */
  const [fontConversions, setFontConversions] = useState<FontConversions | null>(null)
  /** settings.xml m:mathPr as set in this session; null when untouched */
  const [mathPrEdit, setMathPrEdit] = useState<MathPr | null>(null)
  /** footnote / endnote properties set in this session (only the fields changed); null when untouched */
  const [notePropsEdit, setNotePropsEdit] = useState<NoteSettings | null>(null)
  /** bumped when the marks were renumbered outside an edit of the note lists */
  const [noteRenumbered, setNoteRenumbered] = useState(0)
  const noteSettings = useMemo<NoteSettings>(
    () => ({
      footnote: { ...doc?.parsed.footnoteProps, ...notePropsEdit?.footnote },
      endnote: { ...doc?.parsed.endnoteProps, ...notePropsEdit?.endnote },
    }),
    [doc, notePropsEdit],
  )
  const notesBeneathText = noteSettings.footnote.pos === 'beneathText'
  /** note numbering in effect per section: settings.xml and this session's document-wide edit, then the section's own */
  const documentNoteProps = useMemo<NoteSettings>(
    () => ({
      footnote: { ...doc?.parsed.settingsNoteProps?.footnote, ...notePropsEdit?.footnote },
      endnote: { ...doc?.parsed.settingsNoteProps?.endnote, ...notePropsEdit?.endnote },
    }),
    [doc, notePropsEdit],
  )
  const sectionNoteProps = useMemo(
    () =>
      sectionNotePropsOf(
        documentNoteProps,
        // the last section is written from its own state
        sections.length > 0
          ? sections.map((s, i) => (i === sections.length - 1 && section) || s.settings)
          : section
            ? [section]
            : [],
      ),
    [documentNoteProps, sections, section],
  )
  /** settings.xml w:characterSpacingControl as set in this session; null when untouched */
  const [spacingControlEdit, setSpacingControlEdit] = useState<SpacingControl | null>(null)
  /** Track moves set in this session; the document carries it (settings.xml w:doNotTrackMoves) */
  const [trackMovesEdit, setTrackMovesEdit] = useState<boolean | null>(null)
  const trackMoves = trackMovesEdit ?? doc?.parsed.doNotTrackMoves !== true
  /** settings.xml w:strictFirstAndLastChars as set in this session; null when untouched */
  const [strictKinsokuEdit, setStrictKinsokuEdit] = useState<boolean | null>(null)
  /** the custom kinsoku lists as set in this session: false = taken away, null = untouched */
  const [kinsokuCustomEdit, setKinsokuCustomEdit] = useState<KinsokuCustom | false | null>(null)
  const [drawingGridEdit, setDrawingGridEdit] = useState<DrawingGrid | null>(null)
  const [snapObjects, setSnapObjects] = useState(snapsToGrid)
  const [snapToOthers, setSnapToOthers] = useState(snapsToObjects)
  const drawingGrid = drawingGridEdit ?? doc?.parsed.drawingGrid ?? null
  useEffect(() => setActiveDrawingGrid(drawingGrid), [drawingGrid])
  // read where the document CSS is rebuilt outside a render (font and style refreshes)
  const autoHyphenationRef = useRef(autoHyphenation)
  autoHyphenationRef.current = autoHyphenation
  // a typed line grid set in the Document dialog: the document CSS is built from the
  // file, so it is told what the sections say now (for the document it was set on)
  const liveTypedGridRef = useRef<{ parsed: ParsedDocFull; typed: boolean } | null>(null)
  const liveDocCss = useCallback(
    (parsed: ParsedDocFull): string =>
      docStyleCss(
        {
          ...parsed,
          autoHyphenation: autoHyphenationRef.current || manualHyphenationRef.current,
        },
        {
          typedGrid:
            liveTypedGridRef.current?.parsed === fileCtxRef.current.doc?.parsed
              ? liveTypedGridRef.current?.typed
              : undefined,
          tableStyles: tableStylesInUse(parsed),
        },
      ),
    [],
  )
  const [pageInfo, setPageInfo] = useState({ current: 1, total: 1 })
  // last page's number for the document-end footer: text for the page marker, num for
  // even/odd parity (section restarts / pageNumberFmt make both differ from the physical count)
  const [lastPageNo, setLastPageNo] = useState<{ text: string; num: number } | null>(null)
  const [firstPageNo, setFirstPageNo] = useState<string | null>(null)
  /** SECTIONPAGES of the first and last pages (the canvas's own header and footer strips) */
  const [edgeSectionPages, setEdgeSectionPages] = useState<{ first: number; last: number } | null>(
    null,
  )
  /** Page-number-format dialog + pending final-section pgNumType write (non-final sections rewrite sectPr via pgNumDirtySections) */
  const [pgNumModal, setPgNumModal] = useState<{
    fmt: string
    start: string
    restart: boolean
    /** the heading level whose number leads the page number; '' = none */
    chapStyle: string
    chapSep: string
  } | null>(null)
  const [pgNumEdit, setPgNumEdit] = useState<{
    fmt?: string
    start?: number
    chapter?: PageNumberChapter | null
  } | null>(null)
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
  // counts the strips of the page gaps left with their edit committed: each is drawn again
  const [gapHfDrawn, setGapHfDrawn] = useState(0)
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

  /** the AI header/footer tool edits the strip the matching edge area shows */
  const commitHf = (kind: 'header' | 'footer', next: HeaderFooter, viewOverride?: HfView) => {
    commitHfAt(
      kind === 'header' ? 0 : lastSectionIdx,
      kind,
      viewOverride ?? (kind === 'header' ? headerAreaView : footerAreaView),
      next,
    )
  }
  /** "Different first page" toggle (ribbon checkbox); page 1's header/footer become the first-page variant, as in Word */
  const toggleTitlePg = (on: boolean) => {
    hfEditorRef.current?.exit()
    armPageSetupUndo()
    setTitlePg(on)
    setTitlePgDirty(true)
    setStatus(on ? t('appTitlePgOn') : t('appTitlePgOff'))
  }
  const [showMarks, setShowMarks] = useState(false)
  // Word keeps View ▸ Ruler on across documents and launches
  const [showRuler, setShowRuler] = useStoredFlag('aidocs.showRuler')
  const [leftPane, setLeftPane] = useSidePanel<LeftPane>('nav', loadLeftPane, null, panelRoom)
  const navOpen = leftPane === 'nav'
  const showNav = navOpen && !room.hidden.has('nav')
  const setShowNav = useCallback((on: boolean) => setLeftPane(on ? 'nav' : null), [setLeftPane])
  const closeNav = useCallback(() => setLeftPane(null), [setLeftPane])
  const [navTab, setNavTab] = useState<NavTab>('headings')
  const [navTabRequest, setNavTabRequest] = useState<{ tab: NavTab; nonce: number } | null>(null)
  const clearNavTabRequest = useCallback(() => setNavTabRequest(null), [])
  const showThumbnails = showNav && navTab === 'pages'
  // Review → Reviewing Pane: the outermost right-edge panel (Word's vertical pane)
  const [showReviewPane, setShowReviewPane] = useSidePanel('review', false, false, panelRoom)
  const [viewMode, setViewMode] = useState<ViewMode>('print')
  const [readMode, setReadMode] = useState(false)
  // the writing view's own face (the bar's font picker; a view preference,
  // the document's fonts stay untouched). '' = the view's default stack.
  const [storyFace, setStoryFace] = useState(loadStoryFace)
  // Read mode is a print-layout reading, so a view pick and Read Mode are exclusive
  // Draft gives way to Print Layout while a header or footer is edited, and comes back after
  const draftAwaitsHfRef = useRef(false)
  const switchView = (mode: ViewMode) => {
    draftAwaitsHfRef.current = false
    setViewMode(mode)
    setReadMode(false)
  }
  const setReadModeExclusive = (v: boolean) => {
    if (v) setViewMode('print')
    setReadMode(v)
  }
  // Story Focus: dim everything but the sentence the caret sits in (the
  // story-view bar's toggle; the plugin draws the dim ranges)
  const [storyFocus, setStoryFocus] = useState(false)
  // the view Story View returns to when it closes (Leave Story, Esc): the one
  // the document was in before entering
  const [storyReturnView, setStoryReturnView] = useState<ViewMode>('print')
  const [showGrid, setShowGrid] = useState(false)
  useEffect(() => (showGrid ? showPageGrids(drawingGrid) : undefined), [showGrid, drawingGrid])
  const [splitView, setSplitView] = useState(false)
  const styleAreaTwips = useStyleAreaTwips()
  // Draft and Outline alone have the style area
  const styleAreaPx =
    (viewMode === 'draft' || viewMode === 'outline') && !readMode ? twipsToPx(styleAreaTwips) : 0
  const [showPagePreview, setShowPagePreview] = useState(false)
  const [splitHtml, setSplitHtml] = useState('')
  const [showFind, setShowFind] = useState(false)
  const [imageDragOver, setImageDragOver] = useState(false)
  const [findFocusInput, setFindFocusInput] = useState(0)
  const [findFocusReplace, setFindFocusReplace] = useState(0)
  const [findFocusGoTo, setFindFocusGoTo] = useState(0)
  const [findStep, setFindStep] = useState<{ dir: 1 | -1; nonce: number } | null>(null)
  // last pagination pass, read by the Go To tab (page / section / line targets)
  const pageLayoutRef = useRef<PageLayout | null>(null)
  /** live section list of the last pass (header obstacles of the next pass) */
  const lastSecListRef = useRef<SectionInfo[] | null>(null)
  /** display-time only (cutsAsDrawn): the layout never reads them */
  const drawnCutsRef = useRef<PageCut[] | null>(null)
  const cutsNow = useCallback(() => drawnCutsRef.current ?? pageLayoutRef.current?.cuts, [])
  /** draws what the last pass placed per page again (page borders, line
   *  numbers, column rules, page sheets, the margin's comments and change
   *  bars, the cut marks of nested tables): from its cuts, or from the pages
   *  as the canvas shows them. The last page's sheet and cutsNow follow */
  const pageOverlaysRef = useRef<((asDrawn: boolean, zoomFactor: number) => void) | null>(null)
  /** those were last drawn from the canvas: a table in columns came out taller
   *  under the zoom and its page ends lower (settleColumnFlowHeights) */
  const overlaysAsDrawnRef = useRef(false)
  /** runs the debounced pagination pass now (set by the scheduler effect);
   *  `fresh` runs one even when none is pending */
  const flushPaginationRef = useRef<(fresh?: boolean) => void>(() => {})
  const locatePageRef = useRef<() => void>(() => {})
  /** the current pass's layout, after any pending pass: readers that need
   *  the document as it stands (TOC numbers, the preview snapshot) */
  const layoutNow = useCallback((fresh = false): PageLayout | null => {
    flushPaginationRef.current(fresh)
    return pageLayoutRef.current
  }, [])
  /** the page layout as it stands, only while it is the document's own: no pass is run for the asking */
  const pageSourceRef = useRef<() => PageSource | null>(() => null)
  const [showShortcuts, setShowShortcuts] = useState(false)
  const [showCustomizeKeyboard, setShowCustomizeKeyboard] = useState(false)
  const [showAutoCorrect, setShowAutoCorrect] = useState(false)
  const [autoTextList, setAutoTextList] = useState(autoTextEntries)
  const [docAutoText, setDocAutoText] = useState<AutoTextEntry[]>([])
  const docAutoTextRef = useRef<AutoTextEntry[]>([])
  /** a style definition an AutoFormat rule adds; set once the style actions exist */
  const defineStyleRef = useRef<(up: StyleUpsert) => void>(() => {})
  const applyHeadingLevelRef = useRef<(level: 0 | 1 | 2 | 3) => void>(() => {})
  const [showPreferences, setShowPreferences] = useState(false)
  const commandHostRef = useRef<CommandHost | null>(null)
  /** the commands the menu bar shows greyed out, as last reported to it */
  const menuDisabledRef = useRef<readonly CommandId[]>([])
  /** the whole of that report, to send again when the menu has moved a tick by itself */
  const menuStateRef = useRef<ReturnType<typeof menuCommandState> | null>(null)
  const runCommand = useCallback((command: ActionCommandId, payload?: string) => {
    if (commandHostRef.current) runMenuCommand(commandHostRef.current, command, payload)
  }, [])
  const ribbonActionsRef = useRef<{
    stepFontSize?: (dir: 1 | -1) => void
    nudgeFontSize?: (dir: 1 | -1) => void
    toggleRibbon?: () => void
  }>({})
  const [ribbonCollapsed, setRibbonCollapsed] = useState(false)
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
  const [commentPanelOpen, setCommentPanelOpen] = useSidePanel('comments', false, false, panelRoom)
  const [showStylesPane, setShowStylesPane] = useSidePanel('styles', false, false, panelRoom)
  const stylesPaneRef = useRef<StylesPaneHandle>(null)
  const [showSelectionPane, setShowSelectionPane] = useSidePanel(
    'selection',
    false,
    false,
    panelRoom,
  )
  const [showCitationsPane, setShowCitationsPane] = useSidePanel(
    'citations',
    false,
    false,
    panelRoom,
  )
  const [commentFocus, setCommentFocus] = useState<{
    id: string
    nonce: number
    reply?: boolean
    edit?: boolean
  } | null>(null)
  /** Style definitions pending write-back (key = styleId), saved via SaveOptions.styleUpserts */
  const [defaultFonts, setDefaultFonts] = useState<DefaultFonts>()
  const fontSettingsVersionRef = useRef(0)
  const fontSettingsPendingRef = useRef<Promise<void> | null>(null)
  const [styleUpserts, setStyleUpserts] = useState<Record<string, StyleUpsert>>({})
  const styleUpsertsRef = useRef(styleUpserts)
  styleUpsertsRef.current = styleUpserts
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
  const putWatermark = useCallback((next: WatermarkState) => {
    setWatermark(next.text)
    setWatermarkStyle(next.style)
    setWatermarkPicture(next.picture)
    setWatermarkDirty(next.dirty)
  }, [])
  const applyWatermark = useCallback(
    (spec: Watermark | null) => {
      armPageSetupUndo()
      putWatermark(watermarkStateOf(spec))
    },
    [armPageSetupUndo, putWatermark],
  )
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
  const footnotesRef = useRef(footnotes)
  footnotesRef.current = footnotes
  /** Footnote ids already shown in canvas page gaps (the end-of-document list skips them to avoid duplication) */
  const [gapNoteIds, setGapNoteIds] = useState<Set<string>>(new Set())
  /** the last page's footnote area: no gap follows that page to hold it */
  const [lastPageNotes, setLastPageNotes] = useState<LastPageNotes | null>(null)
  const [endnotes, setEndnotes] = useState<NoteInfo[]>([])
  /** Endnote-area anchor: measured flow-end Y (layout px from the page-wrap top); null until measured */
  const [endnotesAreaTop, setEndnotesAreaTop] = useState<number | null>(null)
  const [notesDirty, setNotesDirty] = useState(false)
  const [sources, setSources] = useState<SourceInfo[]>([])
  const [sourcesDirty, setSourcesDirty] = useState(false)
  const [docKeysDirty, setDocKeysDirty] = useState(false)
  const [citationStyle, setCitationStyle] = useState<CitationStyleId | null>(null)
  const [zoteroDocumentData, setZoteroDocumentDataState] = useState('')
  const [zoteroDocumentDataDirty, setZoteroDocumentDataDirty] = useState(false)
  const zoteroDocumentDataRef = useRef('')
  const setZoteroDocumentData = useCallback((value: string) => {
    zoteroDocumentDataRef.current = value
    setZoteroDocumentDataState(value)
  }, [])
  const zoteroNoteFields =
    footnotes.some((note) => note.zoteroField) || endnotes.some((note) => note.zoteroField)
  const [zoteroInstalled, setZoteroInstalled] = useState(false)
  useEffect(() => {
    let live = true
    const check = () =>
      void window.desktop.zoteroAvailable?.().then((found) => live && setZoteroInstalled(found))
    check()
    // Zotero installed or started while the document is open
    window.addEventListener('focus', check)
    return () => {
      live = false
      window.removeEventListener('focus', check)
    }
  }, [])
  const [showZoteroQuickCite, setShowZoteroQuickCite] = useState(false)
  const [showZoteroLibrary, setShowZoteroLibrary] = useSidePanel('zotero', false, false, panelRoom)
  const [zoteroAutoRefresh, setZoteroAutoRefreshState] = useState(loadZoteroAutoRefresh)
  const zoteroAutoRefreshRef = useRef(zoteroAutoRefresh)
  zoteroAutoRefreshRef.current = zoteroAutoRefresh
  const toggleZoteroAutoRefresh = useCallback(() => {
    setZoteroAutoRefreshState((on) => {
      saveZoteroAutoRefresh(!on)
      return !on
    })
  }, [])
  const zoteroNoteFieldsRef = useRef(zoteroNoteFields)
  zoteroNoteFieldsRef.current = zoteroNoteFields
  /** Quick Cite and the library pane: cites the items at the caret, or names what went wrong */
  const citeZoteroItems = useCallback(async (keys: string[]): Promise<StringKey | null> => {
    const target = editorRef.current
    if (!target) return 'zoteroCannotInsert'
    const generation = currentDocGeneration()
    const result = await citeFromZotero(target, keys, {
      isCurrent: () => editorRef.current === target && currentDocGeneration() === generation,
      documentData: zoteroDocumentDataRef.current,
      noteFields: zoteroNoteFieldsRef.current,
      citeData: (wanted, style) => window.desktop.zoteroCiteData(wanted, style),
      refresh: async () => {
        const refreshed = await window.desktop.zoteroCommand('refresh')
        if (!refreshed.ok) throw new Error(refreshed.error ?? 'Zotero refresh failed')
      },
    })
    return result.ok ? null : result.error
  }, [])
  const closeZoteroQuickCite = useCallback(() => {
    setShowZoteroQuickCite(false)
    editorRef.current?.view.focus()
  }, [])
  const [themeFonts, setThemeFonts] = useState<ThemeFonts | null>(null)
  const [themeFontsDirty, setThemeFontsDirty] = useState(false)
  const [themeColors, setThemeColors] = useState<ThemeColors | null>(null)
  // Word's built-in table styles under the document theme, for Table Design
  const builtInTableStylesRef = useRef<Map<string, StyleInfo> | null>(null)
  const [builtInQuickStyles, setBuiltInQuickStyles] = useState<StyleMap>(new Map())
  useEffect(() => {
    let live = true
    void loadBuiltInTableStyleInfos(themeColors).then((infos) => {
      if (live) builtInTableStylesRef.current = infos
    })
    return () => {
      live = false
    }
  }, [themeColors])
  useEffect(() => {
    let live = true
    void loadBuiltInQuickStyleInfos(themeColors, themeFonts).then((infos) => {
      if (live) setBuiltInQuickStyles(infos)
    })
    return () => {
      live = false
    }
  }, [themeColors, themeFonts])
  const [themeColorsDirty, setThemeColorsDirty] = useState(false)
  const [themeFormat, setThemeFormat] = useState<ThemeFormat | null>(null)
  const [customSets, setCustomSets] = useState<CustomStyleSet[]>(customStyleSets)
  const [showSaveStyleSet, setShowSaveStyleSet] = useState(false)
  const [showStyleOrganizer, setShowStyleOrganizer] = useState(false)
  const [savedThemes, setSavedThemes] = useState<SavedTheme[]>([])
  useEffect(() => {
    void loadSavedThemes().then(setSavedThemes)
  }, [])
  /** the file as the page shows it once a theme pick repainted the body: per theme read so far */
  const bodyThemeRef = useRef<{
    parsed: ParsedDocFull
    shown: ThemeReading
    readings: Map<string, ThemeReading>
  } | null>(null)
  /** header and footer parts as they read under the theme on the page; null = as the file has them */
  const [themedHf, setThemedHf] = useState<{
    parsed: ParsedDocFull
    parts: PartsReading['parsed']
  } | null>(null)
  const hfParsed =
    (themedHf && themedHf.parsed === doc?.parsed ? themedHf.parts : doc?.parsed) ?? null
  const [commentComposing, setCommentComposing] = useState(false)
  const [trackChanges, setTrackChanges] = useState(false)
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
  const [tcPrefs, setTcPrefs] = useState<TrackChangesOptions>(loadTrackChangesOptions)
  const tcOptions = useMemo(() => ({ ...tcPrefs, trackMoves }), [tcPrefs, trackMoves])
  const setTcOptions = (next: TrackChangesOptions) => {
    setTcPrefs(next)
    if (next.trackMoves !== trackMoves) setTrackMovesEdit(next.trackMoves)
  }
  const [showTcOptions, setShowTcOptions] = useState(false)
  const [showHighlightChanges, setShowHighlightChanges] = useState(false)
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
  const openPanels: Array<[SidePanel, boolean]> = [
    ['ai', showAi],
    ['nav', navOpen],
    ['comments', commentsUi.panel],
    ['styles', showStylesPane],
    ['citations', showCitationsPane],
    ['selection', showSelectionPane],
    ['zotero', showZoteroLibrary],
    ['review', showReviewPane],
  ]
  panelRoom.openRef.current = openPanels.flatMap(([panel, open]) => (open ? [panel] : []))
  useEffect(() => {
    if (commentComposing) setCommentPanelOpen(true)
  }, [commentComposing, setCommentPanelOpen])
  useEffect(() => {
    if (commentFocus && !commentCardsPossible) setCommentPanelOpen(true)
  }, [commentFocus, commentCardsPossible, setCommentPanelOpen])
  useEffect(() => {
    revisionDisplayState.mode = revisionDisplay
    revisionDisplayState.balloons = balloonMode
    revisionDisplayState.balloonsActive = balloonsActive
    if (editor) editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false))
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [revisionDisplay, balloonMode, balloonsActive])
  // section breaks on tracked-deleted paragraph marks don't break in Word's
  // markup views (only the Original view restores them)
  const delSectBreaks = useMemo(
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
  const [compareDialog, setCompareDialog] = useState<'compare' | 'combine' | null>(null)
  const [autoSave, setAutoSave] = useAutoSavePref('aidocs.autoSave', window.desktop)
  // Large documents (the same lite-tier cut-off that turns check-as-you-type
  // spelling off) do not autosave: one save serializes the whole docx on the
  // renderer main thread and commits a version, seconds of work every 30 s and
  // on every window blur. The switch shows off; a deliberate toggle still
  // turns it on for this open.
  const [largeDocAutoSaveForced, setLargeDocAutoSaveForced] = useState(false)
  const autoSaveActive = autoSave && (!largeDocSpellOff || largeDocAutoSaveForced)
  useEffect(() => {
    setLargeDocAutoSaveForced(false)
  }, [largeDocSpellOff])
  // tab closed but this renderer kept alive (shell freeze workaround): go inert
  const [tornDown, setTornDown] = useState(false)
  const [aiPreset, setAiPreset] = useState<{
    text: string
    nonce: number
    autoRun?: boolean
    attachments?: AttachmentMeta[]
  } | null>(null)
  // experimental voice control hands a request and the files it is about to the panel from the main process
  useEffect(() => {
    const ask = (event: Event): void => {
      const request = (event as CustomEvent<unknown>).detail as {
        text?: string
        attachments?: AttachmentMeta[]
      } | null
      const text = request?.text
      if (typeof text !== 'string' || !text.trim()) return
      setShowAi(true)
      setAiPreset({ text, nonce: Date.now(), autoRun: true, attachments: request?.attachments })
    }
    window.addEventListener('genoffice:ask-assistant', ask)
    return () => window.removeEventListener('genoffice:ask-assistant', ask)
  }, [setShowAi])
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
  // the same answer as a ref, so the per-edit gate can skip a whole-document
  // scan without waiting for React (null = the current document is unscanned)
  const liveDocCjkRef = useRef<boolean | null>(null)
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
  // header and footer strips break by the document's hyphenation rules: other rules, other heights
  useEffect(() => onDocHyphenationChange(() => setHfMeasureEpoch((e) => e + 1)), [])
  const [stats, setStats] = useState<{ body: DocStats; notes: DocStats } | null>(null)
  const [showLinkModal, setShowLinkModal] = useState(false)
  const [fieldEdit, setFieldEdit] = useState<FieldRange | null>(null)
  const [showTableModal, setShowTableModal] = useState(false)
  const [showZoomDialog, setShowZoomDialog] = useState(false)
  const [showEquationModal, setShowEquationModal] = useState(false)
  const [showBookmarkModal, setShowBookmarkModal] = useState(false)
  const [showCrossRefModal, setShowCrossRefModal] = useState(false)
  const [showCaptionModal, setShowCaptionModal] = useState(false)
  useEffect(() => setAutoCaptionBlocks(() => fileCtxRef.current.doc?.parsed.blocks ?? []), [])
  useEffect(() => setFormulaSourceBlocks(() => fileCtxRef.current.doc?.parsed.blocks ?? []), [])
  const [showDocumentDialog, setShowDocumentDialog] = useState(false)
  const [showChangeCase, setShowChangeCase] = useState(false)
  const [showDateTime, setShowDateTime] = useState(false)
  const [showDropCap, setShowDropCap] = useState(false)
  const [showWatermarkDialog, setShowWatermarkDialog] = useState(false)
  const [showColumnsDialog, setShowColumnsDialog] = useState(false)
  const [showSymbolDialog, setShowSymbolDialog] = useState(false)
  const [showIconsDialog, setShowIconsDialog] = useState(false)
  const [showChangePictureIcon, setShowChangePictureIcon] = useState(false)
  const [showPageNumbers, setShowPageNumbers] = useState(false)
  const [showBulletsNumbering, setShowBulletsNumbering] = useState(false)
  const [showTranslationLanguage, setShowTranslationLanguage] = useState(false)
  const [showIndexTables, setShowIndexTables] = useState(false)
  const [showHyphenation, setShowHyphenation] = useState(false)
  const [showEquationOptions, setShowEquationOptions] = useState(false)
  const [showFootnoteDialog, setShowFootnoteDialog] = useState(false)
  const [showRevealFormatting, setShowRevealFormatting] = useState(false)
  const [showRecipients, setShowRecipients] = useState(false)
  const [showFilterRecipients, setShowFilterRecipients] = useState(false)
  const [showFindRecipient, setShowFindRecipient] = useState(false)
  const [showProperties, setShowProperties] = useState(false)
  const [showRename, setShowRename] = useState(false)
  const [showBordersShading, setShowBordersShading] = useState(false)
  const [showFontSubstitution, setShowFontSubstitution] = useState(false)
  const [mergeRule, setMergeRule] = useState<MergeRule | null>(null)
  const [showNumber, setShowNumber] = useState(false)
  const [showSort, setShowSort] = useState(false)
  const [showTextDirection, setShowTextDirection] = useState(false)
  const [showAltText, setShowAltText] = useState(false)
  const [showLineNumbers, setShowLineNumbers] = useState(false)
  const [showReduceFileSize, setShowReduceFileSize] = useState(false)
  const [reduceSelection, setReduceSelection] = useState<string[]>([])
  const [showTemplateGallery, setShowTemplateGallery] = useState(false)
  const [insertFileRange, setInsertFileRange] = useState<{
    fileName: string
    bookmarks: string[]
    answer: (options: { range: string | null; link: boolean } | undefined) => void
  } | null>(null)
  const [insertPictureOptions, setInsertPictureOptions] = useState<{
    fileName: string
    answer: (options: { link: boolean } | undefined) => void
  } | null>(null)
  const [showLinks, setShowLinks] = useState(false)
  const [showParagraphSpacing, setShowParagraphSpacing] = useState(false)
  const [showSizePosition, setShowSizePosition] = useState(false)
  // Word's Focus: the page alone, still editable; Esc brings the window back
  const [focusMode, setFocusMode] = useState(false)
  useEffect(() => {
    if (!focusMode) return
    const onKey = (e: KeyboardEvent) => {
      // an open dialog takes the Escape for itself
      if (e.key === 'Escape' && !isModalOpen()) setFocusMode(false)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [focusMode])
  const [propertyChanges, setPropertyChanges] = useState<PropertyChanges | null>(null)
  const [showInsertField, setShowInsertField] = useState(false)
  const [pasteSpecialTarget, setPasteSpecialTarget] = useState<Editor | null>(null)
  const [tabsTarget, setTabsTarget] = useState<Editor | null>(null)
  const [fitTextTarget, setFitTextTarget] = useState<Editor | null>(null)
  const [eaLayoutDialog, setEaLayoutDialog] = useState<{
    editor: Editor
    kind: 'combine' | 'vert'
    text: string
  } | null>(null)
  const [textEffectsTarget, setTextEffectsTarget] = useState<Editor | null>(null)
  const [languageTarget, setLanguageTarget] = useState<Editor | null>(null)
  const [markCitationAt, setMarkCitationAt] = useState<{
    text: string
    from: number
    at: number
  } | null>(null)
  const [markEntryAt, setMarkEntryAt] = useState<{ text: string; at: number } | null>(null)
  const [markTocAt, setMarkTocAt] = useState<{ text: string; at: number } | null>(null)
  const [autoText, setAutoText] = useState<{
    mode: 'new' | 'insert'
    suggestedName: string
    entries: AutoTextEntry[]
  } | null>(null)
  const [eqLayoutDialog, setEqLayoutDialog] = useState<{
    editor: Editor
    kind: EqLayoutKind
    target: EqLayoutTarget
  } | null>(null)
  const [phoneticGuide, setPhoneticGuide] = useState<{ editor: Editor; target: RubyTarget } | null>(
    null,
  )
  const [pictureDialog, setPictureDialog] = useState<{
    kind: PictureDialogKind
    source: PictureEditSource
  } | null>(null)
  const [eqEditTarget, setEqEditTarget] = useState<MathEditTarget | null>(null)
  const [ctxMenu, setCtxMenu] = useState<ContextMenuState | null>(null)
  const ctxSeq = useRef(0)
  useEffect(() => {
    window.desktop.armContextMenu?.()
    return window.desktop.onContextMenuRequest?.((req) => {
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
  useEffect(() => window.desktop.onViewImage?.((src) => setViewImage(src)), [])
  const saveImageAs = useCallback((src: string) => void window.desktop.saveImageAs(src), [])
  const [showFontDialog, setShowFontDialog] = useState(false)
  const [showParaDialog, setShowParaDialog] = useState(false)
  /** the span the reader is naming to withhold it from the model */
  const [redactTarget, setRedactTarget] = useState<{
    from: number
    to: number
    selection: string
    usedLabels: string[]
    storedLabel: string | null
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
  /** the default paragraph style's spacing: what was set in this session, else what the file says */
  const defaultStyleSpacing = () => {
    const styles = ribbonStylesRef.current
    const styleId = defaultParagraphStyleId(styles) ?? 'Normal'
    const pending = styleUpserts[styleId]?.pPr
    const info = styles?.get(styleId)?.display
    return {
      before: pending?.spaceBeforeTwips ?? info?.spaceBeforeTwips,
      after: pending?.spaceAfterTwips ?? info?.spaceAfterTwips,
      line: pending?.lineSpacing ?? info?.lineSpacing,
      // a pending spacing is always a multiple; the file's may be an exact height
      multiple: pending?.lineSpacing != null || (info?.lineRule ?? 'auto') === 'auto',
    }
  }
  const defaultParagraphSpacing = () => {
    const { before, after, line, multiple } = defaultStyleSpacing()
    return { beforeTwips: before ?? 0, afterTwips: after ?? 0, line: multiple && line ? line : 1 }
  }
  // the last section's first-page choice is the live toggle; an earlier section's is what the file says
  const activeTitlePg =
    activeSection >= sections.length - 1 ? titlePg : (sections[activeSection]?.titlePg ?? false)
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
  const zoteroSessionGenerationRef = useRef<number | null>(null)
  const editor = useEditor({
    extensions: editorExtensions,
    // Nothing subscribes to Tiptap's delete event. Computing it replays every
    // edit and compares all changed ranges against one another after Replace All.
    enableCoreExtensions: { delete: false },
    content: { type: 'doc', content: [{ type: 'docParagraph' }] },
    editorProps: {
      // Word checks spelling as you type by default; user toggle in Review → Spelling.
      // useEditor re-applies these options on every render, so the value must
      // be the effective one or a re-render undoes the large-document override
      attributes: { class: 'doc-page', spellcheck: 'false' },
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
        // payload goes down the plain-text lane, formatting like typing.
        // Paste and Match Style (⌥⇧⌘V / Ctrl+Shift+V) joins it: the clipboard's
        // text goes in literally whatever flavors the event carries, never
        // through the Markdown lane below (genoffice#2856). Both flags are one-shot and
        // consumed before deciding, so an armed match-style can't leak into a
        // later plain Cmd+V.
        const matchStyle = takePlainPaste()
        if (matchStyle || takeTextReroute()) {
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
        let ownRunPicture = false
        if (html) {
          try {
            const imgDom = new window.DOMParser().parseFromString(html, 'text/html')
            htmlImgSrcs = [...imgDom.querySelectorAll('img')]
              .map((img) => img.getAttribute('src') ?? '')
              .filter(Boolean)
            htmlHasText = (imgDom.body.textContent ?? '').trim().length > 0
            ownRunPicture = [...imgDom.querySelectorAll('img[data-image-meta]')].some(
              (img) => pastedRunPictureAttrs(img as HTMLElement) !== false,
            )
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
              let content = editorRef.current
                ? pastedMathBookmarks(parsed.content, editorRef.current)
                : parsed.content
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
        // a copied picture of a line of text also rides as a bitmap: its markup pastes it back in the line
        if (imageFile && !ownRunPicture && (!text.trim() || imageOnlyHtml)) {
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
              const fetched = await window.desktop.fetchImage(src)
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
  useEffect(() => {
    if (editor) setMathClipboardDocument(editor, fileBlocks)
  }, [editor, fileBlocks])
  useEffect(() => {
    saveTrackChangesOptions(tcOptions)
    trackChangesOptionsState.current = tcOptions
    if (!editor) return
    editor.storage.trackChanges.trackMoves = tcOptions.trackMoves
    editor.storage.trackChanges.trackFormatting = tcOptions.trackFormatting
    editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false))
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [tcOptions, editor])

  // every header/footer consumer (strips, gaps, heights, preview, AI, save) reads
  // through one resolver, so pending edits, Link to Previous and inheritance agree
  // the section list as Word sees it right now: a deleted break paragraph merges its
  // section into the next, pending breaks are already in `sections`. Derived from the
  // document itself (not the paint-time measurement), so a strip edit lands in the right
  // slot even before the canvas has re-measured
  const hfSectionsMemoRef = useRef<SectionInfo[] | null>(null)
  const hfSections = useMemo(() => {
    if (!editor || sections.length <= 1) return sections
    const present: Array<{ docxIndex: number }> = []
    editor.state.doc.forEach((node) => {
      const di = node.attrs?.docxIndex
      if (typeof di === 'number') present.push({ docxIndex: di })
    })
    const next = liveSections(sections, present as BlockBox[], undefined, delSectBreaks)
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
  }, [editor, sections, delSectBreaks, docVersion])
  const hfState = useMemo<HfSectionState>(
    () => ({
      sections: hfSections,
      edits: sectionHfEdits,
      links: hfLinks,
      docStrips: { header, footer, variants: hfVariants },
      parsed: hfParsed,
    }),
    [hfSections, sectionHfEdits, hfLinks, header, footer, hfVariants, hfParsed],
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
  // the header/footer value is rebuilt from the parsed part on every lookup:
  // keep the reference while its fields stay shallow-equal, so an unrelated
  // render (typing) does not re-render the memoized ribbon
  const shownHeaderRaw = hfValueAt(0, 'header', headerAreaView)
  const shownHeaderRef = useRef(shownHeaderRaw)
  if (
    shownHeaderRaw !== shownHeaderRef.current &&
    !(
      shownHeaderRaw &&
      shownHeaderRef.current &&
      shallowEqual(shownHeaderRaw, shownHeaderRef.current)
    )
  )
    shownHeaderRef.current = shownHeaderRaw
  const shownHeader = shownHeaderRef.current
  const shownFooterRaw = hfValueAt(lastSectionIdx, 'footer', footerAreaView)
  const shownFooterRef = useRef(shownFooterRaw)
  if (
    shownFooterRaw !== shownFooterRef.current &&
    !(
      shownFooterRaw &&
      shownFooterRef.current &&
      shallowEqual(shownFooterRaw, shownFooterRef.current)
    )
  )
    shownFooterRef.current = shownFooterRaw
  const shownFooter = shownFooterRef.current
  /** images of the strip an edge area shows (logos etc., display-only; floating shapes render separately) */
  const hfImagesOf = (kind: 'header' | 'footer') =>
    hfResolveAt(
      kind === 'header' ? 0 : lastSectionIdx,
      kind,
      kind === 'header' ? headerAreaView : footerAreaView,
    ).images?.filter((img) => !img.floating)
  /** those, and the floating ones the strip's lines keep off (hfStripImages) */
  const hfStripImagesOf = (kind: 'header' | 'footer') =>
    hfStripImages(
      hfResolveAt(
        kind === 'header' ? 0 : lastSectionIdx,
        kind,
        kind === 'header' ? headerAreaView : footerAreaView,
      ).images,
    )?.filter((img) => !hfImageHangsOnPara(img))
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
    setSectionHfEdits((m) => ({ ...m, [target.key]: hfTextCommit(m[target.key], next) }))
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
  const hfLinkRows = useMemo(() => hfPictureLinkRows(hfState), [hfState])
  // the strips as the last change left them: several rows are changed between two renders
  const sectionHfEditsRef = useRef(sectionHfEdits)
  const hfEditsRendered = useRef(sectionHfEdits)
  // a render that still holds the state from before a change must not take the change back
  if (hfEditsRendered.current !== sectionHfEdits) {
    hfEditsRendered.current = sectionHfEdits
    sectionHfEditsRef.current = sectionHfEdits
  }
  /** a change Edit > Links made to a strip, undone like one to a link of the text; false when no part takes it */
  const commitHfLinkChange = (
    change: (state: typeof hfState) => Pick<typeof hfState, 'edits'> | null,
    join?: boolean,
    field?: HfFieldChange,
  ): boolean => {
    const before = sectionHfEditsRef.current
    const after = change({ ...hfState, edits: before })?.edits
    if (!after || !editor) return false
    sectionHfEditsRef.current = after
    setSectionHfEdits(after)
    const made = { era: hfState.parsed ?? null, ...(field ? { field } : {}) }
    recordHfEdit(editor, hfEditSwaps(before, after, made), join === true)
    return true
  }
  const commitHfPictureLink: HfLinkHost['set'] = (row, change, join) =>
    commitHfLinkChange((state) => withHfPictureLink(state, row, change), join)
  /** where the picture of a strip under `at` leads, as the strip stands now */
  const hfPictureAsShown = (at: HfFloatPick['target']) =>
    hfResolveAt(at.section, at.kind, at.variant).images?.find(
      (img) => img.hlinkDrawing === at.drawing,
    )
  // Insert Link on the selected picture of a header or footer that is no part of
  // its text: the link is the picture's own and one step of the document's history
  const hfPictureAsShownRef = useRef(hfPictureAsShown)
  hfPictureAsShownRef.current = hfPictureAsShown
  const hfPictureLinkRef = useRef<() => PictureLinkTarget | null>(() => null)
  hfPictureLinkRef.current = () => {
    const at = hfPictureRef.current?.target
    const image = at && editor ? hfPictureAsShown(at) : undefined
    if (!at || !editor || !image) return null
    return {
      // the focus goes back to the strip being edited
      editor: hfEditorRef.current?.editor ?? editor,
      pos: -1,
      inline: false,
      link: image.hlink ?? null,
      strip: {
        set: (link, join) =>
          !readMode &&
          !isProtected &&
          commitHfLinkChange(
            (state) =>
              withHfPictureHyperlink(state, at.section, at.kind, at.variant, at.drawing, link),
            join,
          ),
      },
    }
  }
  useEffect(() => {
    setStripPictureLinkSource(() => hfPictureLinkRef.current())
    return () => setStripPictureLinkSource(null)
  }, [])
  /** the INCLUDETEXT / LINK fields of the headers, footers and notes, for Edit > Links */
  const partFieldLinks = useMemo(
    () => [
      ...hfFieldLinkRows(hfState).flatMap((row) => partFieldLink(row, { in: 'hf', row }) ?? []),
      ...noteFieldLinks('footnote', footnotes),
      ...noteFieldLinks('endnote', endnotes),
    ],
    [hfState, footnotes, endnotes],
  )
  const commitPartFieldLink: PartLinkHost['set'] = (link, change, join) => {
    if (link.type !== 'blockField' || !link.part) return false
    const { part } = link
    if (part.in === 'hf') {
      const { row } = part
      const becomes = change.broken
        ? null
        : { instr: change.instr ?? row.instr, locked: change.locked ?? row.locked }
      return commitHfLinkChange((state) => withHfFieldLink(state, row, change), join, {
        row,
        was: { instr: row.instr, locked: row.locked },
        becomes,
      })
    }
    const setList = part.kind === 'footnote' ? setFootnotes : setEndnotes
    setList((list) =>
      list.map((note) =>
        note.id === part.id
          ? {
              ...note,
              linkFieldEdits: {
                ...note.linkFieldEdits,
                [link.index]: { ...note.linkFieldEdits?.[link.index], ...change },
              },
            }
          : note,
      ),
    )
    setNotesDirty(true)
    return true
  }
  const replayHfEdits = (swaps: HfEditSwap[]) => {
    const strips = { ...hfStateRef.current, edits: sectionHfEditsRef.current }
    sectionHfEditsRef.current = replayHfEditSwaps(strips, swaps)
    setSectionHfEdits(sectionHfEditsRef.current)
  }
  const replayHfEditsRef = useRef(replayHfEdits)
  replayHfEditsRef.current = replayHfEdits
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
    armPageSetupUndo()
    const next = { ...cur, [kind === 'header' ? 'headerDist' : 'footerDist']: twips }
    if (saved >= 0) editSectionSettings((_s, i) => (i === saved ? next : null))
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
    void window.desktop.getRecentFiles().then(setRecent)
    const loadSettings = () => void window.desktop.getAiSettings().then(setSettings)
    loadSettings()
    return window.desktop.onAiSettingsChanged?.(loadSettings)
  }, [])

  useEffect(() => {
    rememberAiPanelOpen('aidocs.showAi', showAi)
  }, [showAi])

  useEffect(() => {
    saveLeftPane(leftPane)
  }, [leftPane])

  // Ignore Once is remembered for the document it was said in
  useEffect(() => {
    if (editor) resetIgnoredGrammar(editor)
    forgetStoryGrammar()
  }, [editor, aiPanelKey])
  useEffect(() => {
    if (editor) setGrammarHiddenEverywhere(hideGrammar)
  }, [editor, hideGrammar])
  // bumped by the context menu after Add to Dictionary / a language change:
  // the words on the page are looked up again
  const [respellNonce, setRespellNonce] = useState(0)
  const respellNonceSeen = useRef(0)
  const respell = useCallback(
    () => void requestAnimationFrame(() => setRespellNonce((n) => n + 1)),
    [],
  )
  useEffect(() => window.desktop.onSpellDictionaryReady?.(respell), [respell])
  /** the headers and footers standing on the pages without an editor, in page order */
  const closedHfCopies = (): ClosedStoryCopy[] => {
    const pm = editor?.view.dom
    const wrap = pm?.closest('.page-wrap')
    if (!pm || !wrap) return []
    const state = hfStateRef.current
    const parts = new Map<string, Pick<ClosedStoryCopy, 'doc' | 'key'>>()
    const copy = (el: HTMLElement, si: number, kind: 'header' | 'footer', variant: HfView) => {
      const id = `${si}:${kind}:${variant}`
      let part = parts.get(id)
      if (!part) {
        part = {
          doc: hfStoryDoc(resolveHf(state, si, kind, variant).value),
          key: hfCommitTarget(state, si, kind, variant)?.key,
        }
        parts.set(id, part)
      }
      return { el, ...part }
    }
    const closed = (el: HTMLElement) => !el.classList.contains('page-hf-editing')
    const edges = [...wrap.querySelectorAll<HTMLElement>(':scope > .page-hf')].filter(closed)
    const gaps = [...pm.querySelectorAll<HTMLElement>('.page-gap-hf[data-hf-kind]')].filter(closed)
    return [
      ...edges
        .filter((el) => el.classList.contains('page-hf-header'))
        .map((el) => copy(el, 0, 'header', headerAreaView)),
      ...gaps.map((el) =>
        copy(
          el,
          Number(el.dataset.hfSection ?? 0),
          el.dataset.hfKind === 'footer' ? 'footer' : 'header',
          (el.dataset.hfVariant as HfView | undefined) ?? 'default',
        ),
      ),
      ...edges
        .filter((el) => el.classList.contains('page-hf-footer'))
        .map((el) => copy(el, lastSectionIdx, 'footer', footerAreaView)),
    ]
  }
  const closedHfCopiesRef = useRef(closedHfCopies)
  closedHfCopiesRef.current = closedHfCopies
  const closedSpellRef = useRef<ReturnType<typeof closedStorySpelling> | null>(null)
  useEffect(() => {
    const marks = closedStorySpelling({ copies: () => closedHfCopiesRef.current() })
    closedSpellRef.current = marks
    return () => {
      closedSpellRef.current = null
      marks.destroy()
    }
  }, [])
  // the red lines are drawn by the page itself (spell-marks), not by the browser:
  // its markers only appear beside typing, so text that came with a file had none
  useEffect(() => {
    localStorage.setItem(SPELLCHECK_KEY, spellcheck ? '1' : '0')
    setSpellMarksActive(editor, spellcheckActive)
    // a header or footer open for editing draws its own lines by the same switch
    const story = hfEditorRef.current?.editor
    if (story) setSpellMarksActive(story, spellcheckActive)
    const boxes = textboxEditorsIn(document).map((box) => box.editor)
    setBoxSpellMarks(boxes, spellcheckActive)
    closedSpellRef.current?.setActive(spellcheckActive)
    if (respellNonce !== respellNonceSeen.current) {
      refreshSpellMarks(editor, ...(story ? [story] : []), ...boxes)
      closedSpellRef.current?.refresh()
    }
    respellNonceSeen.current = respellNonce
  }, [editor, spellcheck, spellcheckActive, respellNonce])
  // a part that closes hands over its Ignore Once words, and its strip shows its text again
  useEffect(() => {
    closedSpellRef.current?.refresh()
  }, [hfEditing])
  useEffect(() => {
    closedSpellRef.current?.later()
  }, [hfState, headerAreaView, footerAreaView, pageInfo.total, viewMode])

  // Ctrl/⌘+wheel zoom: Chromium delivers a trackpad pinch as ctrlKey wheel
  // events with small fractional deltas (kept continuous), while a mouse notch
  // steps ten percentage points. Must be non-passive to preventDefault.
  // The viewport point under the cursor is stashed for the zoom layout effect
  // below so the content there stays put (public #238); set only when the zoom
  // actually changes, else a clamped tick would leave a stale anchor behind.
  // the anchor names the zoom value it was taken for: the canvas follows the
  // target after ZOOM_CANVAS_APPLY_MS, and only that value may use it (a later
  // programmatic zoom anchors at the viewport center)
  const zoomAnchorRef = useRef<{ zoom: number; vx: number; vy: number } | null>(null)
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
        if (next !== z) zoomAnchorRef.current = anchor ? { ...anchor, zoom: next } : null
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
    writeLocked ||
    editRestriction === 'readOnly' ||
    editRestriction === 'forms' ||
    editRestriction === 'comments'
  /** protected for forms with a section left open (w:formProt off): the editor takes edits there */
  const formsOpen =
    !writeLocked &&
    editRestriction === 'forms' &&
    sections.some((s) => s.settings.formProt === false)
  /** the body takes no edit anywhere */
  const bodyLocked = isProtected && !formsOpen
  /** comments restriction: body read-only but adding comments stays allowed */
  const commentsAllowed = !writeLocked && editRestriction === 'comments'
  /**
   * Read-only protection with regions open to everyone (Word's editing
   * exceptions, w:permStart w:edGrp="everyone"): those regions stay editable
   * and highlighted, the rest of the body stays locked (PermRegionsExtension).
   */
  const permRegionsActive = useMemo(
    () =>
      !writeLocked &&
      editRestriction === 'readOnly' &&
      !!doc?.parsed.blocks.some(
        (block) =>
          block.permEditable === true ||
          !!block.table?.rows.some((row) => row.some((cell) => cell.permEditable === true)),
      ),
    [writeLocked, editRestriction, doc],
  )
  /** trackedChanges restriction: editing allowed, revision recording forced on */
  const trackChangesForced = !writeLocked && editRestriction === 'trackedChanges'

  // the trackedChanges restriction keeps the recorder on (the ribbon toggle is disabled)
  useEffect(() => {
    if (trackChangesForced && !trackChanges) setTrackChanges(true)
  }, [trackChangesForced, trackChanges])

  useEffect(() => (editor ? onEditableChange(editor, forceRender) : undefined), [editor])

  // Read Mode / Protect Document: the document becomes read-only; Esc leaves Read Mode.
  // A phased open stays editable (the append boundary is guarded by
  // StreamingTailGuardExtension; saves wait for the full content).
  useEffect(() => {
    if (!editor) return
    setEditorEditable(editor, !readMode && (!bodyLocked || permRegionsActive))
    setPermRegionsEnabled(editor, !readMode && permRegionsActive)
    if (!readMode) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !isModalOpen()) setReadMode(false)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [editor, readMode, bodyLocked, permRegionsActive])

  // forms protection section by section: the guard refuses edits in the protected ones
  useEffect(() => {
    if (!editor) return
    const guard = editor.storage.sectionEditGuard
    guard.sections = sections
    guard.locked = formsOpen ? sections.map((s) => s.settings.formProt !== false) : null
    guard.onBlocked = () => setStatus(t('appProtectSectionLocked'))
  }, [editor, sections, formsOpen])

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

  // heading folds stop at a section's last paragraph, and their triangles run the command
  useEffect(() => {
    if (!editor) return
    const storage = editor.storage.headingCollapse
    storage.sectionEnds = new Set(sections.slice(0, -1).map((s) => s.lastBlockIndex))
    storage.onToggle = (pos, collapse) =>
      runCommand('heading-collapse', `${collapse ? 'collapse' : 'expand'}@${pos}`)
    storage.labels = { expand: t('appHeadingExpand'), collapse: t('appHeadingCollapse') }
    if (headingCollapseKey.getState(editor.state)?.collapsed.length)
      editor.view.dispatch(
        editor.state.tr
          .setMeta(headingCollapseKey, { refresh: true })
          .setMeta('addToHistory', false),
      )
  }, [editor, sections, lang, runCommand])

  // story view (View ▸ Story View): the plugin draws the margin markers and
  // keeps typed text off the document's hidden formatting, only while the view
  // mode is story; Focus dims everything but the caret's sentence, inside the
  // view only
  useEffect(() => {
    if (!editor) return
    editor.commands.setStoryViewActive(viewMode === 'story')
    editor.commands.setStoryViewFocus(storyFocus && viewMode === 'story')
  }, [editor, viewMode, storyFocus])

  // entering Story View records the view it came from, so Leave Story (and Esc)
  // returns the document to where it was
  const viewBeforeStoryRef = useRef<ViewMode>('print')
  useEffect(() => {
    if (viewMode === 'story') {
      if (viewBeforeStoryRef.current !== 'story') setStoryReturnView(viewBeforeStoryRef.current)
      viewBeforeStoryRef.current = 'story'
    } else {
      viewBeforeStoryRef.current = viewMode
    }
  }, [viewMode])

  // Backstop for paths that bypass the view buttons (read-only opens land in read mode)
  useEffect(() => {
    if (readMode && viewMode !== 'print') setViewMode('print')
  }, [readMode, viewMode])

  // the preview reads the canvas as pages: Draft gives way in the render that mounts it
  const draftBreaksRef = useRef<HTMLDivElement>(null)
  const draftHeldRef = useRef(false)
  const viewModeRef = useRef(viewMode)
  viewModeRef.current = viewMode
  // the header or footer is done: Draft comes back, unless another view was picked meanwhile
  const hfWasOpenRef = useRef(false)
  useEffect(() => {
    if (hfEditing) {
      hfWasOpenRef.current = true
      return
    }
    if (!hfWasOpenRef.current) return
    hfWasOpenRef.current = false
    if (!draftAwaitsHfRef.current) return
    draftAwaitsHfRef.current = false
    if (viewModeRef.current === 'print') setViewMode('draft')
  }, [hfEditing])
  const showPreview = useCallback((show: boolean) => {
    if (show && viewModeRef.current === 'draft') {
      draftHeldRef.current = true
      setViewMode('print')
    }
    setShowPagePreview(show)
  }, [])
  useEffect(() => {
    if (showPagePreview || !draftHeldRef.current) return
    draftHeldRef.current = false
    if (viewMode === 'print') setViewMode('draft')
  }, [showPagePreview, viewMode])

  // window title follows the document, so the OS window list and Switch Window show file names
  useEffect(() => {
    document.title = doc ? doc.fileName : 'GenOffice Docs'
  }, [doc])

  useEffect(() => window.desktop.onTeardown?.(() => setTornDown(true)), [])

  /** performance.now() of the last finished pagination pass: the recovery
   *  copy yields to an edit cascade (RECOVERY_PASS_QUIET_MS) */
  const lastPaginationPassAtRef = useRef(0)
  // Crash-recovery copy: while the document is dirty, push a serialized
  // copy to the main process every 30s; a normal save (or discarding on close) removes
  // it, and reopening the file offers Restore/Discard when a newer copy exists.
  useEffect(() => {
    if (tornDown) return
    // serializing blocks the page: between the user's inputs, not on top of them
    const composingNow = () => {
      const view = fileCtxRef.current.editor?.view
      return !!view && view.composing
    }
    let cancelWait = () => {}
    // consecutive ticks deferred by a running cascade: two may yield, the third
    // still writes the copy (continuous typing must not postpone it forever)
    let yielded = 0
    const timer = window.setInterval(() => {
      cancelWait()
      cancelWait = runWhenInputIdle(
        () => {
          // still composing after the longest wait: the next tick takes it
          if (composingNow()) return
          // an edit cascade (pagination passes) runs in the same window:
          // serializing on top of it is what blocks the page for ~0.7 s — the
          // copy goes on the next tick instead
          if (
            performance.now() - lastPaginationPassAtRef.current < RECOVERY_PASS_QUIET_MS &&
            yielded < 2
          ) {
            yielded++
            return
          }
          yielded = 0
          // probe-visible timing (GOAL 24n): the serialization blocks the
          // page for seconds on a large document and the 30 s tick can land
          // on top of an edit cascade — __recoveryLog attributes that work
          const tRec = performance.now()
          const w = window as unknown as { __recoveryLog?: Array<{ t: number; ms: number }> }
          if (!w.__recoveryLog) w.__recoveryLog = []
          const done = () => {
            w.__recoveryLog!.push({
              t: Math.round(tRec),
              ms: Math.round(performance.now() - tRec),
            })
            if (w.__recoveryLog!.length > 50)
              w.__recoveryLog!.splice(0, w.__recoveryLog!.length - 50)
          }
          void writeRecoveryCopyImpl(fileCtxRef.current).then(done, done)
        },
        { busy: composingNow },
      )
    }, 30_000)
    return () => {
      window.clearInterval(timer)
      cancelWait()
    }
  }, [tornDown])

  // MCP bridge: let an external agent drive this visible editor. Commands arrive
  // from the shell main process and run against the live ctx (refs refresh per render).
  useEffect(() => {
    if (tornDown || !editor) return
    return installMcpBridge({
      getCtx: () => fileCtxRef.current,
      insertPictureAtSelection: (target, dataUrl) => insertImageFromDataUrl(target, dataUrl),
    })
  }, [tornDown, editor])

  // Recompute the document-level line-height factor while editing:
  // docStyleCss decides it once at parse time, so typing CJK into a blank document
  // kept the Western factor until save/reopen (whole page ~8% shorter than the file).
  useEffect(() => {
    setLiveDocCjk(null)
    liveDocCjkRef.current = null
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
      liveDocCjkRef.current = has
      setLiveDocCjk(has)
    }
    let timer = 0
    // the whole-document scan only runs when the answer could have flipped:
    // CJK text arriving, content being deleted (the last of it could go), or
    // an unknown step kind. A rescan after every pause made long documents
    // lag (issue #2781); the fast paths answer from the touched text alone.
    const onUpdate = ({
      transaction,
      appendedTransactions,
    }: {
      transaction: Transaction
      appendedTransactions: Transaction[]
    }) => {
      window.clearTimeout(timer)
      const batch = [transaction, ...appendedTransactions]
      if (batch.some((tr) => textHasCjk(touchedText(tr) ?? ''))) {
        liveDocCjkRef.current = true
        setLiveDocCjk(true)
        return
      }
      if (liveDocCjkRef.current === true && !batch.some(deletedAnything)) return
      if (liveDocCjkRef.current === false && batch.every((tr) => touchedText(tr) !== null)) return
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
    if (!splitView || !editor) return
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
  const [exportLocksPreview, setExportLocksPreview] = useState(false)
  // the dialog auto-opened the pagination preview: close it again with the dialog
  const printAutoOpenedPreviewRef = useRef(false)

  /** App state bundle for the extracted file actions (file-actions.ts); refreshed every render. */
  const fileCtxRef = useRef<FileActionContext>(null as unknown as FileActionContext)
  const seenAliasSeqRef = useRef(0)
  // style-pane previews patch the parsed styles; a font-settle rebuild must keep them
  const liveStylesRef = useRef<{
    parsed: ParsedDocFull
    styles: Map<string, StyleInfo>
    theme?: Pick<ParsedDocFull, 'docDefaults' | 'themeFonts' | 'themeColors'>
  } | null>(null)
  const liveParsed = useCallback((parsed: ParsedDocFull): ParsedDocFull => {
    const live = liveStylesRef.current
    return live?.parsed === parsed ? { ...parsed, styles: live.styles, ...live.theme } : parsed
  }, [])
  fileCtxRef.current = {
    editor,
    doc,
    resetCommentUndoStore,
    dirtyRef,
    saveInFlightRef,
    saveIncompleteRef,
    pendingMixedExportRef,
    bumpPendingExportTick: () => setPendingExportTick((n) => n + 1),
    printAutoOpenedPreviewRef,
    setShowPrintDialog,
    setStatus,
    setRecent,
    setShowAi,
    setDoc,
    setAiPanelKey,
    setDocCss,
    setDocLoading,
    setReadMode,
    setLargeDocSpellOff,
    setShowPagePreview: showPreview,
    section,
    sectionDirty,
    sections,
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
    propertyChanges,
    setPropertyChanges,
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
    pageSource: (settle) => {
      // as Update Field does: the pass that is due, and the one its own writes ask for
      if (settle) for (let i = 0; i < 2 && !pageSourceRef.current(); i++) layoutNow()
      const pages = pageSourceRef.current()
      return (
        pages && {
          ...pages,
          words: {
            above: t('ribbonCrossRefAbove'),
            below: t('ribbonCrossRefBelow'),
            onPage: (n) => t('ribbonCrossRefOnPage', { n }),
          },
        }
      )
    },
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
    hideGrammar,
    hideGrammarDirty,
    setHideGrammar,
    setHideGrammarDirty,
    autoHyphenation,
    autoHyphenationDirty,
    setAutoHyphenation,
    setAutoHyphenationDirty,
    hyphenationEdit,
    setHyphenationEdit,
    endManualHyphenation: () => {
      manualHyphenationRef.current = false
      setManualHyphenation(false)
    },
    defaultTabStopEdit,
    setDefaultTabStopEdit,
    gutterAtTopEdit,
    setGutterAtTopEdit,
    fontConversions,
    setFontConversions,
    spacingControlEdit,
    setSpacingControlEdit,
    trackMovesEdit,
    setTrackMovesEdit,
    strictKinsokuEdit,
    setStrictKinsokuEdit,
    kinsokuCustomEdit,
    setKinsokuCustomEdit,
    drawingGridEdit,
    setDrawingGridEdit,
    mathPrEdit,
    setMathPrEdit,
    notePropsEdit,
    setNotePropsEdit,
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
    docKeysDirty,
    setDocKeysDirty,
    citationStyle,
    setCitationStyle,
    zoteroDocumentData,
    zoteroDocumentDataDirty,
    setZoteroDocumentData,
    setZoteroDocumentDataDirty,
    themeFonts,
    themeFontsDirty,
    themeColors,
    themeColorsDirty,
    themeFormat,
    setThemeFormat,
    shownBlocks: () =>
      bodyThemeRef.current?.parsed === doc?.parsed ? bodyThemeRef.current!.shown.blocks : null,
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
    promptDocxPassword: (info) =>
      setDocPwdPrompt({
        path: info.path,
        name: info.name,
        template: info.template,
        value: '',
        errorKey: '',
        busy: false,
      }),
  }

  const loadFile = useCallback(async (result: OpenDocxResult) => {
    const outcome = await loadFileImpl(fileCtxRef.current, result)
    // a failed open with no document yet (boot, or the open that superseded the
    // boot open) must land on blank instead of the "Opening…" screen
    if (outcome === 'failed' && !fileCtxRef.current.doc) await newFileImpl(fileCtxRef.current)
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
      window.desktop.onRenamedDocx(({ oldPath, newPath }) => {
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
    // The shell holds the previous tab visible until this view has painted
    // its editor chrome, so dropping a .docx never flashes a blank white view.
    requestAnimationFrame(() => window.desktop.signalTabReady?.())
    const unsubscribe = window.desktop.onOpenDocx((result) => {
      void commitOpenedFile(result)
    })
    // With no pending file the window lands directly in the editor on a blank document
    // (the AI panel carries the generate-from-prompt flow). StrictMode runs the mount
    // effect twice but the pending queues can only be consumed once, so the consume
    // Promise lives in a ref and its result is processed only once.
    bootPendingRef.current ??= Promise.all([
      window.desktop.consumePendingOpenDocx(),
      // Still consume the one-shot new-blank flag so it doesn't leak into the next open
      window.desktop.consumeNewBlankDoc(),
      window.desktop.consumeAiDocContent(),
    ])
    void bootPendingRef.current
      .then(async ([pending, , aiContent]) => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        // A failed open (corrupt file etc.) falls back to a blank document —
        // otherwise the tab shows "Opening…" forever with only a status-bar
        // line explaining why (github.com/genspark-ai/genoffice issue #102).
        // 'password': the prompt is up; its cancel path lands on blank instead.
        const outcome = pending ? await loadFile(pending) : 'canceled'
        if (outcome === 'canceled') await resetFile()
        if (aiContent && !pending) {
          // fileCtxRef refreshes per render: wait until resetFile's setDoc landed
          for (let i = 0; i < 100 && !fileCtxRef.current.doc; i++) {
            await new Promise((resolve) => setTimeout(resolve, 20))
          }
          await applyAiDocContentImpl(fileCtxRef.current, aiContent)
        }
      })
      // Open failures also land on a blank document, or the tab stays at "Opening…" forever
      .catch(() => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        void resetFile().catch(() => {})
      })
    return unsubscribe
  }, [commitOpenedFile, editor, loadFile, resetFile])

  const openFile = useCallback(
    () =>
      runGuardedCandidate(
        () => window.desktop.confirmDocumentReplace(),
        () => window.desktop.openDocx(),
        commitOpenedFile,
        replacesDocument,
      ),
    [commitOpenedFile],
  )

  /** `fromGallery` names a template of the templates folder; without it the user picks a file */
  const newFromTemplate = useCallback(
    (fromGallery?: string) =>
      runGuardedCandidate(
        () => window.desktop.confirmDocumentReplace(),
        () => window.desktop.openTemplate(fromGallery),
        commitOpenedFile,
        replacesDocument,
      ),
    [commitOpenedFile],
  )

  /** new document from the built-in blank template (AI can then generate into it) */
  const newFile = useCallback(
    () => runGuardedDocumentAction(() => window.desktop.confirmDocumentReplace(), resetFile),
    [resetFile],
  )

  const openRecent = useCallback(
    (path: string) =>
      runGuardedCandidate(
        () => window.desktop.confirmDocumentReplace(),
        () => window.desktop.openDocxPath(path),
        commitOpenedFile,
        replacesDocument,
      ),
    [commitOpenedFile],
  )

  /** decrypt-and-open retry loop for the password prompt (wrong password stays in the dialog) */
  const submitDocPwd = async () => {
    if (!docPwdPrompt || docPwdPrompt.busy || !docPwdPrompt.value) return
    setDocPwdPrompt({ ...docPwdPrompt, busy: true, errorKey: '' })
    const res = docPwdPrompt.template
      ? await window.desktop.openTemplateDecrypt(docPwdPrompt.value)
      : await window.desktop.openDocxDecrypt(docPwdPrompt.path, docPwdPrompt.value)
    if (res.ok) {
      // Open deferred the replace guard for the encrypted file (see
      // replacesDocument); it runs once, here, now that a real document exists.
      // Declining keeps both the prompt and the current document.
      if (!(await window.desktop.confirmDocumentReplace())) {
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
      const res = await window.desktop.setDocPassword(cur?.filePath ?? null, result.openPassword)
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
    const sectionsProtected = result.sectionsProtected
    if (sectionsProtected) {
      const patch = (settings: SectionSettings, i: number): SectionSettings | null =>
        (settings.formProt !== false) === sectionsProtected[i]
          ? null
          : { ...settings, formProt: sectionsProtected[i] ? undefined : false }
      const touched = sections.flatMap((s, i) => (patch(s.settings, i) ? [i] : []))
      editSectionSettings((s, i) => patch(s.settings, i))
      const last = sections.length - 1
      if (touched.includes(last) && section) {
        setSection(patch(section, last) ?? section)
        setSectionDirty(true)
      }
      const earlier = touched.filter((i) => i !== last)
      if (earlier.length > 0) setSectionsDirty((d) => [...new Set([...d, ...earlier])])
      if (touched.length > 0) {
        dirtyRef.current = true
        changed = true
      }
    }
    if (result.removePersonalInfo !== undefined) {
      setRemovePersonalInfo(result.removePersonalInfo)
      setRemovePersonalInfoDirty(true)
      dirtyRef.current = true
      changed = true
    }
    if (changed) setStatus(t('appProtectUpdated'))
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
    (saveAs: boolean, auto = false, commitMessage?: string) =>
      saveImpl(fileCtxRef.current, saveAs, auto, undefined, undefined, undefined, commitMessage),
    [],
  )

  // ---- Mailings: the data source and the merge ----

  /** the recipient list the user picked; null until they pick one */
  const [mergeSource, setMergeSource] = useState<MergeDataSource | null>(null)
  const [mergePanel, setMergePanel] = useState<{ mode: MergeOutputMode; pick: number } | null>(null)
  const [mergeRecordIndex, setMergeRecordIndex] = useState(0)
  const [mergeRange, setMergeRange] = useState<MergeRange>(MERGE_RANGE_ALL)
  /** rows of the list the user unticked, the conditions the rest must meet and their order */
  const [mergeExcluded, setMergeExcluded] = useState<ReadonlySet<number>>(() => new Set())
  const [mergeQuery, setMergeQuery] = useState<RecipientQuery>(EMPTY_RECIPIENT_QUERY)
  // a new list starts whole, at its first record; the old index may be past its end
  useEffect(() => {
    setMergeRecordIndex(0)
    setMergeRange(MERGE_RANGE_ALL)
    setMergeExcluded(new Set())
    setMergeQuery(EMPTY_RECIPIENT_QUERY)
  }, [mergeSource])
  /** the list as the preview and the merge take it */
  const mergeRecipients = useMemo(
    () =>
      mergeSource && {
        ...mergeSource,
        records: activeRecords(mergeSource.records, mergeExcluded, mergeQuery),
      },
    [mergeSource, mergeExcluded, mergeQuery],
  )
  const mergeRecipientCount = mergeRecipients?.records.length ?? 0
  // Merge All Windows has a window to bring back only while one stands outside the tab strip
  const [windowsDetached, setWindowsDetached] = useState(false)
  useEffect(() => {
    let live = true
    void window.desktop.detachedWindowCount?.().then((n) => live && setWindowsDetached(n > 0))
    const off = window.desktop.onDetachedWindowsChanged?.((n) => setWindowsDetached(n > 0))
    return () => {
      live = false
      off?.()
    }
  }, [])
  /** Preview Results: the merge fields show the current recipient instead of their names */
  const [mergePreview, setMergePreviewOn] = useState(false)
  const previewRecords = mergeRecipients?.records
  const previewRecord = (mergePreview && previewRecords?.[mergeRecordIndex]) || null
  /** what the Ask and Fill-in fields were answered since Preview Results was turned on */
  const [previewAnswers, setPreviewAnswers] = useState<ReadonlyMap<string, string>>(NO_ANSWERS)
  useEffect(() => {
    if (!mergePreview) setPreviewAnswers(NO_ANSWERS)
  }, [mergePreview])
  useEffect(() => {
    if (editor && !editor.isDestroyed)
      setMergePreview(editor, previewRecord, previewRecords, mergeRecordIndex, previewAnswers)
  }, [editor, previewRecord, previewRecords, mergeRecordIndex, previewAnswers])
  useEffect(
    () => setMergeRecordIndex((index) => Math.max(Math.min(index, mergeRecipientCount - 1), 0)),
    [mergeRecipientCount],
  )

  /** open the file dialog and read the recipient list the user chose */
  const pickMergeDataSource = useCallback(async () => {
    const result = await window.desktop.pickMergeDataSource()
    if (!result) return
    if (!result.ok) {
      setStatus(result.error)
      return
    }
    setMergeSource(result.source)
    setStatus(
      t('appMergeSourceLoaded', {
        name: result.source.name,
        n: result.source.records.length,
      }),
    )
  }, [])

  /** a question an Ask or Fill-in rule puts during the merge, and where its answer goes */
  const [mergeQuestion, setMergeQuestion] = useState<{
    prompt: MergePrompt
    total: number
    answer: (text: string) => void
  } | null>(null)

  // Preview Results puts the questions of the record it shows, each once while it stays on
  useEffect(() => {
    if (!editor || editor.isDestroyed || !previewRecord || !previewRecords) return
    const prompts = mergePreviewPrompts(
      editor.state,
      previewRecords,
      mergeRecordIndex,
      previewAnswers,
    )
    if (prompts.length === 0) return
    let live = true
    let asking: { prompt: MergePrompt; total: number; answer: (text: string) => void } | null = null
    void (async () => {
      const answers = new Map(previewAnswers)
      for (const prompt of prompts) {
        const text = await new Promise<string>((answer) => {
          asking = { prompt, total: previewRecords.length, answer }
          setMergeQuestion(asking)
        })
        if (!live) return
        answers.set(prompt.key, text)
      }
      setPreviewAnswers(answers)
    })()
    return () => {
      live = false
      // the preview went away or moved on under an open question: nobody is left to hear the answer
      const stale = asking
      setMergeQuestion((open) => (open === stale ? null : open))
    }
  }, [editor, previewRecord, previewRecords, mergeRecordIndex, previewAnswers])

  /** build the merged documents and write them where the user says */
  const mergeMailings = useCallback(
    async (request: MailMergeRequest): Promise<MailMergeResponse> => {
      try {
        const files = await buildMailMergeFiles(
          fileCtxRef.current,
          request,
          (prompt) =>
            new Promise<string>((answer) =>
              setMergeQuestion({
                prompt,
                total: (request.firstRecord ?? 1) + request.records.length - 1,
                answer,
              }),
            ),
        )
        if (files.length === 0) return { ok: false, error: t('appMergeNothingToWrite') }
        const written = await window.desktop.writeMergeOutput({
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
          setStatus(t('appMergeWritten', { n: written.count ?? files.length }))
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
    const proposed = await suggestedSaveAsName(fileCtxRef.current)
    if (!proposed) return
    await saveImpl(fileCtxRef.current, true, false, proposed)
  }, [])

  // inserting a section break needs one save for the new section to take effect; the
  // flag is consumed in the render after state commit, guaranteeing the save closure
  // sees the latest sectionsDirty/trailingStartType
  const pendingSectionSaveRef = useRef(false)
  // sections carried in by Insert > File are modelled only by the reload: a save that
  // raced further edits skipped it, so it is asked for again, a few times at most
  const carriedSectionRetriesRef = useRef(0)
  useEffect(() => {
    if (pendingSectionSaveRef.current && doc?.filePath) {
      pendingSectionSaveRef.current = false
      void save(false, true).then((saved) => {
        if (!saved || !saveIncompleteRef.current || carriedSectionRetriesRef.current <= 0) {
          carriedSectionRetriesRef.current = 0
          return
        }
        carriedSectionRetriesRef.current--
        pendingSectionSaveRef.current = true
        forceRender()
      })
    }
  })

  // an unsaved break undone or deleted takes its modelled section with it
  useEffect(() => {
    const live = editor && dropRemovedPendingSections(editor.state.doc, sections)
    if (!live) return
    const gone = new Set(live.dropped)
    const shift = (d: number[]) =>
      d.filter((i) => !gone.has(i)).map((i) => i - live.dropped.filter((g) => g < i).length)
    setSections(live.sections)
    setSectionsDirty(shift)
    setPgNumDirtySections(shift)
    // docVersion: the doc identity is what changes, and it is not a React value
  }, [editor, sections, docVersion])

  /** Layout-tab settings per section; one behind an unsaved break has them written into its break paragraph */
  const editSectionSettings = (
    settingsOf: (s: SectionInfo, i: number) => SectionSettings | null,
  ) => {
    const patched = editor
      ? rewritePendingSectPrs(editor, sections, (s, i) => {
          const next = settingsOf(s, i)
          return next && applySectionSettings(s.sectPrXml, next)
        })
      : sections
    setSections((prev) =>
      prev.map((s, i) => {
        const next = settingsOf(s, i)
        return next ? { ...s, settings: next, sectPrXml: patched[i]?.sectPrXml ?? s.sectPrXml } : s
      }),
    )
  }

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
    // a body without a w:sectPr: the properties it is read with, so a break has something to copy
    let xml = sec.sectPrXml || defaultSectPrXml(sec.settings)
    if (isLast ? sectionDirty : sectionsDirty.includes(idx)) {
      xml = applySectionSettings(xml, (isLast && section) || sec.settings)
      xml = applyTitlePg(xml, isLast ? titlePg : sec.titlePg)
    } else if (isLast && titlePgDirty) {
      xml = applyTitlePg(xml, titlePg)
    }
    if (isLast ? pgNumEdit !== null : pgNumDirtySections.includes(idx)) {
      const pg = isLast
        ? pgNumEdit
        : {
            fmt: sec.pageNumberFmt,
            start: sec.pageNumberStart,
            chapter: sec.pageNumberChapter ?? null,
          }
      xml = applyPageNumType(xml, pg?.fmt, pg?.start, pg?.chapter)
    }
    return xml
  }

  const insertSectionBreak = useCallback(
    (
      type: SectionInfo['startType'],
      afterBlockIndex?: number,
      // the AI tool's own section mirror (fresh between renders) and the sectPr copy it chose
      ai?: { sectPr: string; sections: SectionInfo[] },
      // the save that follows re-reads the file and empties the undo history
      saveNow = true,
    ): boolean => {
      if (!editor || !doc) return false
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
        defaultSectPrXml(section ?? sections[0]?.settings ?? DEFAULT_SECTION)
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
      editor
        .chain()
        .focus()
        .insertContentAt(pos, {
          type: 'docProtected',
          attrs: {
            blockType: 'passthrough',
            label: 'Section break paragraph',
            previewText: '',
            genXml,
          },
        })
        .run()
      // modelled now, not when the save re-reads the file: a save that races
      // further edits skips the reload, and a whole-document page setup would
      // miss the section. A ribbon break in a never-saved document stays out
      // of the model: it takes effect on the first save.
      const breakAfter =
        afterBlockIndex ?? ($head.depth > 0 ? $head.index(0) : pmDoc.childCount - 1)
      const created =
        target && (ai || doc.filePath)
          ? pendingSectionAt(pmDoc, target, breakAfter, sectPrCopy)
          : null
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
      if (created) {
        setSections((prev) => {
          const next = [...prev]
          next.splice(targetSection, 0, created)
          if (next[targetSection + 1]) {
            next[targetSection + 1] = {
              ...next[targetSection + 1]!,
              firstBlockIndex: created.lastBlockIndex + 1,
              startType: type,
            }
          }
          return next
        })
        const shift = (d: number[]) => d.map((i) => (i >= targetSection ? i + 1 : i))
        setSectionsDirty(shift)
        setPgNumDirtySections(shift)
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
        if (saveNow) pendingSectionSaveRef.current = true
        setStatus(t('appSectionBreakInserted', { type: labels[type] }))
      } else {
        setStatus(t('appSectionBreakPending'))
      }
      return created !== null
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
  // "This point forward" needs the section after the new break modelled at once: a saved
  // document, and a caret section that is not itself waiting behind an unsaved break
  const canApplyForward =
    !!doc?.filePath && sections.length > 0 && !sections[activeSection]?.pendingBreak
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
    renameStyle: (styleId, name) =>
      setStyleUpserts((prev) => ({
        ...prev,
        [styleId]: { ...(prev[styleId] ?? { styleId }), styleId, name },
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
  /** the library card the open define dialog customizes */
  const [listCard, setListCard] = useState<number | null>(null)
  /** the list style Bullets and Numbering opens on: one just added or modified */
  const [addedListStyle, setAddedListStyle] = useState<string | undefined>()
  /** the list style Modify Style is open on */
  const [modifiedListStyle, setModifiedListStyle] = useState<string | null>(null)
  const [listRecentsEpoch, setListRecentsEpoch] = useState(0)

  // Story View: Esc leaves, back to the view the document came in from. An
  // Escape meant for something else never claims the view (storyEscLeavesView):
  // the context menu, the comment popup and the dialogs close on their own
  // Escape instead, and so does an Escape inside the find panel.
  const [storyFontOpen, setStoryFontOpen] = useState(false)
  useEffect(() => {
    if (viewMode !== 'story') return
    const onKey = (e: KeyboardEvent) => {
      // the picker's Escape closes the picker first; the view's Escape still
      // needs the other overlays to have closed themselves
      if (storyFontOpen && storyEscLeavesView(e, false)) {
        setStoryFontOpen(false)
        return
      }
      if (
        !storyEscLeavesView(
          e,
          !!(showLinkModal || listDialog || ctxMenu || commentPopup || storyFontOpen),
        )
      )
        return
      setViewMode(storyReturnView)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [viewMode, showLinkModal, listDialog, ctxMenu, commentPopup, storyFontOpen, storyReturnView])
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
  const listStyles = useMemo(
    () =>
      listStyleEntries(
        doc?.parsed.listStyles,
        pendingNumbering.styleDefs,
        pendingNumbering.removedStyles,
        doc
          ? listStyleEdits(
              doc.parsed,
              pendingNumbering,
              new Map(
                Object.values(styleUpserts).flatMap((up) =>
                  up.name && !up.remove ? [[up.styleId, up.name] as const] : [],
                ),
              ),
            )
          : undefined,
      ),
    [doc, pendingNumbering, styleUpserts],
  )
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
      const kindAttr = levels[0]?.numFmt === 'bullet' ? 'bullet' : 'ordered'
      onSelectedParagraphs(editor, (c) => c.setNode('docListItem', { kind: kindAttr, numId, ilvl }))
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

  // a copy made in a saved document can be pasted elsewhere as a link to it
  useEffect(() => {
    if (!editor) return
    return offerCopiesAsLinkSource(editor, () => !!fileCtxRef.current.doc?.filePath)
  }, [editor])

  // what the document's own glossary part holds is offered beside this computer's entries
  const glossaryBytes = doc?.parsed.hasGlossary ? doc.parsed.internal.originalBytes : undefined
  useEffect(() => {
    docAutoTextRef.current = []
    setDocAutoText([])
    if (!glossaryBytes) return
    let alive = true
    void documentAutoText(glossaryBytes).then((entries) => {
      if (!alive) return
      docAutoTextRef.current = entries
      setDocAutoText(entries)
    })
    return () => {
      alive = false
    }
  }, [glossaryBytes])
  /** an entry goes in the way its place keeps it: pasted, or read from the glossary part */
  const insertAnyAutoText = useCallback(
    (entry: AutoTextEntry) => {
      if (!editor) return
      if (entry.from !== 'document') insertAutoText(editor, entry)
      else if (glossaryBytes)
        void insertDocumentAutoText(editor, glossaryBytes, entry.name, insertFileNotesRef.current())
    },
    [editor, glossaryBytes],
  )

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
      insertTable: (cols) => insertTableAt(editor, 1, cols, true),
      autoText: () => [...autoTextEntries(), ...docAutoTextRef.current],
      insertAutoText: insertAnyAutoText,
      openOptions: () => {
        setAutoTextList(autoTextEntries())
        setShowAutoCorrect(true)
      },
      defineStyle: (up) => defineStyleRef.current(up),
    }
    return () => {
      storage.hooks = null
    }
  }, [editor, allocateListNumId, createCustomListDef, insertAnyAutoText])

  // ---- Inline fields: insertion and F9 update (cached results recomputed locally) ----

  const fieldValue = useCallback(
    (instr: string, lang?: string): string => {
      const kw = instr.trim().split(/\s+/)[0]?.toUpperCase()
      const now = new Date()
      const picture = datePictureOf(instr)
      const dated = (text: string) => (wantsFullWidth(instr) ? toFullWidth(text) : text)
      switch (kw) {
        case 'DATE':
        case 'CREATEDATE':
        case 'SAVEDATE':
          return dated(
            picture
              ? formatDatePicture(now, picture, lang)
              : now.toLocaleDateString(lang ?? 'zh-CN'),
          )
        case 'TIME':
          return dated(
            picture
              ? formatDatePicture(now, picture, lang)
              : now.toLocaleTimeString(lang ?? 'zh-CN', { hour: '2-digit', minute: '2-digit' }),
          )
        case 'NUMPAGES':
          return formatFieldNumber(instr, pageInfo.total)
        case 'PAGE':
          return formatFieldNumber(instr, pageInfo.current)
        case 'FILENAME':
          return formatFieldText(
            instr,
            (/\\p\b/i.test(instr) ? doc?.filePath : null) ?? doc?.fileName ?? '',
          )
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

  const fieldValueRef = useRef(fieldValue)
  fieldValueRef.current = fieldValue

  const insertField = useCallback(
    (instr: string, lang?: string) => {
      if (!editor) return
      // a table of contents entry shows nothing: it is a marker, as an index entry is
      const entry = /^\s*TC\s+(\S[\s\S]*?)\s*$/i.exec(instr)?.[1]
      if (entry && !getActiveSubEditor()) {
        insertFieldMarks(editor, [
          { at: editor.state.selection.to, attrs: { term: '', tc: entry } },
        ])
        setStatus(t('appFieldInserted', { instr }))
        return
      }
      const value = fieldValue(instr, lang) || ' '
      // a caret in a header, footer or text box takes the field, as it takes typing
      const sub = getActiveSubEditor()
      const target = sub?.isEditable && sub.schema.marks.instrField ? sub : editor
      // a header or footer keeps page numbers live: its own field node, not a cached result
      const live = liveHfFieldOf(instr)
      if (live && target.schema.nodes.hfField) {
        insertHfField(target, live)
        setStatus(t('appFieldInserted', { instr }))
        return
      }
      target
        .chain()
        .focus()
        .insertContent({
          type: 'text',
          text: value,
          marks: [
            {
              type: 'instrField',
              attrs: RULE_FIELD_INSTR.test(instr)
                ? { instr, fieldId: nextFieldId(target.state.doc), fieldPart: 'single' }
                : // the page in view stands in until the layout gives the field its own
                  { instr, ...(PAGE_FIELD_INSTR.test(instr) ? { dirty: true } : {}) },
            },
            // Word names the months and days of a date field in the language of its text
            ...(lang && target.schema.marks.docTextStyle
              ? [
                  {
                    type: 'docTextStyle',
                    attrs: { lang: JSON.stringify({ [languageSlot(lang)]: lang }) },
                  },
                ]
              : []),
          ],
        })
        .unsetMark('instrField')
        .run()
      setStatus(t('appFieldInserted', { instr }))
    },
    [editor, fieldValue],
  )

  /** F9: recompute the inline field caches (PAGE/NUMPAGES/date-time/file name, caption numbers, formulas); TOC has its own Update Table */
  const updateFields = useCallback(() => {
    if (!editor) return
    // codes typed between Cmd+F9's braces become fields first, in the editor that has the keys too
    const typedIn = focusedEditor()
    let closed = closeFieldCodes(editor, fieldValue)
    if (typedIn && typedIn !== editor) closed += closeFieldCodes(typedIn, fieldValue)
    // asked for by hand: a pass that is due runs first (and the one its own writes ask for),
    // so the pages are the document's
    for (let i = 0; i < 2 && !pageSourceRef.current(); i++) layoutNow()
    // a table of contents, an index or a table of figures the selection is in is rebuilt
    const tableHost = commandHostRef.current
    const tables = tableHost
      ? updateFieldTablesAtSelection(editor, tableHost)
      : { updated: 0, locked: 0 }
    const { state, view } = editor
    const jobs: Array<{ from: number; to: number; text: string; marks: readonly PmMark[] }> = []
    let changed = 0
    state.doc.descendants((node, pos) => {
      if (!node.isText) return
      const mark = node.marks.find((m) => m.type.name === 'instrField')
      // a page field takes the page it stands on from the layout below, never the one in view
      if (!mark || isFieldLocked(mark) || PAGE_FIELD_INSTR.test(String(mark.attrs.instr))) return
      const slots = parseLangAttr(
        node.marks.find((m) => m.type.name === 'docTextStyle')?.attrs.lang,
      )
      const next = fieldValue(
        String(mark.attrs.instr),
        slots?.val ?? slots?.eastAsia ?? slots?.bidi,
      )
      if (!next || (next === node.text && mark.attrs.dirty !== true)) return
      if (next !== node.text) changed++
      // a field recomputed here carries its result: nothing is left for Word to update
      const marks = node.marks.map((m) =>
        m === mark ? mark.type.create({ ...mark.attrs, dirty: false }) : m,
      )
      jobs.push({ from: pos, to: pos + node.nodeSize, text: next, marks })
    })
    const tr = state.tr
    const blocks = doc?.parsed.blocks ?? EMPTY_BLOCKS
    const pages = fileCtxRef.current.pageSource?.() ?? null
    const headings = numberingContextOf(editor)
    if (pages) changed += refreshPageFields(tr, pages, blocks, true)
    replaceFieldRuns(tr, jobs)
    const words = { above: t('ribbonCrossRefAbove'), below: t('ribbonCrossRefBelow') }
    const noteRefs =
      refreshNoteRefFields(tr, words) +
      refreshNumberRefs(tr, editor.storage.listNumbering.defs, { words })
    const updated =
      changed +
      noteRefs +
      refreshTableFormulas(tr) +
      renumberSeqFields(tr, blocks, {
        skip: unreliableSeqLabelsOf(blocks, state.schema, headings),
        headings,
        dropDirty: true,
        words,
      })
    if (tr.docChanged) view.dispatch(tr)
    const n = updated + closed + tables.updated
    setStatus(
      n > 0
        ? t('appFieldsUpdated', { n })
        : t(tables.locked > 0 ? 'ribbonLinksIsLocked' : 'appNoFieldsToUpdate'),
    )
    // linked text the selection is in is read from its file again
    void updateLinksAtSelection(editor, blocks, insertFileNotesRef.current()).then((results) => {
      if (results.length === 0) return
      const failed = results.find((r) => r.status !== 'updated')
      setStatus(
        failed ? t(linkStatusKey(failed)) : t('appFieldsUpdated', { n: n + results.length }),
      )
    })
  }, [editor, fieldValue, doc, layoutNow])

  // editorRef: lets the handlePaste closure (the useEditor config exists before the instance) reach the instance
  /**
   * A table style as drawn: the document's own, else Word's built-in one. A
   * built-in style the gallery wrote into this document in this session reads
   * as the built-in one (under the document's theme), so it looks the same
   * before and after the document's style list is read again.
   */
  function tableStyleDisplayOf(styleId: string) {
    const builtIn = builtInTableStylesRef.current?.get(styleId)?.tableDisplay
    const pending = styleUpsertsRef.current[styleId]
    if (builtIn && pending?.sourceXml === builtInTableStyle(styleId)?.xml) return builtIn
    return ribbonStylesRef.current?.get(styleId)?.tableDisplay ?? builtIn
  }

  function defaultTableStyleId(): string | null {
    const styles = ribbonStylesRef.current
    const own = [...(styles?.values() ?? [])].find(
      (info) =>
        info.type === 'table' && (info.isDefault || info.name.toLowerCase() === 'normal table'),
    )
    if (own) return own.styleId
    const pending = aiStyleUpsertsRef.current.TableNormal
    return styles?.has('TableNormal') || (pending && !pending.remove) ? 'TableNormal' : null
  }

  // the table style layer reads the same table styles as the gallery's command
  useEffect(() => {
    if (!editor) return
    editor.storage.tableStyleLayer.lookup = (styleId) => tableStyleDisplayOf(styleId)
  }, [editor])
  useEffect(() => {
    editorRef.current = editor
    zoteroControllerRef.current = null
  }, [editor])

  useEffect(
    () =>
      window.desktop.onZoteroRequest(async (request) => {
        try {
          const activeEditor = editorRef.current
          if (!activeEditor) throw new Error('No active GenOffice document')
          // a session belongs to the document it started on: its field ids mean nothing in the next
          const generation = currentDocGeneration()
          if (request.command === 'Application_getActiveDocument')
            zoteroSessionGenerationRef.current = generation
          else if (request.command === 'Document_complete')
            zoteroSessionGenerationRef.current = null
          else if ((zoteroSessionGenerationRef.current ?? generation) !== generation)
            throw new Error('The document was closed')
          const controller =
            zoteroControllerRef.current ??
            new ZoteroDocumentController(activeEditor, {
              get: () => zoteroDocumentDataRef.current,
              set: (value) => {
                // a Refresh writes the preferences back unchanged: that is not an edit to save
                if (value === zoteroDocumentDataRef.current) return
                setZoteroDocumentData(value)
                setZoteroDocumentDataDirty(true)
              },
            })
          zoteroControllerRef.current = controller
          const result = await controller.handle(request)
          window.desktop.respondToZotero({ requestId: request.requestId, ok: true, result })
        } catch (error) {
          window.desktop.respondToZotero({
            requestId: request.requestId,
            ok: false,
            error: error instanceof Error ? error.message : String(error),
          })
        }
      }),
    [setZoteroDocumentData],
  )

  // Refresh on Open: once per opened document, after all of it has streamed in
  const zoteroRefreshedGenerationRef = useRef(-1)
  const zoteroOpenedParsed = doc?.parsed
  useEffect(() => {
    // Zotero is looked for at startup: a document opened before the answer waits for it
    if (!zoteroOpenedParsed || !editor || !zoteroInstalled) return
    const generation = currentDocGeneration()
    if (zoteroRefreshedGenerationRef.current === generation) return
    let live = true
    void waitForFullContent().then(() => {
      if (!live || currentDocGeneration() !== generation || editorRef.current !== editor) return
      // counted only now: a run cut short while the document streamed in leaves it to the next
      if (zoteroRefreshedGenerationRef.current === generation) return
      zoteroRefreshedGenerationRef.current = generation
      const run = shouldAutoRefresh({
        enabled: zoteroAutoRefreshRef.current,
        zoteroInstalled: true,
        editable: editor.isEditable,
        hasDocumentData: zoteroDocumentDataRef.current !== '',
        hasFields: hasZoteroFields(editor),
        noteFields: zoteroNoteFieldsRef.current,
      })
      if (!run) return
      // Zotero not running, or busy with another document: the user can still press Refresh
      void window.desktop.zoteroCommand('refresh').then(
        (result) => !result.ok && console.warn('Zotero Refresh on Open skipped', result.error),
        (error: unknown) => console.warn('Zotero Refresh on Open skipped', error),
      )
    })
    return () => {
      live = false
    }
  }, [zoteroOpenedParsed, editor, zoteroInstalled])

  /** Pasted list items lacking a numId (schema default null; saving would lose list semantics):
   *  reuse the numId of an existing same-kind instance, otherwise fall back to creating a definition */
  useEffect(() => {
    if (!editor) return
    const fill = () => {
      const missing: Array<{ pos: number; attrs: Record<string, unknown> }> = []
      const reuse: Partial<Record<'bullet' | 'ordered', string>> = {}
      editor.state.doc.descendants((node, pos) => {
        if (node.type.name !== 'docListItem') return
        const kind = (node.attrs.kind as 'bullet' | 'ordered') ?? 'bullet'
        if (node.attrs.numId !== null) {
          if (!reuse[kind]) reuse[kind] = String(node.attrs.numId)
          return
        }
        missing.push({ pos, attrs: node.attrs })
      })
      if (missing.length === 0) return
      const idOf: Partial<Record<'bullet' | 'ordered', string | null>> = {}
      let tr = editor.state.tr
      for (const item of missing) {
        const kind = (item.attrs.kind as 'bullet' | 'ordered') ?? 'bullet'
        if (!(kind in idOf)) idOf[kind] = reuse[kind] ?? allocateListNumId(kind)
        const numId = idOf[kind]
        if (numId) tr = tr.setNodeMarkup(item.pos, undefined, { ...item.attrs, numId })
      }
      if (tr.docChanged) {
        const before = editor.state.doc
        editor.view.dispatch(tr)
        carryDocSeen(editor, before)
      }
    }
    // a numId-less list item can only appear inside a range a step touched,
    // so the whole-document walk runs only when that happened. Walking every
    // keystroke made long documents lag (issue #2781).
    const onFillUpdate = ({
      transaction,
      appendedTransactions,
    }: {
      transaction: Transaction
      appendedTransactions: Transaction[]
    }) => {
      const batch = [transaction, ...appendedTransactions]
      if (batch.some((tr) => touchesNode(tr, (node) => node.type.name === 'docListItem'))) fill()
    }
    editor.on('update', onFillUpdate)
    return () => {
      editor.off('update', onFillUpdate)
    }
  }, [editor, allocateListNumId])

  /** Open the page-number-format dialog (initial value = the cursor section's pgNumType) */
  const openPgNumModal = useCallback(() => {
    const sec = sections[Math.min(activeSection, sections.length - 1)]
    setPgNumModal({
      fmt: sec?.pageNumberFmt ?? 'decimal',
      start: sec?.pageNumberStart !== undefined ? String(sec.pageNumberStart) : '1',
      restart: sec?.pageNumberStart !== undefined,
      chapStyle: sec?.pageNumberChapter ? String(sec.pageNumberChapter.style) : '',
      chapSep: sec?.pageNumberChapter?.sep ?? 'hyphen',
    })
  }, [sections, activeSection])

  /** Apply the page-number format to the cursor's section: final section via SaveOptions.pgNumType, others rewrite their sectPr */
  const applyPgNumFormat = useCallback(() => {
    if (!pgNumModal) return
    const fmt = pgNumModal.fmt === 'decimal' ? undefined : pgNumModal.fmt
    const start =
      !pgNumModal.restart || pgNumModal.start.trim() === ''
        ? undefined
        : Math.max(0, parseInt(pgNumModal.start, 10) || 0)
    const chapter = pgNumModal.chapStyle
      ? { style: Number(pgNumModal.chapStyle), sep: pgNumModal.chapSep }
      : null
    const idx = sections.length > 0 ? Math.min(activeSection, sections.length - 1) : -1
    armPageSetupUndo()
    if (idx >= 0) {
      const patched = editor
        ? rewritePendingSectPrs(editor, sections, (s, i) =>
            i === idx ? applyPageNumType(s.sectPrXml, fmt, start, chapter) : null,
          )
        : sections
      setSections((prev) =>
        prev.map((s, i) =>
          i === idx
            ? {
                ...s,
                pageNumberFmt: fmt,
                pageNumberStart: start,
                pageNumberChapter: chapter ?? undefined,
                sectPrXml: patched[i]?.sectPrXml ?? s.sectPrXml,
              }
            : s,
        ),
      )
    }
    if (idx < 0 || idx === sections.length - 1) {
      setPgNumEdit({
        ...(fmt !== undefined ? { fmt } : {}),
        ...(start !== undefined ? { start } : {}),
        chapter,
      })
    } else {
      setPgNumDirtySections((d) => (d.includes(idx) ? d : [...d, idx]))
    }
    setPgNumModal(null)
    setStatus(t('appPgNumFormatSet'))
  }, [pgNumModal, sections, activeSection, editor, armPageSetupUndo])

  const exportPdf = useCallback(
    (outPath?: string, closingPreview?: boolean) =>
      exportPdfImpl(fileCtxRef.current, outPath, closingPreview),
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

  // for real-device verification: trigger export directly via CDP (same as __pageDebug)
  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__exportPdf = exportPdf
    ;(window as unknown as Record<string, unknown>).__exportImages = exportImages
    ;(window as unknown as Record<string, unknown>).__openPagePreview = () => showPreview(true)
    ;(window as unknown as Record<string, unknown>).__setRevisionDisplay = (
      mode: RevisionDisplayMode,
    ) => setRevisionDisplay(mode)
  }, [exportPdf, exportImages, showPreview])

  // Headless export mode (--headless-export): this renderer lives in a hidden
  // window whose only job is to run the File menu's PDF or HTML export against
  // a path the CLI chose, then report back so the main process can quit.
  const headlessExportStartedRef = useRef(false)
  useEffect(() => {
    if (headlessExportStartedRef.current) return
    headlessExportStartedRef.current = true
    void (async () => {
      const target = await window.desktop.consumeHeadlessExport()
      if (!target) return
      const report = await runHeadlessDocumentExport(
        target.outPath,
        // A failed open falls back to an untitled blank document (filePath
        // null); exporting that would hand the CLI a blank PDF and call it
        // success, so only a document that came from disk counts as ready.
        () => {
          const doc = fileCtxRef.current.doc
          return { opened: typeof doc?.filePath === 'string', failed: doc?.filePath === null }
        },
        target.format === 'html' ? exportHtml : target.format === 'md' ? exportMarkdown : exportPdf,
      )
      window.desktop.headlessExportDone(report)
    })()
  }, [exportPdf, exportHtml, exportMarkdown])

  useEffect(() => {
    const pending = pendingMixedExportRef.current
    if (pending === false) return
    if (!showPagePreview) {
      // preview dismissed while the export was parked: settle as canceled
      pendingMixedExportRef.current = false
      pending.resolve(false)
      setStatus(t('appExportPdfCanceled'))
      return
    }
    // The ref keeps holding `pending` while the wait runs; every settle path
    // must claim it (identity check + clear in one sync segment), so a loop
    // superseded by a newer deferral dies silently instead of double-settling
    // or exporting concurrently.
    const claim = () => {
      if (pendingMixedExportRef.current !== pending) return false
      pendingMixedExportRef.current = false
      return true
    }
    const timer = window.setTimeout(async () => {
      // preview pages mount asynchronously; the export needs at least one.
      // Never re-enter exportPdf without a page: the pageless paths would
      // defer again (unbounded loop) or repeat an already-failed direct print.
      for (let i = 0; i < 40 && !document.querySelector('.pv-page'); i++) {
        await new Promise((r) => window.setTimeout(r, 250))
        if (pendingMixedExportRef.current !== pending) return
        if (!document.querySelector('.pagination-preview')) {
          if (!claim()) return
          pending.resolve(false)
          setStatus(t('appExportPdfCanceled'))
          return
        }
      }
      if (!claim()) return
      if (!document.querySelector('.pv-page')) {
        pending.resolve(false)
        setStatus(t('appExportPdfFailed', { error: 'pagination preview produced no pages' }))
        return
      }
      setExportLocksPreview(true)
      const ok = await exportPdf(pending.outPath, pending.closePreview).catch(() => false)
      setExportLocksPreview(false)
      // a Print the user started meanwhile owns the preview now
      if (pending.closePreview && !showPrintDialogRef.current) {
        flushSync(() => setShowPagePreview(false))
      }
      if (pending.closePreview) {
        const unparked = unparkPrintLayout()
        // the pass the closed preview asked for was put off while the export was parked
        layoutNow()
        await unparked.catch(() => {})
      }
      pending.resolve(ok)
    }, 1200)
    return () => window.clearTimeout(timer)
  }, [showPagePreview, pendingExportTick, exportPdf, layoutNow])

  // Highlight Changes > in printed document: the print sheet prints the live pages, so
  // the Markup view switches while the sheet is open and comes back when it closes
  const [printHighlight, setPrintHighlight] = useState<boolean | null>(null)
  const printRestoreDisplayRef = useRef<RevisionDisplayMode | null>(null)
  useEffect(() => {
    if (showPrintDialog) {
      // a rerun while the sheet is open still restores the view the screen had before it
      const screen = printRestoreDisplayRef.current ?? revisionDisplayRef.current
      const target = displayForPrint(screen, printHighlight)
      if (target === revisionDisplayRef.current) return
      printRestoreDisplayRef.current = screen
      setRevisionDisplay(target)
    } else if (printRestoreDisplayRef.current) {
      setRevisionDisplay(printRestoreDisplayRef.current)
      printRestoreDisplayRef.current = null
    }
  }, [showPrintDialog, printHighlight])

  const closePrintDialog = useCallback(() => {
    setShowPrintDialog(false)
    if (printAutoOpenedPreviewRef.current) {
      printAutoOpenedPreviewRef.current = false
      setShowPagePreview(false)
    }
  }, [])

  // ---- References: footnotes / endnotes ----

  const [notePrompt, setNotePrompt] = useState<NotePrompt | null>(null)

  /** App state bundle for the extracted review actions (review-actions.ts); refreshed every render. */
  const reviewCtxRef = useRef<ReviewContext>(null as unknown as ReviewContext)
  /** the document's notes, for content that brings notes of its own (Insert > File, a link's update) */
  const insertFileNotes = (): InsertFileNotes => {
    const notesOf = (kind: 'footnote' | 'endnote') =>
      kind === 'footnote' ? reviewCtxRef.current.footnotes : reviewCtxRef.current.endnotes
    return {
      list: notesOf,
      add: (kind, notes) => {
        const ctx = reviewCtxRef.current
        const next = [...notesOf(kind), ...notes]
        ;(kind === 'footnote' ? ctx.setFootnotes : ctx.setEndnotes)(next)
        ctx.setNotesDirty(true)
      },
    }
  }
  const insertFileNotesRef = useRef(insertFileNotes)
  insertFileNotesRef.current = insertFileNotes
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
    currentDocBytes: () => buildDocBytesImpl(fileCtxRef.current),
    get revisionFilter() {
      return revisionFilterRef.current
    },
    showRevision: (target) => showRevision(target),
    showAllMarkup: () => setRevisionDisplay('all'),
    storyRevisions: () => storyRevisionsRef.current,
    applyStoryRevisions: (targets, mode, all) => applyStoryRevisions(targets, mode, all),
    currentStoryRevision: () =>
      storyRevisionsRef.current.find((r) => r.story.id === lastStoryRef.current) ?? null,
  }

  const insertNote = useCallback((kind: 'footnote' | 'endnote') => {
    setNotePrompt({ kind })
  }, [])

  /** what the dialog opens on: the caret's section's numbering, and the document's placement (the page has one) */
  /** the section the caret's notes are numbered in (a new paragraph after a saved break is in the next one) */
  const noteSectionAtCaret = (): number => {
    const head = editor?.state.selection.$head
    const at =
      editor && head && head.depth > 0
        ? noteBlockSections(editor.state.doc, sections)[head.index(0)]
        : undefined
    return Math.min(at ?? activeSection, Math.max(sections.length - 1, 0))
  }
  const activeNoteProps = (kind: NoteKind): NoteProps => {
    const { pos: _own, ...numbering } = sectionNoteProps[noteSectionAtCaret()]?.[kind] ?? {}
    const pos = noteSettings[kind].pos
    return { ...numbering, ...(pos ? { pos } : {}) }
  }
  const renumberNotes = (props: typeof sectionNoteProps) => {
    if (!editor) return
    setNoteProps(props, sections)
    const tr = editor.state.tr
    renumber(tr, 'footnote')
    renumber(tr, 'endnote')
    // the numbers follow the setting, which is an undo step of its own
    if (tr.docChanged) editor.view.dispatch(tr.setMeta('addToHistory', false))
  }
  const noteNumberingSigOf = (props: typeof sectionNoteProps, list: readonly SectionInfo[]) =>
    JSON.stringify([
      props.map((p) =>
        [p.footnote, p.endnote].map((k) => [
          k.numFmt,
          k.numStart ?? 1,
          k.numRestart ?? 'continuous',
        ]),
      ),
      list.map((s) => [s.lastBlockIndex, s.pendingBreak ? 1 : 0]),
    ])
  const noteNumberingSig = noteNumberingSigOf(sectionNoteProps, sections)
  /** the numbering the marks were last counted under; a file opens counted by the engine */
  const noteNumberingRef = useRef<{ parsed: unknown; sig: string } | null>(null)
  useEffect(() => {
    if (!editor || !doc) return
    const counted = noteNumberingRef.current
    noteNumberingRef.current = { parsed: doc.parsed, sig: noteNumberingSig }
    if (counted?.parsed !== doc.parsed) {
      setFootnotePages(new Map())
      const opened = readSections(doc.parsed)
      const sig = noteNumberingSigOf(
        sectionNotePropsOf(
          doc.parsed.settingsNoteProps,
          opened.map((s) => s.settings),
        ),
        opened,
      )
      if (sig === noteNumberingSig) return
    } else if (counted.sig === noteNumberingSig) return
    // a section added, removed or given other note properties: its marks count again
    renumberNotes(sectionNoteProps)
    setNoteRenumbered((n) => n + 1)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, doc, noteNumberingSig])

  // the Footnote and Endnote dialog's Apply: the marks renumber and redraw now, the file takes it on save.
  // A section's own properties win over the document's, so a document-wide change goes into every section too.
  const applyNoteSettings = (
    delta: NoteSettings,
    scope: 'document' | 'section',
    columns?: NoteColumnCount,
  ) => {
    if (!editor) return
    const last = Math.max(sections.length - 1, 0)
    const at = noteSectionAtCaret()
    const hit = (i: number) => scope === 'document' || i === at
    const withColumns = ({ footnoteColumns: _was, ...s }: SectionSettings): SectionSettings =>
      columns == null ? s : { ...s, footnoteColumns: columns }
    const own = (s: SectionSettings): SectionSettings => ({
      ...(columns === undefined ? s : withColumns(s)),
      ...(Object.keys(delta.footnote).length > 0
        ? { footnotePr: { ...s.footnotePr, ...delta.footnote } }
        : {}),
      ...(Object.keys(delta.endnote).length > 0
        ? { endnotePr: { ...s.endnotePr, ...delta.endnote } }
        : {}),
    })
    editSectionSettings((s, i) => (hit(i) ? own(s.settings) : null))
    if (section && hit(last)) {
      setSection(own(section))
      setSectionDirty(true)
    }
    const earlier = sections.map((_, i) => i).filter((i) => i < last && hit(i))
    if (earlier.length > 0) setSectionsDirty((d) => [...new Set([...d, ...earlier])])
    if (scope === 'document')
      setNotePropsEdit({
        footnote: { ...notePropsEdit?.footnote, ...delta.footnote },
        endnote: { ...notePropsEdit?.endnote, ...delta.endnote },
      })
    const next = sectionNoteProps.map((p, i) =>
      hit(i)
        ? {
            footnote: { ...p.footnote, ...delta.footnote },
            endnote: { ...p.endnote, ...delta.endnote },
          }
        : p,
    )
    renumberNotes(next)
    noteNumberingRef.current = doc && {
      parsed: doc.parsed,
      sig: noteNumberingSigOf(next, sections),
    }
  }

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
      selection: editor.state.doc.textBetween(from, to, '\n').trim(),
      usedLabels: redactLabelsInFile(
        editor.getJSON(),
        hfContents(hfStateRef.current),
        footnotesLiveRef.current,
        endnotesLiveRef.current,
      ),
      storedLabel: redactionLabelIn(editor, from, to),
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
  const handleRevisionRanges = useCallback(
    (action: 'accept' | 'reject', targets: RevisionRange[]) =>
      handleRevisionRangesImpl(reviewCtxRef.current, action, targets),
    [],
  )
  // Word: navigating onto a change hidden by the current view shows All
  // Markup; the view switch must commit before the scroll can find the text
  const showRevision = useCallback(
    // reveal: the caller sits outside the editor (the AI panel's list), where
    // selecting alone shows nothing
    (target: RevisionRange, reveal = false) => {
      if (!editor) return
      const show = target.story
        ? () => showStoryRevisionRef.current(target as StoryRevision)
        : () => {
            setActiveStoryId(null)
            selectRevision(editor, target)
            if (reveal) revealSelectedRevision(editor)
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
  useEffect(() => {
    setInlineComments(comments)
    if (editor && balloonMode === 'inline')
      editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false))
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [comments])

  /** Uncapped width-fit ratio (%) from the scroller's measured size */
  const rawFitWidth = useCallback(() => {
    if (!section) return null
    const scroller = document.querySelector('.editor-scroll')
    if (!scroller) return null
    return fitRatio(scroller, twipsToPx(section.pageWidth) + markupExtra) * 100
  }, [section, markupExtra])

  /** Last auto-fit: if current zoom still equals its value → "fit mode", re-fit on size changes */
  const lastFitRef = useRef<{ mode: ZoomFitMode; value: number } | null>(null)
  /** the applied canvas zoom (matches `.doc-zoom`), synced in a layout effect so
   *  layout-phase readers never see the previous value */
  const zoomLiveRef = useRef(canvasZoom)
  useLayoutEffect(() => {
    zoomLiveRef.current = canvasZoom
  }, [canvasZoom])
  /** the target zoom (set at once by the slider/wheel/API; the canvas follows
   *  within ZOOM_CANVAS_APPLY_MS): the fit-mode decisions compare the user's
   *  target, not the canvas that lags behind it */
  const zoomTargetRef = useRef(zoom)
  zoomTargetRef.current = zoom

  /** Word's page-width / text-width / whole-page zoom: the zoom ratio for the current window size */
  const fitZoomFor = useCallback(
    (mode: ZoomFitMode): number | null => {
      if (!section) return null
      const scroller = document.querySelector('.editor-scroll')
      if (!scroller) return null
      const pad = 48
      const wFit = fitRatio(scroller, twipsToPx(section.pageWidth) + markupExtra) * 100
      const hFit = ((scroller.clientHeight - pad) / twipsToPx(section.pageHeight)) * 100
      const textW = twipsToPx(section.pageWidth - section.marginLeft - section.marginRight)
      const tFit = fitRatio(scroller, textW + markupExtra) * 100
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
      if (lf != null && Math.abs(zoomTargetRef.current - lf.value) <= 0.5) {
        refitZoom(lf.mode) // fit mode: follow the container in the user's chosen fit
        return
      }
      // The overflow test uses the uncapped ratio: a manual zoom that still
      // fits (or is smaller than fit) is the user's choice and must be kept.
      // A height-only change (a classic horizontal scrollbar appearing for the
      // zoomed-in page) must not clamp a zoom the user just chose.
      if (!widthChanged || zoomTargetRef.current <= raw + 0.5) return
      refitZoom('width')
    })
    ro.observe(el)
    return () => ro.disconnect()
  }, [doc, refitZoom, rawFitWidth])

  // markup column appearing/disappearing changes the canvas width without a
  // pane resize: apply the same follow/clamp rules as the ResizeObserver above
  const refitForCanvasWidth = useCallback(
    (clampManual: boolean) => {
      if (!doc) return
      const raw = rawFitWidth()
      if (raw == null) return
      const lf = lastFitRef.current
      if (lf != null && Math.abs(zoomTargetRef.current - lf.value) <= 0.5) refitZoom(lf.mode)
      else if (clampManual && zoomTargetRef.current > raw + 0.5) refitZoom('width')
    },
    [doc, rawFitWidth, refitZoom],
  )
  useEffect(() => refitForCanvasWidth(true), [refitForCanvasWidth, markupExtra])

  // Read Mode opens at 1:1 — the same page size as the Page Preview — and the
  // user's zoom / fit mode is restored on exit (wheel zoom still works inside).
  // Layout effect: it must snapshot/restore before the ResizeObserver reacts to
  // the .read-mode chrome toggling (RO callbacks fire at layout time, after
  // layout effects but before passive effects), or zoomFit would rewrite
  // lastFitRef first; zoomTargetRef is synced here for the same reason. The
  // saved value is the user's target zoom, not the applied canvas lagging
  // behind it.
  const preReadZoomRef = useRef<{
    zoom: number
    fit: { mode: ZoomFitMode; value: number } | null
  } | null>(null)
  useLayoutEffect(() => {
    if (readMode) {
      preReadZoomRef.current = { zoom: zoomTargetRef.current, fit: lastFitRef.current }
      lastFitRef.current = null
      zoomTargetRef.current = 100
      setZoom(100)
    } else if (preReadZoomRef.current) {
      const prev = preReadZoomRef.current
      preReadZoomRef.current = null
      lastFitRef.current = prev.fit
      zoomTargetRef.current = prev.zoom
      setZoom(prev.zoom)
    }
  }, [readMode])

  // separator rows above the note areas: the notes parts' separator paragraphs
  // under the document's styles (module-level: the slicer, gaps and preview read one row)
  useLayoutEffect(() => {
    const rowOf = (sep?: NoteSeparator) =>
      noteSeparatorRow(
        section?.docGrid,
        doc && sep ? resolveNoteStyle(doc.parsed, sep.styleId, sep.spacing) : undefined,
      )
    setNoteSeparatorRows({
      footnote: rowOf(doc?.parsed.footnoteSeparator),
      endnote: rowOf(doc?.parsed.endnoteSeparator),
    })
  }, [doc, section])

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

  // the footnote columns of a section's pages (null: one column, the area as it always was)
  const compatibilityMode = doc?.parsed.compatibilityMode
  const noteColumnsOf = useCallback(
    (s: SectionSettings) => noteColumnLayout(s, compatibilityMode),
    [compatibilityMode],
  )
  const hasNoteColumns = useMemo(
    () =>
      footnotes.length > 0 &&
      // the last section is written from its own state
      (sections.length > 0
        ? sections.map((s, i) => (i === sections.length - 1 && section) || s.settings)
        : section
          ? [section]
          : []
      ).some((s) => noteColumnsOf(s) !== null),
    [footnotes, sections, section, noteColumnsOf],
  )
  const noteColumnsStatsRef = useRef<NoteColumnsStats>({ rounds: 0, stop: 'settled' })

  // per-note render metrics: resolved style line height/size plus the entry's
  // height at the renderers' exact styles (DOM wrap truth; the char-width
  // estimate stays as the DOM-less fallback and the parity runner's model)
  const noteRenderInfoOf = useMemo(() => {
    type NoteRenderInfo = Pick<PageNoteItem, 'height' | 'fontFamily' | 'squeezes'> &
      Required<Pick<PageNoteItem, 'lineHeightPx' | 'fontSizePt'>>
    const measures = new NoteMeasures<NoteRenderInfo>()
    return (
      fn: NoteInfo | undefined,
      no: number,
      sec: SectionSettings,
      kind: NoteKind,
      fmt?: string,
      view: NoteView = revisionDisplay,
    ): NoteRenderInfo => {
      const contentW = noteColumnWidth(
        twipsToPx(sec.pageWidth - sec.marginLeft - sec.marginRight),
        kind === 'footnote' ? noteColumnsOf(sec) : null,
      )
      // the grid snaps the line height: sections of one width can differ in it
      const key = `${kind}|${noteMarkText(kind, no, fmt)}|${Math.round(contentW)}|${sec.docGrid?.type ?? ''}:${sec.docGrid?.linePitch ?? ''}|${view}|${docHyphenationSig()}`
      return measures.get(fn, key, () => {
        const style = noteStyleOf(fn)
        const { lineHeightPx, fontSizePt, fontFamily } = noteRowMetrics(style, sec.docGrid)
        const content = noteContentOf(fn, view)
        const measured = measureNoteDom(
          { no, ...(fmt ? { fmt } : {}), ...content },
          kind,
          contentW,
          lineHeightPx,
          fontSizePt,
          fontFamily,
          (compatibilityMode ?? 0) >= 15,
        ) ?? {
          height: estimateFootnoteHeight(
            content.text,
            contentW,
            sec.docGrid,
            undefined,
            style,
            content.richParas,
          ),
        }
        return { ...measured, lineHeightPx, fontSizePt, ...(fontFamily ? { fontFamily } : {}) }
      })
    }
    // hfMeasureEpoch: the notes wrap anew once a late font has loaded
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [noteStyleOf, revisionDisplay, noteColumnsOf, compatibilityMode, hfMeasureEpoch])

  // the numbers the body shows right now: inserting or deleting a note renumbers
  // its in-text marks in document order, and the note areas must say the same
  const noteMarkNumbers = useMemo(() => {
    const out = new Map<string, { num: number; fmt?: string }>()
    editorRef.current?.state.doc.descendants((node) => {
      if (node.type.name !== 'docNoteRef') return true
      const key = `${node.attrs.kind}:${node.attrs.id}`
      if (!out.has(key))
        out.set(key, {
          num: Number(node.attrs.num),
          ...(typeof node.attrs.fmt === 'string' ? { fmt: node.attrs.fmt } : {}),
        })
      return false
    })
    return out
    // the lists change whenever marks are added or removed, the note settings when they are renumbered
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [footnotes, endnotes, doc, sectionNoteProps, noteRenumbered])

  // display number of a note: the mark in the body, else the engine's body-order
  // numbering (numStart / eachSect applied), else the list position
  const noteNo = useCallback(
    (kind: 'footnote' | 'endnote', id: string, index: number): number =>
      noteMarkNumbers.get(`${kind}:${id}`)?.num ??
      doc?.parsed.noteNumbers?.[`${kind}:${id}`] ??
      index + 1,
    [noteMarkNumbers, doc],
  )
  // the number format of a note: its section's, as its mark in the body carries it
  const noteFmt = useCallback(
    (kind: 'footnote' | 'endnote', id: string): string | undefined => {
      const mark = noteMarkNumbers.get(`${kind}:${id}`)
      return mark ? mark.fmt : doc?.parsed.noteNumFmts?.[`${kind}:${id}`]
    },
    [noteMarkNumbers, doc],
  )

  // page-bottom heights (px) reserved for footnote references inside a block, one per
  // reference in run order, measured with the marker the page will draw
  const footnoteBandsOf = useCallback(
    (b: Block): NonNullable<BlockMeta['footnoteBands']> => {
      const runs = blockNoteScanRuns(b)
      if (runs.length === 0 || footnotes.length === 0) return []
      const noOf = new Map(footnotes.map((f, i) => [f.id, noteNo('footnote', f.id, i)]))
      const bands: NonNullable<BlockMeta['footnoteBands']> = []
      for (const run of runs) {
        if (run.noteRef?.kind !== 'footnote') continue
        const sec =
          sections.find((s) => (b.docxIndex ?? 0) <= s.lastBlockIndex)?.settings ?? section
        if (!sec) continue
        const fn = footnotes.find((f) => f.id === run.noteRef!.id)
        const info = noteRenderInfoOf(
          fn,
          noOf.get(run.noteRef!.id) ?? 0,
          sec,
          'footnote',
          noteFmt('footnote', run.noteRef!.id),
        )
        const cut = noteCutOf(fn?.paraFormats, info.height, info.lineHeightPx)
        bands.push({
          id: run.noteRef.id,
          heightPx: info.height,
          ...(hasNoteColumns ? { lines: noteLines(info.height, info.lineHeightPx) } : {}),
          ...(cut ? { cut } : {}),
        })
      }
      // the once-per-page separator is charged by the pagination engine, not per block
      return bands
    },
    [footnotes, sections, section, noteRenderInfoOf, noteNo, noteFmt, hasNoteColumns],
  )

  // typed w:docGrid line pitch (pt) when every section shares one; null = no snapping
  const gridPitchPt = useMemo(() => docGridPitchPt(sections), [sections])
  const typedGridNow = useMemo(
    () => sections.some((s) => sectionGridPitchPt(s) != null),
    [sections],
  )
  useEffect(() => {
    const parsed = doc?.parsed
    if (!parsed) return
    const kept = liveTypedGridRef.current
    const first = kept?.parsed !== parsed
    liveTypedGridRef.current = { parsed, typed: typedGridNow }
    // a document just read: its CSS was built from the same sections
    if (first || kept.typed === typedGridNow) return
    setDocCss(liveDocCss(liveParsed(parsed)))
  }, [typedGridNow, doc?.parsed, liveDocCss, liveParsed])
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
  // the default paragraph style's size, which a snapToChars section counts its cells from
  const gridBasePtRef = useRef(12)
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
      section,
      { titlePg, evenOddHf, legacyBands, mirrorMargins, firstPageNo: firstPageNoOf(sections) },
    )
    // hfMeasureEpoch: re-measure once the doc-scoped styles have committed
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    section,
    sections,
    hfResolveAt,
    hfPhantom,
    titlePg,
    evenOddHf,
    legacyBands,
    mirrorMargins,
    hfMeasureEpoch,
  ])
  const effTopSingle = section ? effectiveTopPx(section, singleHfPx.headerPx) : 0
  const effBottomSingle = section ? bodyBottomPx(section, singleHfPx) : 0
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
  const canvasBottom = canvasSection ? bodyBottomPx(canvasSection, singleHfPx) : 0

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
        { titlePg, evenOddHf, legacyBands, mirrorMargins },
      )
    },
    // hfMeasureEpoch: re-measure once the doc-scoped styles have committed
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [hfState, hfPhantom, titlePg, evenOddHf, legacyBands, mirrorMargins, hfMeasureEpoch],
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
  // what a parsed block asks of the paginator. Read twice per block on every
  // pass, and a table's answer scans its whole XML: kept until an input changes
  const blockMetaOf = useMemo(() => {
    const known = new Map<number, BlockMeta | undefined>()
    const metaOf = (docxIndex: number): BlockMeta | undefined => {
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
    }
    return (docxIndex: number): BlockMeta | undefined => {
      if (known.has(docxIndex)) return known.get(docxIndex)
      const meta = metaOf(docxIndex)
      known.set(docxIndex, meta)
      return meta
    }
  }, [doc, blockByDocxIndex, defaultParaStyle, footnoteBandsOf])
  // shadow BlockPlan inputs (I9): the model-side twin of the measureBlocks scrape
  const planProps = useMemo(
    () => (doc ? planPropsOf(doc.parsed, sections, revisionDisplay === 'original') : null),
    [doc, sections, revisionDisplay],
  )
  // the BlockPlan of the current editor state keyed by rendered element; built
  // per measure so a transaction between passes cannot leave it stale
  const blockPlans = useCallback(
    (): PlanOf | undefined =>
      editor && planProps
        ? planByElement(editor.state.doc, editor.view, planProps, floatShiftsOf(editor.state))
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
          const refY = band ? b.top + (b.spaceBeforePx ?? 0) + band.offset : undefined
          const page = refY === undefined ? blockPage : pageOfY(slices, refY)
          const fmt = noteFmt('footnote', id)
          const info = noteRenderInfoOf(fn, noOf.get(id) ?? 0, sec, 'footnote', fmt)
          const cols = hasNoteColumns ? noteColumnsOf(sec) : null
          const item: PageNoteItem = {
            ...(cols ? { cols } : {}),
            no: noOf.get(id) ?? 0,
            ...(fmt ? { fmt } : {}),
            id,
            ...noteContentOf(fn, revisionDisplay),
            ...info,
          }
          const carry = refY === undefined ? null : noteCarryAt(slices, id, refY)
          if (!carry) {
            if (revisionDisplay === 'all' && page === out.length - 1 && noteHasRevisions(fn))
              item.accepted = {
                ...noteContentOf(fn, 'accepted'),
                ...noteRenderInfoOf(fn, item.no, sec, 'footnote', fmt, 'accepted'),
              }
            out[page]?.push(item)
          } else {
            const { headPx, restPx } = carry
            out[page]?.push({ ...item, height: headPx, part: { fromPx: 0 } })
            out[carry.page].push({ ...item, height: restPx, part: { fromPx: headPx } })
          }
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
      noteFmt,
      revisionDisplay,
      hasNoteColumns,
      noteColumnsOf,
    ],
  )

  // w:numRestart="eachPage": a mark's number depends on the page it lands on and its width
  // on where the line breaks, so the pass that laid the pages out numbers the marks by page
  // and lays out again until the numbers hold (NotePageSettle). Not an edit: no undo step,
  // and the document is no more modified than it was.
  const footnotePerPage = footnotesRestartPerPage(sectionNoteProps)
  const footnotePerPageRef = useRef(footnotePerPage)
  footnotePerPageRef.current = footnotePerPage
  const noteSettleRef = useRef(new NotePageSettle())
  const settleFootnotePages = useCallback(
    (blocks: BlockBox[], slices: PageSlice[], pageNotes: PageNoteItem[][]) => {
      const view = editorRef.current
      if (!view) return
      const pages = new Map<string, number>()
      pageNotes.forEach((items, page) => {
        for (const item of items) if (!pages.has(item.id)) pages.set(item.id, page)
      })
      // a mark the opened file does not hold yet counts on the page its block starts on
      const topOf = new Map(blocks.filter((b) => b.el).map((b) => [b.el as Element, b.top]))
      const shown: Array<[string, number]> = []
      view.state.doc.forEach((block, offset) => {
        block.descendants((node) => {
          if (node.type.name !== 'docNoteRef' || node.attrs.kind !== 'footnote') return true
          const id = String(node.attrs.id)
          if (node.attrs.mark == null) shown.push([id, Number(node.attrs.num)])
          if (!pages.has(id)) {
            const top = topOf.get(view.view.nodeDOM(offset) as Element)
            if (top !== undefined) pages.set(id, pageOfY(slices, top))
          }
          return false
        })
      })
      setFootnotePages(pages)
      const before = view.state.doc
      const tr = view.state.tr
      renumber(tr, 'footnote')
      const asked: Array<[string, number]> = []
      tr.doc.descendants((node) => {
        if (node.type.name !== 'docNoteRef') return true
        if (node.attrs.kind === 'footnote' && node.attrs.mark == null)
          asked.push([String(node.attrs.id), Number(node.attrs.num)])
        return false
      })
      const settle = noteSettleRef.current
      const go = settle.step(before, JSON.stringify(shown), JSON.stringify(asked))
      ;(window as unknown as Record<string, unknown>).__noteSettle = settle.stats
      if (!go) return
      const wasDirty = dirtyRef.current
      view.view.dispatch(tr.setMeta('addToHistory', false))
      dirtyRef.current = wasDirty
      carryDocSeen(view, before)
      settle.carry(view.state.doc)
      setNoteRenumbered((n) => n + 1)
    },
    [],
  )

  // an endnote entry as drawn in a section: its height and line box at that section's width and grid
  const endnoteItemIn = useCallback(
    (n: NoteInfo, i: number, sec: SectionSettings): PageNoteItem => {
      const no = noteNo('endnote', n.id, i)
      const fmt = noteFmt('endnote', n.id)
      const info = noteRenderInfoOf(n, no, sec, 'endnote', fmt)
      return {
        ...(fmt ? { fmt } : {}),
        no,
        id: n.id,
        ...noteContentOf(n, revisionDisplay),
        ...info,
      }
    },
    [noteRenderInfoOf, noteNo, noteFmt, revisionDisplay],
  )
  // endnote-area entries (shared by pagination preview and page slicing), in the final section
  const allEndnoteItems = useMemo<PageNoteItem[]>(() => {
    if (!section || endnotes.length === 0) return []
    const sec = sections[sections.length - 1]?.settings ?? section
    return endnotes.map((n, i) => endnoteItemIn(n, i, sec))
  }, [endnotes, sections, section, endnoteItemIn])

  // w:endnotePr w:pos="sectEnd": each section's endnotes print at its end (a section
  // that suppresses them hands them on); the last section's stay in the end area
  const sectEndnotesOn =
    noteSettings.endnote.pos === 'sectEnd' && sections.length > 1 && endnotes.length > 0
  const endnoteHomesRef = useRef<EndnoteHomes | null>(null)
  // read while rendering, so the first layout of a file already has the rows in place
  const endnoteHomes = useMemo(() => {
    if (!editor || !sectEndnotesOn) return null
    const next = endnoteHomesOf(editor.state.doc, sections)
    if (endnoteHomesRef.current?.sig !== next.sig) endnoteHomesRef.current = next
    return endnoteHomesRef.current
    // docVersion: the doc identity is what changes, and it is not a React value
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, sectEndnotesOn, sections, endnotes, docVersion])
  const endnoteLayout = useMemo(() => {
    if (!sectEndnotesOn || !endnoteHomes) return null
    const { groups, tail } = groupSectionEndnotes(
      allEndnoteItems,
      endnoteHomes,
      sections.map((s) => !!s.settings.noEndnote),
    )
    const listed = new Map(endnotes.map((n, i) => [n.id, [n, i] as const]))
    return {
      tail,
      // a row takes the width and grid of the section it is printed in
      groups: groups.map((group) => {
        const sec = sections[group.section]?.settings
        return {
          ...group,
          items: group.items.map((item) => {
            const at = listed.get(item.id)
            return sec && at ? endnoteItemIn(at[0], at[1], sec) : item
          }),
        }
      }),
    }
  }, [sectEndnotesOn, endnoteHomes, allEndnoteItems, sections, endnotes, endnoteItemIn])
  /** the entries of the end-of-document area */
  const endnoteItems = endnoteLayout?.tail ?? allEndnoteItems
  const sectEndnoteGroups = endnoteLayout?.groups ?? NO_SECT_ENDNOTES
  const tailEndnotes = useMemo(() => {
    if (!endnoteLayout) return endnotes
    const ids = new Set(endnoteLayout.tail.map((item) => item.id))
    return endnotes.filter((n) => ids.has(n.id))
  }, [endnotes, endnoteLayout])
  const editNoteRef = useRef(editNote)
  editNoteRef.current = editNote
  // before the pagination pass below: it measures the rows this puts in the flow
  useEffect(() => {
    if (editor)
      setSectionEndnotes(editor.view, sectEndnoteGroups, sections, (id) =>
        editNoteRef.current('endnote', id),
      )
  }, [editor, sectEndnoteGroups, sections])

  // canvas column mode (canvasColumnMode): 'mixed' paints every multi-column
  // document through the per-block column-layout decorations
  const colMode = useMemo<'none' | 'mixed'>(() => canvasColumnMode(sections), [sections])

  // Read Mode has no pages: equal columns shared by the whole document flow
  // through the reading page as one CSS multicol box (readModeColumnFlow)
  const readColFlow = useMemo(
    () => (readMode ? readModeColumnFlow(sections) : null),
    [readMode, sections],
  )

  // sectPr w:vAlign pages carry visual block translates (vAlignShiftSpecs), so
  // measurement must neutralize them exactly like mixed-column translates
  const hasVAlign = useMemo(
    () => sections.some((s) => s.settings.vAlign === 'center' || s.settings.vAlign === 'bottom'),
    [sections],
  )
  // vertical-text sections (verticalTextSpecs) ride the same translate channel
  const hasVertical = useMemo(() => sections.some((s) => sectionVertical(s.settings)), [sections])

  // single-flow measuring state for the columned canvas: it neutralizes the per-block
  // translates/gap compression (widths stay — line boxes must reflect column wrapping),
  // so DOM measurement yields 1-D coordinates matching the engine's column flow
  // (synchronous layout round-trip, no visible flicker)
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

  // real TOC page-number backfill: each heading's (docHeading) page from the
  // current pass's PageCut list. Returns page numbers matching docHeadings in
  // document order 1:1; null when not computable (page numbers left blank).
  const headingPages = useCallback((): number[] | null => {
    if (!editor || !section) return null
    const layout = layoutNow()
    if (!layout || layout.cuts.length === 0) return null
    const { pages, misses } = headingPagesOf(
      layout.blocks,
      layout.cuts,
      collectHeadings(editor.state.doc, editor.storage.listNumbering?.styles).map(
        (h) => editor.view.nodeDOM(h.pos) as HTMLElement | null,
      ),
    )
    const dbg = (window as unknown as { __pageDebug?: Record<string, unknown> }).__pageDebug
    if (dbg) dbg.headingPageMisses = ((dbg.headingPageMisses as number) ?? 0) + misses
    return pages
  }, [editor, section, layoutNow])

  // status-bar page number: real page slicing (same algorithm as the pagination preview). Edits remeasure with debounce; scrolling only relocates
  useEffect(() => {
    if (!doc || !section) {
      setPageInfo({ current: 1, total: 1 })
      setLastPageNo(null)
      setFirstPageNo(null)
      setEdgeSectionPages(null)
      pageLayoutRef.current = null
      pageOverlaysRef.current = null
      overlaysAsDrawnRef.current = false
      drawnCutsRef.current = null
      publishPageBoxes(null)
      return
    }
    const scroller = document.querySelector('.editor-scroll')
    if (!scroller) return
    // Blink lays text out at the zoomed font size and snaps line boxes to device
    // pixels, so block heights read under a 10% (or 88%) canvas zoom differ from
    // the 100% layout by up to a pixel per line — enough to move page breaks and
    // to park a paragraph in the wrong column of an unequal-width section
    // (genoffice#1970). Passes measure the canvas at zoom 1 and restore the
    // view zoom before the viewport-dependent reads (locate). What a pass
    // lays out is therefore the same at every zoom: a zoom change keeps this
    // effect and only locates again.
    const liveFactor = () =>
      canvasZoomOf(scroller.querySelector<HTMLElement>('.doc-zoom'), zoomLiveRef.current / 100)
    let factor = liveFactor()
    const mTopPx = canvasTop
    // shared paper = the widest section's page; narrower pages are centered on it
    const paperWPx = paperWidthPx(sections, sections[0]?.settings ?? section)
    const pageLeftOf = (set: SectionSettings) => pageLeftPx(set, paperWPx)
    const mixedPaper = sections.some((s) => pageLeftOf(s.settings) > 0.5)
    const contentH = twipsToPx(section.pageHeight) - effTopSingle - effBottomSingle
    let slices: PageSlice[] = []
    let timer: number | null = null
    let rowFillSig = ''
    // wrapped boxes placed on a page, by page: the obstacles the passes seed
    let pageBoxes: PageBoxObstacles = new Map()
    // passes a pass schedules for itself (widths / suppression applied late);
    // a document whose column widths never settle must not paginate forever
    const chain = new FollowUpChain()
    let selfScheduled = false
    // set by the cleanup: document.fonts.ready and other promise callbacks of
    // this run can still fire after the effect was re-created (a new section)
    // and would schedule a pass of this stale closure next to the live one
    let disposed = false
    let retrigger: string[] = []
    let passGen = 0
    const pushFollowEvent = (
      why: string,
      dirtyIndex: number | null,
      progress: boolean,
      verdict: string,
    ) => {
      const w = window as unknown as Record<string, unknown>
      const ev = (w.__followEvents ??= []) as Array<Record<string, unknown>>
      ev.push({
        t: Math.round(performance.now()),
        passGen,
        why,
        dirtyIndex,
        progress,
        verdict,
      })
      if (ev.length > 200) ev.splice(0, ev.length - 200)
    }
    // several reasons in one pass debounce into one follow-up; decoration-only
    // re-decisions (justify shrink, float flow) arrive after a pass and re-run
    // it from the changed block, through the same chain
    const followUpAt = (why: string, dirtyIndex: number | null, progress = false) => {
      retrigger.push(why)
      // While the phased tail streams every chunk already schedules the next
      // pass (and measures everything it finds): a follow-up here only adds a
      // second full pass per chunk (math-wrap chains ran 7 passes on the way).
      // The pass that runs once the tail settles sees the applied state.
      if (isPhasedContentPending()) {
        pushFollowEvent(why, dirtyIndex, progress, 'phased')
        return
      }
      const verdict = chain.request(why, dirtyIndex, progress)
      pushFollowEvent(why, dirtyIndex, progress, verdict)
      if (verdict !== 'run') return
      selfScheduled = true
      // A follow-up runs the whole-document pass: its dirtyIndex is only the
      // FIRST block of possibly many re-decided ones (width/columns/charSpace
      // pass the first re-wrapped block, justify-shrink/tab-wrap the minimum
      // position, rowFills the first row) — a fast path that checked one block
      // and skipped the pass could keep a slicing whose other blocks moved
      // (audit 2026-12-26). The follow-up chain is also only advanced by a
      // real pass (chain.beginPass): a skipped pass would leave its reasons
      // pending forever.
      onUpdate(null, dirtyIndex, true)
    }
    const followUp = (why: string, progress = false) => followUpAt(why, null, progress)
    // anchored drawings that get their size after a pass (picture decode, late
    // group layout) re-run it from their block; the preview never prints a pass
    // whose floats were measured before the boxes existed
    let layoutDoc: PmNode | null = null
    const floatWatch = new FloatWatch((changed) => {
      const pm = pmEl()
      let top: Element | null = changed[0]
      while (top && top.parentElement && top.parentElement !== pm) top = top.parentElement
      const bi = lastBlocks.findIndex((b) => b.el === top)
      followUpAt('float-geometry', bi >= 0 ? bi : null)
    })
    let secWidthSig = ''
    let charSpaceSig = ''
    let wrapApplied: ReadonlyMap<HTMLElement, string> | null = null
    const colWidthPass = newWidthPassState()
    // the body editor: an open first-page header editor is an earlier .ProseMirror
    const pmEl = () =>
      document.querySelector('.editor-scroll .ProseMirror.doc-page') as HTMLElement | null
    const locate = () => {
      const pm = pmEl()
      if (!pm || slices.length === 0) return
      factor = liveFactor()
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
        let insideGap = false
        for (const gap of pm.querySelectorAll<HTMLElement>(
          `${PAGE_TURN_SEL}, .page-repeat-header`,
        )) {
          if (gap.classList.contains('page-repeat-header') && insideFloatTable(gap)) continue
          const r = gap.getBoundingClientRect()
          if (r.top < midScreen) {
            gapAbove += Math.min(r.height, midScreen - r.top)
            pullUpAbove += Math.max(0, -parseFloat(gap.style.marginTop) || 0)
            if (midScreen < r.bottom && isPageTurn(gap)) insideGap = true
          }
        }
        // a midpoint inside a gap band lands on the band's top, i.e. the page
        // boundary itself: nudge it onto the page below (sub-pixel ties)
        const y = (midScreen - origin - gapAbove) / factor + pullUpAbove
        return pageAt(slices, insideGap ? y + 1 : y)
      }
      // the page whose gap box starts at or above the midpoint (inside a gap band
      // the page below it is current, where the DOM sum lands too)
      const fromCuts = () => {
        let page = 1
        for (const e of pagePaperEdges(drawnCutsRef.current ?? pageCuts, mTopPx)) {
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
    let paperLaid: [number | null, boolean] = [null, false]
    let paperDrawn: [number | null, boolean] | null = null
    let planDiff: PlanDiff[] = []
    // M-3: a pass whose measurement reproduces the last applied layout changes
    // nothing in the DOM; it only refreshes the diagnostics
    let noopSnap: {
      doc: PmNode
      zoom: number
      dirty: boolean
      epoch: number
      cutSig: string
      blocksSig: string
      flowsSig: string
      notesSig: string
      slicesSig: string
      slices: PageSlice[]
      blocks: BlockBox[]
      cuts: PageCut[]
      carries: FlowCarry[]
    } | null = null
    let noopPasses = 0
    // inputs outside the doc that change layout without touching it (fonts, table styles)
    let layoutInputEpoch = 0
    // incremental measure (GOAL 25): the previous pass's raw block trace — the
    // next pass reuses it for every top-level child before the first edited one
    let measureTrace: MeasureTrace | null = null
    let measureTraceEpoch = -1
    let measureReused = 0
    let measureNote = ''
    const blocksSignature = (bs: BlockBox[]): string => {
      let h = 2166136261
      const mix = (s: string) => {
        for (let i = 0; i < s.length; i++) {
          h ^= s.charCodeAt(i)
          h = Math.imul(h, 16777619)
        }
        h ^= 31
        h = Math.imul(h, 16777619)
      }
      for (const b of bs) {
        mix(
          `${b.top.toFixed(2)}|${b.height.toFixed(2)}|${b.section}|${b.docxIndex}|${b.floated ? 1 : 0}|${b.emptyPara ? 1 : 0}|${b.anchorOnly ? 1 : 0}|${b.spaceBeforePx ?? ''}|${b.spaceAfterPx ?? ''}|${b.leadFoldPx ?? ''}|${b.padBeforePx ?? ''}|${b.marginBeforePx ?? ''}|${b.lineLeadPx ?? ''}|${b.footnoteExtraPx ?? ''}|${b.leadMtPx ?? ''}|${b.pageRelVyPx ?? ''}|${b.carryAppliedPx ?? ''}|${b.shiftAppliedPx ?? ''}|${b.anchorDyPx ?? ''}|${b.floatPicture ? 1 : 0}|${b.floatTable ? 1 : 0}|${b.anchorShifted ? 1 : 0}|${b.oversizeLineH ?? ''}|${b.fixedWidthPx ?? ''}|${b.widthPx ?? ''}|${b.breakOnlyLineH ?? ''}|${b.isEndnotes ? 1 : 0}|${b.isFloatSpill ? 1 : 0}`,
        )
        if (b.lineOffsets) mix(b.lineOffsets.join(','))
        if (b.lineBoxes) mix(JSON.stringify(b.lineBoxes))
        if (b.tableRows) mix(JSON.stringify(b.tableRows))
        if (b.colWraps) mix(JSON.stringify(b.colWraps))
        if (b.noteBands) mix(JSON.stringify(b.noteBands))
      }
      return `${bs.length}:${h}`
    }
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
      let resumePages = 0
      let nearMiss = Infinity
      let nearPage = -1
      let nearTop = -1
      for (let p = dirtyPage - 1; p > 0; p--) {
        if (!isResumePage(lastPre, p)) continue
        resumePages++
        const page = lastPre[p]
        let k = -1
        for (let i = 0; i < d; i++) {
          const dist = Math.abs(blocks[i].top - page.start)
          if (dist < nearMiss) {
            nearMiss = dist
            nearPage = p
            nearTop = i
          }
          if (dist < 0.5) {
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
      resumeDiag = {
        ...resumeDiag,
        d,
        dirtyPage,
        pages: lastPre.length,
        resumePages,
        nearMiss: nearMiss === Infinity ? -1 : Math.round(nearMiss * 100) / 100,
        nearPage,
        nearTop,
        nearTopFloated: nearTop >= 0 ? !!blocks[nearTop]?.floated : false,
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
    const remeasure = () => {
      if (disposed) return
      // a pass during a PDF export re-slices under the print media and rebuilds
      // the preview; the export keeps its page list, so the new sheets print in
      // every later group
      if (scroller.closest('.app.pv-exporting')) {
        timer = window.setTimeout(remeasure, EXPORT_PASS_RETRY_MS)
        return
      }
      timer = null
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
        const liveZoom = canvasZoomOf(zoomEl, zoomLiveRef.current / 100)
        // Only column-layout documents need the zoom-1 layout (see
        // settleColumnFlowHeights / genoffice#1970): the swap re-lays out the
        // whole canvas twice per pass, which a single-flow document pays for
        // nothing. Without column flow, measure directly at the live zoom:
        // factor = liveZoom keeps every px conversion matching the DOM, and the
        // live zoom is read again on every pass, so a late zoom change is seen.
        const zoom1Layout = colMode !== 'none' || hasVAlign || hasVertical || mirrorMargins
        const swapZoom = zoom1Layout && zoomEl !== null && Math.abs(liveZoom - 1) > 0.0001
        const scrollTop = scroller.scrollTop
        const scrollLeft = scroller.scrollLeft
        if (swapZoom) zoomEl.style.zoom = '1'
        factor = swapZoom ? 1 : liveZoom
        let fast = false
        try {
          // the pass reads the page as it stands at zoom 1, without what the
          // last zoom needed (settleColumnFlowHeights)
          if (editor && zoom1Layout) clearColumnFlowFixes(editor.view)
          const drawnOn = paperDrawn && pmEl()
          if (drawnOn) setPaperBox(drawnOn, ...paperLaid)
          const turned =
            !!editor && syncVerticalCellBoxes(editor.view.dom as HTMLElement, editor.view)
          fast = Boolean(!turned && edited && edited.size > 0 && tryFastPass(edited))
          if (!fast) {
            if (!edited) fastReject = 'trigger'
            else if (edited.size === 0) fastReject = 'none'
            remeasurePass(dirty)
          }
          if (editor)
            syncReflections(
              editor.view.dom as HTMLElement,
              (editor.storage.listNumbering as { styles?: Map<string, StyleInfo> } | undefined)
                ?.styles,
            )
        } finally {
          // tables painted into columns keep, under the zoom, the height the
          // layout at zoom 1 gave them (border snapping, settleColumnFlowHeights)
          if (editor && zoom1Layout) recordColumnFlowHeights(editor.view)
          if (swapZoom) {
            zoomEl.style.zoom = String(liveZoom)
            factor = liveZoom
            // a table that came out taller moved the pages below it: what the
            // pass drew per page from its cuts is drawn again from the canvas
            // (a fast pass drew nothing, and moved nothing)
            if (editor && settleColumnFlowHeights(editor.view, liveZoom)) {
              const drawnOn = fast && paperDrawn && pmEl()
              if (!fast) {
                pageOverlaysRef.current?.(true, liveZoom)
                overlaysAsDrawnRef.current = true
              } else if (drawnOn && paperDrawn) setPaperBox(drawnOn, ...paperDrawn)
            }
            scroller.scrollTop = scrollTop
            scroller.scrollLeft = scrollLeft
          }
        }
        if (fast) {
          fastPasses++
          const dbg = (window as unknown as Record<string, Record<string, unknown>>).__pageDebug
          if (dbg) dbg.fastPasses = fastPasses
        }
        locate()
        // the layout stands for this document, whichever pass confirmed it
        layoutDoc = editor?.state.doc ?? null
      } finally {
        lastPassMs = performance.now() - lastPassAt
        lastPaginationPassAtRef.current = performance.now()
        // a pass that threw between the add and the pre-setPageGaps remove
        // must not leave the gap widgets hidden
        pmEl()?.classList.remove('measuring-natural')
      }
    }
    const remeasurePass = (dirty: number | null) => {
      const pm = pmEl()
      if (!pm) return
      const passStartScheduled = selfScheduled
      if (selfScheduled) chain.beginPass()
      else chain.reset()
      const passStartLog = [...chain.log]
      const passStartPasses = chain.passes
      layoutHealth.beginPass(!selfScheduled)
      selfScheduled = false
      retrigger = []
      const tStart = performance.now()
      let tMeasure = 0
      let tSlice = 0
      let sliceIters = 0
      let sliceSplit = ''
      let tocMs = 0
      // ---- perf instrumentation (GOAL 22): coupling-stage attribution ----
      const couplingMs: Record<string, number> = {}
      const timed = <T,>(name: string, fn: () => T): T => {
        const t0 = performance.now()
        try {
          return fn()
        } finally {
          couplingMs[name] = (couplingMs[name] ?? 0) + (performance.now() - t0)
        }
      }
      // --------------------------------------------------------------------------
      // ---- throwaway instrumentation (GOAL 22): where layout flushes land ----
      // a forced read pays whatever the preceding writes left dirty; an
      // expensive flushAt means pending layout work, a ~0 one means the next
      // stage's own read would have paid it anyway
      const flushMs: Record<string, number> = {}
      const flushAt = (name: string) => {
        const t0 = performance.now()
        void pm.offsetHeight
        flushMs[name] = Math.round(performance.now() - t0)
      }
      flushAt('entry')
      // --------------------------------------------------------------------------
      // consecutive anchor-paragraph runs collapse onto their band union before
      // measurement (layout-affecting, idempotent)
      timed('anchorBands', () =>
        syncAnchorBands(pm, factor, (doc?.parsed.compatibilityMode ?? 0) >= 15),
      )
      // later blocks were read before this pass's writes landed: one more
      // pass settles the chain (FollowUpChain refuses a repeating cause)
      const planOf = timed('blockPlans', () => blockPlans())
      const obstacleShadow = timed('obstacleShadow', () => newObstacleShadow())
      pageReaderShadow.enabled =
        import.meta.env.DEV ||
        (window as unknown as { __pageReaderShadow?: boolean }).__pageReaderShadow === true
      // the previous pass's block leads: where its gap widgets stand in the DOM
      const prevLayout = pageLayoutRef.current
      const pageLeads = prevLayout
        ? pageLeadsOf(prevLayout.cuts, prevLayout.blocks)
        : new Map<Element, number>()
      // header and footer drawings reaching into the body of each page of the previous
      // pass (its cuts name the variant and section a page shows)
      const headerObstacleCache = new Map<number, ReturnType<typeof hfPageBodyObstacles>>()
      const headerObstaclesOf = (pageIdx: number) => {
        const hit = headerObstacleCache.get(pageIdx)
        if (hit) return hit
        const cut = prevLayout?.cuts[pageIdx]
        const prevSecs = lastSecListRef.current
        const si = prevSecs ? Math.min(cut?.section ?? 0, prevSecs.length - 1) : 0
        const set = prevSecs ? prevSecs[si]?.settings : section
        let out: ReturnType<typeof hfPageBodyObstacles> = []
        if (cut && set) {
          const end = prevSecs?.[si]?.lastBlockIndex
          const hsi = end === undefined ? -1 : hfSections.findIndex((s) => s.lastBlockIndex === end)
          const at = hsi >= 0 ? hsi : si
          out = hfPageBodyObstacles(
            {
              header: hfResolveAt(at, 'header', cut.hf.variant).images,
              footer: hfResolveAt(at, 'footer', cut.hf.variant).images,
            },
            set,
            cut,
            { mirrorMargins, legacyBands },
          )
        }
        headerObstacleCache.set(pageIdx, out)
        return out
      }
      const firstPagePush = mTopPx - twipsToPx((sections[0]?.settings ?? section)?.marginTop ?? 0)
      if (!prevLayout) pageBoxes = new Map()
      const obstaclesChanged = timed('wrapObstacles', () =>
        syncWrapObstacles(
          pm,
          factor,
          editor.view,
          planOf,
          obstacleShadow,
          pageLeads,
          headerObstaclesOf,
          pageBoxes,
          !!prevLayout,
        ),
      )
      flushAt('afterWrapObstacles')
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
      timed('alignJoined', () => alignJoinedParagraphs(pm, factor, editor.view))
      flushAt('afterNaturalAlign')
      // a columned canvas measures + slices in the single-flow measuring state (fillLineBoxes
      // also reads the DOM for line sampling, so it must share the state); display-state DOM
      // reads like gap positioning happen outside the measuring state
      // first changed top-level child in the DOM: the incremental measure keeps
      // the recorded prefix strictly before it (dirty is a doc child index)
      let dirtyEl: HTMLElement | null = null
      if (dirty !== null && editor && Number.isInteger(dirty) && dirty >= 0) {
        const doc0 = editor.state.doc
        if (dirty < doc0.childCount) {
          let pos = 0
          for (let i = 0; i < dirty; i++) pos += doc0.child(i).nodeSize
          const dom = editor.view.nodeDOM(pos)
          let el = dom instanceof HTMLElement ? dom : null
          while (el && el.parentElement && el.parentElement !== pm)
            el = el.parentElement as HTMLElement
          if (el && el.parentElement === pm) dirtyEl = el
        }
      }
      const traceEpoch = layoutInputEpoch
      const traceForPass =
        measureTrace && measureTraceEpoch === traceEpoch && dirtyEl ? measureTrace : null
      const measured = measureSingleFlow(pm, () => {
        const t0 = performance.now()
        const origin = pm.getBoundingClientRect().top + mTopPx * factor
        const measuredContent = measureBlocks(
          pm,
          origin,
          factor,
          planOf,
          true,
          floatCarriesOf(editor.state),
          { dirtyEl, trace: traceForPass },
        )
        const { blocks, totalHeight, floats, sectBreaks } = measuredContent
        measureTrace = measuredContent.trace ?? null
        measureTraceEpoch = traceEpoch
        measureReused = measuredContent.reusedChildren ?? 0
        measureNote = measuredContent.reuseNote ?? ''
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
        const passCtx: PassContext = {
          sections,
          section,
          delSectBreaks,
          endnoteItems,
          endnoteSeparatorPx: noteSeparatorPx('endnote'),
          hfHeightsOf,
          singleHfPx,
          singleGeom: { contentHeight: contentH, forceBreak: false, ...singleVariantGeom },
          evenOddHf,
          titlePg,
          // when the canvas column layout is inactive, measure as full-width single flow
          dropCols: colMode === 'none' || viewMode !== 'print',
          seamCuts: colMode === 'mixed' && viewMode === 'print' && !readMode,
          // a turn shape keeps one translate per paragraph: mirrored pages
          // move every other page sideways, so their turns push whole
          seamTurns: !mirrorMargins,
          blockMetaOf,
          ...(hasVertical ? { inlineExtraOf: blockInlineExtraPx } : {}),
          factor,
          resumeFor: (bs, secSig) => resumeFor(bs, secSig, dirty) ?? undefined,
          ...(hasNoteColumns
            ? { noteColumns: { of: noteColumnsOf, stats: noteColumnsStatsRef.current } }
            : {}),
          out: sliceOut,
        }
        const flow = timed('prepareFlow', () =>
          prepareFlow({ blocks, totalHeight, floats, sectBreaks }, passCtx),
        )
        const secList = flow.secList
        lastSecListRef.current = secList
        const hfHs = secList ? flow.hfHeights : null
        const geoms = flow.geoms
        const t1 = performance.now()
        const { slices: s, cuts, resumed } = sliceFlow(flow, passCtx)
        if (resumed) resumePasses++
        tSlice = performance.now() - t1
        lastPre = sliceOut.preParity ?? []
        lastOut = sliceOut
        lastSecSig = flow.secSig
        sliceIters = sliceOut.iterations ?? 0
        sliceSplit = `${Math.round(sliceOut.fillMs ?? 0)}+${Math.round(sliceOut.sliceRunMs ?? 0)}`
        return {
          blocks,
          secList,
          hfHs,
          s,
          cuts,
          geoms,
          flow,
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
      })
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
      flushAt('afterMeasure')
      slices = measured.s
      pageCuts = cuts
      drawnCutsRef.current = null
      lastBlocks = blocks
      lastPassChildCount = editor?.state.doc.childCount ?? lastPassChildCount
      const pageNotes = timed('pageNotes', () => pageFootnotesOf(blocks, slices))
      const tSig0 = performance.now()
      const cutSig = JSON.stringify(
        cuts.map((c) => [
          c.start,
          c.end,
          c.section,
          c.regions ?? null,
          c.repeatHeader ?? null,
          c.continuedSection ?? false,
          c.physHeight ?? null,
          c.liftTop ?? null,
          c.leadSpill ?? null,
          !!c.leadTable,
          !!c.cutTable,
          !!c.tailTable,
          c.lead,
          c.capacityPx,
          c.usedPx,
          c.physUsedPx,
          c.padPx,
          c.hf,
          !!c.leadDropsSpaceBefore,
          c.leadMtPx ?? null,
          c.pageNo,
          c.display,
          !!c.blank,
          c.floats,
          c.anchored,
          c.boxes,
        ]),
      )
      const blocksSig = blocksSignature(blocks)
      const flowsSig = JSON.stringify([
        measured.rowSplits,
        rowFills,
        floatVShifts,
        floatPullUps,
        floatCarries,
        floatFlows,
        floatSplits,
        oversizeClips,
        floats.map((f) => [
          f.top,
          f.height,
          f.anchorTop,
          f.pinned,
          f.pageRelV,
          f.pageRelFromPage ?? false,
          f.noSpill ?? false,
        ]),
      ])
      const notesSig = JSON.stringify(pageNotes)
      const slicesSig = JSON.stringify(measured.s)
      const sigMs = Math.round(performance.now() - tSig0)
      if (
        editor &&
        !obstaclesChanged &&
        noopSnap &&
        noopSnap.doc === editor.state.doc &&
        noopSnap.zoom === factor &&
        noopSnap.dirty === dirtyRef.current &&
        noopSnap.epoch === layoutInputEpoch &&
        noopSnap.cutSig === cutSig &&
        noopSnap.blocksSig === blocksSig &&
        noopSnap.flowsSig === flowsSig &&
        noopSnap.notesSig === notesSig &&
        noopSnap.slicesSig === slicesSig
      ) {
        noopPasses++
        slices = noopSnap.slices
        pageCuts = noopSnap.cuts
        lastBlocks = noopSnap.blocks
        const dbg = (window as unknown as Record<string, unknown>).__pageDebug as
          Record<string, unknown> | undefined
        if (dbg) {
          Object.assign(dbg, {
            slices,
            fastPasses,
            fastReject,
            pageCuts,
            passGen,
            noopPasses,
            planDiff,
            carriedSamples,
            resumePasses,
            retrigger,
            retriggerLog: chain.log,
            followUps: chain.passes,
            layoutHealth: layoutHealth.snapshot(),
            remeasureMs: performance.now() - tStart,
            coupling: couplingMs,
            flush: flushMs,
            measureMs: tMeasure,
            sliceMs: tSlice,
            sliceIters,
            sliceSplit,
            commitMs: undefined,
            syncMs: undefined,
            gapsBuildMs: undefined,
            setGapsMs: undefined,
          })
        }
        const hist = ((window as unknown as Record<string, unknown>).__passHistory ??= []) as Array<
          Record<string, unknown>
        >
        hist.push({
          t: Math.round(performance.now()),
          passGen,
          outcome: 'noop',
          passStartScheduled,
          passStartLog,
          passStartPasses,
          selfScheduled,
          retrigger: [...retrigger],
          retriggerLog: [...chain.log],
          followUps: chain.passes,
          loopStops: chain.stops,
          noopPasses,
          fastReject,
          remeasureMs: Math.round(performance.now() - tStart),
          measureMs: Math.round(tMeasure),
          sliceMs: Math.round(tSlice),
          measureCache: {
            hit: measureReused > 0,
            reused: measureReused,
            blocks: blocks.length,
            note: measureNote,
            dirty,
          },
          rowFillsLen: rowFills.length,
          sigMs,
          tocMs,
          dirtyRef: dirtyRef.current,
        })
        if (hist.length > 200) hist.splice(0, hist.length - 200)
        return
      }
      passGen++
      const floatWatchRec = timed('floatWatch', () => floatWatch.record(pm))
      pageLayoutRef.current = {
        passGen,
        blocks,
        slices,
        sections: secList ?? [],
        cuts,
        geoms: measured.geoms,
        hfHeights: hfHs ?? [singleHfPx],
        rowSplits: measured.rowSplits,
        carries: [],
        floats,
        floatPullUps,
        flow: measured.flow,
        pageNotes,
      }
      if (mirrorMargins) locateCaretPageRef.current()
      const blockIndex = timed('blockIndex', () => new BlockIndex(blocks))
      // document-end footer shows the last page's displayed number, not the physical count
      if (slices.length > 0) {
        const lastIdx = slices.length - 1
        const num = secList ? pageNumbers(slices, secList)[lastIdx] : slices.length
        // same values: keep the state object — a fresh object re-renders the
        // whole App after every pass even when the numbers did not move
        const lastText = cuts[lastIdx]?.display ?? String(num)
        setLastPageNo((prev) =>
          prev && prev.num === num && prev.text === lastText ? prev : { num, text: lastText },
        )
        const firstText = cuts[0]?.display ?? null
        setFirstPageNo((prev) => (prev === firstText ? prev : firstText))
        const counts = sectionPageCounts(slices)
        const first = counts[0]
        const last = counts[lastIdx]
        setEdgeSectionPages((prev) =>
          prev?.first === first && prev.last === last ? prev : { first, last },
        )
      }
      // locked table lines are read by the TOC refresh and again by the gap
      // builder's DOM backfill: one walk per pass, shared by both
      let lockedLinesPass: Set<number> | null = null
      const lockedLinesOnce = (): Set<number> => {
        if (!lockedLinesPass)
          lockedLinesPass = lockedTableLines(editor!.state.doc, doc.parsed.blocks ?? EMPTY_BLOCKS)
        return lockedLinesPass
      }
      // Auto-refresh TOC page numbers from the fresh slicing, like Word's field
      // update. Gated on dirtyRef — our pagination approximates Word's, so a
      // pristine open keeps the file's numbers. History-exempt: a field result
      // change is not an edit to undo.
      const tTocA = performance.now()
      if (editor && dirtyRef.current && slices.length > 0) {
        // probe-visible timing (GOAL 24p): the TOC refresh dispatches into the
        // view inside the pass and re-arms the edit timer — __tocLog attributes
        // its cost and shows which passes dispatch
        const tToc = performance.now()
        const headings = timed('tocHeadings', () =>
          collectHeadings(editor.state.doc, editor.storage.listNumbering?.styles),
        )
        const tDisplays = performance.now()
        // heading pos → top-level block top: one TopLevelPositions walk instead
        // of a linear view.nodeDOM(pos) per heading (211 × 7700 siblings)
        const positions = new TopLevelPositions(editor.view)
        const topByPos = new Map<number, number>()
        for (const b of blocks) {
          if (!b.el) continue
          const range = positions.of(b.el)
          if (range) topByPos.set(range.from, b.top)
        }
        // as the header/footer numbers show it: the section's format, and its chapter number
        const displays = headings.map((h) => {
          const top = topByPos.get(h.pos)
          if (top === undefined) return undefined
          const idx = Math.min(Math.max(pageOfY(slices, top) + 1, 1), slices.length)
          return cuts[idx - 1]?.display
        })
        const tLocked = performance.now()
        const tr = editor.state.tr
        const lockedLines = lockedLinesOnce()
        const tApply = performance.now()
        if (applyTocPageDisplays(editor.state.doc, tr, headings, displays, lockedLines)) {
          const tDispatch = performance.now()
          tr.setMeta('addToHistory', false)
          tr.setMeta(TOC_PAGE_REFRESH_META, true)
          const before = editor.state.doc
          editor.view.dispatch(tr)
          const tCarry = performance.now()
          // a field refresh is not a user edit: keep the AI freshness baseline
          carryDocSeen(editor, before)
          const wToc = window as unknown as {
            __tocLog?: Array<{ t: number; ms: number; parts: Record<string, number> }>
          }
          if (!wToc.__tocLog) wToc.__tocLog = []
          const done = performance.now()
          wToc.__tocLog.push({
            t: Math.round(tToc),
            ms: Math.round(done - tToc),
            parts: {
              build: Math.round(tDisplays - tToc),
              displays: Math.round(tLocked - tDisplays),
              locked: Math.round(tApply - tLocked),
              apply: Math.round(tDispatch - tApply),
              dispatch: Math.round(tCarry - tDispatch),
              carry: Math.round(done - tCarry),
            },
          })
          if (wToc.__tocLog.length > 50) wToc.__tocLog.splice(0, wToc.__tocLog.length - 50)
        }
      }
      tocMs = Math.round(performance.now() - tTocA)
      if (editor && footnotePerPageRef.current)
        timed('footnotePages', () => settleFootnotePages(blocks, slices, pageNotes))
      // M-4: while the tail streams early passes only measure and slice; the
      // DOM apply stages (gaps, floats, overlays, annotations) run on the last
      // streaming pass (tail within STREAMING_APPLY_REMAINING) and at settle
      if (isPhasedContentPending() && phasedContentRemaining() > STREAMING_APPLY_REMAINING) return
      // M4 always-on pagination in the canvas: render page gaps before page-leading blocks
      // (print view only; gaps don't count as content — measureBlocks subtracts them, so
      // slice results are gap-independent and refresh is idempotent)
      let tGapsBuild: number | undefined
      let tSetGaps: number | undefined
      let tCommit: number | undefined
      const tGaps0 = performance.now()
      if (editor) {
        const gaps: PageGapSpec[] = []
        // mid-paragraph gaps by their paragraph: a paragraph the column layout
        // turns from a page's last column to the next page's first carries its
        // gap at the tail's x and with the head's lift (turnGap below)
        const lineGapOf = new Map<HTMLElement, PageGapSpec>()
        // in-table gap height per split floating table (its anchor paragraph
        // skips the same distance to start beside the last portion)
        const carryGaps = new Map<number, number>()
        const overlayCutAnchors: LineAnchor[] = []
        const nestedGaps: NestedTableGap[] = []
        const overlayPages: number[] = []
        const carries: FlowCarry[] = []
        const lineRectsOf = createLineRectsCache()
        const gapIds = new Set<string>()
        let firstPageFloats: { els: HTMLElement[]; key: string } | undefined
        let lastPageFloats: { els: HTMLElement[]; key: string } | undefined
        if (viewMode === 'print' && !readMode) {
          const pmRect = pm.getBoundingClientRect()
          // per-page header/footer for the gaps (previous page's footer + next page's
          // header), variant-selected like the pagination preview (first page / odd-even /
          // per-section references), with real page numbers for the '#' marker
          const parsed = doc.parsed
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
            // the floating ones its lines keep off come along as shapers (hfStripImages)
            const split = (imgs?: HfImage[] | null) => ({
              images: hfStripImages(imgs),
              floats: [
                ...(kind === 'header' && pendingWatermarkImage ? [pendingWatermarkImage] : []),
                ...(imgs?.filter(
                  (img) =>
                    img.floating &&
                    !hfImageHangsOnPara(img) &&
                    !(watermarkDirty && (img.wordArt || img.watermark)),
                ) ?? []),
              ],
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
          const hfOfPage = (idx: number) => cuts[idx].hf
          /** width a strip is laid out at: the declaring section's column (hfPartWidthPx) */
          const stripColumnW = (hf: ReturnType<typeof pageHfOf>, kind: 'header' | 'footer') =>
            secList
              ? { columnW: hfPartWidthPx(secList, hf.section, kind, hf.variant, hf.owner) }
              : {}
          // Like Word there is no variant switcher: a header/footer part is edited on the
          // page that shows it. Every page turn carries both strips, empty ones too, so a
          // double-click in any page's margin opens its own part in place (hfMarginDblClick)
          // instead of the copy on the first or last page.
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
          /** the same for its floating footer pictures: paragraph offsets measure from the footer strip's top */
          const footFloatBoxOf = (pageIdx: number): HfFloatBox => {
            const s = secList?.[slices[pageIdx].section]?.settings ?? section
            const box = floatBoxOf(pageIdx)
            return {
              ...box,
              paraOriginY: box.pageH - sectionPageBox(s).footerDist - hfOfPage(pageIdx).footerPx,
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
          const mixedWidths =
            mixedPaper ||
            mirrorMargins ||
            (canvasSet != null &&
              (secList ?? []).some(
                (s) =>
                  Math.abs(
                    twipsToPx(
                      s.settings.pageWidth - s.settings.marginLeft - s.settings.marginRight,
                    ) - canvasContentWPx,
                  ) > 0.5,
              ))
          // equal-width docs: strip centered, clamped to the canvas paper. Differing-width
          // docs: strip gets its section's width and is aligned to the body blocks' left
          // edge afterwards by measurement (alignGapHfStrips) — gap-box origins vary per
          // gap kind, so no static left works here
          const sizeGapHf = (el: HTMLElement, box: { contentWidth: number }) => {
            if (mixedWidths) {
              el.style.width = `${box.contentWidth}px`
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
            mixedWidths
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
            if (slice.start === slices[k].start && slices[k].end > slices[k].start) return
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
              marginBottom: bodyBottomPx(prevSec, prevHf),
              marginLeft: twipsToPx(nextSec.marginLeft),
              marginRight: twipsToPx(nextSec.marginRight),
              // header/footer strip inset on the paper (alignGapHfStrips): survives
              // the inline/in-cell gaps below overriding marginLeft/Right with the host
              // block's paper offset (which folds in paragraph indents and cell positions)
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
            const noteCols = items[0]?.cols ?? null
            const fnH =
              items.length > 0 ? noteAreaPx(items, noteCols) + noteSeparatorPx('footnote') : 0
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
            {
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
              sizeGapHf(el, box)
              // the footer belongs to the page ABOVE the gap: its own section's
              // left margin, not the next section's (alignGapHfStrips)
              el.style.setProperty('--hf-ml', `${bodyLeftOf(prevSec, k)}px`)
              hfEls.push(el)
            }
            {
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
              sizeGapHf(el, box)
              el.style.setProperty('--hf-ml', `${bodyLeftOf(nextSec, k + 1)}px`)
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
            // the floating footer pictures of the page above the gap, hung from its bottom edge
            const footBox: HfFloatBox | null =
              gapFooter.floats.length > 0
                ? { ...footFloatBoxOf(k), belowPaperPx: GAP_BAND + metrics.marginTop }
                : null
            if (footBox)
              for (const img of gapFooter.floats)
                hfEls.push(
                  tagHfFloatEl(makeHfFloatImgEl(img, footBox, 'gapFoot'), gapFooter, k, 'footer'),
                )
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
                    hfKey: `e${gapHfDrawn}·${pageNoTextOf(k)}·${pageNoTextOf(k + 1)}·${visiblePages}·${sectionPages[k]}/${sectionPages[k + 1]}·${gapFooter.section}${gapFooter.variant[0]}·${gapHeader.section}${gapHeader.variant[0]}·${hfSig(gapFooter.value)}·${hfSig(gapHeader.value)}·f${floatSig(gapHeader.floats)}·ff${footBox ? `${floatSig(gapFooter.floats)}@${Math.round(footBox.paraOriginY ?? 0)},${Math.round(footBox.pageH)},${Math.round(footBox.belowPaperPx ?? 0)},${Math.round(footBox.paperX ?? 0)}` : ''}·g${mixedWidths ? 1 : 0}:${stripGeomSig(prevSec, k)}:${stripGeomSig(nextSec, k + 1)}·h${docHyphenationSig()}`,
                  }
                : {}
            // previous page's footnotes: rendered into the top of the gap (page-bottom area), with the gap enlarged by the reserved height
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
                noteCols,
              )
              // the area hangs a few px below the body's end (.page-gap-notes): not onto a picture there
              if (prevHf.footerRisePx) notes.style.marginTop = '-5px'
              notesKey = `${prevHf.footerRisePx ? 'r' : ''}${noteCols ? `c${noteCols.count}:${Math.round(noteCols.gapPx)}:` : ''}${Math.round(fnH)}:${notesLeft.toFixed(1)}:${contentW.toFixed(1)}:${noteSettings.footnote.numFmt ?? ''}${notesBeneathText ? 'b' : ''}:${items.map((n) => `${n.no}${n.fmt ?? ''}${n.part ? `[${n.part.fromPx.toFixed(1)}+${n.height.toFixed(1)}]` : ''}${n.text}`).join('|')}:h${docHyphenationSig()}`
              notesMetrics = {
                ...notesMetrics,
                marginBottom: metrics.marginBottom + fnH,
                bodyMarginBottom: metrics.marginBottom,
              }
            }
            const markShown = () => items.forEach((n) => gapIds.add(n.id))
            // the gap of a page that ends at a row boundary, padded to the paper bottom
            // with the page's notes above it
            const rowGapPad = Math.max(Math.round(remaining), Math.round(fnH))
            const rowGapMetrics: GapMetrics =
              rowGapPad > 0
                ? {
                    ...metrics,
                    marginBottom: metrics.marginBottom + rowGapPad,
                    bodyMarginBottom: metrics.marginBottom,
                  }
                : metrics
            const rowGapNotes = () => {
              if (!notes) return {}
              if (!notesBeneathText) notes.style.top = `${5 + rowGapPad - Math.round(fnH)}px`
              markShown()
              return { notes, notesKey }
            }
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
              if (notes && pad > 0 && !notesBeneathText) notes.style.top = `${5 + pad}px`
              gaps.push({
                el,
                page: k + 1,
                boundaryY: slice.start,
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
                ...(cut.leadDropsSpaceBefore
                  ? {
                      suppressLeadMt: true,
                      leadDropPx: droppedLeadSpacePx(
                        el,
                        blocks[lead.block - 1]?.el,
                        blocks[lead.block - 1]?.flowSpaceAfterPx,
                      ),
                    }
                  : {}),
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
                if (notes && pad > 0 && !notesBeneathText) notes.style.top = `${5 + pad}px`
                gaps.push({
                  pos: editor.state.doc.content.size,
                  kind: 'inline',
                  page: k + 1,
                  boundaryY: slice.start,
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
                  ...(notes ? { notes, notesKey } : {}),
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
            const cutOff = lead.lineOffset ?? 0
            if (lead.kind === 'row' || lead.kind === 'cell') {
              // the previous pass's gap rows and repeated headers are not rows of the
              // measured table (domTableRows): index the same list
              const realRows = outerTableRows(b.el)
              if (lead.kind === 'row') {
                const tr = realRows[lead.row ?? -1]
                if (!tr) {
                  missCut(`row ${lead.row} beyond ${realRows.length} DOM rows`)
                  return
                }
                // the I11 shadow of the row sampler: the measured row top must still be
                // where the DOM row sits (a tr's offset includes the in-table gaps and
                // the phantom-row residue above it, like the sampler reads them)
                const gapRects = blockGapRects(b.el)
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
                try {
                  const $pos = editor.view.state.doc.resolve(editor.view.posAtDOM(tr, 0))
                  // w:tblHeader repetition: the engine reserved slice.repeatHeader.height
                  // at the top of this page's column, so cloning the source header rows
                  // below the gap fills exactly that space. Clones are decorations —
                  // page-gap-inline keeps them out of the virtual coordinates.
                  const repeat = repeatHeaderClones(tr, slice.repeatHeader?.height, factor)
                  const repeatHeaderEls = repeat?.els
                  const repeatHeaderPx = repeat?.px ?? 0
                  repeatHeaderEls?.forEach((el) => el.classList.add('page-gap-inline'))
                  // the spanning gap cell must cover exactly the table's column
                  // grid: a wider colSpan adds phantom columns, which collapses
                  // colgroup-less fixed-layout tables to ~1px columns (makeGapEl)
                  const gridCols = tableGridCols(tr.closest('table'))
                  for (let d = $pos.depth; d > 0; d--) {
                    if ($pos.node(d).type.name === 'docTableRow') {
                      gaps.push({
                        pos: $pos.before(d),
                        kind: 'table',
                        cols: gridCols,
                        page: k + 1,
                        boundaryY: slice.start,
                        ...(fsplit ? { floatGap: true } : {}),
                        ...(repeatHeaderPx > 0 ? { repeatHeaderPx } : {}),
                        metrics: rowGapMetrics,
                        ...rowGapNotes(),
                        ...hfProps,
                        ...(repeatHeaderEls
                          ? {
                              repeatHeaderEls,
                              repeatHeaderKey: repeat!.key,
                            }
                          : {}),
                      })
                      if (fsplit) {
                        const gapH = rowGapMetrics.marginBottom + GAP_BAND + metrics.marginTop
                        carryGaps.set(fsplit.blockTop, (carryGaps.get(fsplit.blockTop) ?? 0) + gapH)
                      }
                      break
                    }
                  }
                } catch {
                  // posAtDOM failed: skip decorating this round
                  missCut(`row ${lead.row} has no ProseMirror position`)
                }
                return
              }
              // in-row cut point (page break between a cell's lines): anchor at the first line after it
              const cutRow =
                lead.row !== undefined && lead.row >= 0 ? (realRows[lead.row] ?? null) : null
              const anchor = nextLineAnchor(b.el, cutOff, factor, lineRectsOf)
              if (anchor == null) {
                missCut(`no line anchor after the cut in row ${lead.row}`)
                return
              }
              // anchors inside the read-only nested-table NodeView have no distinct PM
              // position (posAtDOM collapses them all to the node start), so no widget
              // can reach them: the gaps go into the view's DOM (syncNestedTableGaps,
              // pos is unused there), and a turn neither helper can place stays an
              // overlay marker
              if (anchorElement(anchor)?.closest('.doc-nested-table')) {
                // a turn between two of its rows: an in-table gap row, padded to the
                // paper bottom like a row cut
                const row = nestedRowAtCut(anchor, NESTED_ROW_TOL_PX * factor)
                const table = row?.closest('table')
                if (row && table) {
                  nestedGaps.push({
                    row,
                    gap: {
                      pos: 0,
                      kind: 'table',
                      cols: tableGridCols(table),
                      page: k + 1,
                      boundaryY: slice.start,
                      metrics: rowGapMetrics,
                      ...rowGapNotes(),
                      ...hfProps,
                    },
                  })
                  return
                }
                // a turn between a row's lines: Word splits the row, each cell
                // carrying on at the next page's top
                // Word 2013+ cells keep widow/orphan control (as planRowSplit)
                const cellWidow = b.modernTableHeaders === true && !b.cellWidowOff
                const split = nestedRowSplit(
                  anchor,
                  factor,
                  NESTED_ROW_TOL_PX,
                  (cell, off) => nextLineAnchor(cell, off, factor, lineRectsOf),
                  cellWidow,
                )
                if (split) {
                  const last = split.cells.length - 1
                  if (notes && !notesBeneathText)
                    notes.style.top = `${5 + split.cells[last].liftPx}px`
                  markShown()
                  nestedGaps.push({
                    row: split.row,
                    gap: {
                      pos: 0,
                      kind: 'cell',
                      page: k + 1,
                      boundaryY: slice.start,
                      metrics: notesMetrics,
                    },
                    cells: split.cells.map(({ mark, liftPx, block }, i) => {
                      const r = block.getBoundingClientRect()
                      return {
                        mark,
                        liftPx,
                        gap: {
                          pos: 0,
                          kind: 'cell' as const,
                          page: k + 1,
                          boundaryY: slice.start,
                          metrics: {
                            ...notesMetrics,
                            marginBottom: notesMetrics.marginBottom + liftPx,
                            bodyMarginBottom: metrics.marginBottom,
                            marginLeft: (r.left - pmRect.left) / factor - pageLeftOf(nextSec),
                            marginRight: (pmRect.right - r.right) / factor - pageLeftOf(nextSec),
                          },
                          // one set of notes and header/footer strips, on the gap painted last
                          ...(i === last
                            ? { ...(notes ? { notes, notesKey } : {}), ...hfProps }
                            : {}),
                        },
                      }
                    }),
                  })
                  return
                }
                overlayCutAnchors.push(anchor)
                overlayPages.push(k + 1)
                return
              }
              const pos = posFromAnchor(editor.view, anchor)
              if (pos == null) {
                missCut(`cell lead has no ProseMirror position`)
                return
              }
              const cutCell = singleCutCell(cutRow, anchor, factor)
              const rowEdgeOf = (gapLeft: number) => {
                const rr = cutRow?.getBoundingClientRect()
                return cutRow && rr
                  ? {
                      rowEdge: {
                        left: (rr.left - gapLeft) / factor,
                        width: rr.width / factor,
                        ...splitRowEdges(cutRow),
                      },
                    }
                  : {}
              }
              // a row the page plan split over its cells: one in-cell gap per cell that carries on
              const split = rowCellCutsAt(measured.rowSplits, b.top, lead.row ?? -1, slice.start)
              // the header rows the table repeats lead the row's part on the next page
              const repeat = cutRow
                ? repeatHeaderClones(cutRow, slice.repeatHeader?.height, factor)
                : null
              const cellGaps: PageGapSpec[] = []
              // (not under a mixed-column page: the pull-up over its vacated space
              // rides the single band or the marker below)
              for (const { cut, anchor: at, block } of splitRowAnchors(
                cutRow,
                pullUp > 0.5 ? [] : split.cuts,
                factor,
                lineRectsOf,
              ) ?? []) {
                const cellPos = posFromAnchor(editor.view, at)
                const site =
                  cellPos == null ? null : splitGapSite(editor.view, cellPos, block, factor)
                if (!site) {
                  cellGaps.length = 0
                  break
                }
                // the widget's containing block is the host's content box
                const hostCs = getComputedStyle(site.host)
                const hostRect = site.host.getBoundingClientRect()
                const inset = (side: 'Left' | 'Right') =>
                  ((parseFloat(hostCs[`padding${side}`]) || 0) +
                    (parseFloat(hostCs[`border${side}Width`]) || 0)) *
                  factor
                const r = {
                  left: hostRect.left + inset('Left'),
                  right: hostRect.right - inset('Right'),
                }
                cellGaps.push({
                  pos: site.pos,
                  kind: 'cell',
                  page: k + 1,
                  boundaryY: slice.start,
                  liftPx: cut.liftPx + site.gapPx,
                  beforePx: cut.beforePx - site.gapPx,
                  ...(repeat ? { repeatPx: repeat.px } : {}),
                  ...(site.after ? { after: true as const } : {}),
                  metrics: {
                    ...metrics,
                    marginLeft: (r.left - pmRect.left) / factor - pageLeftOf(nextSec),
                    marginRight: (pmRect.right - r.right) / factor - pageLeftOf(nextSec),
                  },
                  // the turn's own gap carries the strips; the rest only draw
                  ...(cut.cell === split.turnCell
                    ? {
                        ...hfProps,
                        ...rowEdgeOf(pmRect.left + pageLeftOf(nextSec) * factor),
                        ...(repeat
                          ? {
                              repeatHeaderEls: repeat.els,
                              repeatHeaderKey: repeat.key,
                              repeatHeaderPx: repeat.px,
                              repeatCols: cutRow
                                ?.closest('table')
                                ?.querySelector(':scope > colgroup'),
                            }
                          : {}),
                      }
                    : { peer: true as const }),
                })
              }
              if (cellGaps.some((g) => !g.peer)) {
                gaps.push(...cellGaps)
              } else if (cutCell) {
                // a row cut without a plan, one cell crossing: a real inline gap band; bleed to the paper
                // edges from the anchor's block (the widget's containing block)
                const r = (
                  anchorElement(anchor)?.closest('td > *, th > *') ?? cutCell
                ).getBoundingClientRect()
                gaps.push({
                  pos,
                  kind: 'cell',
                  page: k + 1,
                  boundaryY: slice.start,
                  metrics: {
                    ...notesMetrics,
                    // rect offsets from the paper edge already include the page margins
                    marginLeft: (r.left - pmRect.left) / factor - pageLeftOf(nextSec),
                    marginRight: (pmRect.right - r.right) / factor - pageLeftOf(nextSec),
                  },
                  ...(pullUp > 0.5 ? { pullUp } : {}),
                  ...(notes ? { notes, notesKey } : {}),
                  ...rowEdgeOf(pmRect.left + pageLeftOf(nextSec) * factor),
                  ...hfProps,
                })
                markShown()
              } else {
                // neither: the zero-height dashed marker (it can't host header/footer strips)
                gaps.push({ pos, kind: 'cut', page: k + 1, metrics })
              }
              return
            }
            // mid-paragraph page break (line-level cut point): insert an inline gap at the
            // broken line. Fallback: font-load reflow can leave lineStartAnchor's exact-offset
            // match just outside tolerance; the first line after the cut still gets the gap
            const anchor =
              lineStartAnchor(b.el, cutOff, factor, lineRectsOf) ??
              nextLineAnchor(b.el, cutOff, factor, lineRectsOf)
            const pos = anchor ? posFromAnchor(editor.view, anchor) : undefined
            if (pos == null) {
              console.warn('[pagination] no line anchor at page boundary', slice.start)
              missCut('no line anchor at the cut')
              return
            }
            // fold the block's offset from the paper edge (page margin + indent) into negative margins so the gap spans exactly the paper width
            const elRect = b.el.getBoundingClientRect()
            const lineGap: PageGapSpec = {
              pos,
              page: k + 1,
              boundaryY: slice.start,
              metrics: {
                ...notesMetrics,
                marginLeft: (elRect.left - pmRect.left) / factor - pageLeftOf(nextSec),
                marginRight: (pmRect.right - elRect.right) / factor - pageLeftOf(nextSec),
              },
              ...(pullUp > 0.5 ? { pullUp } : {}),
              ...(notes ? { notes, notesKey } : {}),
              ...hfProps,
            }
            gaps.push(lineGap)
            lineGapOf.set(b.el, lineGap)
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
          // the last page has no gap under it; its floating footer pictures ride a
          // zero-height widget at the document end
          if (slices.length > 0) {
            const lastIdx = slices.length - 1
            const lastFooter = pageHfOf(lastIdx, 'footer')
            const floats = lastFooter.floats
            if (floats.length > 0) {
              const box = footFloatBoxOf(lastIdx)
              lastPageFloats = {
                els: floats.map((img) =>
                  tagHfFloatEl(makeHfFloatImgEl(img, box, 'tail'), lastFooter, lastIdx, 'footer'),
                ),
                key: `${floatSig(floats)}·${Math.round(box.pageW)}x${Math.round(box.pageH)}·${Math.round(box.marginLeft)}·${Math.round(box.marginBottom)}·${Math.round(box.paraOriginY ?? 0)}·${Math.round(box.paperX ?? 0)}·${lastFooter.section}${lastFooter.variant[0]}${lastIdx}`,
              }
            }
          }
          // silently dropped boundaries merge two pages into one giant page — surface them
          const boundaries = slices.slice(1).filter((s, k) => s.start !== slices[k].start).length
          const turns =
            gaps.filter((g) => !g.peer).length + nestedGaps.length + overlayCutAnchors.length
          if (turns !== boundaries) {
            gapBoundaryMismatch++
            console.warn(`[pagination] ${turns} page gaps built for ${boundaries} boundaries`)
          }
          // DOM-only (contenteditable=false subtrees the save path never reads);
          // a pristine open keeps the file's cached results like the refresh above
          const everyTocLine = pm.querySelectorAll<HTMLElement>('.doc-toc-line[data-toc-anchor]')
          // the lines of a locked table keep the page they show
          const lockedLines = everyTocLine.length > 0 ? lockedLinesOnce() : null
          const lockedEls = [...(lockedLines ?? [])].map((pos) => editor.view.nodeDOM(pos))
          const tocLines =
            lockedEls.length > 0
              ? [...everyTocLine].filter((line) => !lockedEls.some((el) => el?.contains(line)))
              : [...everyTocLine]
          if (tocLines.length > 0 && slices.length > 0) {
            const anchorIdx = new Map<string, number>()
            for (const b of parsed.blocks) {
              if (b.docxIndex == null) continue
              for (const a of b.hiddenBookmarks ?? []) anchorIdx.set(a, b.docxIndex)
            }
            const topByIdx = new Map<number, number>()
            for (const b of blocks) {
              if (b.docxIndex != null) topByIdx.set(b.docxIndex, b.top)
            }
            backfillTocPageDom(
              tocLines,
              (anchor) => {
                const idx = anchorIdx.get(anchor)
                const top = idx === undefined ? undefined : topByIdx.get(idx)
                if (top === undefined) return undefined
                // pageAt is 1-based; pageNoTextOf indexes nums/slices 0-based
                return pageNoTextOf(Math.max(0, Math.min(pageOfY(slices, top), slices.length - 1)))
              },
              dirtyRef.current,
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
        const rowFillEls: Array<{ el: Element; targetPx: number; extraPx?: number }> = []
        for (const f of rowFills) {
          const b = blocks[blockIndex.firstAtTop(f.blockTop, (bb) => !!bb.tableRows)]
          if (!b?.el) continue
          const trs = Array.from(b.el.querySelectorAll('tr')).filter(
            (tr) =>
              !tr.closest('.doc-nested-table') &&
              !tr.classList.contains('page-gap') &&
              !tr.classList.contains('page-repeat-header'),
          )
          const tr = trs[f.row]
          if (tr)
            rowFillEls.push({
              el: tr,
              targetPx: f.targetPx,
              ...(f.extraPx ? { extraPx: f.extraPx } : {}),
              ...(f.padPx !== undefined ? { padPx: f.padPx } : {}),
            })
        }
        setRowFills(editor.view, rowFillEls, layoutBatch, factor)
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
        for (const f of floatVShifts) {
          const b = pageRelBlockAt(f.blockTop)
          if (b?.el) floatVEls.push({ el: b.el, dyPx: f.dyPx })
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
        const tableGapOf = new Map<number, PageGapSpec>()
        for (const gap of gaps)
          if ('pos' in gap && gap.kind === 'table' && !gap.floatGap && gap.page !== undefined)
            tableGapOf.set(gap.page, gap)
        // mixed-column canvas: paint the engine's regions via per-block width/translate
        // decorations. Built while the natural measuring state still holds: a paragraph
        // cut at column seams resolves where its tail lines start in the plain flow
        const colSpecs =
          viewMode === 'print' && !readMode && colMode === 'mixed' && secList
            ? columnLayoutSpecs(
                blocks,
                slices,
                secList,
                (el, off) => lineStartAnchor(el, off, factor, lineRectsOf),
                (page) => {
                  const m = tableGapOf.get(page)?.metrics
                  return m && m.marginBottom + GAP_BAND + m.marginTop
                },
              )
            : []
        for (const spec of colSpecs) {
          for (const part of spec.table?.parts ?? []) {
            const gap = part.turnPage === undefined ? undefined : tableGapOf.get(part.turnPage)
            if (gap) {
              // the rows below the gap start at their page's top: the table's
              // flow height gives the stacked columns' space back
              const prev = cuts[part.turnPage! - 1]
              gap.pullUp = Math.max(0, prev.usedPx - prev.physUsedPx)
              gap.columnTopPx = part.gapTopPx
            } else if (part.headerPx > 0) {
              const tr = outerTableRows(spec.el)[part.row]
              const repeat = tr ? repeatHeaderClones(tr, part.headerPx, factor) : null
              repeat?.els.forEach((el) => el.classList.add('page-gap-inline'))
              part.headerEls = repeat?.els
              part.headerKey = repeat?.key
            }
          }
          if (!spec.turn) continue
          const gap = lineGapOf.get(spec.el)
          if (gap) turnGap(gap, spec, spec.turn)
          else {
            // no gap inside the paragraph to carry the turn: paint it whole in the head's column
            spec.dx += spec.turn.shiftPx
            delete spec.turn
          }
        }
        // the cuts learn the gap widgets' geometry: every page reader below
        // (float shifts, cell boxes, frames, status bar, thumbnails) reads them
        applyGapLedger(cuts, gapLedgerOf([...gaps, ...nestedGaps.map((g) => g.gap)], overlayPages))
        if (pageLayoutRef.current) pageLayoutRef.current.carries = carries
        // no gap widgets (web / read mode, one page): the flow is the page
        const ledgered = cuts.some((c) => c.gap)
        setFloatVShifts(editor.view, floatVEls, layoutBatch)
        stage('floatV')
        pm.classList.remove('measuring-natural')
        setPageGaps(editor.view, gaps, firstPageFloats, layoutBatch, lastPageFloats)
        stage('pageGaps')
        // Draft keeps what decides where lines wrap, so its page breaks are the print layout's
        const wrapsAsPrint = (viewMode === 'print' || viewMode === 'draft') && !readMode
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
          wrapsAsPrint && secList && hfHs
            ? sectionWidthSpecs(blocks, secList, sectionGeoms(secList, hfHs), paperWPx)
            : []
        // sections disagreeing on the typed docGrid pitch: per-block pitch vars
        const gridSpecs = wrapsAsPrint && secList ? sectionGridPitchSpecs(blocks, secList) : []
        // sections disagreeing on the docGrid charSpace delta: per-block letter-spacing vars
        const charSpecs =
          wrapsAsPrint && secList
            ? [
                ...sectionCharSpaceSpecs(blocks, secList, doc.parsed.balanceDbcsSpacing === true),
                ...sectionCharCellSpecs(blocks, secList, gridBasePtRef.current),
                ...sectionRightIndentSpecs(
                  blocks,
                  secList,
                  gridBasePtRef.current,
                  (doc.parsed.compatibilityMode ?? 0) < 15,
                ),
              ]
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
        const mirrorIndSpecs =
          viewMode === 'print' && !readMode && pm.querySelector('.doc-mirror-ind')
            ? mirrorIndentSpecs(
                blocks,
                slices,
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
          mirrorIndSpecs,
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
        layoutBatch.commit()
        tCommit = performance.now() - tCommit0
        const tStory0 = performance.now()
        storyCopiesRebuilt()
        // ---- diagnostic (GOAL 22): storyCopiesRebuilt rides inside stage('commit') ----
        {
          const d = (window as unknown as { __lbDiag?: Array<Record<string, unknown>> }).__lbDiag
          const last = d?.[d.length - 1]
          if (last) last.storyMs = Math.round(performance.now() - tStory0)
        }
        stage('commit')
        flushAt('afterCommit')
        // page turns between nested-table rows: gap rows inside the read-only views
        syncNestedTableGaps(editor.view, nestedGaps)
        // in-table gap bands live in the spanning cell's coordinate space:
        // re-anchor them to the paper before the strips are measured/aligned
        syncColumnTableFlow(pm)
        alignTableGapFills(pm, factor)
        stage('tableGapFills')
        // the stylesheet centers a strip on the paper: it sits on the left margin
        // only when the side margins are equal
        const offCenter = (secList?.map((s) => s.settings) ?? [section]).some(
          (s) => s != null && s.marginLeft !== s.marginRight,
        )
        if ((secWSpecs.length > 0 || mirrorMargins || offCenter) && section) {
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
        pinMarginStripPictures(pm, factor, cuts)
        pinParagraphRelVPictures(
          pm,
          planOf,
          new Set(gaps.flatMap((g) => ('el' in g && g.suppressLeadMt ? [g.el] : []))),
        )
        stage('clampCells')
        syncCutOverlays((pm.closest('.page-wrap') as HTMLElement) ?? pm, overlayCutAnchors, factor)
        stage('cutOverlays')
        const draftLayer = draftBreaksRef.current
        if (draftLayer) {
          // columns and vertical text flow as one plain column here: its page starts are not the print layout's
          const breaks =
            viewMode === 'draft' && colMode === 'none' && !hasVertical
              ? draftAutoBreaks(cuts, blocks, {
                  endsInPageBreak: (i) => blocks[i]?.el?.querySelector('br.doc-page-br') != null,
                  startsWithMark: (i) =>
                    blocks[i]?.breakBeforeBr === true ||
                    blocks[i]?.el?.classList.contains('page-break-before') === true,
                })
              : []
          // the layer sits outside the zoomed canvas: its px are screen px
          const layerTop = draftLayer.getBoundingClientRect().top
          const flowTop = pm.getBoundingClientRect().top + mTopPx * factor
          syncDraftBreaks(
            draftLayer,
            breaks.map((b) => {
              const el = b.block === undefined ? undefined : blocks[b.block]?.el
              const above = b.block ? blocks[b.block - 1]?.el : undefined
              const top = el ? el.getBoundingClientRect().top : flowTop + b.y * factor
              // between two paragraphs the rule sits in the space between them
              const from = el && above ? above.getBoundingClientRect().bottom : top
              return (Math.min(from, top) + top) / 2 - layerTop
            }),
          )
        }
        let redrawOverlays: (
          pageCuts: readonly PageCut[] | undefined,
          zoomFactor: number,
        ) => void = () => {}
        {
          // page border (w:pgBorders): per-page overlay boxes (w:display can
          // exclude pages; the border must not run through the page gaps)
          const pbSec = secList?.[0]?.settings ?? section
          const borderStyle = pbSec ? pageBorderStyleOf(pbSec) : null
          const wrapEl = (pm.closest('.page-wrap') as HTMLElement) ?? pm
          const firstFrame = pbSec
            ? { left: pageLeftOf(pbSec), width: twipsToPx(pbSec.pageWidth) }
            : undefined
          const drawPageOverlays = (
            pageCuts: readonly PageCut[] | undefined,
            zoomFactor: number,
            mark?: (name: string) => void,
          ) => {
            syncPageBorders(wrapEl, borderStyle, zoomFactor, firstFrame, pageCuts)
            mark?.('pageBorders')
            syncLineNumbers(
              wrapEl,
              pm,
              blocks,
              secList ?? [],
              zoomFactor,
              blockMetaOf,
              firstFrame,
              pageCuts,
            )
            mark?.('lineNumbers')
            syncColumnRules(
              wrapEl,
              pm,
              blocks,
              viewMode === 'print' && !readMode ? (secList ?? []) : [],
              zoomFactor,
              firstFrame,
              pageCuts,
            )
            mark?.('columnRules')
            // differing-width documents paint one sheet per page (the shared paper is transparent)
            syncPageSheets(
              wrapEl,
              zoomFactor,
              mixedPaper && viewMode === 'print' && !readMode ? (firstFrame ?? null) : null,
              pageCuts,
            )
          }
          drawPageOverlays(cuts, factor, stage)
          const drawMarginAnnotations = (
            pageCuts: readonly PageCut[] | undefined,
            zoomFactor: number,
          ) =>
            syncMarginAnnotations(
              wrapEl,
              pm,
              comments,
              zoomFactor,
              doc.parsed.blocks,
              editor.view,
              marginHandlersRef.current,
              pageCuts,
            )
          drawMarginAnnotations(cuts, factor)
          // the same again, with the page cut marks of nested tables, when the
          // pages moved under the zoom: without cuts the pages are read from the
          // canvas as it is drawn
          redrawOverlays = (pageCuts, zoomFactor) => {
            syncCutOverlays(wrapEl, overlayCutAnchors, zoomFactor)
            drawPageOverlays(pageCuts, zoomFactor)
            drawMarginAnnotations(pageCuts, zoomFactor)
          }
          overlaysAsDrawnRef.current = false
        }
        stage('sheets+annotations')
        tSetGaps = performance.now() - tSet0
        if (obstaclesChanged) followUp('obstacles')
        // the boxes this pass put on each page are the next pass's obstacles;
        // a pass still moving paragraphs has the anchors at transient places
        if (!obstaclesChanged) {
          const placed = timed('pageBoxes', () =>
            pageBoxObstacles(pm, factor, cuts, floats, firstPagePush),
          )
          if (pageBoxObstaclesSig(placed) !== pageBoxObstaclesSig(pageBoxes)) {
            pageBoxes = placed
            followUp('pageBoxes')
          }
        }
        // a fill just applied to a split row changed the table height under the slices
        const fSig = rowFillsSig(rowFills, (f) => {
          const b = blocks[blockIndex.firstAtTop(f.blockTop, (bb) => !!bb.tableRows)]
          return b?.el ? rowFillTableId(b.el) : undefined
        })
        if (fSig !== rowFillSig) {
          rowFillSig = fSig
          // a filled split row lives inside its table block: resume the
          // follow-up from that block's page instead of a whole-document pass
          const fillTop = rowFills.length > 0 ? rowFills[0]!.blockTop : null
          const fillIdx =
            fillTop === null ? -1 : blocks.findIndex((b) => Math.abs(b.top - fillTop) < 0.5)
          followUpAt('rowFills', fillIdx >= 0 ? fillIdx : null)
        }
        // the shrink loops measured line breaks the new widths just moved;
        // their re-decision rides the follow-up pass already scheduled
        // once a pass has left every width where it was, a later pass (an edit adds or
        // drops a block) re-wraps only the blocks whose own widths it moved; until then
        // every block is measured against the widths still landing
        const wrapNow = wrapKeys(
          [...secWSpecs, ...colSpecs, ...vertSpecs, ...sectStartSpecs],
          charSpecs,
        )
        const rewrapped = wrapApplied && changedWrapBlocks(wrapApplied, wrapNow)
        // the first block whose wrap key moved is the follow-up's dirty index:
        // the resume path then re-slices from its page, not the whole document
        const firstRewrapped =
          rewrapped && rewrapped.length > 0
            ? blocks.findIndex((b) => b.el !== undefined && rewrapped.includes(b.el))
            : -1
        const wrapDirty = firstRewrapped >= 0 ? firstRewrapped : null
        // freshly applied wrap widths (section widths, unequal column widths,
        // vertical-text line lengths) change line breaks: one follow-up remeasure with them in the DOM
        const wSig = wrapWidthSig([...secWSpecs, ...colSpecs, ...vertSpecs, ...sectStartSpecs])
        let wrapWidthsChanged = false
        // column widths settling further down the document each pass are
        // progress, not a loop (widthPassGate): a long document with columns
        // of different widths needs a pass per seam
        const colProgress = colGranted && colWidthPass.advanced
        if (wSig !== secWidthSig) {
          secWidthSig = wSig
          wrapWidthsChanged = true
          // While the tail streams in, every chunk already asks for the next
          // pass (and the signature grows with the newly mounted section
          // starts): a width follow-up here only runs a second full pass per
          // chunk. The next streaming pass measures with these widths in the DOM.
          if (!isPhasedContentPending()) followUpAt('width', wrapDirty, colProgress)
        }
        if (colGranted) {
          wrapWidthsChanged = true
          followUpAt('columns', wrapDirty, colProgress)
        }
        // freshly applied per-block letter-spacing changes line breaks the same way
        const cSig =
          charSpecs.length === 0
            ? ''
            : `${charSpecs.length}:${[...new Set(charSpecs.map((s) => s.charSpacePt ?? (s.charCellPt !== undefined ? `c${s.charCellPt}` : `r${s.rightIndentPt}`)))].join(',')}`
        if (cSig !== charSpaceSig) {
          charSpaceSig = cSig
          wrapWidthsChanged = true
          followUpAt('charSpace', wrapDirty)
        }
        // the baseline is every pass's keys, not just stable ones: the next
        // dispatch then diffs against it and names only the blocks whose own
        // widths moved since. Without a baseline (the first pass of this effect
        // run) name the blocks that carry wrap keys: a null detail makes every
        // listener sweep all ~5k paragraphs
        wrapApplied = wrapNow
        const affected = rewrapped ?? (wrapNow.size > 0 ? [...wrapNow.keys()] : null)
        // a width change that moved no block's wrap key needs no dispatch:
        // every listener's settled results still hold (GOAL 22 — an unnamed
        // dispatch costs the listeners a full cache clear + measure)
        if (wrapWidthsChanged && (!affected || affected.length > 0))
          timed('wrapWidthsEvent', () =>
            document.dispatchEvent(
              new CustomEvent(WRAP_WIDTHS_COMMITTED_EVENT, {
                detail: affected ? { blocks: affected } : null,
              }),
            ),
          )
        // the last page paints as a full sheet like the ones above it:
        // extend the canvas to that page's paper bottom, measured from the last gap
        const paperBoxOf = (
          pageCuts: readonly PageCut[],
          laid: boolean,
        ): [number | null, boolean] => {
          const bands = pagePaperEdges(pageCuts, mTopPx).filter((e) => e.gap.kind !== 'cut')
          const lastBand = bands[bands.length - 1]
          if (!lastBand || slices.length <= 1) return [null, false]
          const last = slices[slices.length - 1]
          const lastSec = secList?.[last.section]?.settings ?? section
          const lastHf = hfHs?.[last.section] ?? singleHfPx
          const paperTop = lastBand.gapBottom - effectiveTopPx(lastSec, lastHf.headerPx)
          if (laid && pageReaderShadow.enabled) {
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
          // a mixed-column last page keeps its columns stacked in the flow with no
          // following gap to pull up over the vacated space: pin the box to the
          // paper bottom (the stacked tail below holds nothing visible)
          const stackedTail = last.regions && colMode === 'mixed' && (last.physHeight ?? 0) > 0
          return [paperH, !!stackedTail]
        }
        paperLaid = paperBoxOf(cuts, true)
        paperDrawn = null
        setPaperBox(pm, ...paperLaid)
        // the last page's paper bottom (layout px from the paper stack's top)
        const lastPaperBottom =
          slices.length === 1 ? twipsToPx(section.pageHeight) : (paperLaid[0] ?? undefined)
        const firstSet = secList?.[0]?.settings ?? section
        const pageBoxesOn = (pageCuts: readonly PageCut[]) =>
          publishPageBoxes(
            viewMode === 'print' && !readMode
              ? () =>
                  measurePageBoxes(pm, pageCuts, {
                    first: { left: pageLeftOf(firstSet), width: twipsToPx(firstSet.pageWidth) },
                    settingsOf: (i) =>
                      secList?.[Math.min(i, secList.length - 1)]?.settings ?? section,
                    mirrorMargins,
                  })
              : null,
          )
        pageBoxesOn(cuts)
        let tailNotes: LastPageNotes | null = null
        // the paper box first: the last page's frame ends with the canvas
        pageOverlaysRef.current = (asDrawn, zoomFactor) => {
          const drawn = asDrawn
            ? cutsAsDrawn(
                cuts,
                gapWidgetTops(pm, pm.getBoundingClientRect().top + mTopPx * zoomFactor, zoomFactor),
              )
            : null
          if (drawn || drawnCutsRef.current) {
            drawnCutsRef.current = drawn
            paperDrawn = drawn && paperBoxOf(drawn, false)
            setPaperBox(pm, ...(paperDrawn ?? paperLaid))
            pageBoxesOn(drawn ?? cuts)
            const movedPx = (paperDrawn?.[0] ?? paperLaid[0] ?? 0) - (paperLaid[0] ?? 0)
            setLastPageNotes(tailNotes && { ...tailNotes, topPx: tailNotes.topPx + movedPx })
          }
          redrawOverlays(asDrawn ? undefined : cuts, zoomFactor)
        }
        // endnote area: Word puts it right after the last body line, not at the page
        // bottom — anchor it to the flow end measured in the final display state
        timed('endnotesArea', () =>
          setEndnotesAreaTop(
            endnoteItems.length > 0
              ? endnotesAnchorY(
                  pm,
                  (pm.closest('.page-wrap') ?? pm).getBoundingClientRect().top,
                  factor,
                )
              : null,
          ),
        )
        // the last page's footnotes: at its bottom margin, laid out like the areas in the gaps
        const lastIdx = slices.length - 1
        // (a note there reads with its changes accepted; the Reviewing pane lists them)
        const tailItems = (pageNotes[lastIdx] ?? []).map(({ accepted, ...item }) =>
          accepted ? { ...item, squeezes: undefined, ...accepted } : item,
        )
        if (
          viewMode === 'print' &&
          !readMode &&
          tailItems.length > 0 &&
          lastPaperBottom !== undefined
        ) {
          const lastSec = secList?.[slices[lastIdx].section]?.settings ?? section
          const cols = tailItems[0].cols ?? null
          const heightPx = noteAreaPx(tailItems, cols) + noteSeparatorPx('footnote')
          const wrapTop = (pm.closest('.page-wrap') ?? pm).getBoundingClientRect().top
          const textEnd = notesBeneathText ? endnotesAnchorY(pm, wrapTop, factor) : null
          const bottomPx = bodyBottomPx(lastSec, cuts[lastIdx].hf)
          const topPx =
            textEnd ??
            (pm.getBoundingClientRect().top - wrapTop) / factor +
              lastPaperBottom -
              bottomPx -
              heightPx
          const side = pageMargins(lastSec, cuts[lastIdx].pageNo, mirrorMargins)
          tailNotes = {
            items: tailItems,
            cols,
            topPx: Math.round(topPx * 10) / 10,
            leftPx: pageLeftOf(lastSec) + twipsToPx(side.left),
            widthPx: twipsToPx(lastSec.pageWidth - lastSec.marginLeft - lastSec.marginRight),
            heightPx,
            lineHeightPx: footnoteLineHeightPx(lastSec.docGrid),
          }
        }
        setLastPageNotes((prev) =>
          JSON.stringify(prev) === JSON.stringify(tailNotes) ? prev : tailNotes,
        )
        // for real-device verification/troubleshooting: current slices and block geometry (read-only snapshot, no functional dependency)
        flushAt('end')
        ;(window as unknown as Record<string, unknown>).__pageDebug = {
          ...(hasNoteColumns ? { noteColumns: { ...noteColumnsStatsRef.current } } : {}),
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
          passGen,
          noopPasses,
          floatBoxes: floatWatchRec.boxes,
          floatsZeroHeight: floatWatchRec.zeroHeight,
          planDiff,
          planDiffHistogram: planDiffHistogram(planDiff),
          obstacleShadow: { wrappers: obstacleShadow.wrappers, boxes: obstacleShadow.boxes },
          layoutHealth: layoutHealth.snapshot(),
          carriedSamples,
          measureCache: {
            hit: measureReused > 0,
            reused: measureReused,
            blocks: blocks.length,
            note: measureNote,
            dirty,
          },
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
          coupling: couplingMs,
          flush: flushMs,
          measureMs: tMeasure,
          sliceMs: tSlice,
          sliceIters,
          sliceSplit,
          commitMs: tCommit,
          syncMs,
          gapsBuildMs: tGapsBuild,
          setGapsMs: tSetGaps,
        }
        // compact history of passes (diagnostics for the follow-up chain)
        const hist = ((window as unknown as Record<string, unknown>).__passHistory ??= []) as Array<
          Record<string, unknown>
        >
        hist.push({
          t: Math.round(performance.now()),
          passGen,
          outcome: 'applied',
          passStartScheduled,
          passStartLog,
          passStartPasses,
          selfScheduled,
          retrigger: [...retrigger],
          retriggerLog: [...chain.log],
          followUps: chain.passes,
          loopStops: chain.stops,
          noopPasses,
          fastReject,
          remeasureMs: Math.round(performance.now() - tStart),
          measureMs: Math.round(tMeasure),
          sliceMs: Math.round(tSlice),
          measureCache: {
            hit: measureReused > 0,
            reused: measureReused,
            blocks: blocks.length,
            note: measureNote,
            dirty,
          },
          rowFillsLen: rowFills.length,
          rowFillsSig: fSig,
          sigMs,
          tocMs,
          dirtyRef: dirtyRef.current,
        })
        if (hist.length > 200) hist.splice(0, hist.length - 200)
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
        noopSnap = {
          doc: editor.state.doc,
          zoom: factor,
          dirty: dirtyRef.current,
          epoch: layoutInputEpoch,
          cutSig,
          blocksSig,
          flowsSig,
          notesSig,
          slicesSig,
          slices,
          blocks,
          cuts,
          carries,
        }
      }
      setLayoutRev((v) => v + 1)
    }
    // The shrink loops wait for a pause after an edit: a pass that is due has
    // them measure first, so it slices the lines they leave. That happens
    // before the pass begins, never inside it: what they dispatch may ask for
    // a pass of its own, and then that one runs instead of this one.
    const duePass = () => {
      const due = timer
      // ---- perf instrumentation (GOAL 22): streaming pass cost, dumped by
      // e2e/perf-startup.spec.ts (streamPasses) ----
      const t0 = performance.now()
      const streaming = isPhasedContentPending()
      const childCount = editor ? editor.state.doc.childCount : -1
      flushDeferredMeasures()
      const tFlush = performance.now()
      let ran = false
      if (timer === due) {
        if (!streaming && tFlush - t0 > 8 && typeof window !== 'undefined') {
          // a heavy deferred shrink measure just ran (the settled cold/delta
          // pass): yield before the whole-document remeasure so the two are
          // separate tasks instead of one 4-6 s freeze (the measurement's
          // dispatch also gets its convergence round in between)
          const token = due
          window.setTimeout(() => {
            if (disposed || timer !== token) return
            timer = null
            remeasure()
          }, 0)
        } else {
          ran = true
          remeasure()
        }
      }
      if (streaming && typeof window !== 'undefined') {
        const rec = (window as unknown as { __streamPasses?: Array<Record<string, unknown>> })
          .__streamPasses
        rec?.push({
          t: Math.round(t0),
          childCount,
          flushMs: Math.round(tFlush - t0),
          remeasureMs: Math.round(performance.now() - tFlush),
          lastPassMs: Math.round(lastPassMs),
        })
      }
      // ---- perf instrumentation (GOAL 22): the edit phase's duePass cost too
      // (the pass recreates __pageDebug, so this write outlives it until the
      // next pass) ----
      const dbg = (window as unknown as { __pageDebug?: Record<string, unknown> }).__pageDebug
      if (dbg)
        dbg.duePass = {
          t: Math.round(t0),
          streaming,
          ran,
          flushMs: Math.round(tFlush - t0),
          remeasureMs: Math.round(performance.now() - tFlush),
        }
    }
    const onUpdate = (
      fastIndex: number | null = null,
      dirtyIndex: number | null = fastIndex,
      isFollowUp = false,
    ) => {
      if (disposed) return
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
        timer = window.setTimeout(duePass, delay)
        return
      }
      if (timer) window.clearTimeout(timer)
      // a whole-document pass after every pause blocks typing on long
      // documents: wait longer when the last pass was slow (Word paginates in
      // the background too); short documents keep the 300 ms feel. A typed
      // edit arriving after a follow-up re-arms the timer with the edit delay.
      timer = window.setTimeout(
        duePass,
        isFollowUp
          ? FOLLOW_UP_PASS_DELAY_MS
          : Math.min(EDIT_PASS_DEBOUNCE_MAX_MS, Math.max(300, lastPassMs * EDIT_PASS_DUTY)),
      )
    }
    // while a phased open streams its tail, this effect re-runs as the section
    // state fills in: a synchronous whole-document pass per run made a long
    // open quadratic, so the paced scheduler takes it (the last chunk's update
    // still lands a full pass once the tail has settled)
    flushPaginationRef.current = (fresh = false) => {
      if (fresh) {
        // a forced fresh pass re-applies the whole layout state, never a no-op
        noopSnap = null
        onUpdate()
      }
      // before the pass, not inside it: a pass this asks for is the one run below
      flushDeferredMeasures()
      if (timer === null) return
      window.clearTimeout(timer)
      remeasure()
    }
    pageSourceRef.current = () => {
      const layout = pageLayoutRef.current
      const pm = pmEl()
      if (!editor || !pm || !layout || layout.cuts.length === 0) return null
      // a place on the canvas tells its page only where the sheets are drawn one under the
      // other with the text running down them: the page view, and no columns drawn as one
      // flow down every sheet (there the canvas and the cuts disagree). Sideways pages are
      // asked through the flow the layout cut, like columns standing side by side, and so
      // are the sheets of Multiple Pages: the same layout, drawn as a grid
      if (viewMode !== 'print' || readMode) return null
      const byFlow = colMode === 'mixed' || hasVertical || multipageActiveRef.current != null
      if (timer !== null || isPhasedContentPending() || layoutDoc !== editor.state.doc) return null
      const { cuts } = layout
      const counts = sectionPageCounts(layout.slices)
      const secs = lastSecListRef.current
      const view = editor.view
      // the canvas zoom as applied (see remeasure), not this closure's
      const zoomNow = liveFactor()
      const factsAt = (screenY: number): PageFacts | null => {
        const i = pageAtCanvasY(cuts, mTopPx, (screenY - pm.getBoundingClientRect().top) / zoomNow)
        return i === null ? null : factsOf(i)
      }
      const factsOf = (i: number): PageFacts => {
        const cut = cuts[i]
        const fmt = secs?.[Math.min(cut.section, secs.length - 1)]?.pageNumberFmt
        return {
          index: i,
          number: cut.pageNo,
          display: cut.display,
          chaptered: cut.display !== formatPageNumber(cut.pageNo, fmt),
          sectionPages: counts[i],
        }
      }
      const boxOf = (pos: number): DOMRect | null => {
        const el = view.nodeDOM(pos)
        if (!(el instanceof HTMLElement)) return null
        const box = el.getBoundingClientRect()
        if (box.height > 0) return box
        // a floating text box leaves its block no height: the box is what the page draws
        const drawn = el.querySelector('.doc-textbox')?.getBoundingClientRect()
        return drawn && drawn.height > 0 ? drawn : null
      }
      // columns stand side by side, so there the flow the layout cut tells the page: a
      // block's own, and what is inside a block that sits on one page
      const flowPageAt = (pos: number, edge?: 'top' | 'bottom'): PageFacts | null => {
        const $pos = view.state.doc.resolve(pos)
        const nested = $pos.depth > 0
        const el = view.nodeDOM(nested ? $pos.before(1) : pos)
        const block = el instanceof HTMLElement ? lastBlocks.find((b) => b.el === el) : undefined
        if (!block || !(block.height > 0)) return null
        const last = cuts.length - 1
        const first = Math.min(Math.max(pageOfY(cuts, block.top), 0), last)
        const end = Math.min(Math.max(pageOfY(cuts, flowBottomOf(block) - 1), first), last)
        if (cuts[first].blank || cuts[end].blank) return null
        if (first === end) return factsOf(first)
        return nested || !edge ? null : factsOf(edge === 'top' ? first : end)
      }
      return {
        pageCount: visiblePageCount(layout.slices),
        edited: dirtyRef.current,
        hfPage: (sectionEnd, variant) => {
          const section = secs?.findIndex((s) => s.lastBlockIndex === sectionEnd) ?? -1
          const i = cuts.findIndex(
            (c) => c.section === section && c.hf.variant === variant && !c.blank,
          )
          return i < 0 ? null : factsOf(i)
        },
        noteBookmarkPage: (name) => {
          const parsed = fileCtxRef.current.doc?.parsed
          const id = noteOfBookmark(name, footnotesRef.current, parsed?.footnotes ?? [])
          if (id !== null) {
            const i = layout.pageNotes.findIndex((p) => p.some((n) => n.id === id))
            return i < 0 || !cuts[i] || cuts[i].blank ? null : factsOf(i)
          }
          const endId = noteOfBookmark(name, endnotesLiveRef.current, parsed?.endnotes ?? [])
          const top = endId === null ? null : endnoteFlowTop(layout.blocks, endnoteItems, endId)
          const i = top === null ? -1 : pageOfY(cuts, top)
          return i < 0 || !cuts[i] || cuts[i].blank ? null : factsOf(i)
        },
        boxPageAt: (pos, nth) => {
          if (byFlow) return undefined
          const el = view.nodeDOM(pos)
          const drawn =
            el instanceof HTMLElement
              ? el.querySelectorAll('.doc-textbox')[nth]?.getBoundingClientRect()
              : undefined
          if (!drawn || !(drawn.height > 0)) return undefined
          const first = factsAt(drawn.top + 1)
          const last = first && factsAt(drawn.bottom - 1)
          return first && last && first.index === last.index ? first : null
        },
        pageAt: (pos, edge) => {
          try {
            if (byFlow) return flowPageAt(pos, edge)
            if (edge) {
              const box = boxOf(pos)
              return box && factsAt(edge === 'top' ? box.top + 1 : box.bottom - 1)
            }
            const at = view.coordsAtPos(pos, 1)
            const y = (at.top + at.bottom) / 2
            // text that is not drawn (hidden, collapsed) reports a place outside its paragraph
            const box = boxOf(view.state.doc.resolve(pos).before())
            return box && y >= box.top && y <= box.bottom ? factsAt(y) : null
          } catch {
            return null
          }
        },
      }
    }
    if (isPhasedContentPending()) onUpdate()
    else {
      // a pass that starts directly (effect re-run after the streaming tail
      // settles, doc/section state landing) must see the shrink loops'
      // pending measures first, like duePass does: their decorations then
      // ride this pass instead of dispatching after its slice and paying a
      // follow-up pass. A heavy flush (the cold tail measure) gets its own
      // task, as duePass yields after one.
      const tFlush = performance.now()
      flushDeferredMeasures()
      if (performance.now() - tFlush > 8)
        window.setTimeout(() => {
          if (!disposed) remeasure()
        }, 0)
      else remeasure()
    }
    // async @font-face loading triggers a full reflow (line-break points change); pagination
    // must be remeasured, and cached line samples invalidated (block heights may not change)
    // header/footer strips probed under a fallback face re-measure too
    // (debounced: loadingdone fires per face, thousands of times on CJK documents)
    let hfTimer: number | undefined
    const onFontsChanged = (reprobeHf: boolean) => {
      layoutInputEpoch++
      bumpLineSampleFontEpoch()
      // strut metrics measured under a fallback face before a bundled font loaded
      if (takeSettledMetricFaces()) {
        const parsed = fileCtxRef.current.doc?.parsed
        if (parsed) setDocCss(liveDocCss(liveParsed(parsed)))
      }
      if (reprobeHf) {
        bumpHfProbeFontEpoch()
        if (hfTimer) window.clearTimeout(hfTimer)
        hfTimer = window.setTimeout(() => setHfMeasureEpoch((e) => e + 1), 300)
      }
      onUpdate()
    }
    // the epoch bump re-runs this effect; an already-settled ready promise must not re-probe
    const fontsLoading = document.fonts.status === 'loading'
    document.fonts.ready.then(() => onFontsChanged(fontsLoading)).catch(() => {})
    const onLoadingDone = () => onFontsChanged(true)
    document.fonts.addEventListener('loadingdone', onLoadingDone)
    // a CJK font's localized name resolves through the installed face's other
    // spelling: the alias map lands over IPC, after the first layout, so the
    // document is re-styled and re-paginated like a settled metric face. An
    // update that touches no declared font must not reflow anything.
    const onAliases = (names: readonly string[]) => {
      seenAliasSeqRef.current = fontAliasAnswers().seq
      const parsed = fileCtxRef.current.doc?.parsed
      if (!parsed) return
      if (!docFontsCoveredBy(parsed, names).length) return
      layoutInputEpoch++
      bumpLineSampleFontEpoch()
      setDocCss(liveDocCss(liveParsed(parsed)))
      onUpdate()
    }
    const offFontAliases = onFontAliasesChanged(onAliases)
    const offTableStyle = onTableStyleFirstDrawn(() => {
      const parsed = fileCtxRef.current.doc?.parsed
      if (!parsed) return
      layoutInputEpoch++
      // before the next paint: the table is already drawn under the style's name
      flushSync(() => setDocCss(liveDocCss(liveParsed(parsed))))
      onUpdate()
    })
    // an answer that landed between the open's setDocCss and this subscription
    const landed = fontAliasAnswers()
    if (landed.seq !== seenAliasSeqRef.current) onAliases(landed.names)
    scroller.addEventListener('scroll', locate, { passive: true })
    locatePageRef.current = locate
    const onDocUpdate = ({ transaction }: { transaction: Transaction }) => {
      resetWidthPassHistory(colWidthPass)
      if (transaction.getMeta(TOC_PAGE_REFRESH_META)) {
        // the TOC page refresh rewrites fieldDisplay.right on the TOC lines (the
        // node view patches the page span in place): the fast path re-checks
        // those lines' heights instead of paying a whole-document pass for the
        // refresh itself (probe 24q: the re-armed pass cost 1.7 s). It is a
        // follow-up of the pass that issued it: the short follow-up delay, and
        // the timer is re-armed once, not once per rewritten line.
        const indices = changedTopLevelIndices(transaction)
        if (indices !== null && indices.length > 0) {
          let first = indices[0]!
          for (const idx of indices) if (idx < first) first = idx
          onUpdate(first, first, true)
          if (fastEdits) for (const idx of indices) if (idx !== first) fastEdits.add(idx)
          return
        }
      }
      onUpdate(singleInlineEditIndex(transaction), firstChangedTopLevelIndex(transaction))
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
    const onShrinkTr = (props: {
      transaction: Transaction
      appendedTransactions?: Transaction[]
    }) => {
      // a heading folded or opened without an edit: the same blocks at other heights
      const batch = [props.transaction, ...(props.appendedTransactions ?? [])]
      if (
        batch.some((tr) => tr.getMeta(headingCollapseKey)) &&
        !batch.some((tr) => tr.docChanged)
      ) {
        resetWidthPassHistory(colWidthPass)
        onUpdate()
      }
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
        const idx = pmDoc.resolve(Math.min(minPos, pmDoc.content.size)).index(0)
        if (props.transaction.getMeta(JUSTIFY_CONVERGE_META)) {
          // a convergence round reshapes lines before the fixed point: keep the
          // pending follow-up pass debounced without spending the chain reason
          // budget per round (before: one full pass per round, 3 extra passes)
          onUpdate(null, idx, true)
          return
        }
        followUpAt('justify-shrink', idx)
        return
      }
      if (props.transaction.getMeta(floatFlowChangedMeta)) followUp('float-flow')
      if (hyphenationRelayout(props.transaction)) {
        bumpLineSampleFontEpoch()
        followUp('hyphenation')
      }
      const tabFrom = props.transaction.getMeta(tabReflowMeta) as number | undefined
      if (tabFrom !== undefined && editor) {
        const { doc: pmDoc } = editor.state
        followUpAt('tab-wrap', pmDoc.resolve(Math.min(tabFrom, pmDoc.content.size)).index(0))
      }
    }
    editor?.on('transaction', onShrinkTr)
    // an equation wrapped to its column after the pass measured it is taller now.
    // One wrap pass dispatches an event per changed block: coalesce them into
    // one follow-up request (each request used to spend a chain repeat)
    let mathWrapMin: number | null = null
    let mathWrapQueued = false
    const onMathWrap = (e: Event) => {
      const bi = lastBlocks.findIndex((b) => b.el === (e as CustomEvent<HTMLElement>).detail)
      if (bi >= 0 && (mathWrapMin === null || bi < mathWrapMin)) mathWrapMin = bi
      else if (bi < 0 && mathWrapMin === null) mathWrapMin = -1
      if (mathWrapQueued) return
      mathWrapQueued = true
      queueMicrotask(() => {
        mathWrapQueued = false
        const idx = mathWrapMin
        mathWrapMin = null
        followUpAt('math-wrap', idx !== null && idx >= 0 ? idx : null)
      })
    }
    document.addEventListener(MATH_WRAP_CHANGED_EVENT, onMathWrap)
    return () => {
      disposed = true
      document.removeEventListener(MATH_WRAP_CHANGED_EVENT, onMathWrap)
      floatWatch.dispose()
      flushPaginationRef.current = () => {}
      locatePageRef.current = () => {}
      pageSourceRef.current = () => null
      // the paper box outlives this closure: the next pass must not measure a drawn one
      const drawnOn = paperDrawn && pmEl()
      if (drawnOn) setPaperBox(drawnOn, ...paperLaid)
      pageOverlaysRef.current = null
      overlaysAsDrawnRef.current = false
      drawnCutsRef.current = null
      if (timer) window.clearTimeout(timer)
      if (hfTimer) window.clearTimeout(hfTimer)
      document.fonts.removeEventListener('loadingdone', onLoadingDone)
      offFontAliases()
      offTableStyle()
      scroller.removeEventListener('scroll', locate)
      editor?.off('update', onDocUpdate)
      editor?.off('transaction', onShrinkTr)
    }
  }, [
    doc,
    section,
    sections,
    editor,
    viewMode,
    readMode,
    blockMetaOf,
    blockPlans,
    pageFootnotesOf,
    settleFootnotePages,
    hasNoteColumns,
    noteColumnsOf,
    endnoteItems,
    sectEndnoteGroups,
    noteSettings,
    notesBeneathText,
    editNote,
    canvasTop,
    effTopSingle,
    effBottomSingle,
    singleVariantGeom,
    singleHfPx,
    hfHeightsOf,
    measureSingleFlow,
    colGeomsFor,
    colMode,
    hasVAlign,
    hasVertical,
    header,
    footer,
    hfVariants,
    titlePg,
    evenOddHf,
    mirrorMargins,
    autoHyphenation,
    hfState,
    hfSections,
    hfResolveAt,
    gapHfDrawn,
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
    watermarkDirty,
  ])
  // a zoom change runs no layout pass, and the tables painted into columns
  // come out at another height under the new zoom (settleColumnFlowHeights)
  useEffect(() => {
    if (!editor || editor.isDestroyed) return
    const zoomEl = (editor.view.dom as HTMLElement).closest<HTMLElement>('.doc-zoom')
    const liveZoom = canvasZoomOf(zoomEl, canvasZoom / 100)
    const moved = settleColumnFlowHeights(editor.view, liveZoom)
    // a table that came out taller moved the pages below it: what is placed
    // per page (borders, line numbers, column rules, the margin's comments and
    // change bars) follows, and goes back once it no longer does
    if (moved || overlaysAsDrawnRef.current) {
      pageOverlaysRef.current?.(moved, liveZoom)
      overlaysAsDrawnRef.current = moved
    }
  }, [canvasZoom, editor])
  // the page under the viewport middle moves with the zoom, the layout does not
  useEffect(() => locatePageRef.current(), [canvasZoom])

  // the preview measures the canvas without its page gaps (clearPageGaps) and
  // nothing else asks for a pass when it closes: this puts the pages back,
  // before the uncovered canvas paints
  const previewStrippedGapsRef = useRef(false)
  useLayoutEffect(() => {
    if (showPagePreview) previewStrippedGapsRef.current = true
    else if (previewStrippedGapsRef.current) {
      previewStrippedGapsRef.current = false
      layoutNow(true)
    }
  }, [showPagePreview, layoutNow])

  // the continued merged cells of a table that runs on through columns carry the
  // colours they were laid out with: a pass gives them the dark page's
  const fillsDarkRef = useRef(darkPage)
  useLayoutEffect(() => {
    if (fillsDarkRef.current === darkPage) return
    fillsDarkRef.current = darkPage
    if (document.querySelector('.editor-scroll .doc-col-fill')) layoutNow(true)
  }, [darkPage, layoutNow])

  // Shapes sized as a share of the page follow a page setup the user changed.
  // A file's own cached sizes stay as they are until then: a section counts
  // once it is dirty, and from then on (an undo takes the dirt away again).
  const relGeometryRef = useRef<{ doc: unknown; keys: string[]; edited: Set<number> } | null>(null)
  const openedParsed = doc?.parsed
  useEffect(() => {
    if (!editor) return
    const last = Math.max(sections.length - 1, 0)
    const settingsAt = (i: number) => (i === last && section) || sections[i]?.settings || section
    const keys = Array.from({ length: last + 1 }, (_, i) => pageGeometryKey(settingsAt(i)))
    const was = relGeometryRef.current
    const same = !!was && was.doc === openedParsed && was.keys.length === keys.length
    const edited = same ? was.edited : new Set<number>()
    relGeometryRef.current = { doc: openedParsed, keys, edited }
    if (!same) return
    const moved = keys.map(
      (key, i) =>
        key !== was.keys[i] &&
        (edited.has(i) || (i === last ? sectionDirty : sectionsDirty.includes(i))),
    )
    if (!moved.some(Boolean)) return
    moved.forEach((yes, i) => yes && edited.add(i))
    // an undo replays the page setup from inside its own transaction: fit once that has landed
    window.setTimeout(() => {
      if (editor.isDestroyed) return
      fitRelativeShapes(editor, (topIndex) => {
        const i = Math.min(sectionIndexAtBlock(editor.state.doc, sections, topIndex), last)
        return moved[i] ? (settingsAt(i) ?? null) : null
      })
    }, 0)
  }, [editor, sections, section, sectionDirty, sectionsDirty, openedParsed])

  // section at the cursor: the target the Layout tab acts on
  useEffect(() => {
    if (!editor || sections.length === 0) {
      setActiveSection(0)
      return
    }
    const locateSection = () => {
      const { $head } = editor.state.selection
      const topIndex = $head.depth > 0 ? $head.index(0) : 0
      setActiveSection(sectionIndexAtBlock(editor.state.doc, sections, topIndex))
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
  }, [editor, sections, mirrorMargins])

  // status-bar word count: the whole text is re-walked per doc, so pace it
  // (Word refreshes its count on idle too). A trailing throttle, not a
  // debounce: the streamed tail of a phased open would keep resetting one
  const [wordCount, setWordCount] = useState(0)
  // Word's "selected/total" pair; 0 means no selection, so the bar falls back
  // to the plain total. Cheap enough (a text range, not a document walk) to
  // follow the selection directly rather than ride the throttle above.
  const [selectionWordCount, setSelectionWordCount] = useState(0)
  const [selectionHead, setSelectionHead] = useState(0)
  // the Comments panel re-renders its whole card list (and rescans the comment
  // anchors) from the doc identity: let that catch up after a typing burst
  // instead of on every keystroke
  const deferredCommentsDoc = useDeferredValue(editor?.state.doc ?? null)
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
  // the story view's two-ink split (own / others; genoffice#2654), scoped under
  // .view-story so the page view's per-author rainbow is untouched
  const [ownAuthor, setOwnAuthor] = useState(authorName())
  useEffect(() => onAuthorNameChanged(() => setOwnAuthor(authorName())), [])
  const storyAuthorStyle = useMemo(
    () =>
      viewMode === 'story'
        ? storyAuthorshipCss(
            allRevisions,
            ownAuthor,
            revisionFilter.hiddenAuthors,
            movesByAuthor(tcOptions),
          )
        : '',
    [viewMode, allRevisions, ownAuthor, revisionFilter.hiddenAuthors, tcOptions],
  )
  // the picked face rides in front of the view's own stack: a missing font
  // just falls through, the way the default stack always has
  const storyFaceStyle = useMemo(
    () => (viewMode === 'story' ? storyFaceRule(storyFace) : ''),
    [viewMode, storyFace],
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
      const count = selectedWordsOf(editor)
      setSelectionWordCount((prev) => (prev === count ? prev : count))
      const head = editor.state.selection.head
      setSelectionHead((prev) => (prev === head ? prev : head))
      // a caret move in the body ends the stop on a change outside it
      if (lastStoryRef.current !== null) setActiveStoryId(null)
    }
    refreshSelection()
    // ranges added to the selection leave the live one where it is
    let added = multiSelectRanges(editor.view)
    const onTransaction = () => {
      const now = multiSelectRanges(editor.view)
      if (now === added) return
      added = now
      setSelectionWordCount(selectedWordsOf(editor))
    }
    editor.on('selectionUpdate', refreshSelection)
    editor.on('transaction', onTransaction)
    return () => {
      editor.off('selectionUpdate', refreshSelection)
      editor.off('transaction', onTransaction)
    }
  }, [editor])
  useEffect(() => {
    if (!editor) return
    let timer = 0
    let slowWalk = false
    const refresh = () => {
      timer = 0
      const started = performance.now()
      setWordCount(wordCountOfDoc(editor.state.doc, editor.storage.listNumbering?.defs))
      const ranges = doc ? revisionsOfDoc(editor.state.doc) : []
      // a click on a listed change finds it again through the edits made since this read
      listsRead(editor, ranges)
      setRevisionRanges(ranges)
      const count = selectedWordsOf(editor)
      setSelectionWordCount((prev) => (prev === count ? prev : count))
      slowWalk = performance.now() - started > WORD_COUNT_SLOW_WALK_MS
    }
    // debounce: the whole-document count runs after a pause in typing, not
    // every throttle window in the middle of a burst (Word's status bar waits
    // too; the old leading throttle fired a full recension per 400 ms typed)
    const onUpdate = () => {
      if (timer) window.clearTimeout(timer)
      timer = window.setTimeout(
        refresh,
        slowWalk ? WORD_COUNT_SLOW_INTERVAL_MS : WORD_COUNT_THROTTLE_MS,
      )
    }
    refresh()
    editor.on('update', onUpdate)
    return () => {
      window.clearTimeout(timer)
      editor.off('update', onUpdate)
    }
  }, [editor, doc, docLoading])

  /** the counts of Word's Word Count dialog: pages/lines estimated from the current layout */
  const documentStats = useCallback((): DocStats | null => {
    if (!editor) return null
    const text = documentTextForWordCount(editor.state.doc)
    const pm = document.querySelector('.ProseMirror.doc-page')
    const zoomFactor = canvasZoom / 100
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
    // Word counts list numbers as words (listLabelText), not as characters
    const labels = listLabelText(editor.state.doc, editor.storage.listNumbering?.defs)
    const stats = textStats(text)
    return {
      ...stats,
      words: stats.words + countWords(labels),
      asianChars: stats.asianChars + asianCharCount(labels),
      nonAsianWords: stats.nonAsianWords + nonAsianWordCount(labels),
      pages: pageInfo.total,
      paragraphs,
      lines,
    }
  }, [editor, canvasZoom, pageInfo.total])
  const openStats = useCallback(() => {
    const body = documentStats()
    if (!body) return
    const notes = textStats([...footnotes, ...endnotes].map((note) => note.text).join('\n'))
    // a note's lines are not laid out where they can be measured: one per paragraph
    setStats({ body, notes: { ...notes, pages: 0, lines: notes.paragraphs } })
  }, [documentStats, footnotes, endnotes])

  // Review > Editor, the Tools menu and Word's F7 all run the same AI proofread
  // behind the one-time whole-document-rewrite acknowledgement
  const runAiProofread = useCallback(() => {
    if (
      localStorage.getItem(AI_REWRITE_ACK_KEY) !== '1' &&
      !window.confirm(t('ribbonAiRewriteConfirm'))
    )
      return
    localStorage.setItem(AI_REWRITE_ACK_KEY, '1')
    setShowAi(true)
    setAiPreset({ text: t('ribbonEditorPrompt'), nonce: Date.now(), autoRun: true })
  }, [setShowAi])

  // "has unsaved changes" check shared by the close guard and autosave; refreshed on every
  // render (all edit paths forceRender), so the guard's query reads the latest value
  const anyDirtyRef = useRef(false)
  const hasUnsavedChanges = isDocDirty(fileCtxRef.current)
  anyDirtyRef.current = hasUnsavedChanges

  // close guard: the main process queries dirty state before closing a tab/window; choosing "Save" runs a full save and reports back
  useEffect(() => {
    const offCheck = window.desktop.onCloseCheck?.(() => {
      window.desktop.reportCloseCheck({
        dirty: !!doc && (anyDirtyRef.current || dirtyRef.current),
        autoSave: autoSaveActive && !!doc?.filePath,
        filePath: doc?.filePath ?? null,
      })
    })
    const offSave = window.desktop.onCloseSaveRequest?.(() => {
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
        (ok) => window.desktop.reportCloseSaveResult(ok === true),
        () => window.desktop.reportCloseSaveResult(false),
      )
    })
    // "Save to history": serialize the live buffer and commit it as a version
    // without writing the file. A buffer that cannot be serialized (no path,
    // busy renderer) reports false and the main process falls back to discard.
    const offHistory = window.desktop.onCloseHistoryRequest?.(() => {
      void (async () => {
        const fp = fileCtxRef.current.doc?.filePath
        if (!fp) {
          window.desktop.reportCloseHistoryResult(false)
          return
        }
        try {
          const bytes = await buildDocBytesImpl(fileCtxRef.current)
          if (!bytes) {
            window.desktop.reportCloseHistoryResult(false)
            return
          }
          const buffer = bytes.buffer.slice(
            bytes.byteOffset,
            bytes.byteOffset + bytes.byteLength,
          ) as ArrayBuffer
          // close-dialog "Save to history": a persisted snapshot, not the
          // panel's named Commit — keep the green Save label
          const res = await window.desktop.commitDocVersion(fp, undefined, buffer, 'manual')
          window.desktop.reportCloseHistoryResult(res.ok === true)
        } catch {
          window.desktop.reportCloseHistoryResult(false)
        }
      })()
    })
    return () => {
      offCheck?.()
      offSave?.()
      offHistory?.()
    }
  }, [doc, save, autoSave, autoSaveActive])

  // autosave: every 30s and on window blur, silently persist pending changes
  // (large documents stay off unless the user turns the switch on)
  useEffect(() => {
    if (tornDown || !autoSaveActive || !doc || !doc.filePath) return
    const tick = () => {
      if (!isDocDirty(fileCtxRef.current)) return
      if (editor?.view.composing) return // don't interrupt IME input
      const active = document.activeElement as HTMLElement | null
      if (active?.closest('td[contenteditable], .doc-textbox')) return // mid in-place edit
      void save(false, true)
    }
    // the timed save waits for a pause in the typing; leaving the window saves at once
    let cancelWait = () => {}
    const id = window.setInterval(() => {
      cancelWait()
      cancelWait = runWhenInputIdle(tick, { busy: () => !!editor?.view.composing })
    }, 30_000)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      cancelWait()
      window.removeEventListener('blur', tick)
    }
  }, [tornDown, autoSaveActive, doc, editor, save])

  // After an AI run finishes on a never-saved document, silently save it once: the
  // first save derives the file name from the first heading (see deriveAutoFileName
  // in file-actions), which also renames the shell tab — mirrors slides, where AI
  // generation names and persists the draft deck.
  useEffect(() => {
    const handler = () => {
      const cur = fileCtxRef.current
      if (!cur.doc || cur.doc.filePath || !anyDirtyRef.current) return
      if (editor?.view.composing) return
      void save(false, true)
    }
    window.addEventListener('ai-docs-run-done', handler)
    return () => window.removeEventListener('ai-docs-run-done', handler)
  }, [editor, save])

  // Save runs ahead of the editor keymaps (capture phase): with a non-Latin
  // layout active the keystroke otherwise reaches the editor's own bindings and
  // the report sees Ctrl+S undo the last edit instead of saving the document.
  useEffect(() => {
    const handler = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && isCommandLetter(e, 's')) {
        e.preventDefault()
        e.stopPropagation()
        void save(e.shiftKey)
      }
    }
    window.addEventListener('keydown', handler, true)
    return () => window.removeEventListener('keydown', handler, true)
  }, [save])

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
      if (isModalOpen()) {
        // Ctrl+H is Replace here; macOS would delete a letter of the dialog's field with it
        if (e.ctrlKey && !e.shiftKey && !e.altKey && isCommandLetter(e, 'h')) e.preventDefault()
        return
      }
      const canEdit = !!editor?.isEditable && focusInEditor()
      const chord = chordFromEvent(e)
      const menuKey =
        chord && !e.defaultPrevented ? windowKeyCommand(currentKeyOverrides(), chord) : null
      if (menuKey) {
        e.preventDefault()
        // greyed out in the menu bar, the key does nothing, as there
        if (!menuDisabledRef.current.includes(menuKey)) runCommand(menuKey)
        // the looser tests below would also take these chords (Find answers any ⌘F)
        return
      }
      if (isCommandKey(e) && isCommandLetter(e, 'o')) {
        e.preventDefault()
        void openFile()
      }
      if ((e.metaKey || e.ctrlKey) && isCommandLetter(e, 'f')) {
        e.preventDefault()
        if (doc) {
          // bump even when the panel is already open: focus returns to the find box
          setShowFind(true)
          setFindFocusInput((n) => n + 1)
        }
      }
      // Word's replace: Ctrl+H everywhere (macOS Cmd+H is the system hide role,
      // which never reaches the renderer, so this branch is Ctrl+H there too)
      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && isCommandLetter(e, 'h')) {
        e.preventDefault()
        if (doc) {
          setShowFind(true)
          setFindFocusReplace((n) => n + 1)
        }
      }
      // Go To: ⌥⌘G on the Mac (Word for Mac), Ctrl+G elsewhere
      if (isCommandKey(e) && !e.shiftKey && e.altKey === IS_MAC && e.code === 'KeyG' && doc) {
        e.preventDefault()
        setShowFind(true)
        setFindFocusGoTo((n) => n + 1)
      }
      // Word dialog shortcuts: Font ⌘D / Paragraph ⌥⌘M / Hyperlink ⌘K
      if (
        isCommandKey(e) &&
        !e.shiftKey &&
        !e.altKey &&
        isCommandLetter(e, 'd') &&
        doc &&
        canEdit
      ) {
        e.preventDefault()
        setShowFontDialog(true)
      }
      if (isCommandKey(e) && e.altKey && e.code === 'KeyM' && doc && canEdit) {
        e.preventDefault()
        setShowParaDialog(true)
      }
      if (
        isCommandKey(e) &&
        !e.shiftKey &&
        !e.altKey &&
        isCommandLetter(e, 'k') &&
        doc &&
        canEdit
      ) {
        e.preventDefault()
        setShowLinkModal(true)
      }
      const updateKey =
        e.key === 'F9' || (IS_MAC && e.metaKey && e.altKey && e.shiftKey && e.code === 'KeyU')
      if (e.key === 'F9' && e.altKey && doc && editor) {
        e.preventDefault()
        toggleAllFieldCodes(editor.view)
      } else if (IS_MAC && e.key === 'F9' && e.shiftKey && doc && editor) {
        // Word for Mac's ⇧F9: the code of the field the caret is in
        e.preventDefault()
        const target = focusedEditor() ?? editor
        const { state, view } = target
        const field = fieldRangeAt(state, state.selection.from)
        if (field && isFieldCodeOpen(field.mark))
          closeFieldCodes(target, (instr) => fieldValueRef.current(instr), field)
        else if (field) toggleFieldCodes(view, field)
      } else if (updateKey && doc && editor?.isEditable) {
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
      if (isCommandKey(e) && !e.shiftKey && !e.altKey && e.key in ALIGN_KEYS && editor && canEdit) {
        e.preventDefault()
        // route into a focused textbox sub-editor, like the ribbon does
        const target = getActiveSubEditor() ?? editor
        alignSelectionOrTable(target, ALIGN_KEYS[e.key])
      }
      // Word line-spacing shortcuts ⌘1 / ⌘2 / ⌘5; e.code because shifted-digit
      // layouts (AZERTY) make e.key unreliable
      const SPACING_KEYS: Record<string, number> = { Digit1: 1, Digit2: 2, Digit5: 1.5 }
      if (
        isCommandKey(e) &&
        !e.shiftKey &&
        !e.altKey &&
        e.code in SPACING_KEYS &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        runCommand('line-spacing', String(SPACING_KEYS[e.code]))
      }
      // Paragraph styles ⌥⌘0 Normal / ⌥⌘1..3 headings; Word for Mac's ⇧⌘N is Normal as well
      // (off the Mac Ctrl+Shift+N is New Window)
      const STYLE_KEYS: Record<string, 0 | 1 | 2 | 3> = {
        Digit0: 0,
        Digit1: 1,
        Digit2: 2,
        Digit3: 3,
      }
      const normalKey = IS_MAC && e.metaKey && e.shiftKey && !e.altKey && !e.ctrlKey
      if (normalKey && e.code === 'KeyN' && editor && canEdit) {
        e.preventDefault()
        if (!getActiveSubEditor()) applyParagraphStyle(editor, 'p', ribbonStylesRef.current)
      }
      if (isCommandKey(e) && e.altKey && !e.shiftKey && e.code in STYLE_KEYS && editor && canEdit) {
        e.preventDefault()
        // textboxes have no heading nodes — same gate as the ribbon style gallery
        if (!getActiveSubEditor()) applyHeadingLevelRef.current(STYLE_KEYS[e.code])
      }
      // Word grow/shrink font ⇧⌘. / ⇧⌘, — via the ribbon closure so bursts stay coalesced
      if (
        isCommandKey(e) &&
        e.shiftKey &&
        !e.altKey &&
        (e.code === 'Period' || e.code === 'Comma') &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        runCommand(e.code === 'Period' ? 'font-grow' : 'font-shrink')
      }
      // Word's one-point nudge ⌘] / ⌘[
      if (
        isCommandKey(e) &&
        !e.shiftKey &&
        !e.altKey &&
        (e.code === 'BracketRight' || e.code === 'BracketLeft') &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        ribbonActionsRef.current.nudgeFontSize?.(e.code === 'BracketRight' ? 1 : -1)
      }
      // Superscript / subscript: ⇧⌘= / ⇧⌘- as in Word for Mac, where ⌘. is Cancel
      // and ⌘, Preferences. Off the Mac, where Ctrl+Shift+- is the non-breaking
      // hyphen, the unshifted pair is on Ctrl+. / Ctrl+,
      const vertAlign = e.shiftKey
        ? e.code === 'Equal'
          ? 'superscript'
          : IS_MAC && e.code === 'Minus'
            ? 'subscript'
            : null
        : IS_MAC
          ? null
          : e.code === 'Period'
            ? 'superscript'
            : e.code === 'Comma'
              ? 'subscript'
              : null
      if (isCommandKey(e) && !e.altKey && vertAlign && editor && canEdit) {
        e.preventDefault()
        runCommand(vertAlign)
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
        const target = getActiveSubEditor() ?? editor
        if (target) onSelectedText(target, (c) => c.unsetAllMarks())
      }
      // Indent and outdent: ⌃⇧M (and ⌃M) / ⇧⌘M as in Word for Mac, Ctrl+M /
      // Ctrl+Shift+M elsewhere. Never bare ⌘M: it minimizes the window, and
      // indenting a paragraph on the way out would be a silent edit.
      const indentKey = e.ctrlKey && !e.metaKey && !e.altKey && e.code === 'KeyM'
      const macOutdentKey =
        IS_MAC && e.metaKey && e.shiftKey && !e.ctrlKey && !e.altKey && e.code === 'KeyM'
      if ((indentKey || macOutdentKey) && editor && canEdit) {
        e.preventDefault()
        const out = IS_MAC ? macOutdentKey : e.shiftKey
        if (!getActiveSubEditor()) stepParagraphIndent(editor, out ? -1 : 1)
      }
      if (isCommandKey(e) && !e.altKey && e.code === 'KeyT' && editor && canEdit) {
        e.preventDefault()
        if (!getActiveSubEditor()) stepHangingIndent(editor, e.shiftKey ? -1 : 1)
      }
      // Clear paragraph formatting: Word for Mac's ⌥⌘Q, Word for Windows' Ctrl+Q (⌘Q quits on macOS)
      const clearParaKey =
        e.code === 'KeyQ' &&
        !e.shiftKey &&
        (e.ctrlKey ? !e.metaKey && !e.altKey : IS_MAC && e.metaKey && e.altKey)
      if (clearParaKey && canEdit) {
        e.preventDefault()
        if (editor && !getActiveSubEditor()) clearParagraphFormatting(editor)
      }
      // Formatting marks: ⌘8 in Word for Mac, Ctrl+Shift+8 on Windows
      if (isCommandKey(e) && !e.altKey && e.code === 'Digit8' && doc) {
        e.preventDefault()
        runCommand('show-marks')
      }
      // Track changes ⇧⌘E; forced by an editing restriction it cannot be turned off
      if (isCommandKey(e) && e.shiftKey && !e.altKey && e.code === 'KeyE' && doc) {
        e.preventDefault()
        if (!isProtected && !trackChangesForced) toggleTrackChangesByUser()
      }
      // Word Count is Ctrl+Shift+G in Word for Windows; Word for Mac gives ⇧⌘G to Find Previous
      if (!IS_MAC && e.ctrlKey && e.shiftKey && !e.altKey && e.code === 'KeyG' && doc) {
        e.preventDefault()
        runCommand('word-count')
      }
      // New comment ⌥⌘A (Word for Mac; Windows Word's Ctrl+Alt+M stays on the
      // Paragraph dialog here)
      if (isCommandKey(e) && e.altKey && e.code === 'KeyA' && doc && canEdit) {
        e.preventDefault()
        runCommand('insert-comment')
      }
      // Footnote ⌥⌘F, endnote ⌥⌘E on the Mac / Ctrl+Alt+D on Windows. The
      // endnote key is platform-exclusive: ⌥⌘D belongs to the macOS Dock.
      if (isCommandKey(e) && e.altKey && doc && canEdit) {
        const endnoteCode = IS_MAC ? 'KeyE' : 'KeyD'
        const note = e.code === 'KeyF' ? 'footnote' : e.code === endnoteCode ? 'endnote' : null
        if (note) {
          e.preventDefault()
          runCommand(note === 'footnote' ? 'insert-footnote' : 'insert-endnote')
        }
      }
      // Date / time fields ⌥⇧D / ⌥⇧T
      if (e.altKey && e.shiftKey && !e.metaKey && !e.ctrlKey && doc && canEdit) {
        const instr = e.code === 'KeyD' ? 'DATE' : e.code === 'KeyT' ? 'TIME' : null
        if (instr) {
          e.preventDefault()
          runCommand('insert-field', instr)
        }
      }
      // Proofread F7; on the Mac F7 is Spelling and Grammar, as in Word
      if (!IS_MAC && e.key === 'F7' && !e.shiftKey && doc) {
        e.preventDefault()
        runCommand('ai-proofread')
      }
    }
    window.addEventListener('keydown', handler)
    return () => window.removeEventListener('keydown', handler)
  }, [
    save,
    openFile,
    editor,
    doc,
    updateFields,
    runCommand,
    trackChangesForced,
    isProtected,
    toggleTrackChangesByUser,
  ])

  // double-click an inline equation / click an equation block's edit button (ones with LaTeX source or MathType OMML) -> reopen the equation dialog for editing
  useEffect(() => {
    const handler = (e: Event) => {
      const detail = (
        e as CustomEvent<{
          pos: number
          latex: string
          kind?: 'inline' | 'block'
          isMathType?: boolean
          omml?: string
        }>
      ).detail
      if (editor && doc && detail) setEqEditTarget({ kind: 'inline', ...detail })
    }
    window.addEventListener('ai-docs-edit-inline-math', handler)
    return () => window.removeEventListener('ai-docs-edit-inline-math', handler)
  }, [editor, doc])

  // one host for every entry point that runs a command; rebuilt each render so a handler reads current state
  // the selection of whichever editor has the caret: a text box, a header or footer, or the body
  const hyphenationSettings = hyphenationSettingsOf(doc?.parsed, hyphenationEdit)
  const applyHyphenation = (next: HyphenationSettings & { auto: boolean }, manual = false) => {
    const parsed = doc?.parsed
    if (!editor || !parsed) return
    const edit: Partial<HyphenationSettings> = {}
    if (next.caps !== hyphenationSettings.caps) edit.caps = next.caps
    if (next.limit !== hyphenationSettings.limit) edit.limit = next.limit
    if (next.zoneTwips !== hyphenationSettings.zoneTwips) edit.zoneTwips = next.zoneTwips
    const rulesChanged = Object.keys(edit).length > 0
    if (!rulesChanged && next.auto === autoHyphenation && manual === manualHyphenationRef.current)
      return
    if (rulesChanged) setHyphenationEdit({ ...hyphenationEdit, ...edit })
    // words break at other places now with no change to the content: the cached line
    // samples are stale, and the pagination effect runs a pass on the new value
    bumpLineSampleFontEpoch()
    if (next.auto !== autoHyphenation) {
      // set before the CSS below is built; the render that follows writes the same value
      autoHyphenationRef.current = next.auto
      setAutoHyphenation(next.auto)
      setAutoHyphenationDirty(true)
    }
    manualHyphenationRef.current = manual
    setManualHyphenation(manual)
    setDocCss(liveDocCss(liveParsed(parsed)))
    // Chromium hyphenates only under an explicit lang, as on open (file-actions)
    const docLang = next.auto ? hyphenationLangOf(parsed) : undefined
    if (docLang) editor.view.dom.setAttribute('lang', docLang)
    else editor.view.dom.removeAttribute('lang')
    // a manual run goes through the text boxes and the strips too: they break as the body does
    const config = hyphenationConfigOf(parsed, next.auto || manual, next)
    const hand = () => {
      if (fileCtxRef.current.doc?.parsed === parsed) setHyphenation(editor, config)
    }
    if (config.dict && !hyphenationReady(config.dict)) void loadHyphenation(config.dict).then(hand)
    else hand()
  }
  const mathPr = mathPrEdit ?? doc?.parsed.mathPr ?? DEFAULT_MATH_PR
  // after the commit: the wrap measures against the stylesheet this render wrote
  useEffect(() => setMathWrapRules(mathPr), [mathPr])
  const applyMathPr = (next: MathPr) => {
    if (!editor || !doc) return
    setMathPrEdit(next)
    setMathLimits(next)
    refreshLimitDefaults(editor)
  }
  /** the selected text; `orCaretWord` lets a bare caret stand for the word it is in, as Word's Thesaurus reads it */
  const selectedProjection = (orCaretWord = false): string => {
    const target = getActiveSubEditor() ?? editor
    const range = !target?.state.selection.empty
      ? target?.state.selection
      : orCaretWord
        ? wordRangeAtCaret(target)
        : null
    if (!target || !range) return ''
    return redactTextBetween(target.getJSON() as RedactableNode, range.from, range.to, ' ').trim()
  }
  commandHostRef.current = {
    editor,
    hasDoc: Boolean(doc),
    get gridBasePt() {
      return gridBasePtRef.current
    },
    newFile: () => void newFile(),
    openFile: () => void openFile(),
    openRecent: (path) => void openRecent(path),
    save: (saveAs) => void save(saveAs),
    newFromTemplate: () => setShowTemplateGallery(true),
    saveAsTemplate: () => void saveAsTemplateImpl(fileCtxRef.current),
    nameWithAi: () => void nameWithAi(),
    exportPdf: () => void exportPdf(),
    exportHtml: () => void exportHtml(),
    exportMarkdown: () => void exportMarkdown(),
    exportImages: () => void exportImages(),
    printDoc: () => void printDoc(),
    stepZoom: (dir) => setZoom((z) => stepDocsZoom(z, dir)),
    setZoom: (pct) => setZoom(clampDocsZoom(pct)),
    zoomFit,
    toggleAi: () => setShowAi((v) => !v),
    toggleDark: () => updateDarkPage(!darkPageRef.current),
    toggleMarks: () => setShowMarks((v) => !v),
    toggleStylesPane: () => setShowStylesPane((v) => !v),
    toggleSelectionPane: () => setShowSelectionPane((v) => !v),
    togglePicturePane: (open) => setShowPicturePane((v) => open ?? !v),
    toggleCitationsPane: () => setShowCitationsPane((v) => !v),
    openZoteroQuickCite: () => setShowZoteroQuickCite(true),
    toggleZoteroLibrary: () => setShowZoteroLibrary((v) => !v),
    toggleZoteroAutoRefresh,
    toggleDrawing: () => {
      if (inkTool !== 'select') return setInkTool('select')
      // the pen's controls are on the Draw tab, and the ribbon puts the pen away off it
      setRibbonTabRequest({ tab: 'draw', nonce: Date.now() })
      setInkTool(inkActive.kind)
    },
    setDesignAsDefault: () => {
      const parsed = doc?.parsed
      if (!parsed) return
      const { before, after, line, multiple } = defaultStyleSpacing()
      const bytes = parsed.internal.originalBytes
      void Promise.all([
        readDocxStylesXml(bytes, Object.values(styleUpserts)),
        themeFormat ?? readDocxThemeFormat(bytes),
      ]).then(([stylesXml, format]) => {
        saveDesignDefault({
          ...(themeFonts ? { fonts: themeFonts } : {}),
          ...(themeColors ? { colors: themeColors } : {}),
          ...(format ? { format } : {}),
          styles: styleSetXmlOf(stylesXml),
          ...(after != null && line != null && multiple
            ? { spacing: { ...(before ? { beforeTwips: before } : {}), afterTwips: after, line } }
            : {}),
        })
        setStatus(t('ribbonSetAsDefaultDone'))
      })
    },
    nothingToCrop: () => setStatus(t('ribbonAutoCropNothing')),
    selectChartData: () => {
      if (editor && !openDataOfChart(editor)) setStatus(t('ribbonSelectDataNone'))
    },
    stepFontSize: (dir) => ribbonActionsRef.current.stepFontSize?.(dir),
    clearFormatting: () =>
      editor && clearAllFormatting(editor, getActiveSubEditor(), ribbonStylesRef.current),
    createListDef: (levels) => {
      setListRecentsEpoch((n) => n + 1)
      return createCustomListDef(levels)
    },
    listStyleNum: (styleId) => {
      const style = listStyles.find((s) => s.styleId === styleId)
      return style ? listStyleNumImpl(numberingCtxRef.current, style) : null
    },
    openListDialog: (kind, card, styleId) => {
      setListCard(card ?? null)
      setModifiedListStyle(styleId ?? null)
      setListDialog(kind)
    },
    modifyListStyle: (styleId, name, levels) => {
      const style = listStyles.find((s) => s.styleId === styleId)
      const modified =
        style &&
        modifyListStyleAsStep(
          numberingCtxRef.current,
          style,
          name,
          levels,
          (id) => aiStyleUpsertsRef.current[id],
        )
      if (!modified) return
      setListDialog(null)
      setAddedListStyle(styleId)
      setShowBulletsNumbering(true)
    },
    addListStyle: (name, levels) => {
      const styleId = addListStyleImpl(numberingCtxRef.current, name, levels, listStyles)
      if (!styleId) return
      setListDialog(null)
      setAddedListStyle(styleId)
      setShowBulletsNumbering(true)
    },
    deleteListStyle: (styleId) => {
      const style = listStyles.find((s) => s.styleId === styleId)
      if (style) deleteListStyleImpl(numberingCtxRef.current, style)
    },
    applyStyle: (styleId) => {
      const styles = ribbonStylesRef.current
      const info = styles?.get(styleId) ?? undefinedStyles.get(styleId)
      if (editor && info)
        applyGalleryStyle(
          editor,
          getActiveSubEditor(),
          info,
          styles,
          formatState.charStyleId,
          definingStyle(info),
        )
    },
    aiPreset: (text) => {
      setShowAi(true)
      setAiPreset({ text, nonce: Date.now(), autoRun: true })
    },
    applyHeadingLevel: (level) => applyHeadingLevelRef.current(level),
    checkSpelling: (grammarAt) => {
      setSpellingGrammarAt(grammarAt ?? null)
      setShowSpelling(true)
    },
    thesaurus: () => {
      // a word or a short phrase, as on the right-click menu; the model reads the projection
      const text = selectedProjection(true)
      if (!text || text.length > 20) return setStatus(t('appThesaurusSelect'))
      setShowAi(true)
      setAiPreset({ text: t('appSynonymsPrompt', { text }), nonce: Date.now(), autoRun: true })
    },
    translate: (scope) => {
      const langName = t(ribbonLangKey(translationLanguage(lang)))
      if (scope === 'selection') {
        // the passage goes in the request, as on the right-click menu, so a text box's is found;
        // a bare caret stands for the word it is in there too
        const text = selectedProjection(true)
        if (!text) return setStatus(t('appTranslateSelect'))
        setShowAi(true)
        setAiPreset({
          text: t('appTranslateSelectionPrompt', { lang: langName, text }),
          nonce: Date.now(),
          autoRun: true,
        })
        return
      }
      // a whole-document rewrite asks once, as the ribbon's Translate does
      if (
        localStorage.getItem(AI_REWRITE_ACK_KEY) !== '1' &&
        !window.confirm(t('ribbonAiRewriteConfirm'))
      )
        return
      localStorage.setItem(AI_REWRITE_ACK_KEY, '1')
      setShowAi(true)
      setAiPreset({
        text: t('ribbonTranslatePrompt', { lang: langName }),
        nonce: Date.now(),
        autoRun: true,
      })
    },
    pickMergeDataSource: () => void pickMergeDataSource(),
    toggleMergePreview: () => setMergePreviewOn((on) => !on),
    hasMergeSource: Boolean(mergeSource),
    openRuleDialog: setMergeRule,
    onDisk: Boolean(doc?.filePath),
    moveFile: () =>
      void window.desktop.moveDoc().then((result) => {
        if (result && !result.ok) setStatus(t(moveErrorKey(result)))
      }),
    toggleReadOnlyRecommended: () => {
      const { recommended, ...rest } = writeProtection ?? {}
      const next: WriteProtection = recommended ? rest : { ...rest, recommended: true }
      setWriteProtection(Object.keys(next).length > 0 ? next : null)
      setWriteProtectionDirty(true)
      dirtyRef.current = true
    },
    listNumId: (kind, reuse) =>
      (reuse ? firstListNumId(doc?.parsed.blocks ?? EMPTY_BLOCKS, kind) : null) ??
      allocateListNumId(kind),
    openDialog: (dialog) =>
      ({
        table: setShowTableModal,
        link: setShowLinkModal,
        equation: setShowEquationModal,
        bookmark: setShowBookmarkModal,
        crossReference: setShowCrossRefModal,
        caption: setShowCaptionModal,
        document: setShowDocumentDialog,
        changeCase: setShowChangeCase,
        dateTime: setShowDateTime,
        dropCap: setShowDropCap,
        watermark: setShowWatermarkDialog,
        columns: setShowColumnsDialog,
        symbol: setShowSymbolDialog,
        pageNumbers: setShowPageNumbers,
        bulletsNumbering: setShowBulletsNumbering,
        translationLanguage: setShowTranslationLanguage,
        indexTables: setShowIndexTables,
        hyphenation: setShowHyphenation,
        equationOptions: setShowEquationOptions,
        footnote: setShowFootnoteDialog,
        revealFormatting: setShowRevealFormatting,
        recipients: setShowRecipients,
        filterRecipients: setShowFilterRecipients,
        findRecipient: setShowFindRecipient,
        properties: setShowProperties,
        rename: setShowRename,
        bordersShading: setShowBordersShading,
        fontSubstitution: setShowFontSubstitution,
        number: setShowNumber,
        // Word refuses a table with merged cells before its dialog opens
        sort: (open: boolean) => {
          if (editor && sortScope(editor.state) === 'mergedCells')
            setStatus(t(SORT_REFUSALS.mergedCells))
          else setShowSort(open)
        },
        textDirection: setShowTextDirection,
        altText: setShowAltText,
        lineNumbers: setShowLineNumbers,
        icons: setShowIconsDialog,
        changePictureIcon: setShowChangePictureIcon,
        paragraphSpacing: setShowParagraphSpacing,
        saveStyleSet: setShowSaveStyleSet,
        styleOrganizer: setShowStyleOrganizer,
        reduceFileSize: (open: boolean) => {
          setReduceSelection(open && editor ? selectedPictureSources(editor.state) : [])
          setShowReduceFileSize(open)
        },
        sizePosition: setShowSizePosition,
        field: setShowInsertField,
        font: setShowFontDialog,
        paragraph: setShowParaDialog,
        shortcuts: setShowShortcuts,
        customizeKeyboard: setShowCustomizeKeyboard,
        autocorrect: (open: boolean) => {
          if (open) setAutoTextList(autoTextEntries())
          setShowAutoCorrect(open)
        },
        preferences: setShowPreferences,
      })[dialog](true),
    insertChart: (type) => {
      const pos = editor ? insertNewChart(editor, type) : null
      if (pos !== null) openChartData(pos)
    },
    openTableDialog: setTableDialog,
    openPasteSpecial: setPasteSpecialTarget,
    openTabsDialog: setTabsTarget,
    openMarkCitation: () => {
      if (!editor) return
      const { from, to } = editor.state.selection
      setMarkCitationAt({ text: editor.state.doc.textBetween(from, to, ' ').trim(), from, at: to })
    },
    openMarkIndexEntry: () => {
      if (!editor) return
      const { from, to } = editor.state.selection
      setMarkEntryAt({ text: editor.state.doc.textBetween(from, to, ' ').trim(), at: to })
    },
    openMarkTocEntry: () => {
      if (!editor) return
      const { from, to } = editor.state.selection
      setMarkTocAt({ text: editor.state.doc.textBetween(from, to, ' ').trim(), at: to })
    },
    nextMisspelling: () => {
      if (!editor || !spellcheckEnabled()) return
      const stories: ProofStory[] = [
        {
          doc: () => editor.state.doc,
          editor: () => editor,
          open: () => Promise.resolve(editor),
          dismissed: (w) => spellingDismissed(editor.state, w),
        },
        ...proofStories(),
      ]
      // the walk starts in the story that has the caret: a text box, an open header or footer, or the body
      const active = getActiveSubEditor()
      const start = Math.max(0, active ? stories.findIndex((s) => s.editor() === active) : 0)
      const { empty, to } = (stories[start].editor() ?? editor).state.selection
      const hit = misspellingAfterCaret(
        stories,
        start,
        { empty, to },
        (w) => window.desktop.spellIsMisspelled?.(w) ?? false,
      )
      if (!hit) return setStatus(t('appSpellingComplete'))
      const { word } = hit
      void stories[hit.story].open().then((target) => {
        if (!target || target.isDestroyed) return
        const { doc } = target.state
        if (word.to > doc.content.size || doc.textBetween(word.from, word.to) !== word.word) return
        // the walk left the open header or footer; without the keyboard it would not close by itself
        const strip = hfEditorRef.current
        if (strip && strip.editor !== target) strip.exit()
        target.chain().focus().setTextSelection({ from: word.from, to: word.to }).run()
        const dom = target.view.domAtPos(word.from).node
        ;(dom instanceof Element ? dom : dom.parentElement)?.scrollIntoView({ block: 'nearest' })
        // Word shows the word's suggestions as on a right-click
        const at = target.view.coordsAtPos(word.to)
        setCtxMenu({
          x: at.left,
          y: at.bottom,
          seq: ++ctxSeq.current,
          pos: target === editor ? word.to : null,
          imageSrc: null,
          link: null,
          note: null,
          story: target === editor ? null : { editor: target, pos: word.to },
        })
      })
    },
    copyTextPrompt: (kind) => {
      const prompts = [t('appCopyTextTo'), t('appCopyTextFrom')]
      setStatus((shown) =>
        kind ? prompts[kind === 'to' ? 0 : 1] : prompts.includes(shown) ? '' : shown,
      )
    },
    showMergeFields: () => {
      if (mergeSource?.fields.length)
        setRibbonTabRequest({ tab: 'mailings', dropdown: 'mergefield', nonce: Date.now() })
    },
    setIndexSection: (nth, change, wrap) => {
      if (!editor || !doc) return
      const range = indexBlockRanges(editor, doc.parsed.blocks)[nth]
      if (!range) return
      const access = aiPageSetupAccess
      const sectionAt = (block: number) =>
        access.list().find((s) => block >= s.firstBlock && block <= s.lastBlock)
      const blocks = doc.parsed.blocks
      const edges = indexSectionEdges(range, access.list(), (block) => {
        const node = editor.state.doc.maybeChild(block)
        return (
          !!node &&
          node.textContent === '' &&
          xmlOfNode(node as never, blocks).includes('<w:sectPr')
        )
      })
      if (!edges) return
      const { startsIt, endsIt } = edges
      let [first, last] = range
      if (!wrap && !(startsIt && endsIt)) return
      armPageSetupUndo()
      if (!startsIt) {
        if (access.insertBreak('continuous', first - 1)) return
        first++
        last++
      }
      if (!endsIt && access.insertBreak('continuous', last)) return
      const home = sectionAt(first)
      const current = home && access.current(home.index)
      if (home && current) access.set(home.index, { settings: change(current.settings) })
      // as after a section break: the layout follows the sections of the file
      if (doc.filePath) pendingSectionSaveRef.current = true
    },
    autoMarkIndex: () => {
      if (!editor) return
      void pickAndAutoMark(editor).then((result) => {
        if (result.status === 'password') setStatus(t('appDocPwdTitle'))
        else if (result.status === 'failed')
          setStatus(t('ribbonItAutoMarkFailed', { error: result.error }))
        else if (result.status === 'marked')
          setStatus(
            result.count > 0
              ? t('ribbonItAutoMarked', { count: String(result.count) })
              : t('ribbonItAutoMarkNone'),
          )
      })
    },
    openLinks: () => setShowLinks(true),
    insertFile: () => {
      if (!editor) return
      void pickAndInsertFile(editor, {
        notes: insertFileNotes(),
        askOptions: (fileName, bookmarks) =>
          new Promise((answer) => setInsertFileRange({ fileName, bookmarks, answer })),
        insertLinked: (source, notes, instr) => insertLinkedFileBody(editor, source, notes, instr),
      }).then((result) => {
        if (result.status === 'password') setStatus(t('appDocPwdTitle'))
        else if (result.status === 'empty') setStatus(t('ribbonInsertFileEmpty'))
        else if (result.status === 'failed')
          setStatus(t('ribbonInsertFileFailed', { error: result.error }))
        else if (result.status === 'inserted' && result.unlinked)
          setStatus(t('ribbonLinksNotLinked'))
        else if (result.status === 'inserted' && result.leftOut > 0)
          setStatus(t('ribbonInsertFileLeftOut', { count: String(result.leftOut) }))
        // as after a section break: the layout follows the sections of the file
        if (result.status === 'inserted' && result.sections && doc?.filePath) {
          pendingSectionSaveRef.current = true
          carriedSectionRetriesRef.current = 3
          forceRender()
        }
      })
    },
    openAutoText: (mode) => {
      if (!editor) return
      if (mode === 'new' && editor.state.selection.empty) {
        setStatus(t('ribbonAutoTextSelect'))
        return
      }
      setAutoText({
        mode,
        suggestedName: selectionSnippet(editor),
        entries: [...autoTextEntries(), ...(mode === 'insert' ? docAutoTextRef.current : [])],
      })
    },
    citationHeading: (category) => t(CITATION_CATEGORY_LABELS[category] ?? 'ribbonToaOther'),
    openLanguage: setLanguageTarget,
    openTextEffects: setTextEffectsTarget,
    openTextPane,
    openFitText: (target) => {
      if (textStretch(target.state)) setFitTextTarget(target)
      else setStatus(t('ribbonAsianSelect'))
    },
    openAsianLayout: (target, kind) => {
      const stretch = textStretch(target.state)
      if (stretch) setEaLayoutDialog({ editor: target, kind, text: stretch.text })
      else setStatus(t('ribbonAsianSelect'))
    },
    openPhoneticGuide: (target) => {
      const ruby = rubyTargetOf(target.state)
      if (ruby) setPhoneticGuide({ editor: target, target: ruby })
      else setStatus(t('ribbonPgSelect'))
    },
    openEqLayout: (target, kind) => {
      const found = eqLayoutTargetOf(target.state, kind)
      if (found) setEqLayoutDialog({ editor: target, kind, target: found })
      else setStatus(t(kind === 'enclose' ? 'ribbonEcSelect' : 'ribbonCcSelect'))
    },
    openPictureDialog: (kind, source) => setPictureDialog({ kind, source }),
    pickImage: () => window.desktop.pickImage(),
    openFind: (tab) => {
      setShowFind(true)
      ;({ find: setFindFocusInput, replace: setFindFocusReplace, goto: setFindFocusGoTo })[tab](
        (n) => n + 1,
      )
    },
    pageLayout: () => pageLayoutRef.current,
    findStep: (dir) => {
      if (!showFind) {
        setShowFind(true)
        setFindFocusInput((n) => n + 1)
        return
      }
      setFindStep((s) => ({ dir, nonce: (s?.nonce ?? 0) + 1 }))
    },
    showLayoutTab: () => setRibbonTabRequest({ tab: 'layout', nonce: Date.now() }),
    openMailMerge: (mode) => setMergePanel((open) => ({ mode, pick: (open?.pick ?? 0) + 1 })),
    labelMainDocument: doc?.parsed.mailMergeMainType === 'mailingLabels',
    showTableDesignTab: () => setRibbonTabRequest({ tab: 'tableDesign', nonce: Date.now() }),
    defineTableStyle: (style) => {
      const base = defaultTableStyleId()
      upsertStyleDef(base && base !== style.styleId ? { ...style, basedOn: base } : style)
    },
    defaultTableStyleId,
    hasStyle: (styleId) =>
      !!ribbonStylesRef.current?.has(styleId) ||
      (!!aiStyleUpsertsRef.current[styleId] && !aiStyleUpsertsRef.current[styleId].remove),
    tableStyleDisplay: (styleId) => tableStyleDisplayOf(styleId),
    showObjectFormatTab: () => {
      const tab = formatState.imageSelected
        ? 'pictureFormat'
        : formatState.textboxSelected
          ? 'shapeFormat'
          : null
      if (tab) setRibbonTabRequest({ tab, nonce: Date.now() })
      else setStatus(t('ribbonFormatObjectSelect'))
    },
    insertField,
    insertNote,
    editNote,
    convertNote: (kind, id) =>
      void convertNotesImpl(
        reviewCtxRef.current,
        kind === 'footnote' ? 'toEndnotes' : 'toFootnotes',
        { kind, id },
      ),
    noNotes: () => setStatus(t('ribbonNoNotes')),
    blocks: doc?.parsed.blocks ?? EMPTY_BLOCKS,
    docBytes: doc?.parsed.internal.originalBytes ?? null,
    sources,
    citationStyle: citationStyle ?? DEFAULT_CITATION_STYLE,
    setCitationStyle: (style) => {
      setCitationStyle(style)
      setSourcesDirty(true)
    },
    headingPages: () => ribbonActions.headingPages(),
    pagesOf: (positions, edge) => {
      const layout = editor && section ? layoutNow() : null
      if (!editor || !layout || layout.cuts.length === 0) return null
      return headingPagesOf(
        layout.blocks,
        layout.cuts,
        positions.map((pos) => editor.view.nodeDOM(pos) as HTMLElement | null),
        edge,
      ).pages
    },
    review: {
      toggleSpellcheck: () => ribbonActions.onSpellcheck(!spellcheckActive),
      resetIgnoredWords: () => {
        if (editor) resetIgnoredGrammarInStories()
        void window.desktop.spellResetIgnored?.().then(() => {
          if (editor) clearIgnoredOnce(editor)
          for (const story of proofStories()) {
            const open = story.editor()
            if (open) clearIgnoredOnce(open)
          }
          forgetKeptIgnoredOnce()
          forgetIgnoredWords()
          setRespellNonce((n) => n + 1)
          setStatus(t('ribbonIgnoredWordsReset'))
        })
      },
      toggleGrammarMarks: () => {
        setGrammarHiddenPref(!hideGrammar)
        setHideGrammar(!hideGrammar)
        // written to the document only when it differs from what the file says
        if (doc) setHideGrammarDirty(!hideGrammar !== (doc.parsed.hideGrammaticalErrors ?? false))
      },
      deleteComment: (id) => (id ? deleteComment(id) : ribbonActions.onDeleteComment()),
      resolveComment: (id) => {
        const thread = id ?? commentThreadAtCaretImpl(reviewCtxRef.current)
        if (thread) resolveComment(thread, true)
      },
      reopenComment: (id) => resolveComment(id, false),
      replyToComment: (id) => {
        setShowComments(true)
        setCommentFocus({ id, nonce: Date.now(), reply: true })
      },
      editComment: (id) => {
        setShowComments(true)
        setCommentFocus({ id, nonce: Date.now(), edit: true })
        startMarginCommentEdit(id)
      },
      replaceMisspelling: (pos, word, to, marked) => {
        if (editor)
          applySpellingSuggestion(
            editor,
            pos,
            word,
            to,
            marked ? window.desktop.spellReplace : undefined,
          )
      },
      ignoreSpelling: (word) => {
        setWordAside(word, 'ignored')
        void window.desktop.spellIgnoreWord?.(word).then(respell)
      },
      learnSpelling: (word) => {
        setWordAside(word, 'learned')
        void window.desktop.spellAddWord?.(word).then(respell)
      },
      respell,
      deleteAllComments: (resolvedOnly) => ribbonActions.onDeleteAllComments(resolvedOnly),
      gotoComment: (dir) => ribbonActions.onGotoComment(dir),
      toggleComments: () => ribbonActions.onShowComments(),
      toggleVersions: () => openVersionsDrawer(),
      toggleTrackChanges: () => ribbonActions.onTrackChanges(!trackChanges),
      revisionDisplay,
      setRevisionDisplay: (mode) => ribbonActions.onRevisionDisplay(mode),
      toggleMarkup: (kind) => {
        const filter = revisionFilterRef.current
        if (typeof kind === 'string') {
          setRevisionFilter({ ...filter, [kind]: !filter[kind] })
          return
        }
        const hidden = filter.hiddenAuthors
        setRevisionFilter({
          ...filter,
          hiddenAuthors: hidden.includes(kind.author)
            ? hidden.filter((a) => a !== kind.author)
            : [...hidden, kind.author],
        })
      },
      setBalloonMode,
      openTrackChangesOptions: () => setShowTcOptions(true),
      openHighlightChanges: () => setShowHighlightChanges(true),
      resolveRevisions: (action, scope) =>
        action === 'accept'
          ? ribbonActions.onAcceptRevision(scope)
          : ribbonActions.onRejectRevision(scope),
      gotoRevision: (dir) => ribbonActions.onGotoRevision(dir),
      toggleReviewPane: () => ribbonActions.onToggleReviewPane(),
      compare: () => setCompareDialog('compare'),
      combine: () => setCompareDialog('combine'),
      protect: () => ribbonActions.onProtectDoc(),
    },
    design: {
      setTheme: (pick) => designRef.current.setTheme(pick),
      setPageColor: (hex) => ribbonActions.onPageColor(hex),
      setWatermark: (text) => ribbonActions.onWatermark(text),
      setParagraphSpacing: (spacing) => designRef.current.setParagraphSpacing(spacing),
      applyStyleSet: (set) => designRef.current.applyStyleSet(set),
      resetStyleSet: () => designRef.current.resetStyleSet(),
      saveStyleSet: (name) => designRef.current.saveStyleSet(name),
      deleteStyleSet: (id) => designRef.current.deleteStyleSet(id),
      savedTheme: (name) => designRef.current.savedTheme(name),
      openedTheme: () => designRef.current.openedTheme(),
      browseTheme: () => designRef.current.browseTheme(),
      saveTheme: () => designRef.current.saveTheme(),
      deleteTheme: (name) => designRef.current.deleteTheme(name),
    },
    view: {
      mode: viewMode,
      setMode: switchView,
      readMode,
      setReadMode: setReadModeExclusive,
      openPagePreview: () => showPreview(true),
      openZoomDialog: () => setShowZoomDialog(true),
      toggleRuler: () => setShowRuler((v) => !v),
      toggleGrid: () => setShowGrid((v) => !v),
      toggleNavigation: () => setShowNav(!showNav),
      toggleThumbnails: () => {
        if (showThumbnails) return setShowNav(false)
        setNavTabRequest({ tab: 'pages', nonce: Date.now() })
        setShowNav(true)
      },
      toggleSplit: () => setSplitView((v) => !v),
      toggleRibbon: () => ribbonActionsRef.current.toggleRibbon?.(),
      toggleFocus: () => {
        if (!focusMode) setStatus(t('ribbonFocusHint'))
        setFocusMode(!focusMode)
      },
      newWindow: () => void window.desktop.openNewTab(doc?.filePath ?? null),
      arrangeAll: () => void window.desktop.arrangeAllWindows(),
      mergeWindows: () => void window.desktop.gatherWindows(),
      switchWindow: (dir) =>
        void window.desktop.listDocsTabs().then((tabs) => {
          const next = neighbourWindow(tabs, dir)
          if (next) void window.desktop.focusDocsTab(next)
        }),
      closePane: () => setSplitView(false),
    },
    headerFooter: {
      header: shownHeader,
      footer: shownFooter,
      setHeader: (next) => ribbonActions.onHeader(next),
      setFooter: (next) => ribbonActions.onFooter(next),
      setFacingPageNumber: (kind, side) => ribbonActions.onFacingPageNumber(kind, side),
      edit: (kind) => ribbonActions.onHfEdit(kind),
      openPageNumberFormat: () => ribbonActions.onPageNumFormat(),
    },
    headerFooterAction: (action) => ribbonActions.onHfAction(action),
    setInkTool,
    clearInk: () => ribbonActions.onInkClearAll(),
    section: sections[activeSection]?.settings ?? section,
    setSection: (next) => ribbonActions.onSection(next),
    setSectionsIn: (scope, change, breakType) =>
      ribbonActions.onSectionsIn(scope, change, breakType),
    setMirrorMargins: (on) => ribbonActions.onMirrorMargins(on),
    setGutterAtTop: (atTop) => ribbonActions.onGutterAtTop(atTop),
    setSectionStart: (type) => ribbonActions.onSectionStart(type),
    insertSectionBreak: (type) => ribbonActions.onInsertSectionBreak(type),
    insertImage: () =>
      editor &&
      void insertImageViaDialog(
        editor,
        (fileName) => new Promise((answer) => setInsertPictureOptions({ fileName, answer })),
      ),
    insertPageBreak: () => editor && insertPageBreakAt(editor),
    insertBlankPage: () => editor && insertBlankPageAt(editor),
    newComment: () => {
      setShowComments(true)
      startNewComment()
    },
    wordCount: openStats,
    aiProofread: runAiProofread,
    toggleTableGridlines,
    tableSectionWidthPx,
    notInTable: () => showToast(t('ribbonNotInTable'), 'error'),
  }
  // native application menu → renderer commands
  useEffect(
    () =>
      window.desktop.onMenuCommand(
        menuCommandRunner(runCommand, () => {
          if (menuStateRef.current) window.desktop.reportCommandState?.(menuStateRef.current)
        }),
      ),
    [runCommand],
  )
  // the menu's paste-and-match-style arms the plain-paste flag just before its
  // paste event fires, so the editor skips the Markdown lane (see genoffice#2856)
  useEffect(() => window.desktop.onPastePlain(armPlainPaste), [])
  useEffect(() => {
    setKeyLayerRunner(runCommand)
    return () => setKeyLayerRunner(null)
  }, [runCommand])
  useEffect(() => {
    setDocumentKeysEditedListener(() => setDocKeysDirty(true))
    return () => setDocumentKeysEditedListener(null)
  }, [])

  // Resolve the bookmark anchor against the original block XML, fall back to
  // matching the heading text of a TOC entry.
  const jumpToAnchor = useCallback(
    (anchor: string, tocTitle = '') => {
      let target: Element | null = null
      if (anchor === TOP_ANCHOR) {
        document.querySelector('.ProseMirror.doc-page')?.firstElementChild?.scrollIntoView({
          behavior: 'smooth',
          block: 'start',
        })
        return
      }
      // the live document first: a bookmark or heading anchor added since the file was read
      const livePos = anchor && editor ? anchorPos(editor.state.doc, anchor) : null
      if (livePos !== null && editor) {
        const dom = editor.view.nodeDOM(livePos)
        if (dom instanceof Element) target = dom
      }
      if (!target && anchor && doc) {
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
    [doc, editor],
  )

  /** ⌘-click / Open Hyperlink: browser or mail program (main-process openExternal), in-document jump for #bookmark */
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
      // a linked picture is followed like a link of the text, its own link first (Word)
      const ownHref = mod && editor ? pictureLinkUnder(editor, e.target) : null
      // a linked picture of a header or footer at the point, by what lies over
      // what: one in front of the text before anything of the text, one behind
      // the text after it (hfPictureFollowedAt)
      const stripHrefOf = (picture: HTMLElement) => {
        const at = hfPictureTargetOf(picture)
        return (at ? hfPictureAsShownRef.current(at)?.hlink?.href : null) ?? null
      }
      const stripPicture =
        mod && editor && scrollContainerRef.current
          ? hfPictureFollowedAt(
              scrollContainerRef.current,
              e.target as Element,
              e.clientX,
              e.clientY,
              {
                editing: hfEditingRef.current != null,
                linked: (picture) => stripHrefOf(picture) != null,
              },
            )
          : null
      const stripHref = stripPicture ? stripHrefOf(stripPicture) : null
      const pictureHref =
        stripPicture && stripPicture.dataset.hfBehind == null ? stripHref : (ownHref ?? stripHref)
      if (pictureHref) {
        e.preventDefault()
        openLink(pictureHref)
        return
      }
      // read-only display anchors are outside contenteditable and would navigate
      // the renderer in place
      const a = (e.target as HTMLElement).closest('a[href]') as HTMLAnchorElement | null
      if (a) {
        e.preventDefault()
        if (mod) openLink(a.getAttribute('href') ?? '')
        return
      }
      if (!mod) return
      // a cross-reference inserted as a hyperlink (\\h) goes to what it refers to
      const field = (e.target as HTMLElement).closest('[data-instr-field]') as HTMLElement | null
      const linked = fieldLinkBookmark(field?.dataset.instrField ?? '')
      if (linked) {
        // to a note, the caret goes with it, as in Word: left on the reference, it would scroll the page back
        const at = editor ? anchorPos(editor.state.doc, linked) : null
        if (editor && at !== null && editor.state.doc.nodeAt(at)?.type.name === 'docNoteRef')
          editor.chain().setNodeSelection(at).scrollIntoView().run()
        return jumpToAnchor(linked)
      }
      const line = (e.target as HTMLElement).closest(
        '.doc-toc-line:not([data-toc-nolink])',
      ) as HTMLElement | null
      if (line) jumpToAnchor(line.dataset.tocAnchor ?? '', line.dataset.tocTitle ?? '')
    },
    [comments, openLink, jumpToAnchor, editor],
  )

  /** Editor right-click menu, only inside the document body */
  const onDocContextMenu = useCallback(
    (e: ReactMouseEvent) => {
      if (readMode || (bodyLocked && !commentsAllowed)) return
      // a picture of the header or footer being edited that is no part of its
      // text: the press selected it (hf-float-edit), the menu is its own
      const stripPicture =
        hfEditingRef.current && scrollContainerRef.current
          ? hfPictureAt(scrollContainerRef.current, e.clientX, e.clientY, {
              behind: true,
              fixed: true,
            })
          : null
      if (stripPicture && hfPictureTargetOf(stripPicture)) {
        const seq = ++ctxSeq.current
        window.desktop.claimContextMenu?.(seq)
        const img =
          stripPicture instanceof HTMLImageElement
            ? stripPicture
            : stripPicture.querySelector('img')
        setCtxMenu({
          x: e.clientX,
          y: e.clientY,
          seq,
          imageSrc: img?.getAttribute('src') ?? null,
          stripPicture: true,
        })
        return
      }
      const bubble = (e.target as HTMLElement).closest(
        '.comment-bubble, .comment-balloon, .doc-del-marker',
      ) as HTMLElement | null
      const noteRow = (e.target as HTMLElement).closest<HTMLElement>('[data-note-row]')
      // a header or footer being edited answers for its own words, on the first page's strip too
      const openHf = hfEditorRef.current?.editor
      const hf =
        openHf && !openHf.isDestroyed && openHf.view.dom.contains(e.target as Node) ? openHf : null
      if (!bubble && !noteRow && !hf && !(e.target as HTMLElement).closest('.doc-page')) return
      // no preventDefault: Blink must still request a context menu so the main
      // process receives the misspelling data it relays to this menu
      const seq = ++ctxSeq.current
      window.desktop.claimContextMenu?.(seq)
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
      if (noteRow?.dataset.noteId) {
        const kind = noteRow.dataset.noteRow === 'endnote' ? 'endnote' : 'footnote'
        setCtxMenu({ x, y, seq, note: { kind, id: noteRow.dataset.noteId, at: 'text' } })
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
        // a picture of a header, footer or text box is selected in the editor that holds it
        if (!fromKeyboard && selectSubEditorPicture(editor, e.target)) {
          selectedNode = true
          // its text box becomes the object selected in the document, as a click on it makes it
          protectedEl ??= (e.target as HTMLElement).closest<HTMLElement>('.doc-protected')
        }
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
        // a press in an open header or footer is not a place in the body
        if (!selectedNode && !fromKeyboard && !hf) {
          const hit = editor.view.posAtCoords({ left: x, top: y })
          if (hit) {
            pos = hit.pos
            // every range: a selection of cells is one range a cell, and stays when the press lands in any
            const { selection } = editor.state
            const inside = selection.ranges.some(
              ({ $from, $to }) => hit.pos >= $from.pos && hit.pos <= $to.pos,
            )
            if (!inside) {
              editor.commands.setTextSelection(hit.pos)
              keepCaretAtPress(editor, editor.state.selection.head)
            } else if (selection instanceof CellSelection) keepCellSelection(editor, selection)
          }
        }
      }
      const anchorEl = (e.target as HTMLElement).closest('a[href]') as HTMLAnchorElement | null
      const tocLine = (e.target as HTMLElement).closest(
        '.doc-toc-line:not([data-toc-nolink])',
      ) as HTMLElement | null
      const link = anchorEl
        ? { href: anchorEl.getAttribute('href') ?? '' }
        : tocLine
          ? {
              href: `#${tocLine.dataset.tocAnchor ?? ''}`,
              toc: true,
              tocTitle: tocLine.dataset.tocTitle ?? '',
            }
          : null
      const mark = (e.target as HTMLElement).closest<HTMLElement>('.doc-note-ref')
      const note =
        mark?.dataset.noteRef && !fromKeyboard
          ? {
              kind:
                mark.dataset.noteKind === 'endnote' ? ('endnote' as const) : ('footnote' as const),
              id: mark.dataset.noteRef,
              at: 'ref' as const,
            }
          : null
      let story: ContextMenuState['story'] = null
      // a text box in text mode answers for its own words, as an open header or footer does
      const sub = hf ?? (editor && textModeBoxAt(editor.view.dom, e.target as Node)) ?? null
      if (sub) {
        const at = fromKeyboard
          ? sub.state.selection.head
          : sub.view.posAtCoords({ left: x, top: y })?.pos
        if (fromKeyboard) {
          const c = sub.view.coordsAtPos(sub.state.selection.head)
          x = c.left
          y = c.bottom
        }
        if (at !== undefined) story = { editor: sub, pos: at }
      }
      setCtxMenu({ x, y, seq, pos, imageSrc, link, note, story })
    },
    [readMode, bodyLocked, commentsAllowed, editor],
  )

  /** what of a page-gap strip stays while its text is edited: its pictures that
   *  tell no line (they are selected there) and what shapes its lines; the
   *  editor draws the picture lines between its paragraphs */
  const hfKeptInEditing = (nodes: Node[]) =>
    nodes.filter(
      (n) =>
        n instanceof HTMLElement &&
        ((n.classList.contains('page-hf-images') &&
          !n.classList.contains('page-hf-picture-line')) ||
          n.classList.contains('page-hf-obstacle')),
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
    el.replaceChildren(...hfKeptInEditing(saved))
    el.classList.add('page-hf-editing')
    let committed = false
    const handle = mountHfEditor(el, {
      value,
      pageNo: page,
      pageTotal: el.dataset.hfTotal ?? '1',
      sectionPages: el.dataset.hfSectionPages,
      spellcheck: spellcheckActive,
      storyKey: hfCommitTarget(hfState, si, kind, variant)?.key,
      blank: hfBlankPara(kind, fileCtxRef.current.doc?.parsed.styles),
      pictureLines: hfPictureLines(resolved.images).lines,
      onCommit: (next) => {
        committed = true
        // the ribbon may have unlinked the section since the editor opened
        commitHfAtRef.current(si, kind, variant, next, resolved.owner)
      },
      onExit: () => {
        host.classList.remove('page-hf-editing')
        // the text committed at a pause is drawn already: the next pagination keeps this element
        host.replaceChildren(...saved)
        // a change of the format alone changes no key of the gap, so what was put back is
        // from before it: ask for the strips anew
        if (committed) setGapHfDrawn((n) => n + 1)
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
        next.replaceChildren(...hfKeptInEditing(saved), handle.editor.view.dom)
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
  const firstPageNoText =
    firstPageNo ?? formatPageNumber(sections[0]?.pageNumberStart ?? 1, sections[0]?.pageNumberFmt)
  const lastPageNoText = lastPageNo?.text ?? String(pageInfo.total)
  const lastPageIdx = Math.max(0, pageInfo.total - 1)
  /** open the strip editor for `kind` on page `pageIdx` (default: the document's first header / last footer) */
  const openHfEditor = (kind: 'header' | 'footer', pageIdx?: number) => {
    hfEditorRef.current?.exit()
    // only Print Layout shows the strips
    if (viewMode !== 'print') {
      const fromDraft = viewMode === 'draft'
      switchView('print')
      draftAwaitsHfRef.current = fromDraft
    }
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
  /** the open header or footer editor, when the part it edits is `key` */
  const openHfOf = (key: string): Editor | null => {
    const handle = hfEditorRef.current
    const open = hfEditingRef.current
    if (!handle || handle.editor.isDestroyed || !open) return null
    const part = hfCommitTarget(hfStateRef.current, open.section, open.kind, open.variant)
    return part?.key === key ? handle.editor : null
  }
  /** what a check goes through after the body: each header and footer part once, in page order, then the text boxes */
  const proofStories = (): ProofStory[] => {
    if (!editor) return []
    const stories: ProofStory[] = []
    const seen = new Set<string>()
    const addHf = (si: number, kind: 'header' | 'footer', variant: HfView, pageIdx?: number) => {
      const key = hfCommitTarget(hfStateRef.current, si, kind, variant)?.key
      if (!key || seen.has(key)) return
      seen.add(key)
      let brought = false
      let left = false
      stories.push({
        doc: () =>
          openHfOf(key)?.state.doc ??
          hfStoryDoc(resolveHf(hfStateRef.current, si, kind, variant).value),
        editor: () => openHfOf(key),
        open: async () => {
          const had = openHfOf(key)
          if (had) return had
          left = false
          openHfEditorRef.current(kind, pageIdx)
          // the first header and the last footer open on the next render
          for (let i = 0; i < 90; i++) {
            const now = openHfOf(key)
            if (now && left) {
              hfEditorRef.current?.exit()
              return null
            }
            if (now) {
              brought = true
              return now
            }
            await new Promise((resolve) => requestAnimationFrame(resolve))
          }
          return null
        },
        leave: () => {
          // a strip still on its way up is closed when it arrives
          left = true
          if (brought && openHfOf(key)) hfEditorRef.current?.exit()
          brought = false
        },
        dismissed: (word) => {
          const open = openHfOf(key)
          return open
            ? spellingDismissed(open.state, word)
            : wordSetAside(word.word) || keptIgnoredOnce(key, word)
        },
        grammar: () => {
          const open = openHfOf(key)
          if (open) return grammarState(open.state)?.findings ?? []
          return keptStoryGrammar(
            key,
            hfStoryDoc(resolveHf(hfStateRef.current, si, kind, variant).value),
          )
        },
        setGrammar: (findings) => {
          const open = openHfOf(key)
          if (open) setGrammarFindings(open, findings)
          else setKeptStoryGrammar(key, findings)
        },
        grammarIgnored: () => {
          const open = openHfOf(key)
          return open ? grammarState(open.state)?.ignored : keptGrammarIgnored(key)
        },
      })
    }
    // only Print Layout shows the strips, and a protected or read-only document opens none
    if (viewMode === 'print' && !readMode && !isProtected) {
      addHf(0, 'header', headerAreaView)
      for (const el of document.querySelectorAll<HTMLElement>('.page-gap-hf[data-hf-kind]'))
        addHf(
          Number(el.dataset.hfSection ?? 0),
          el.dataset.hfKind === 'footer' ? 'footer' : 'header',
          (el.dataset.hfVariant as HfView | undefined) ?? 'default',
          Number(el.dataset.hfPageIdx ?? 0),
        )
      addHf(lastSectionIdx, 'footer', footerAreaView)
    }
    for (const box of textboxEditorsIn(editor.view.dom)) {
      let entered = false
      stories.push({
        doc: () => (box.editor.isDestroyed ? null : box.editor.state.doc),
        editor: () => (box.editor.isDestroyed ? null : box.editor),
        open: () => {
          if (box.editor.isDestroyed) return Promise.resolve(null)
          // a box takes changes in text mode only, the mode a double-click puts it in
          if (!box.editor.isEditable && editor.isEditable) {
            box.setEditing(true)
            entered = true
          }
          return Promise.resolve(box.editor)
        },
        leave: () => {
          if (entered) box.setEditing(false)
          else box.commit()
          entered = false
        },
        dismissed: (word) => spellingDismissed(box.editor.state, word),
        grammar: () => grammarState(box.editor.state)?.findings ?? [],
        setGrammar: (findings) => {
          if (!box.editor.isDestroyed) setGrammarFindings(box.editor, findings)
        },
        grammarIgnored: () => grammarState(box.editor.state)?.ignored,
      })
    }
    return stories
  }
  // Word: a double-click anywhere in a page's top or bottom margin opens that
  // page's header or footer, empty or not (the strips cover only their text)
  /** every page's top and bottom margin on the canvas, from the last pagination pass */
  const marginBandsNow = () => {
    const layout = pageLayoutRef.current
    const pm = editor?.view.dom
    if (!layout || layout.cuts.length === 0 || !pm) return null
    const r = pm.getBoundingClientRect()
    const zf = canvasZoom / 100
    const secList = layout.flow?.secList
    const bands = pageMarginBands(
      cutsNow() ?? layout.cuts,
      parseFloat(getComputedStyle(pm).paddingTop) || 0,
      r.height / zf,
      (page) => {
        const cut = layout.cuts[page]!
        const set = secList?.[cut.section]?.settings ?? section
        return set ? bodyBottomPx(set, cut.hf) : 0
      },
    )
    return { bands, rect: r, zf }
  }
  const hfMarginHitOf = (e: { target: EventTarget | null; clientX: number; clientY: number }) => {
    if (readMode || isProtected || viewMode !== 'print') return null
    if (!(e.target instanceof Element) || e.target.closest(HF_MARGIN_SKIP)) return null
    if (e.target.closest('.page-hf')) return null
    const now = marginBandsNow()
    if (!now || e.clientX < now.rect.left || e.clientX > now.rect.right) return null
    return hfBandAt(now.bands, (e.clientY - now.rect.top) / now.zf)
  }
  const hfMarginHitRef = useRef(hfMarginHitOf)
  hfMarginHitRef.current = hfMarginHitOf
  const hfMarginDblClickRef = useRef((e: ReactMouseEvent) => {
    const hit = hfMarginHitRef.current(e)
    if (hit) openHfEditorRef.current(hit.kind, hit.page)
  })
  // the body keeps its selection: no word under a margin double-click
  useEffect(() => {
    if (!editor) return
    const storage = editor.storage.doubleClickWord
    storage.claimed = (event) => hfMarginHitRef.current(event) != null
    return () => {
      storage.claimed = null
    }
  }, [editor])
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
      open: (kind, pageIdx) => hfFloatEditRef.current.open(kind, pageIdx),
      commit: (t, edit) =>
        hfFloatEditRef.current.commit(t.section, t.kind, t.variant, t.drawing, edit),
      onSelection: (pick) => {
        hfPictureRef.current = pick
        setHfPicture(pick)
      },
      onDoubleClick: () => setShowPicturePane(true),
    })
  }, [])
  const toggleEvenOddHf = (on: boolean) => {
    hfEditorRef.current?.exit()
    armPageSetupUndo()
    setEvenOddHf(on)
    setEvenOddHfDirty(true)
    setStatus(on ? t('appEvenOddOn') : t('appEvenOddOff'))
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
            const picked = await window.desktop.pickImage()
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
      case 'toggleLinkToPrevious': {
        const linked = cur ? hfLinkedAt(cur.section, cur.kind, cur.variant) : null
        if (cur && linked !== null) setHfLink(cur.section, cur.kind, cur.variant, !linked)
        if (linked) refocus()
        break
      }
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

  // Word marks the part being edited by a line across the page where the body
  // starts (header) or ends (footer), tagged with the part's name
  const hfBoundary = (() => {
    if (!hfEditing || viewMode !== 'print') return null
    const band = marginBandsNow()?.bands[hfEditing.pageIdx]
    if (!band) return null
    const { kind, section: si, variant } = hfEditing
    return {
      kind,
      y: kind === 'header' ? band.headerBottom : band.footerTop,
      label: hfSectionLabel(kind, si) ?? t(kind === 'header' ? 'ribbonHeader' : 'ribbonFooter'),
      linked: hfLinkedAt(si, kind, variant) === true,
    }
  })()

  // a double-click on a picture opens Format Picture, as in Word; the image viewer stays
  // on the context menu. One in a header or footer still closed opens that part first.
  const onDocDoubleClick = useCallback(
    (e: ReactMouseEvent) => {
      if (editor && doubleClickedPicture(editor, getActiveSubEditor(), e.nativeEvent)) {
        setShowPicturePane(true)
        return
      }
      const target = e.target as HTMLElement
      if (!target.closest('.doc-page')) return
      const gap = target.closest('.page-gap-hf') as HTMLElement | null
      if (gap) startGapHfEditRef.current(gap)
      else hfMarginDblClickRef.current(e)
    },
    [editor],
  )

  useEffect(
    () =>
      editor ? watchDoubleClickOnAskButton(editor, () => setShowPicturePane(true)) : undefined,
    [editor],
  )

  // genoffice CLI (`open --block`, `selection`): the shell evaluates this hook
  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__genofficeControl = (req: ControlRequest) =>
      handleDocsControl(req, editor, doc !== null, {
        scroller: () => scrollContainerRef.current,
        pageTops: () => {
          const el = scrollContainerRef.current
          if (!editor || !el || viewMode !== 'print' || readMode || multipageMode) return null
          const frames = pageFrames(editor.view.dom, canvasZoom / 100, cutsNow())
          if (!frames) return null
          const wrapTop = frames.wrapRect.top - el.getBoundingClientRect().top + el.scrollTop
          return frames.pages.map((page) =>
            Math.max(0, wrapTop + (page.top * canvasZoom) / 100 - 8),
          )
        },
        zoom: (to) => {
          let next: number
          if (to === 'fit') {
            zoomFit('width')
            next = lastFitRef.current?.value ?? zoom
          } else {
            next =
              typeof to === 'number' ? clampDocsZoom(to) : stepDocsZoom(zoom, to === 'in' ? 1 : -1)
            setZoom(next)
          }
          return { percent: Math.round(next), changed: Math.abs(next - zoom) > 0.5 }
        },
      })
  })

  useEffect(() => (editor ? installSelectionBar(editor) : undefined), [editor])

  // e2e/automation hook: lets tests drive open/edit/save without native dialogs
  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__aidocs = {
      editor,
      openPath: (path: string) => openRecent(path),
      save: () => save(false),
      getStatus: () => status,
      exportPdfTo: (path: string) => exportPdf(path),
      exportHtmlTo: (path: string) => exportHtml(path),
      exportMarkdownTo: (path: string) => exportMarkdown(path),
      subEditor: () => getActiveSubEditor(),
      // a save now would find the page layout standing for the document as it is
      pagesSettled: () => pageSourceRef.current() !== null,
      edited: () => anyDirtyRef.current || dirtyRef.current,
    }
  }, [editor, openRecent, save, status, exportPdf, exportHtml, exportMarkdown])

  // Pending style definitions (Styles pane / AI define_style) show before the
  // save writes them: styles.xml is re-resolved with the patches applied and
  // the live map feeds the gallery, the pane, the format state and the doc CSS.
  const [liveStyles, setLiveStyles] = useState<{
    parsed: ParsedDocFull
    styles: Map<string, StyleInfo>
    theme?: Pick<ParsedDocFull, 'docDefaults' | 'themeFonts' | 'themeColors'>
  } | null>(null)
  const themeEdit = useMemo<ThemeEdit | null>(
    () =>
      themeFontsDirty || themeColorsDirty
        ? {
            ...(themeFontsDirty && themeFonts ? { fonts: themeFonts } : {}),
            ...(themeColorsDirty && themeColors ? { colors: themeColors } : {}),
          }
        : null,
    [themeFonts, themeFontsDirty, themeColors, themeColorsDirty],
  )
  useEffect(() => {
    const parsed = doc?.parsed
    const upserts = Object.values(styleUpserts)
    if (!parsed || (upserts.length === 0 && !themeEdit)) {
      const shown = liveStylesRef.current
      liveStylesRef.current = null
      setLiveStyles(null)
      // an undo took the last pending pick away: the file's own styles and theme show again
      if (parsed && editor && shown?.parsed === parsed) {
        editor.storage.listNumbering.styles = parsed.styles
        editor.storage.listNumbering.docDefaults = parsed.docDefaults
        if (shown.theme && parsed.themeColors) {
          const before = editor.state.doc
          retintThemeRuns(editor, parsed.themeColors)
          repainted(editor, before)
        }
        setDocCss(liveDocCss(parsed))
      }
      return
    }
    let cancelled = false
    previewFontSettings(parsed, upserts, defaultFonts, themeEdit ?? undefined)
      .then((r) => {
        // a document switch or a save re-parse while resolving: their open path already set fresh styles
        if (cancelled || fileCtxRef.current.doc?.parsed !== parsed) return
        const theme = themeEdit
          ? { docDefaults: r.docDefaults, themeFonts: r.themeFonts, themeColors: r.themeColors }
          : undefined
        liveStylesRef.current = { parsed, styles: r.styles, theme }
        setLiveStyles({ parsed, styles: r.styles, theme })
        editor.storage.listNumbering.styles = r.styles
        if (theme) {
          editor.storage.listNumbering.docDefaults = r.docDefaults
          if (r.themeColors) {
            const before = editor.state.doc
            retintThemeRuns(editor, r.themeColors)
            repainted(editor, before)
          }
        }
        setDocCss(liveDocCss(liveParsed(parsed)))
      })
      .catch(() => {})
    return () => {
      cancelled = true
    }
  }, [doc, styleUpserts, defaultFonts, themeEdit, editor, liveDocCss, liveParsed])
  // Tables, shapes, charts and runs on a theme face hold what the file read as:
  // the body is read again under the picked theme and the difference put on the page.
  useEffect(() => {
    const parsed = doc?.parsed
    if (!parsed || !editor) {
      bodyThemeRef.current = null
      return
    }
    if (bodyThemeRef.current?.parsed !== parsed) {
      bodyThemeRef.current = null
      if (!themeEdit) return
      const own = bodyReading(editor, parsed)
      bodyThemeRef.current = { parsed, shown: own, readings: new Map([['', own]]) }
    }
    const body = bodyThemeRef.current
    const key = themeEdit ? JSON.stringify([themeEdit.fonts ?? null, themeEdit.colors ?? null]) : ''
    let cancelled = false
    const show = (reading: ThemeReading) => {
      if (cancelled || fileCtxRef.current.doc?.parsed !== parsed) return
      const before = editor.state.doc
      rethemeBody(editor, body.shown.doc, reading.doc)
      repainted(editor, before)
      const from = body.shown.parts
      const to = reading.parts
      setHeader((v) => rethemedValue(v, from.strips.header, to.strips.header))
      setFooter((v) => rethemedValue(v, from.strips.footer, to.strips.footer))
      setHfVariants((v) => rethemedValue(v, from.strips.variants, to.strips.variants))
      setFootnotes((v) => rethemedNotes(v, from.footnotes, to.footnotes))
      setEndnotes((v) => rethemedNotes(v, from.endnotes, to.endnotes))
      setThemedHf(key === '' ? null : { parsed, parts: to.parsed })
      body.shown = reading
    }
    const read = body.readings.get(key)
    if (read) show(read)
    else if (themeEdit) {
      void themedDocxBytes(parsed.internal.originalBytes, themeEdit)
        .then((bytes) => parseDocxOffThread(bytes, { owned: true }))
        .then((themed) => {
          if (bodyThemeRef.current !== body) return
          const reading = bodyReading(editor, themed)
          // the file's own reading and the last few themes tried stay at hand for undo
          const stale = [...body.readings.keys()].filter((k) => k !== '').slice(0, -2)
          for (const k of stale) body.readings.delete(k)
          body.readings.set(key, reading)
          show(reading)
        })
        .catch(() => {})
    }
    return () => {
      cancelled = true
    }
  }, [doc, editor, themeEdit])
  const liveDocDefaults =
    (liveStyles?.parsed === doc?.parsed ? liveStyles?.theme?.docDefaults : undefined) ??
    doc?.parsed.docDefaults
  // shallow-stable snapshot of every editor read the ribbon displays: caret moves
  // that change none of it keep the reference, so the memoized Ribbon skips
  const rawFormatState = computeFormatState(
    editor,
    liveStyles?.parsed === doc?.parsed ? liveStyles?.styles : doc?.parsed.styles,
    liveDocDefaults,
    doc?.parsed.blocks,
  )
  const formatState = useShallowStable(
    Object.defineProperty({ ...rawFormatState }, 'doc', {
      enumerable: true,
      configurable: true,
      get: () => editor?.state.doc ?? null,
    }) as typeof rawFormatState,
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
  /** the built-in styles this document does not define: listed as in Word, defined with their first use */
  const undefinedStyles = useMemo(
    () => (ribbonStyles ? undefinedBuiltIns(builtInQuickStyles, ribbonStyles) : builtInQuickStyles),
    [builtInQuickStyles, ribbonStyles],
  )
  const gridBasePt = useMemo(
    () => gridBaseSizePt(ribbonStyles, liveDocDefaults),
    [ribbonStyles, liveDocDefaults],
  )
  gridBasePtRef.current = gridBasePt
  const snapsToChars = useMemo(
    () => sections.some((s) => s.settings.docGrid?.type === 'snapToChars'),
    [sections],
  )
  const charCellPt = useMemo(() => docCharCellPt(sections, gridBasePt), [sections, gridBasePt])
  // w:adjustRightInd: what a character grid adds to the right indent below compatibilityMode 15
  const legacyGrid = (doc?.parsed.compatibilityMode ?? 0) < 15
  const rightIndentPt = useMemo(
    () => docRightIndentPt(sections, gridBasePt, legacyGrid),
    [sections, gridBasePt, legacyGrid],
  )
  const gridMovesRightIndent = useMemo(
    () => sections.some((s) => sectionRightIndentPt(s, gridBasePt, legacyGrid) !== 0),
    [sections, gridBasePt, legacyGrid],
  )
  const gridFont = useMemo(() => {
    const d = ribbonStyles?.get(defaultParagraphStyleId(ribbonStyles) ?? '')?.display
    const dd = liveDocDefaults
    return {
      latin: d?.fontAscii ?? d?.font ?? dd?.asciiFont ?? '',
      eastAsia: d?.eastAsiaFont ?? dd?.eastAsiaFont ?? '',
      sizeHalfPoints: Math.round(gridBasePt * 2),
      bold: (d?.bold ?? dd?.bold) === true,
      italic: (d?.italic ?? dd?.italic) === true,
    }
  }, [ribbonStyles, liveDocDefaults, gridBasePt])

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
    setShowAi(true)
    setAiPreset({ text, nonce: Date.now(), autoRun: true })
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
        commit(kind, [...list(kind), { id, text, created: true }])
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

  // AI header/footer tool: reads the live HF state and writes through the same
  // commit path as on-canvas editing (variant routing, per-section edits, dirty flags).
  // The overlay mirrors this render's AI writes: an agent batch runs several tools
  // between renders, so a read right after a set must not see the pre-write state
  // (same pitfall as the comments id-minting ref mirror). Recreated per render,
  // by which time React state has caught up.
  const aiHfCtx = {
    overlay: new Map<string, HeaderFooter>(),
    valueOf(kind: 'header' | 'footer', view: HfView): HeaderFooter | null {
      const pending = this.overlay.get(`${kind}:${view}`)
      if (pending) return pending
      return hfValueAt(kind === 'header' ? 0 : lastSectionIdx, kind, view)
    },
    commit: commitHf,
    titlePg,
    evenOddHf,
    multiHf,
    locked: isProtected || readMode,
  }
  const aiHfCtxRef = useRef(aiHfCtx)
  aiHfCtxRef.current = aiHfCtx
  // AI style / watermark tools read and write the same pending stores the save path drains.
  // The upserts ref mirrors the state synchronously: an agent turn runs several style tools
  // between renders, so a define_style followed by applyStyle must see the pending entry.
  const aiStyleUpsertsRef = useRef(styleUpserts)
  aiStyleUpsertsRef.current = styleUpserts
  /** queue a style definition for the next save; shared by the AI tools and the Styles pane */
  const upsertStyleDef = useCallback((up: StyleUpsert): string | null => {
    const ctx = fileCtxRef.current
    if (!ctx.doc) return 'no document is open'
    const next = withStyleUpsert(aiStyleUpsertsRef.current, up)
    aiStyleUpsertsRef.current = next
    ctx.setStyleUpserts(next)
    return null
  }, [])
  defineStyleRef.current = upsertStyleDef

  const designStateRef = useRef<DesignState>(null as unknown as DesignState)
  const designClockRef = useRef(0)
  designStateRef.current = {
    fonts: themeFonts,
    fontsDirty: themeFontsDirty,
    colors: themeColors,
    colorsDirty: themeColorsDirty,
    format: themeFormat,
    styles: styleUpserts,
  }
  const commitDesign = (next: DesignState) => {
    designStateRef.current = next
    aiStyleUpsertsRef.current = next.styles
    setThemeFonts(next.fonts)
    setThemeFontsDirty(next.fontsDirty)
    setThemeColors(next.colors)
    setThemeColorsDirty(next.colorsDirty)
    setThemeFormat(next.format)
    setStyleUpserts(next.styles)
  }
  /**
   * A Design command's change to the theme or the style definitions, as one undo
   * step. `slot` is the step a command put in the history before it could read
   * what the change needs.
   */
  const changeDesign = (
    change: (state: DesignState) => DesignState,
    slot?: DesignSlot,
    /** the edit the change belongs to, in place of a step of its own */
    into?: Transaction,
  ): boolean => {
    const parsed = fileCtxRef.current.doc?.parsed
    if (!parsed || !editor) return false
    const before = designStateRef.current
    const recorded = designChange(parsed, parsed.internal.originalBytes, before, change(before))
    if (!recorded) return false
    // its step was undone while it read the file: it stays out until that step is redone
    if (slot?.undone) {
      slot.change = recorded
      return false
    }
    // a style change still reading the file gives way to this one; a theme pick leaves it be
    if (recorded.redo.styles) designClockRef.current++
    commitDesign(withDesignSide(before, recorded.redo, null))
    if (slot) slot.change = recorded
    else if (into) withDesignStep(into, { change: recorded })
    else recordDesignStep(editor, { change: recorded })
    return true
  }
  const withStyles = (upserts: StyleUpsert[]) => (state: DesignState) => ({
    ...state,
    styles: upserts.reduce(withStyleUpsert, state.styles),
  })
  const builtInDefinition = (styleId: string): StyleUpsert | null =>
    undefinedStyles.has(styleId)
      ? builtInQuickStyleUpsert(
          styleId,
          defaultParagraphStyleId(ribbonStylesRef.current),
          !!themeFonts,
        )
      : null
  /**
   * What gives the document the definition of a built-in style it does not have,
   * in the edit that uses it. Unstyled text is in Normal already: that needs none.
   */
  const definingStyle = (info: StyleInfo): ((tr: Transaction) => void) | undefined => {
    const definition = info.isDefault ? null : builtInDefinition(info.styleId)
    if (!definition) return undefined
    return (tr) => {
      // a text box has a history of its own, which cannot take the definition back
      if (getActiveSubEditor()) upsertStyleDef(definition)
      else changeDesign(withStyles([definition]), undefined, tr)
    }
  }
  applyHeadingLevelRef.current = (level) => {
    if (!editor) return
    const builtIn =
      level && !headingStyleId(ribbonStyles, level)
        ? undefinedStyles.get(`Heading${level}`)
        : undefined
    if (builtIn)
      applyGalleryStyle(editor, null, builtIn, ribbonStyles, null, definingStyle(builtIn))
    else applyParagraphStyle(editor, level ? `h${level}` : 'p', ribbonStyles)
  }
  // styles.xml with the pending definitions applied: what a style set is laid over
  const stylesXmlRef = useRef<{ parsed: object; styles: object; xml: string } | null>(null)
  useEffect(() => {
    const parsed = doc?.parsed
    if (!parsed) return
    let cancelled = false
    void readDocxStylesXml(parsed.internal.originalBytes, Object.values(styleUpserts))
      .then((xml) => {
        if (!cancelled) stylesXmlRef.current = { parsed, styles: styleUpserts, xml }
      })
      .catch(() => {})
    return () => {
      cancelled = true
    }
  }, [doc, styleUpserts])
  const styleReadsRef = useRef<Promise<void>>(Promise.resolve())
  const waitingDesignRef = useRef<WaitingDesign | null>(null)
  /** runs `apply` on the current styles.xml: at once when it is at hand, so the command's step is in the history when it returns */
  const withStylesXml = (apply: (xml: string, slot?: DesignSlot) => void) => {
    const parsed = fileCtxRef.current.doc?.parsed
    const at = stylesXmlRef.current
    if (!parsed || !editor) return
    const taken = waitingDesignSlot(waitingDesignRef.current, editor.state.doc)
    if (at?.parsed === parsed && at.styles === designStateRef.current.styles)
      return apply(at.xml, taken ?? undefined)
    const slot: DesignSlot = taken ?? { change: null }
    if (!taken) {
      recordDesignStep(editor, slot)
      waitingDesignRef.current = { slot, doc: editor.state.doc }
    }
    const wanted = pendingDesign(designClockRef, slot)
    // picks made while a read is under way go one after the other, each over what the one before left
    styleReadsRef.current = styleReadsRef.current.then(async () => {
      if (!wanted() || fileCtxRef.current.doc?.parsed !== parsed) return
      const pending = Object.values(designStateRef.current.styles)
      const xml = await readDocxStylesXml(parsed.internal.originalBytes, pending).catch(() => null)
      if (xml !== null && wanted() && fileCtxRef.current.doc?.parsed === parsed) apply(xml, slot)
    })
  }
  // the styles the document had when it was opened, for Reset to the Default Style Set
  const openedStylesRef = useRef<{ generation: number; xml: string | null } | null>(null)
  useEffect(() => {
    const parsed = doc?.parsed
    const generation = currentDocGeneration()
    if (!parsed || openedStylesRef.current?.generation === generation) return
    const opened = { generation, xml: null as string | null }
    openedStylesRef.current = opened
    void readDocxStylesXml(parsed.internal.originalBytes)
      .then((xml) => {
        opened.xml = xml
      })
      .catch(() => {})
  }, [doc])
  // the theme the document had when it was opened, for Reset to Theme from Template
  const openedThemeRef = useRef<{ generation: number; pick: ThemePick | null } | null>(null)
  useEffect(() => {
    const parsed = doc?.parsed
    const generation = currentDocGeneration()
    if (!parsed || openedThemeRef.current?.generation === generation) return
    const opened = { generation, pick: null as ThemePick | null }
    openedThemeRef.current = opened
    void readDocxThemeXml(parsed.internal.originalBytes)
      .then((xml) => {
        const theme = themeOfXml(xml)
        if (theme) opened.pick = themePickOf(theme)
      })
      .catch(() => {})
  }, [doc])
  const designRef = useRef<DesignActions>(null as unknown as DesignActions)
  designRef.current = {
    setTheme: ({ fonts, colors, format }) => {
      const changed = changeDesign((state) => ({
        ...state,
        ...(fonts ? { fonts, fontsDirty: true } : {}),
        ...(colors ? { colors, colorsDirty: true } : {}),
        ...(format ? { format } : {}),
      }))
      if (!changed) return
      setStatus(
        colors
          ? t('appThemeColorsApplied', { name: colors.name ?? '' })
          : t('appThemeFontsChanged'),
      )
    },
    setParagraphSpacing: ({ beforeTwips = 0, afterTwips, line }) => {
      const styles = ribbonStylesRef.current
      const styleId = defaultParagraphStyleId(styles) ?? 'Normal'
      changeDesign(
        withStyles([
          {
            styleId,
            ...(styles?.has(styleId) ? {} : { builtIn: true }),
            pPr: { spaceBeforeTwips: beforeTwips, spaceAfterTwips: afterTwips, lineSpacing: line },
          },
        ]),
      )
    },
    applyStyleSet: (set) =>
      withStylesXml((xml, slot) => {
        if (typeof set === 'string')
          return void changeDesign(withStyles(styleSetUpserts(set, xml)), slot)
        const saved = customSets.find((s) => s.id === set.custom)
        if (saved) changeDesign(withStyles(customStyleSetUpserts(saved.xml, xml)), slot)
      }),
    resetStyleSet: () =>
      withStylesXml((xml, slot) => {
        const opened = openedStylesRef.current?.xml
        if (!opened) return
        const now = new Map(listStylesXml(xml).map((s) => [s.styleId, s.xml]))
        const back = styleRestoreUpserts(opened).filter(
          (up) => now.get(up.styleId) !== up.sourceXml,
        )
        if (changeDesign(withStyles(back), slot)) setStatus(t('appStyleSetReset'))
      }),
    saveStyleSet: (name) => {
      const parsed = fileCtxRef.current.doc?.parsed
      if (!parsed) return
      const pending = Object.values(designStateRef.current.styles)
      void readDocxStylesXml(parsed.internal.originalBytes, pending).then((xml) => {
        if (!saveCustomStyleSet(name, styleSetXmlOf(xml))) return
        setCustomSets(customStyleSets())
        setStatus(t('appStyleSetSaved', { name: name.trim() }))
      })
    },
    deleteStyleSet: (id) => {
      deleteCustomStyleSet(id)
      setCustomSets(customStyleSets())
    },
    savedTheme: (name) => {
      const saved = savedThemes.find((s) => s.file === name)
      return saved && themePickOf(saved.theme)
    },
    openedTheme: () => openedThemeRef.current?.pick ?? undefined,
    browseTheme: () => {
      const parsed = fileCtxRef.current.doc?.parsed
      void window.desktop.pickTheme().then((picked) => {
        if (!picked || fileCtxRef.current.doc?.parsed !== parsed) return
        const theme = picked.xml === null ? null : themeOfXml(picked.xml)
        if (!theme) return setStatus(t('appThemeFileNoTheme', { name: picked.name }))
        // as a pick from the gallery: one undo step, and Repeat runs it again
        runCommand('document-theme', JSON.stringify(themePickOf(theme)))
      })
    },
    saveTheme: () => {
      const parsed = fileCtxRef.current.doc?.parsed
      if (!parsed) return
      const { fonts, fontsDirty, colors, colorsDirty, format } = designStateRef.current
      const edit: ThemeEdit = {
        ...(fontsDirty && fonts ? { fonts } : {}),
        ...(colorsDirty && colors ? { colors } : {}),
        ...(format ? { format } : {}),
      }
      void readDocxThemeXml(parsed.internal.originalBytes, edit)
        .then((xml) => window.desktop.saveTheme(themeOfXml(xml)?.name || 'Theme', xml))
        .then(async (saved) => {
          if (saved.error) return setStatus(t('appSaveFailed', { error: saved.error }))
          if (!saved.ok || !saved.path) return
          setSavedThemes(await loadSavedThemes())
          setStatus(t('appThemeSaved', { name: saved.path.replace(/^.*[\\/]|\.thmx$/gi, '') }))
        })
        .catch((err) => setStatus(t('appSaveFailed', { error: String(err) })))
    },
    deleteTheme: (name) => {
      void window.desktop
        .deleteTheme(name)
        .then(loadSavedThemes)
        .then(setSavedThemes)
        .catch(() => {})
    },
  }
  const replayDesign = (change: DesignChange, side: 'undo' | 'redo') => {
    const parsed = fileCtxRef.current.doc?.parsed
    if (!parsed) return
    if (parsed === change.parsed)
      return commitDesign(withDesignSide(designStateRef.current, change[side], null))
    // a save came in between: the file holds the other side, so this one is said in full
    void change.stated
      .then((stated) => {
        if (fileCtxRef.current.doc?.parsed !== parsed) return
        commitDesign(withDesignSide(designStateRef.current, change[side], stated[side]))
      })
      .catch(() => {})
  }
  const replayDesignRef = useRef(replayDesign)
  replayDesignRef.current = replayDesign
  const styleSetSource = useMemo<StyleSetSource | null>(
    () =>
      doc
        ? {
            parsed: doc.parsed,
            pending: Object.values(styleUpserts),
            defaultFonts,
            theme: themeEdit ?? undefined,
            custom: customSets,
          }
        : null,
    [doc, styleUpserts, defaultFonts, themeEdit, customSets],
  )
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
            if (up.remove) {
              out.delete(up.styleId)
              continue
            }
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

  const aiHfAccess = useMemo<AiHeaderFooterAccess>(
    () => ({
      read: () => {
        const ctx = aiHfCtxRef.current
        const textOf = (kind: 'header' | 'footer', view: HfView) => {
          const value = ctx.valueOf(kind, view)
          return value ? hfEditText(value) : ''
        }
        const readOnly: NonNullable<AiHfState['readOnly']> = {}
        const shown = (slot: AiHfSlot, kind: 'header' | 'footer', view: HfView) => {
          const value = ctx.valueOf(kind, view)
          const text = value ? hfShownOnlyText(value) : ''
          if (text) readOnly[slot] = text
        }
        shown('header', 'header', 'default')
        shown('footer', 'footer', 'default')
        if (ctx.titlePg) {
          shown('headerFirst', 'header', 'first')
          shown('footerFirst', 'footer', 'first')
        }
        if (ctx.evenOddHf) {
          shown('headerEven', 'header', 'even')
          shown('footerEven', 'footer', 'even')
        }
        return {
          header: textOf('header', 'default'),
          footer: textOf('footer', 'default'),
          headerFirst: ctx.titlePg ? textOf('header', 'first') : null,
          footerFirst: ctx.titlePg ? textOf('footer', 'first') : null,
          headerEven: ctx.evenOddHf ? textOf('header', 'even') : null,
          footerEven: ctx.evenOddHf ? textOf('footer', 'even') : null,
          titlePg: ctx.titlePg,
          evenOddHf: ctx.evenOddHf,
          multiSection: ctx.multiHf,
          ...(Object.keys(readOnly).length > 0 ? { readOnly } : {}),
        }
      },
      set: (kind, view, text) => {
        const ctx = aiHfCtxRef.current
        if (ctx.locked) return 'the document is read-only; headers/footers cannot be edited'
        if (view === 'first' && !ctx.titlePg) {
          setTitlePg(true)
          setTitlePgDirty(true)
          ctx.titlePg = true
        }
        if (view === 'even' && !ctx.evenOddHf) {
          setEvenOddHf(true)
          setEvenOddHfDirty(true)
          ctx.evenOddHf = true
        }
        const next = applyHfText(ctx.valueOf(kind, view), text)
        ctx.commit(kind, next, view)
        ctx.overlay.set(`${kind}:${view}`, next)
        return null
      },
    }),
    [],
  )

  // AI page-setup tool: reads the live section list (block ranges in PM
  // indexes) and writes through the Layout tab's paths. The mirror lets a
  // batch of tool calls between renders see its own writes: `sections` as they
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
        const ranges = ctx.sections.map(() => ({ first: -1, last: -1 }))
        for (let i = 0; i < pmDoc.childCount; i++) {
          const r = ranges[sectionIndexAtBlock(pmDoc, ctx.sections, i)]!
          if (r.first < 0) r.first = i
          r.last = i
        }
        return ctx.sections.map((sec, i) =>
          describeSection(sec, i, Math.max(ranges[i]!.first, 0), Math.max(ranges[i]!.last, 0)),
        )
      },
      current: (index) => aiPageCtxRef.current.sections[index],
      set: (index, resolved) => {
        const ctx = aiPageCtxRef.current
        if (ctx.locked) return 'the document is read-only; the page setup cannot be changed'
        const sec = ctx.sections[index]
        if (!sec || !editor) return `section ${index} does not exist`
        armPageSetupUndo()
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
          const pgNum = resolved.pgNum
          if (pgNum) setPgNumEdit((pending) => mergePendingPgNum(pending, pgNum))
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
        const ownerIdx = sectionIndexAtBlock(pmDoc, ctx.sections, Math.max(afterBlockIndex, 0))
        const owner = ctx.sections[ownerIdx]
        const copyXml = ctx.effective[ownerIdx]
        insertSectionBreakRef.current(
          type,
          afterBlockIndex,
          copyXml ? { sectPr: copyXml, sections: ctx.sections } : undefined,
        )
        if (!owner || !copyXml) return null
        // insertSectionBreak committed the new section to state; the mirror follows
        const created = pendingSectionAt(pmDoc, owner, afterBlockIndex, copyXml)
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
        return null
      },
    }),
    [editor, armPageSetupUndo],
  )

  const gutterAtTop = gutterAtTopEdit ?? doc?.parsed.gutterAtTop ?? false
  const activeStartType: SectionInfo['startType'] =
    (activeSection >= sections.length - 1 ? trailingStartType : null) ??
    sections[activeSection]?.startType ??
    'nextPage'

  pageSetupStateRef.current = {
    section,
    sections,
    trailingStartType,
    mirrorMargins,
    gutterAtTop,
    titlePg,
    evenOddHf,
    notes: documentNoteProps,
    sectionNotes: sectionNoteProps,
    autoHyphenation,
    hyphenation: hyphenationSettings,
    pageColor,
    watermark: {
      text: watermark,
      style: watermarkStyle,
      picture: watermarkPicture,
      dirty: watermarkDirty,
    },
    typography: {
      spacingControl: spacingControlEdit ?? spacingControlOf(doc?.parsed),
      strictKinsoku: strictKinsokuEdit ?? doc?.parsed.strictFirstAndLastChars === true,
      kinsokuCustom:
        kinsokuCustomEdit === null
          ? (doc?.parsed.kinsokuCustom ?? null)
          : kinsokuCustomEdit || null,
    },
  }
  const pageSetupRender = ++pageSetupRenderRef.current
  useEffect(() => {
    const armed = pageSetupUndoRef.current
    // the effects of a render from before the command can still be pending when
    // it runs: they see none of its changes, and must leave it to its own render
    const waits =
      armed?.held === 'paragraph' ? showParaDialog : armed?.held === 'note' && notePrompt
    if (!armed || waits || armed.render >= pageSetupRender) return
    pageSetupUndoRef.current = null
    if (!editor || !pageSetupStateRef.current) return
    const change = pageSetupChange(armed.before, pageSetupStateRef.current, armed.madeBreak)
    if (!change) return
    const parsed = doc?.parsed
    if (change.undo.watermark && change.redo.watermark && parsed) {
      change.undo.watermark.parsed = change.redo.watermark.parsed = parsed
      const own = parsed.headerImages?.find((img) => img.wordArt || img.watermark)
      if (!change.undo.watermark.state.dirty && own) {
        const stated = watermarkOfDocImage(own, watermarkPageBoxOf(sections.at(-1)?.settings))
        // a shape that cannot be read again leaves the text the file was read with
        stated.catch(() => {})
        change.undo.watermark.stated = stated
      }
    }
    recordPageSetupChange(editor, change, armed.edited)
  })
  const replayPageSetup = (patch: PageSetupPatch) => {
    // a break made again puts its section back in the list: the patch counts with it in
    const made = patch.madeBreak?.index ?? -1
    const last = sections.length - (made >= 0 ? 0 : 1)
    if (made >= 0) {
      const up = (d: number[]) => d.map((i) => (i >= made ? i + 1 : i))
      setSectionsDirty(up)
      setPgNumDirtySections(up)
    }
    if (patch.sections || made >= 0) {
      setSections((prev) => patchSections(prev, patch))
      // the list the patch counts in: with the break's section when it is made again
      const listed = made >= 0 ? patchSections(sections, patch) : sections
      // the last section and one behind an unsaved break are not written from the dirty list
      const rewritten = Object.keys(patch.sections ?? {})
        .map(Number)
        .filter((i) => i < last && !listed[i]?.pendingBreak)
      if (rewritten.length > 0) setSectionsDirty((d) => [...new Set([...d, ...rewritten])])
      const numbered = rewritten.filter((i) => patch.sections?.[i]?.pgNum)
      if (numbered.length > 0) setPgNumDirtySections((d) => [...new Set([...d, ...numbered])])
      const lastPgNum = patch.sections?.[last]?.pgNum
      if (lastPgNum) setPgNumEdit(lastPgNum)
    }
    if (patch.section) {
      setSection((s) => s && { ...s, ...patch.section })
      setSectionDirty(true)
    }
    // back to the file's start type is still a value to write: a save may have come in between
    if ('trailingStartType' in patch)
      setTrailingStartType(patch.trailingStartType ?? patch.sections?.[last]?.startType ?? null)
    if (patch.mirrorMargins !== undefined) {
      setMirrorMargins(patch.mirrorMargins)
      setMirrorMarginsDirty(true)
    }
    if (patch.gutterAtTop !== undefined) setGutterAtTopEdit(patch.gutterAtTop)
    if (patch.titlePg !== undefined || patch.evenOddHf !== undefined) hfEditorRef.current?.exit()
    if (patch.titlePg !== undefined) {
      setTitlePg(patch.titlePg)
      setTitlePgDirty(true)
    }
    if (patch.evenOddHf !== undefined) {
      setEvenOddHf(patch.evenOddHf)
      setEvenOddHfDirty(true)
    }
    // the marks renumber once the sections and this settle (the numbering effect)
    const notes = patch.notes
    if (notes)
      setNotePropsEdit((edit) => ({
        footnote: { ...edit?.footnote, ...notes.footnote },
        endnote: { ...edit?.endnote, ...notes.endnote },
      }))
    if (patch.hyphenation || patch.autoHyphenation !== undefined) {
      const next = {
        ...hyphenationSettings,
        ...patch.hyphenation,
        auto: patch.autoHyphenation ?? autoHyphenation,
      }
      // it dispatches, and this runs inside the undo's own dispatch
      queueMicrotask(() => applyHyphenation(next, manualHyphenationRef.current))
    }
    if ('pageColor' in patch) {
      setPageColor(patch.pageColor ?? null)
      setPageColorDirty(true)
    }
    if (patch.watermark) replayWatermark(patch.watermark)
    const typography = patch.typography
    if (typography && editor) {
      const now = pageSetupStateRef.current?.typography
      if (typography.spacingControl !== undefined) setSpacingControlEdit(typography.spacingControl)
      if (typography.strictKinsoku !== undefined) setStrictKinsokuEdit(typography.strictKinsoku)
      if ('kinsokuCustom' in typography) setKinsokuCustomEdit(typography.kinsokuCustom ?? false)
      queueMicrotask(() => {
        if (typography.spacingControl !== undefined) {
          setSpacingControl(editor.storage.cjkPunctShrink, typography.spacingControl)
          document.dispatchEvent(new Event(DOC_CSS_COMMITTED_EVENT))
        }
        if (typography.strictKinsoku !== undefined || 'kinsokuCustom' in typography)
          setKinsokuLevel(
            editor,
            typography.strictKinsoku ?? now?.strictKinsoku ?? false,
            'kinsokuCustom' in typography
              ? (typography.kinsokuCustom ?? null)
              : (now?.kinsokuCustom ?? null),
          )
      })
    }
  }
  const replayWatermark = ({ state, parsed, stated }: WatermarkSide) => {
    const now = fileCtxRef.current.doc?.parsed
    if (state.dirty || now === parsed) return putWatermark(state)
    // a save came in between: the file holds the other side, so its earlier watermark is said in full
    const said = (spec: Watermark | null) => {
      if (fileCtxRef.current.doc?.parsed === now) putWatermark(watermarkStateOf(spec))
    }
    if (!stated) return said(state.text)
    void stated.then(said, () => said(state.text))
  }
  const replayPageSetupRef = useRef(replayPageSetup)
  replayPageSetupRef.current = replayPageSetup
  const replayListStyle = (change: ListStyleChange, at: 'undo' | 'redo') => {
    const ctx = numberingCtxRef.current
    if (!editor || !ctx.doc) return
    const side = change[at]
    if (ctx.doc.parsed !== change.parsed) {
      // a save came in between: the file holds the other side, so the style is modified to this one
      const style = listStyles.find((s) => s.styleId === change.styleId)
      if (style) queueMicrotask(() => modifyListStyleImpl(ctx, style, side.name, side.levels))
      return
    }
    setPendingNumbering((p) => withListStylePending(p, change, side.pending))
    setStyleUpserts(({ [change.styleId]: _was, ...rest }) =>
      side.upsert ? { ...rest, [change.styleId]: side.upsert } : rest,
    )
    // it dispatches, and this runs inside the undo's own dispatch
    queueMicrotask(() => drawListStyleSide(editor, side))
  }
  const replayListStyleRef = useRef(replayListStyle)
  replayListStyleRef.current = replayListStyle
  useEffect(() => {
    if (!editor) return
    const onTransaction = ({ transaction }: { transaction: Transaction }) => {
      const armed = pageSetupUndoRef.current
      if (armed && transaction.docChanged && transaction.getMeta('addToHistory') !== false)
        armed.edited = true
      for (const patch of replayedPageSetup(transaction)) replayPageSetupRef.current(patch)
      const strips = replayedHfEdits(transaction)
      if (strips.length > 0) replayHfEditsRef.current(strips)
      if (replaysDesign(transaction)) designClockRef.current++
      for (const { change, side } of replayedDesign(transaction))
        replayDesignRef.current(change, side)
      for (const { change, side } of replayedListStyles(transaction))
        replayListStyleRef.current(change, side)
      for (const { fonts, converting } of replayedFontConversions(transaction))
        setFontConversions((state) =>
          converting ? withFontsConverted(state, fonts) : withFontsReverted(state, fonts),
        )
    }
    editor.on('transaction', onTransaction)
    return () => {
      editor.off('transaction', onTransaction)
    }
  }, [editor])

  const ribbonActions = useStableCallbacks({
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
    onNameWithAi: () => void nameWithAi(),
    onSection: (next: SectionSettings) => {
      armPageSetupUndo()
      // layout applies to the cursor's section; the final section's sectPr goes through SaveOptions.section (also drives canvas geometry)
      editSectionSettings((_s, i) => (i === activeSection ? next : null))
      if (sections.length <= 1 || activeSection === sections.length - 1) {
        setSection(next)
        setSectionDirty(true)
      } else {
        setSectionsDirty((d) => (d.includes(activeSection) ? d : [...d, activeSection]))
        setStatus(t('appSectionSettingsApplied', { n: activeSection + 1 }))
      }
    },
    onSectionsIn: (
      scope: 'whole' | 'forward',
      change: (s: SectionSettings) => SectionSettings,
      breakType: SectionInfo['startType'],
    ) => {
      armPageSetupUndo()
      if (scope === 'whole') {
        editSectionSettings((s) => change(s.settings))
        if (section) {
          setSection(change(section))
          setSectionDirty(true)
        }
        const earlier = sections.slice(0, -1).map((_, i) => i)
        if (earlier.length > 0) setSectionsDirty((d) => [...new Set([...d, ...earlier])])
        return
      }
      if (!canApplyForward) return
      // a later section behind an unsaved break saves from its break paragraph: written there too
      const patched = editor
        ? rewritePendingSectPrs(editor, sections, (s, i) =>
            i > activeSection ? applySectionSettings(s.sectPrXml, change(s.settings)) : null,
          )
        : sections
      // the break's own section takes the caret's index; everything after it changes.
      // Without a save the break and the settings stay one step Undo can take back
      const $head = editor?.state.selection.$head
      const unsaved =
        !!editor &&
        !!$head &&
        $head.depth > 0 &&
        breakStandsBetweenFileBlocks(editor.state.doc, $head.index(0))
      const made = insertSectionBreak(breakType, undefined, undefined, !unsaved)
      if (made && unsaved && pageSetupUndoRef.current)
        pageSetupUndoRef.current.madeBreak = activeSection
      const shift = made ? 1 : 0
      const from = activeSection + shift
      const count = sections.length + shift
      setSections((prev) =>
        prev.map((s, i) =>
          i < from
            ? s
            : {
                ...s,
                settings: change(s.settings),
                sectPrXml: (i > from && patched[i - shift]?.sectPrXml) || s.sectPrXml,
              },
        ),
      )
      const earlier = Array.from({ length: count - 1 - from }, (_, k) => from + k)
      if (earlier.length > 0) setSectionsDirty((d) => [...new Set([...d, ...earlier])])
      // the last section is written from its own state
      if (section) {
        setSection(change(section))
        setSectionDirty(true)
      }
    },
    onPageBorderAll: (props: SectionSettings['pageBorderProps'] | null) => {
      const bordered = ({ pageBorderProps: _drop, ...s }: SectionSettings): SectionSettings =>
        props ? { ...s, pageBorder: true, pageBorderProps: props } : { ...s, pageBorder: false }
      armPageSetupUndo()
      editSectionSettings((s) => bordered(s.settings))
      if (section) {
        setSection(bordered(section))
        setSectionDirty(true)
      }
      const earlier = sections.slice(0, -1).map((_, i) => i)
      if (earlier.length > 0) setSectionsDirty((d) => [...new Set([...d, ...earlier])])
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
      armPageSetupUndo()
      editSectionSettings((s) => sized(s.settings))
      if (section) {
        setSection(sized(section))
        setSectionDirty(true)
      }
      const earlier = sections.slice(0, -1).map((_, i) => i)
      if (earlier.length > 0) setSectionsDirty((d) => [...new Set([...d, ...earlier])])
    },
    onMirrorMargins: (on: boolean) => {
      if (on === mirrorMargins) return
      armPageSetupUndo()
      setMirrorMargins(on)
      setMirrorMarginsDirty(true)
    },
    onGutterAtTop: (atTop: boolean) => {
      if (atTop === gutterAtTop) return
      armPageSetupUndo()
      setGutterAtTopEdit(atTop)
      // the caret's section is written by the command that carries this change
      editSectionSettings((s, i) => {
        const moved = gutterMoved(s.settings, atTop)
        return i === activeSection || moved === s.settings ? null : moved
      })
      if (section && sections.length > 1 && activeSection !== sections.length - 1)
        setSection(gutterMoved(section, atTop))
    },
    onSectionStart: (type: SectionInfo['startType']) => {
      const sec = sections[activeSection]
      if (sec?.pendingBreak || type === activeStartType) return
      armPageSetupUndo()
      if (sec)
        setSections((prev) =>
          prev.map((s, i) => (i === activeSection ? { ...s, startType: type } : s)),
        )
      if (sections.length <= 1 || activeSection === sections.length - 1) setTrailingStartType(type)
      else setSectionsDirty((d) => (d.includes(activeSection) ? d : [...d, activeSection]))
    },
    onInsertSectionBreak: (type: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage') =>
      insertSectionBreak(type),
    onPageColor: (next: string | null) => {
      armPageSetupUndo()
      setPageColor(next)
      setPageColorDirty(true)
    },
    onWatermark: (next: Watermark | null) => {
      applyWatermark(next)
      const text = typeof next === 'string' ? next : next && 'text' in next ? next.text : null
      setStatus(
        next
          ? t('appWatermarkSet', { text: text ?? t('ribbonWatermarkPicture') })
          : t('appWatermarkRemoved'),
      )
    },
    onInkTool: setInkTool,
    onInkPresets: setInkPresets,
    onInkActivate: setInkActiveId,
    onInkClearAll: clearInks,
    onInsertNote: insertNote,
    onAddSource: (source: SourceInfo) => {
      setSources((prev) => [...prev, source])
      setSourcesDirty(true)
      setStatus(t('appSourceAdded', { title: source.title }))
    },
    headingPages,
    onZoom: setZoom,
    onZoomFit: zoomFit,
    onZoomDialog: () => setShowZoomDialog(true),
    onDarkPage: updateDarkPage,
    onHeader: (next: HeaderFooter) => commitHfAt(0, 'header', headerAreaView, next),
    onPageNumFormat: openPgNumModal,
    onFacingPageNumber: (kind: 'header' | 'footer', side: 'inside' | 'outside') => {
      const si = kind === 'header' ? 0 : lastSectionIdx
      // odd pages are the right-hand ones: their outer edge is the right
      const odd = side === 'outside' ? 'right' : 'left'
      const even = side === 'outside' ? 'left' : 'right'
      if (!evenOddHf) toggleEvenOddHf(true)
      commitHfAt(si, kind, 'default', hfPageNumberOnly(odd))
      commitHfAt(si, kind, 'even', hfPageNumberOnly(even))
    },
    onFooter: (next: HeaderFooter) => commitHfAt(lastSectionIdx, 'footer', footerAreaView, next),
    onHfAction: (action: HfAction) => onHfAction(action),
    onHfEdit: (kind: 'header' | 'footer') => openHfEditor(kind),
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
      if (ranges.length === 0) {
        setStatus(t('appReviewPaneEmpty'))
        return
      }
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
    onViewMode: switchView,
    onReadMode: setReadModeExclusive,
    onShowGrid: setShowGrid,
    onSplitView: setSplitView,
    onPagePreview: () => showPreview(true),
  })

  // the panel closes; Contextual cards stay unless the panel was the List view itself
  const closeCommentsPanel = useCallback(() => {
    setCommentPanelOpen(false)
    setCommentFocus(null)
    cancelNewComment()
    if (commentsMode === 'list') setShowComments(false)
  }, [cancelNewComment, commentsMode, setCommentPanelOpen])
  const toggleShowComments = useCallback(() => {
    // out of the way of the picture pane, the panel comes back instead of closing unseen
    if (commentsUi.panel && panelRoom.isHidden('comments')) return panelRoom.claim('comments')
    if (showComments) {
      setCommentPanelOpen(false)
      setCommentFocus(null)
      setCommentPopup(null)
      cancelNewComment()
    }
    setShowComments(!showComments)
  }, [showComments, cancelNewComment, commentsUi.panel, panelRoom, setCommentPanelOpen])

  // ---- git-backed version history (docs/document-versioning.md) ----
  // The ONE versions panel of the suite is the shell drawer (2026-12-24
  // unification): every entry point opens it, and the buffer bridge below
  // feeds it the live editor state so docx keeps the full pane's fidelity.

  /** Open the shell versions drawer for the open document. */
  const openVersionsDrawer = useCallback(() => {
    const filePath = fileCtxRef.current.doc?.filePath
    if (filePath) void window.desktop.versionsToggleFor(filePath)
  }, [])

  /**
   * Stable getter for the live editor buffer bytes: the shell versions panel
   * asks for it through the buffer bridge (dirty flag, +N/−N stats, commit of
   * unsaved edits). A fresh arrow per render would re-serialize the whole
   * document on every render; useCallback keeps the identity stable.
   */
  // `preservePageFields`: the versions stats/diff compare the buffer against
  // HEAD, whose page fields still hold the file's values — refreshing the
  // buffer's fields here would put the Word-to-GenOffice page renumbering into
  // the comparison as hundreds of changed lines. The commit path keeps them.
  //
  // Serializing zips the whole docx — the bridge's most expensive step, and
  // the same document state is asked for repeatedly (stats polls, repeated
  // Diff clicks). Cache the last bytes per document object AND the save-relevant
  // context snapshot: header/footer, page setup and style edits change the
  // bytes without a ProseMirror transaction, so the doc object alone would
  // serve stale bytes to the panel (audit 2026-12-26). The preserve flag is
  // part of the key — the commit path must not receive the preserved bytes.
  // The bytes are only cached when the document and the context still stand as
  // they did at the start: a keystroke or header edit during the async build
  // must not map the older bytes to the new state.
  const serializedCacheRef = useRef<{
    doc: unknown
    preserve: boolean
    ctx: unknown[]
    bytes: Uint8Array
  } | null>(null)
  const getBufferBytes = useCallback(async (preservePageFields = false) => {
    const ctxAtStart = fileCtxRef.current
    const doc = ctxAtStart.editor?.state.doc
    const snapshot = serializationCtxSnapshot(ctxAtStart)
    const cached = serializedCacheRef.current
    if (
      cached &&
      doc &&
      cached.doc === doc &&
      cached.preserve === preservePageFields &&
      sameSnapshot(cached.ctx, snapshot)
    ) {
      return cached.bytes
    }
    const bytes = await buildDocBytesImpl(ctxAtStart, undefined, undefined, {
      preservePageFields,
    })
    if (bytes) {
      const ctxAfter = fileCtxRef.current
      // settle can dispatch into the view during serialization (field results):
      // the document and the context must be the ones the serialization started
      // from, otherwise the bytes stand for a state the editor has left
      if (
        doc &&
        ctxAfter.editor?.state.doc === doc &&
        sameSnapshot(serializationCtxSnapshot(ctxAfter), snapshot)
      ) {
        serializedCacheRef.current = {
          doc,
          preserve: preservePageFields,
          ctx: snapshot,
          bytes,
        }
      }
    }
    return bytes
  }, [])

  // buffer bridge: the shell main asks this view for the live editor buffer;
  // answer with the current bytes and the dirty flag (or nothing when the
  // document cannot be serialized — the panel then falls back to disk)
  const docBufferStatsRef = useRef<{
    doc: unknown
    path: string | null
    at: number
    stats: { added?: number; removed?: number; equal?: boolean }
  } | null>(null)
  const docBufferStatsInFlightRef = useRef(false)
  // read through a ref: the bridge subscription below is created once
  const largeDocRef = useRef(false)
  largeDocRef.current = largeDocSpellOff
  useEffect(() => {
    return window.desktop.onVersionsBufferRequest((reqId, purpose) => {
      const dirty = isDocDirty(fileCtxRef.current)
      if (purpose === 'stats') {
        const fp = fileCtxRef.current.doc?.filePath ?? null
        const ed = fileCtxRef.current.editor
        const docKey = ed?.state.doc
        if (!dirty || !fp || !docKey) {
          // clean editor: the disk-vs-HEAD status drives CHANGES (no zipping
          // on the poll — a fresh clean document stays instant)
          window.desktop.versionsBufferReply(reqId, null, null, dirty)
          return
        }
        // Large documents (lite tier and above): the live +N/−N stats need a
        // full docx serialization (buildDocBytes, seconds of main-thread work)
        // on every recalculation. The dirty flag alone drives CHANGES; Diff
        // computes its text on demand.
        if (largeDocRef.current) {
          window.desktop.versionsBufferReply(reqId, null, null, dirty)
          return
        }
        const cached = docBufferStatsRef.current
        // HEAD can move without the editor document changing (commit/save):
        // recompute after 5s at the latest so +N/−N never stays stale
        if (
          cached &&
          cached.doc === docKey &&
          cached.path === fp &&
          Date.now() - cached.at < 5000
        ) {
          window.desktop.versionsBufferReply(reqId, null, null, true, undefined, cached.stats)
          return
        }
        // one serialization at a time: the old panel zipped the whole docx
        // every tick; stacked polls on a slow/large document froze the editor
        if (docBufferStatsInFlightRef.current) {
          window.desktop.versionsBufferReply(
            reqId,
            null,
            null,
            true,
            undefined,
            cached && cached.doc === docKey && cached.path === fp ? cached.stats : undefined,
          )
          return
        }
        docBufferStatsInFlightRef.current = true
        void (async () => {
          try {
            const bytes = await getBufferBytes(true)
            if (!bytes) {
              window.desktop.versionsBufferReply(reqId, null, null, true)
              return
            }
            const buffer = bytes.buffer.slice(
              bytes.byteOffset,
              bytes.byteOffset + bytes.byteLength,
            ) as ArrayBuffer
            const diff = await window.desktop.diffDocVersionsBuffer(fp, buffer)
            if (diff) {
              const stats = {
                added: diff.addedCount,
                removed: diff.removedCount,
                // formatting/media-only edits keep the text identical but are
                // still real changes: do not report them as clean
                equal: diff.equal && diff.contentChanged !== true,
              }
              docBufferStatsRef.current = { doc: docKey, path: fp, at: Date.now(), stats }
              window.desktop.versionsBufferReply(reqId, null, null, true, undefined, stats)
            } else {
              window.desktop.versionsBufferReply(reqId, null, null, true)
            }
          } catch {
            window.desktop.versionsBufferReply(reqId, null, null, true)
          } finally {
            docBufferStatsInFlightRef.current = false
          }
        })()
        return
      }
      void (async () => {
        try {
          // diff: preserve (see getBufferBytes); commit: keep the field refresh
          const bytes = await getBufferBytes(purpose === 'diff')
          // text stays null: the shell extracts the serialized bytes with the
          // same docxToText as HEAD for the diff modal
          window.desktop.versionsBufferReply(reqId, bytes, null, dirty)
        } catch {
          window.desktop.versionsBufferReply(reqId, null, null, dirty)
        }
      })()
    })
  }, [getBufferBytes])

  // shell drawer restore for docx: load the version's bytes into the editor
  // (disk untouched until the next save — the semantics the old pane had,
  // and lazy-media adoption depends on the on-disk parts staying put)
  useEffect(() => {
    return window.desktop.onVersionsRestoreDocx(({ reqId, path: fp, oid }) => {
      void (async () => {
        try {
          const { result } = await window.desktop.openDocVersion(fp, oid)
          if (!result) {
            window.desktop.versionsRestoreDocxReply(reqId, false, 'version unreadable')
            return
          }
          await loadFile(result)
          // The restored version is now the live document but the disk file
          // has not been rewritten yet: mark it unsaved so the panel shows the
          // restored content as pending changes and save/close/commit treat
          // it as unsaved work (the old pane loaded it without a dirty mark,
          // which made a restored doc look clean and hid its diff).
          dirtyRef.current = true
          window.desktop.versionsRestoreDocxReply(reqId, true)
        } catch (err) {
          window.desktop.versionsRestoreDocxReply(reqId, false, String(err))
        }
      })()
    })
  }, [loadFile])

  // shell drawer commit for docx: run the proven commit path on the live
  // buffer (materialize included) and answer the shell with its outcome
  useEffect(() => {
    return window.desktop.onVersionsCommitDocx(({ reqId, path: fp, message }) => {
      void (async () => {
        try {
          // clean editor + disk differs from HEAD (external edit): commit the
          // disk bytes (the shell falls through on this sentinel). A clean
          // editor whose disk is still at HEAD (e.g. a restored version loaded
          // into the editor) still commits the buffer if it differs from HEAD.
          if (!isDocDirty(fileCtxRef.current)) {
            const st = await window.desktop.getVersionsStatus(fp).catch(() => null)
            if (st?.ok && st.changed === true) {
              window.desktop.versionsCommitDocxReply(
                reqId,
                false,
                'nothing to commit in the buffer',
              )
              return
            }
          }
          const bytes = await buildDocBytesImpl(fileCtxRef.current)
          if (!bytes) {
            window.desktop.versionsCommitDocxReply(reqId, false, 'no buffer')
            return
          }
          const buffer = bytes.buffer.slice(
            bytes.byteOffset,
            bytes.byteOffset + bytes.byteLength,
          ) as ArrayBuffer
          const res = await window.desktop.commitDocVersion(
            fp,
            message || undefined,
            buffer,
            'commit',
          )
          // HEAD moved: cached buffer-vs-HEAD stats are stale now
          if (res.ok) docBufferStatsRef.current = null
          // a skipped commit (buffer equals HEAD) created no version: answer
          // false so the shell falls through to the disk bytes, which may
          // differ from HEAD (an external edit)
          window.desktop.versionsCommitDocxReply(
            reqId,
            res.ok && !!res.oid,
            res.ok && !res.oid ? 'nothing to commit in the buffer' : res.error,
          )
        } catch (err) {
          window.desktop.versionsCommitDocxReply(reqId, false, String(err))
        }
      })()
    })
  }, [])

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
  useEffect(() => {
    if (!editor || !doc) return
    const pm = document.querySelector('.editor-scroll .ProseMirror.doc-page') as HTMLElement | null
    const wrap = pm?.closest('.page-wrap') as HTMLElement | null
    if (!pm || !wrap) return
    syncMarginAnnotations(
      wrap,
      pm,
      comments,
      canvasZoom / 100,
      doc.parsed.blocks,
      editor.view,
      marginHandlersRef.current,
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
  const ctxComment = useMemo(() => {
    const none = { id: null, done: false }
    if (!ctxMenu || !editor) return none
    const ids = ctxMenu.commentId
      ? [ctxMenu.commentId]
      : commentIdsAt(editor.state, ctxMenu.pos ?? editor.state.selection.from)
    const at = ids
      .map((id) => comments.find((c) => c.id === id))
      .filter((c): c is CommentInfo => !!c)
    // an open thread first; a resolved one is offered Reopen
    const open = at.filter((c) => !c.done)
    const pool = open.length ? open : at
    const hit = pool.find((c) => !c.parentId) ?? pool[0]
    if (!hit) return none
    const id = hit.parentId ?? hit.id
    return { id, done: comments.find((c) => c.id === id)?.done === true }
  }, [ctxMenu, editor, comments])
  // the context menu acts on the document as it is now, not the throttled pane snapshot
  const liveRevisions = useMemo(
    () => (ctxMenu && editor ? collectRevisions(editor.state.doc) : []),
    [ctxMenu, editor],
  )
  // Undo/redo availability: refreshed on every transaction so the QAT buttons grey out when empty
  const [histState, setHistState] = useState<{
    canUndo: boolean
    canRedo: boolean
    undoName: UndoName | null
    redoName: UndoName | null
  }>({ canUndo: false, canRedo: false, undoName: null, redoName: null })
  useEffect(() => {
    if (!editor) return
    const detachUndoNames = trackUndoNames(editor)
    const refresh = ({ transaction }: { transaction?: { docChanged: boolean } } = {}) => {
      const names = undoRedoNames(editor)
      // a new object per transaction re-rendered the whole App even when undo
      // availability did not change (it changes on edit boundaries, not on
      // every selection/decoration transaction)
      setHistState((prev) => {
        const canUndo = editor.can().undo()
        const canRedo = editor.can().redo()
        return prev.canUndo === canUndo &&
          prev.canRedo === canRedo &&
          prev.undoName === names.undo &&
          prev.redoName === names.redo
          ? prev
          : { canUndo, canRedo, undoName: names.undo, redoName: names.redo }
      })
      if (transaction?.docChanged) setDocVersion((v) => v + 1)
    }
    refresh()
    editor.on('transaction', refresh)
    // comment metadata rides PM undo/redo: deleted comments come back whole,
    // undo of an add removes them again (Word parity)
    const detachCommentSync = attachCommentUndoSync(
      editor,
      () => commentsLiveRef.current,
      (entries) => {
        setComments(entries)
        setCommentsDirty(true)
      },
    )
    return () => {
      detachCommentSync()
      editor.off('transaction', refresh)
      detachUndoNames()
    }
  }, [editor])
  const undoKey = histState.canUndo ? undoNameKey(histState.undoName) : null
  const redoKey = histState.canRedo ? undoNameKey(histState.redoName) : null
  const undoName = undoKey ? stepLabel(t(undoKey)) : null
  const redoName = redoKey ? stepLabel(t(redoKey)) : null
  const undoLabel = undoName ? t('appUndoNamed', { name: undoName }) : t('appUndo')
  const redoLabel = redoName ? t('appRedoNamed', { name: redoName }) : t('appRedo')

  // the native menu's check marks and greyed-out items follow the document, as in Word
  const editTarget = useEditTarget(editor)
  const menuHasDoc = Boolean(doc)
  const {
    editable: menuEditable,
    inTable: menuInTable,
    canMergeCells: menuCanMerge,
    labelSheet: menuLabelSheet,
    hasSelection: menuHasSelection,
    imageSelected: menuPictureSelected,
    hasNotes: menuHasNotes,
    hasChart: menuHasChart,
    canSplitTable: menuCanSplitTable,
    canComment: menuCanComment,
    inEmptyParagraph: menuInEmptyParagraph,
    hasTableOfFigures: menuHasTableOfFigures,
    hasIndex: menuHasIndex,
    hasTableOfAuthorities: menuHasTableOfAuthorities,
    hasLinks: bodyHasLinks,
  } = formatState
  const menuHasLinks = bodyHasLinks || hfLinkRows.length > 0 || partFieldLinks.length > 0
  const menuHasComments = comments.length > 0
  const menuHasMergeSource = Boolean(mergeSource)
  const menuInTextBox = Boolean(formatState.sub)
  const menuCanRepeat = canRepeatCommand({ editor })
  const aiShown = showAi && !room.hidden.has('ai')
  const reviewShown = showReviewPane && !room.hidden.has('review')
  useEffect(() => {
    const state = menuCommandState({
      aiSidebar: aiShown,
      darkPage,
      hasDoc: menuHasDoc,
      editable: menuEditable,
      inTable: menuInTable,
      inTextBox: menuInTextBox,
      spellcheck: spellcheckActive,
      grammarHidden: hideGrammar,
      readOnlyRecommended: Boolean(writeProtection?.recommended),
      onDisk: Boolean(doc?.filePath),
      view: {
        mode: viewMode,
        readMode,
        ruler: showRuler,
        grid: showGrid,
        navigation: showNav,
        split: splitView,
        thumbnails: showThumbnails,
        markup: markupShown(revisionDisplay),
        ribbon: !ribbonCollapsed,
        focus: focusMode,
        reviewPane: reviewShown,
      },
      cellsSelected: menuCanMerge,
      labelSheet: menuLabelSheet,
      hasSelection: menuHasSelection,
      pictureSelected: menuPictureSelected,
      hasNotes: menuHasNotes,
      hasChart: menuHasChart,
      canSplitTable: menuCanSplitTable,
      canComment: menuCanComment,
      inEmptyParagraph: menuInEmptyParagraph,
      hasComments: menuHasComments,
      hasTableOfFigures: menuHasTableOfFigures,
      hasIndex: menuHasIndex,
      hasTableOfAuthorities: menuHasTableOfAuthorities,
      hasLinks: menuHasLinks,
      hasMergeSource: menuHasMergeSource,
      windowsDetached,
      canUndo: histState.canUndo,
      canRedo: histState.canRedo,
      undoName,
      redoName,
      canRepeat: menuCanRepeat,
      target: editTarget,
    })
    menuDisabledRef.current = state.disabled
    menuStateRef.current = state
    window.desktop.reportCommandState?.(state)
  }, [
    aiShown,
    darkPage,
    menuHasDoc,
    menuEditable,
    menuInTable,
    menuInTextBox,
    spellcheckActive,
    hideGrammar,
    viewMode,
    readMode,
    showRuler,
    showGrid,
    showNav,
    splitView,
    showThumbnails,
    revisionDisplay,
    ribbonCollapsed,
    focusMode,
    doc?.filePath,
    writeProtection?.recommended,
    reviewShown,
    menuCanMerge,
    menuLabelSheet,
    menuHasSelection,
    menuPictureSelected,
    menuHasNotes,
    menuHasChart,
    menuCanSplitTable,
    menuCanComment,
    menuInEmptyParagraph,
    menuHasComments,
    menuHasTableOfFigures,
    menuHasIndex,
    menuHasTableOfAuthorities,
    menuHasLinks,
    menuHasMergeSource,
    windowsDetached,
    histState.canUndo,
    histState.canRedo,
    undoName,
    redoName,
    menuCanRepeat,
    editTarget,
  ])
  const quickActions = useMemo(
    () => (
      <>
        <label
          className={`autosave-toggle ${autoSaveActive ? 'on' : ''}`}
          data-tip={t('appAutoSaveTip')}
        >
          <span className="autosave-text">{t('appAutoSave')}</span>
          <span className="autosave-knob" />
          <input
            type="checkbox"
            aria-label={t('appAutoSave')}
            checked={autoSaveActive}
            onChange={(e) => {
              setAutoSave(e.target.checked)
              if (e.target.checked && largeDocSpellOff) setLargeDocAutoSaveForced(true)
            }}
          />
        </label>
        <button
          className="qa-btn"
          data-tip={t('appSaveShortcutTip')}
          aria-label={t('appSaveShortcutTip')}
          disabled={!hasDoc || !hasUnsavedChanges}
          onClick={() => void save(false)}
        >
          <IconSave size={16} />
        </button>
        <button
          className="qa-btn"
          data-tip={undoLabel}
          aria-label={undoLabel}
          disabled={!hasDoc || !histState.canUndo}
          onClick={() => editor?.chain().focus().undo().run()}
        >
          <IconUndo size={16} />
        </button>
        <button
          className="qa-btn"
          data-tip={redoLabel}
          aria-label={redoLabel}
          disabled={!hasDoc || !histState.canRedo}
          onClick={() => editor?.chain().focus().redo().run()}
        >
          <IconRedo size={16} />
        </button>
        <span className="qa-sep" aria-hidden="true" />
      </>
    ),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [hasDoc, hasUnsavedChanges, autoSave, editor, save, lang, histState],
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
    doc && viewMode === 'print' && !readMode && mpUniform && multipageMode
      ? multipageColumns(paneW, mpSlotW, canvasZoom)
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
    // from the canvas as drawn: the cuts are measured at 100%, and a zoomed table is a little shorter
    const frames = pageFramesFromGaps(wrap, canvasZoom / 100)
    // the canvas ends where the content ends; the grid shows the last sheet whole
    const last = frames[frames.length - 1]
    if (last && last.bottom - last.top < canvasPageH) last.bottom = last.top + canvasPageH
    setMpFrames(frames)
  }, [doc, editor, mpWanted, canvasZoom, layoutRev, canvasPageH])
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
    const raf = requestAnimationFrame(() => setMpSnap(snapshotCanvas(wrap, canvasZoom / 100)))
    return () => cancelAnimationFrame(raf)
  }, [multipage, editor, canvasZoom, layoutRev, mpFrames, mpActiveIdx])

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
    return gridTop + slot.top * (canvasZoom / 100)
  }, [mpLayout, mpActiveIdx, canvasZoom])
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
    const bottom = top + slot.height * (canvasZoom / 100)
    const viewTop = scroller.scrollTop
    const viewBottom = viewTop + scroller.clientHeight
    if (bottom > viewTop && top < viewBottom) return
    scroller.scrollTop = Math.max(0, top - 26)
    scrollPosRef.current = { left: scroller.scrollLeft, top: scroller.scrollTop }
  }, [multipage, mpActiveIdx, mpLayout, mpActiveSlotTop, canvasZoom])

  const multipagePrevRef = useRef({ on: false, cols: 1 })
  useLayoutEffect(() => {
    const prevZoom = prevZoomRef.current
    prevZoomRef.current = canvasZoom
    const container = scrollContainerRef.current
    const page = container?.querySelector<HTMLElement>('.doc-zoom')
    if (!container || !page) return
    // the Multiple Pages grid re-flows when its column count changes: keep
    // the active page in view instead of a point that no longer exists
    const prevMp = multipagePrevRef.current
    const colsNow = multipage ? mpCols : 1
    multipagePrevRef.current = { on: multipage, cols: colsNow }
    if (multipage !== prevMp.on || colsNow !== prevMp.cols) {
      zoomAnchorRef.current = null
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
    if (prevZoom === canvasZoom) return
    // the anchor is consumed only by the zoom change it was recorded for: a
    // re-run of this effect during the debounce window (multipage deps moved)
    // must not swallow it, and a programmatic zoom anchors at the viewport center
    const pending = zoomAnchorRef.current
    zoomAnchorRef.current = null
    const anchor = pending && Math.abs(pending.zoom - canvasZoom) <= 0.5 ? pending : null

    const ratio = canvasZoom / prevZoom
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
  }, [canvasZoom, multipage, mpCols, mpActiveSlotTop, editor])

  useEffect(() => {
    if (!editor) return
    editor.view.dispatch(
      editor.state.tr
        .setMeta(formattingMarksPluginKey, {
          // Draft shows every break as a labelled rule, marks on or off
          on: showMarks || viewMode === 'draft',
          breaks: sectionBreakMap(sections),
        })
        .setMeta('addToHistory', false),
    )
  }, [editor, showMarks, viewMode, sections, lang])

  /** the vertical ruler measures a page, so only Print Layout has it, as in Word */
  const vRulerWanted = Boolean(doc && showRuler && !multipage && viewMode === 'print' && !readMode)
  // its strip takes 16px from the view: a fit zoom follows, a zoom the user chose stays
  useEffect(() => refitForCanvasWidth(false), [refitForCanvasWidth, vRulerWanted])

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
      mirrorMargins ||
      lastPageMargins.left !== lastPageMargins.right)
      ? {
          width: `${lastBox.contentWidth}px`,
          left: `${pageLeftOf(lastSection!) + twipsToPx(lastPageMargins.left)}px`,
          transform: 'none',
          bottom: `${lastBox.footerDist}px`,
        }
      : undefined
  // symmetric pin for the leading header (it belongs to the first section): the
  // widened shared paper, or side margins that differ, would otherwise center it
  // at the wrong x
  const edgeHeaderStyle =
    canvasBox &&
    canvasSection &&
    firstPageMargins &&
    (paperW - canvasBox.width > 0.5 ||
      mirrorMargins ||
      firstPageMargins.left !== firstPageMargins.right)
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
  /** View ▸ Ruler: fixed bars around the document view (none in Multiple Pages) */
  const rulersShown = Boolean(doc && showRuler && rulerSection && !multipage)
  const vRulerShown = rulersShown && vRulerWanted
  const docZoomStyle = {
    zoom: canvasZoom / 100,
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
    // end-of-document footnote area sits on the last page's sheet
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
    viewMode === 'story' && storyFocus ? 'story-focus-on' : '',
    showGrid ? 'show-grid' : '',
    tableGridlines ? 'show-table-gridlines' : '',
  ]
    .filter(Boolean)
    .join(' ')

  return (
    <div
      className={`app ${readMode ? 'read-mode' : ''}${viewMode === 'story' ? ' story-chrome' : ''}${focusMode ? ' focus-mode' : ''}${commentsUi.panel ? ' comments-pane-open' : ''}${revisionDisplay !== 'all' ? ` rev-display-${revisionDisplay}` : ''}${balloonsActive && balloonMode === 'revisions' ? ' rev-balloon' : ''}${revisionFilter.insDel ? '' : ' rev-hide-insdel'}${revisionFilter.format ? '' : ' rev-hide-format'}${tcOptions.balloonLines ? '' : ' markup-no-lines'}`}
      data-balloons={balloonsActive ? balloonMode : undefined}
      data-comment-cards={commentsUi.cards ? '' : undefined}
      data-comment-focus={commentFocus?.id}
      data-comment-popup={commentPopup ?? undefined}
    >
      <ToastHost />
      {docCss && <style data-doc-css="">{docCss}</style>}
      {doc && <style data-doc-css="">{mathDefaultsCss(mathPr)}</style>}
      {revisionAuthorStyle && <style data-rev-authors="">{revisionAuthorStyle}</style>}
      {storyAuthorStyle && <style data-story-authors="">{storyAuthorStyle}</style>}
      {storyFaceStyle && <style data-story-face="">{storyFaceStyle}</style>}
      {tcOptionsStyle && <style data-rev-options="">{tcOptionsStyle}</style>}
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
      {doc && charCellPt != null && (
        <style>{`.doc-page { --doc-char-snap:${charCellSpacingCss(charCellPt)} }`}</style>
      )}
      {doc && gridMovesRightIndent && (
        <style data-grid-right-indent="">
          {(rightIndentPt != null ? `.doc-page { --doc-rind-sect:${rightIndentPt}pt } ` : '') +
            GRID_RIGHT_INDENT_RULE}
        </style>
      )}
      {doc && snapsToChars && (
        // snapToChars: a full-width character takes whole cells and sits centred in them
        <style>{`.doc-page .doc-east-asian-font:not(.doc-east-asian-halfwidth, [style*='letter-spacing'] .doc-east-asian-font, .doc-off-grid .doc-east-asian-font, .page-gap-hf *) { letter-spacing: var(--doc-char-snap, var(--doc-char-space, normal)); position: relative; inset-inline-start: calc(var(--doc-char-snap, 0px) / 2) }`}</style>
      )}
      {doc && balancedGrid && !snapsToChars && (
        // full-width spans take the whole delta back (halfwidth kana stay single-byte);
        // an inline run letter-spacing still wins
        <style>{`.doc-page .doc-east-asian-font:not(.doc-east-asian-halfwidth, [style*='letter-spacing'] .doc-east-asian-font, .doc-off-grid .doc-east-asian-font, .page-gap-hf *) { letter-spacing: var(--doc-char-space, normal) }`}</style>
      )}
      {doc && drawingGrid && (
        <style data-drawing-grid="">{`.doc-page, .page-grids { ${gridlinesCss(drawingGrid)} }`}</style>
      )}
      {doc && section && (
        // over-wide tables may spill into the margins (Word/LO), capped at the paper edge
        <style>{`.doc-page { --doc-margin-left:${twipsToPx(section.marginLeft)}px; --doc-margin-right:${twipsToPx(section.marginRight)}px; --doc-margin-top:${twipsToPx((canvasSection ?? section).marginTop)}px }`}</style>
      )}
      {readColFlow && viewMode === 'print' && (
        // Read Mode columns (sectPr w:cols): the column gap follows the document's w:space;
        // measuring-columns is the single-flow measuring state (columns removed, content-box
        // width = column width, toggled instantaneously for measurement, invisible).
        // .doc-page is border-box, so the measured width must add back the left/right margin padding
        <style>{`.editor-scroll .doc-page { column-count: ${readColFlow.cols}; column-gap: ${readColFlow.gapPx}px; column-fill: balance; }
.editor-scroll .doc-page.measuring-columns { column-count: auto; width: ${readColFlow.colWidthPx + twipsToPx(canvasSection?.marginLeft ?? section?.marginLeft ?? 0) + twipsToPx(canvasSection?.marginRight ?? section?.marginRight ?? 0)}px; }`}</style>
      )}
      {/* Theme CSS comes from live state, so a Design ▸ Themes/Fonts/Colors pick shows
          on the page immediately instead of only in the saved file */}
      {doc && (
        <style data-doc-css="">
          {docThemeCss(themeFonts, themeColors, !!docBodyFont(doc.parsed))}
        </style>
      )}
      <Ribbon
        actionsRef={ribbonActionsRef}
        onRibbonCollapsed={setRibbonCollapsed}
        readOnlyRecommended={Boolean(writeProtection?.recommended)}
        mergePreview={mergePreview}
        windowsDetached={windowsDetached}
        quickActions={quickActions}
        mergeSource={mergeRecipients}
        mergeRecordIndex={mergeRecordIndex}
        onMergeRecordIndex={setMergeRecordIndex}
        mergeRange={mergeRange}
        onMergeRange={setMergeRange}
        editor={editor}
        formatState={formatState}
        hasDoc={!!doc}
        onCommand={runCommand}
        editTarget={editTarget}
        styles={ribbonStyles}
        onStyleContextMenu={(info, x, y) => {
          setShowStylesPane(true)
          // the pane may have been closed: open it first, then show its menu at the click
          setTimeout(() => stylesPaneRef.current?.openMenuFor(info, x, y), 0)
        }}
        builtInStyles={undefinedStyles}
        docDefaults={liveDocDefaults}
        documentListPresets={documentLists}
        recentListPresets={recentLists}
        showAi={aiShown}
        section={sections[activeSection]?.settings ?? section}
        tableGridlines={tableGridlines}
        activeSection={sections.length > 1 ? activeSection : null}
        mirrorMargins={mirrorMargins}
        pageColor={pageColor}
        watermark={watermark}
        watermarkPicture={watermarkPicture}
        watermarkDocImage={
          watermarkDirty
            ? null
            : (doc?.parsed.headerImages?.find((img) => img.wordArt || img.watermark) ?? null)
        }
        themeFonts={themeFonts}
        styleSetSource={styleSetSource}
        savedThemes={savedThemes}
        themeColors={themeColors}
        inkTool={inkTool}
        inkPresets={inkPresets}
        inkActiveId={inkActiveId}
        inkCount={inkAnnotations.length}
        sources={sources}
        citationStyle={citationStyle}
        zoteroNoteFields={zoteroNoteFields}
        zoteroLibraryOpen={showZoteroLibrary && !room.hidden.has('zotero')}
        zoteroAutoRefresh={zoteroAutoRefresh}
        showZotero={zoteroInstalled || zoteroDocumentData !== '' || zoteroNoteFields}
        zoom={Math.round(zoom)}
        darkPage={darkPage}
        tabRequest={ribbonTabRequest}
        header={shownHeader}
        footer={shownFooter}
        hfEditing={hfEditingInfo}
        showMarks={showMarks}
        showRuler={showRuler}
        showNav={showNav}
        showStylesPane={showStylesPane && !room.hidden.has('styles')}
        showPicturePane={showPicturePane}
        commentCount={comments.length}
        showComments={showComments && !(commentsUi.panel && room.hidden.has('comments'))}
        commentsMode={commentsMode}
        onCommentsMode={setCommentsMode}
        openCommentCount={comments.filter((c) => !c.parentId && c.done !== true).length}
        resolvedCommentCount={comments.filter((c) => !c.parentId && c.done === true).length}
        commentAtCaret={commentThreadAtCaretImpl(reviewCtxRef.current) !== null}
        trackChanges={trackChanges}
        spellcheck={spellcheckActive}
        revisionDisplay={revisionDisplay}
        balloonMode={balloonMode}
        revisionCount={revisionCount}
        revisionFilter={revisionFilter}
        revisionAuthors={reviewAuthors}
        showReviewPane={reviewShown}
        isProtected={bodyLocked}
        commentsAllowed={commentsAllowed}
        trackChangesForced={trackChangesForced}
        protectActive={
          isProtected || trackChangesForced || (doc?.encrypted ?? false) || !!writeProtection?.hash
        }
        viewMode={viewMode}
        readMode={readMode}
        showGrid={showGrid}
        splitView={splitView}
        {...ribbonActions}
      />

      <div className="app-main" data-panels-aside={[...room.hidden].join(' ') || undefined}>
        {doc && (
          // collapsed, the panel leaves no rail behind: the ribbon's Genspark AI button reopens it
          <div className={`ai-dock${showAi ? '' : ' collapsed ai-dock-off'}`}>
            {/* always mounted: collapse must not drop state or in-flight runs */}
            <AiPanel
              key={aiPanelKey}
              editor={editor}
              blocks={doc.parsed.blocks}
              settings={settings}
              docEmpty={wordCount === 0}
              numIdFallback={
                doc.isBlank ? { bullet: BLANK_BULLET_NUM_ID, ordered: BLANK_ORDERED_NUM_ID } : null
              }
              preset={aiPreset}
              open={showAi}
              hideRail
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
              onRevisionSelect={(rev) => showRevision(rev, true)}
              onRevisionRanges={(action, revs) => {
                if (!isProtected && !trackChangesForced) handleRevisionRanges(action, revs)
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
                  setFindStep(null)
                }}
                focusFindNonce={findFocusInput}
                focusReplaceNonce={findFocusReplace}
                focusGoToNonce={findFocusGoTo}
                stepRequest={findStep}
                layout={() => pageLayoutRef.current}
              />
            )}
            {doc && navOpen && (
              <NavPane
                editor={editor}
                doc={editor.state.doc}
                zoom={canvasZoom / 100}
                pageInfo={pageInfo}
                onClose={closeNav}
                cuts={cutsNow}
                tabRequest={navTabRequest}
                onTabRequestDone={clearNavTabRequest}
                onTabChange={setNavTab}
              />
            )}
            {doc && (
              <AiAskPopover
                // an unsent note belongs to the document it was written in
                key={`ask-${aiPanelKey}`}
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
            {doc && (
              <ChartDataPopover
                key={`chart-data-${aiPanelKey}`}
                editor={editor}
                onEditData={() => runCommand('edit-select-data')}
              />
            )}
            <div
              ref={editorAreaRef}
              className={vRulerShown ? 'editor-area with-rulers' : 'editor-area'}
              style={
                vRulerShown
                  ? ({ '--vruler-w': `${VRULER_BAR_WIDTH}px` } as CSSProperties)
                  : undefined
              }
            >
              {rulersShown && rulerSection && (
                <RulerBar
                  editor={editor}
                  zoom={canvasZoom / 100}
                  pageWidthPx={(rulerDims(rulerSection).pageWidth / 1440) * 96}
                >
                  <Ruler
                    section={rulerSection}
                    editor={editor}
                    zoom={canvasZoom / 100}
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
                </RulerBar>
              )}
              {vRulerShown && rulerSection && (
                <VerticalRuler
                  section={rulerSection}
                  editor={editor}
                  zoom={canvasZoom / 100}
                  top={RULER_BAR_UNIT}
                  onMarginsChange={({ top, bottom }) => {
                    const sec = sections[activeSection]?.settings ?? section
                    ribbonActions.onSection({ ...sec, marginTop: top, marginBottom: bottom })
                  }}
                />
              )}
              <main
                className={`editor-scroll${imageDragOver ? ' image-drop-target' : ''}${doc ? '' : ' start-screen-host'}${doc && styleAreaPx > 0 ? ' has-style-area' : ''}`}
                style={
                  doc && styleAreaPx > 0
                    ? ({ '--style-area-w': `${styleAreaPx}px` } as CSSProperties)
                    : undefined
                }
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
                {doc && viewMode === 'draft' && (
                  <div className="draft-breaks" ref={draftBreaksRef} />
                )}
                {doc && editor && styleAreaPx > 0 && (
                  <StyleArea editor={editor} widthPx={styleAreaPx} styles={ribbonStyles} />
                )}
                {doc ? (
                  <div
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
                      <div
                        className={`${mixedPaper ? 'page-wrap paper-mixed' : 'page-wrap'}${hfEditing ? ' hf-editing' : ''}`}
                        style={
                          multipage
                            ? {
                                marginTop: -mpFrames[mpActiveIdx].top,
                                clipPath: `inset(${mpFrames[mpActiveIdx].top}px 0 calc(100% - ${mpFrames[mpActiveIdx].bottom}px) 0)`,
                              }
                            : undefined
                        }
                      >
                        {/* Boolean(): a trailing 0 (empty non-floating image list) must not render as a literal "0" text node */}
                        {Boolean(
                          multiHf ||
                          headerAreaView !== 'default' ||
                          hfAreaEditRequest?.kind === 'header' ||
                          hfHasVisibleContent(shownHeader, hfImagesOf('header')),
                        ) && (
                          <HeaderFooterArea
                            kind="header"
                            value={shownHeader ?? { text: '' }}
                            storyKey={hfCommitTarget(hfState, 0, 'header', headerAreaView)?.key}
                            blank={hfBlankPara('header', doc?.parsed.styles)}
                            images={hfStripImagesOf('header')}
                            readOnly={isProtected || readMode}
                            onCommit={(next) => {
                              const target = edgeHfTarget('header', headerAreaView)
                              commitHfAt(0, 'header', target.variant, next, target.owner)
                            }}
                            pageNo={firstPageNoText}
                            pageTotal={pageInfo.total}
                            sectionPages={edgeSectionPages?.first}
                            editRequest={
                              hfAreaEditRequest?.kind === 'header' ? hfAreaEditRequest.nonce : null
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
                            pick={{ section: 0, variant: headerAreaView, pageIdx: 0 }}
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
                        {hfBoundary && (
                          <div
                            className={`hf-boundary hf-boundary-${hfBoundary.kind}`}
                            style={{ top: `${hfBoundary.y}px` }}
                            contentEditable={false}
                          >
                            <span className="hf-boundary-tag">{hfBoundary.label}</span>
                            {hfBoundary.linked && (
                              <span className="hf-boundary-tag hf-boundary-tag-end">
                                {t('appHfSameAsPrevious')}
                              </span>
                            )}
                          </div>
                        )}
                        <EditorContent editor={editor} />
                        {/* footnotes already shown per page in page gaps aren't repeated at the end (last page's footnotes still live here) */}
                        <PageFootnotes
                          notes={footnotes}
                          skipIds={gapNoteIds}
                          lastPage={lastPageNotes}
                          numberOf={(n, i) => noteNo('footnote', n.id, i)}
                          fmtOf={(n) => noteFmt('footnote', n.id)}
                          onEdit={(id) => editNote('footnote', id)}
                          onDelete={(id) => deleteNote('footnote', id)}
                        />
                        <PageEndnotes
                          notes={tailEndnotes}
                          top={endnotesAreaTop}
                          numberOf={(n) => noteNo('endnote', n.id, endnotes.indexOf(n))}
                          fmtOf={(n) => noteFmt('endnote', n.id)}
                          onEdit={(id) => editNote('endnote', id)}
                          onDelete={(id) => deleteNote('endnote', id)}
                        />
                        {Boolean(
                          multiHf ||
                          footerAreaView !== 'default' ||
                          hfAreaEditRequest?.kind === 'footer' ||
                          hfHasVisibleContent(shownFooter, hfImagesOf('footer')),
                        ) && (
                          <HeaderFooterArea
                            kind="footer"
                            value={shownFooter ?? { text: '' }}
                            storyKey={
                              hfCommitTarget(hfState, lastSectionIdx, 'footer', footerAreaView)?.key
                            }
                            blank={hfBlankPara('footer', doc?.parsed.styles)}
                            images={hfStripImagesOf('footer')}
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
                            editRequest={
                              hfAreaEditRequest?.kind === 'footer' ? hfAreaEditRequest.nonce : null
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
                            pick={{
                              section: lastSectionIdx,
                              variant: footerAreaView,
                              pageIdx: lastPageIdx,
                            }}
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
                        {(inkAnnotations.length > 0 || inkTool !== 'select') && !readMode && (
                          <InkOverlay
                            tool={isProtected ? 'select' : inkTool}
                            color={inkActive.color}
                            width={inkActive.width}
                            zoom={canvasZoom}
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
                  </div>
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
                    <div className={docZoomClass.replace(' multipage', '')} style={docZoomStyle}>
                      <div className="page-wrap">
                        <div
                          className="doc-page ProseMirror split-doc"
                          dangerouslySetInnerHTML={{ __html: splitHtml }}
                        />
                      </div>
                    </div>
                  </div>
                </div>
              )}
            </div>
            {readMode && (
              <button className="read-exit" onClick={() => setReadMode(false)}>
                {t('appExitReadMode')}
              </button>
            )}
            {doc && editor && viewMode === 'story' && !readMode && (
              <div className="story-bar" role="toolbar" aria-label={t('ribbonStoryView')}>
                <button type="button" className="story-bar-btn" onClick={() => runCommand('bold')}>
                  {t('ribbonMarkerBold')}
                </button>
                <button
                  type="button"
                  className="story-bar-btn"
                  onClick={() => runCommand('italic')}
                >
                  {t('ribbonMarkerItalic')}
                </button>
                <button
                  type="button"
                  className="story-bar-btn"
                  onClick={() => runCommand('insert-link')}
                >
                  {t('ribbonLink')}
                </button>
                <button
                  type="button"
                  className="story-bar-btn"
                  onClick={() => runCommand('bullets')}
                >
                  {t('storyBarList')}
                </button>
                <StoryFontPicker
                  value={storyFace}
                  open={storyFontOpen}
                  onOpenChange={setStoryFontOpen}
                  onChange={(family) => {
                    setStoryFace(family)
                    saveStoryFace(family)
                  }}
                />
                <span className="story-bar-gap" />
                <button
                  type="button"
                  className={`story-bar-btn${trackChanges ? ' on' : ''}`}
                  aria-pressed={trackChanges}
                  disabled={isProtected || trackChangesForced}
                  onClick={() => runCommand('track-changes')}
                >
                  {t('ribbonTrackChanges')}
                </button>
                <button
                  type="button"
                  className={`story-bar-btn${storyFocus ? ' on' : ''}`}
                  aria-pressed={storyFocus}
                  onClick={() => setStoryFocus((v) => !v)}
                >
                  {t('storyBarFocus')}
                </button>
                <span className="story-bar-count">{t('appWordCountN', { n: wordCount })}</span>
                <button
                  type="button"
                  className="story-bar-btn"
                  onClick={() => setViewMode(storyReturnView)}
                >
                  {t('storyBarLeave')}
                </button>
              </div>
            )}
            {doc && editor && showPicturePane && (
              <div className={`picture-pane-slot${room.floating ? ' floating' : ''}`}>
                <FormatPane
                  editor={editor}
                  fs={formatState}
                  theme={themeColors}
                  onCommand={runCommand}
                  hfPicture={hfPicture?.target.fixed ? null : hfPicture}
                  onHfPicture={({ kind, section, variant, drawing }, edit) =>
                    commitHfPictureAt(section, kind, variant, drawing, edit)
                  }
                  onClose={() => setShowPicturePane(false)}
                />
              </div>
            )}
            {doc && commentsUi.panel && (
              <CommentsPanel
                comments={comments}
                docNode={deferredCommentsDoc ?? editor.state.doc}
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
                ref={stylesPaneRef}
                editor={editor}
                styles={ribbonStyles}
                builtIns={undefinedStyles}
                docDefaults={liveDocDefaults}
                fs={formatState}
                canEdit={formatState.editable}
                pending={styleUpserts}
                zoom={zoom}
                onApply={(info) => runCommand('apply-style', info.styleId)}
                onUpsert={(up) => {
                  // changing a built-in style defines it first
                  const definition = builtInDefinition(up.styleId)
                  if (definition) upsertStyleDef(definition)
                  return upsertStyleDef(up)
                }}
                onNotice={setStatus}
                onClose={() => setShowStylesPane(false)}
              />
            )}
            {doc && showCitationsPane && (
              <CitationsPane
                sources={sources}
                canInsert={formatState.editable}
                onInsert={(tag) => runCommand('insert-citation', tag)}
                onClose={() => setShowCitationsPane(false)}
              />
            )}
            {doc && editor && showSelectionPane && (
              <SelectionPane editor={editor} onClose={() => setShowSelectionPane(false)} />
            )}
            {doc && showZoteroLibrary && (
              <ZoteroLibraryPane
                onCite={citeZoteroItems}
                onClose={() => setShowZoteroLibrary(false)}
              />
            )}
            {doc && showZoteroQuickCite && (
              <ZoteroQuickCite onCite={citeZoteroItems} onClose={closeZoteroQuickCite} />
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
                    {t('appPageOf', { current: pageInfo.current, total: pageInfo.total })}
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
              {status && <span className="status-msg"> — {status}</span>}
            </div>
            <div className="status-right">
              {doc && (
                <div className="status-views" role="group">
                  <button
                    className={`status-view-btn${viewMode === 'print' && !readMode ? ' on' : ''}`}
                    data-tip={t('ribbonPrintLayout')}
                    aria-label={t('ribbonPrintLayout')}
                    onClick={() => switchView('print')}
                  >
                    <FluentIcon name="viewPrint" size={FL_STACK} />
                  </button>
                  <button
                    className={`status-view-btn${viewMode === 'web' ? ' on' : ''}`}
                    data-tip={t('ribbonWebLayout')}
                    aria-label={t('ribbonWebLayout')}
                    onClick={() => switchView('web')}
                  >
                    <FluentIcon name="viewWeb" size={FL_STACK} />
                  </button>
                  <button
                    className={`status-view-btn${viewMode === 'outline' ? ' on' : ''}`}
                    data-tip={t('ribbonOutlineView')}
                    aria-label={t('ribbonOutlineView')}
                    onClick={() => switchView('outline')}
                  >
                    <FluentIcon name="viewOutline" size={FL_STACK} />
                  </button>
                  <button
                    className={`status-view-btn${viewMode === 'draft' ? ' on' : ''}`}
                    data-tip={t('ribbonDraft')}
                    aria-label={t('ribbonDraft')}
                    onClick={() => switchView('draft')}
                  >
                    <FluentIcon name="viewDraft" size={FL_STACK} />
                  </button>
                  <button
                    className={`status-view-btn${viewMode === 'story' ? ' on' : ''}`}
                    data-tip={t('ribbonStoryView')}
                    aria-label={t('ribbonStoryView')}
                    onClick={() => switchView('story')}
                  >
                    <FluentIcon name="viewStory" size={FL_STACK} />
                  </button>
                  <button
                    className={`status-view-btn${readMode ? ' on' : ''}`}
                    data-tip={t('ribbonReadMode')}
                    aria-label={t('ribbonReadMode')}
                    onClick={() => setReadModeExclusive(!readMode)}
                  >
                    <FluentIcon name="viewRead" size={FL_STACK} />
                  </button>
                </div>
              )}
              <button
                className="zoom-btn"
                aria-label="−"
                onClick={() => setZoom((z) => stepDocsZoom(z, -1))}
              >
                <FluentIcon name="zoomOut" size={12} />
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
              <button
                className="zoom-btn"
                aria-label="+"
                onClick={() => setZoom((z) => stepDocsZoom(z, 1))}
              >
                <FluentIcon name="zoomIn" size={12} />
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
      {showCustomizeKeyboard && (
        <CustomizeKeyboardDialog
          styles={ribbonStyles ?? FALLBACK_STYLES}
          documentName={doc && !isProtected && !readMode ? doc.fileName : null}
          onClose={() => setShowCustomizeKeyboard(false)}
        />
      )}
      {showLinkModal && <LinkInsertModal editor={editor} onClose={() => setShowLinkModal(false)} />}
      {showBookmarkModal && (
        <BookmarkModal editor={editor} onClose={() => setShowBookmarkModal(false)} />
      )}
      {pictureDialog &&
        editor &&
        createElement(pictureDialog.kind === 'crop' ? CropDialog : CutoutDialog, {
          dataUrl: pictureDialog.source.dataUrl,
          shown: pictureDialog.source.shown,
          onApply: (png: string) => {
            setPictureDialog(null)
            const target = pictureDialog.source.editor
            if (!target.isDestroyed) void replaceSelectedPictureBytes(target, png)
          },
          onCancel: () => setPictureDialog(null),
        })}
      {showCaptionModal && editor && (
        <CaptionModal
          editor={editor}
          blocks={doc?.parsed.blocks ?? EMPTY_BLOCKS}
          onClose={() => setShowCaptionModal(false)}
        />
      )}
      {showCrossRefModal && (
        <CrossRefModal
          editor={editor}
          blocks={doc?.parsed.blocks ?? EMPTY_BLOCKS}
          notes={{ footnote: footnotes, endnote: endnotes }}
          pagesOf={(positions) => commandHostRef.current?.pagesOf(positions) ?? null}
          onClose={() => setShowCrossRefModal(false)}
        />
      )}
      {showChangeCase && (
        <ChangeCaseDialog
          onApply={(mode) => runCommand('change-case', mode)}
          onClose={() => setShowChangeCase(false)}
        />
      )}
      {showColumnsDialog && (
        <ColumnsDialog
          key={activeSection}
          section={sections[activeSection]?.settings ?? section ?? DEFAULT_SECTION}
          multiSection={sections.length > 1}
          canApplyForward={canApplyForward}
          onApply={(value) => runCommand('columns-settings', JSON.stringify(value))}
          onClose={() => setShowColumnsDialog(false)}
        />
      )}
      {editor && doc && mergePanel && (
        <MailMergePanel
          editor={editor}
          source={mergeRecipients}
          onPickSource={() => void pickMergeDataSource()}
          onInsertField={insertField}
          onMerge={mergeMailings}
          recordIndex={mergeRecordIndex}
          onRecordIndex={setMergeRecordIndex}
          previewAnswers={mergePreview ? previewAnswers : undefined}
          range={mergeRange}
          initialMode={mergePanel.mode}
          pick={mergePanel.pick}
          onLabelSheet={(layout) => {
            if (!createLabelSheet(editor, layout)) return
            ribbonActions.onSection(layoutSection(layout, section))
            setMergePanel(null)
          }}
          onClose={() => setMergePanel(null)}
        />
      )}
      {mergeQuestion && (
        <PromptModal
          key={mergeQuestion.prompt.key}
          title={
            mergeQuestion.prompt.record === null
              ? mergeQuestion.prompt.prompt
              : `${mergeQuestion.prompt.prompt} (${t('ribbonMailingsRecord', {
                  n: mergeQuestion.prompt.record,
                  total: mergeQuestion.total,
                })})`
          }
          initial={mergeQuestion.prompt.fallback}
          allowEmpty
          onSubmit={mergeQuestion.answer}
          onClose={() => {
            // closing without an answer takes the field's default
            mergeQuestion.answer(mergeQuestion.prompt.fallback)
            setMergeQuestion((open) => (open === mergeQuestion ? null : open))
          }}
        />
      )}
      {autoText && editor && (
        <AutoTextDialog
          {...autoText}
          onSave={(name) => saveAutoText(editor, name)}
          onInsert={insertAnyAutoText}
          onDelete={(name) => {
            deleteAutoText(name)
            setAutoText({
              ...autoText,
              entries: [...autoTextEntries(), ...docAutoTextRef.current],
            })
          }}
          onClose={() => setAutoText(null)}
        />
      )}
      {markCitationAt && editor && (
        <MarkCitationDialog
          selected={markCitationAt.text}
          onMark={(citation, all) =>
            markCitation(
              editor,
              markCitationAt.at,
              {
                ...citation,
                runs: citationRunsOf(
                  editor.state.doc,
                  markCitationAt.from,
                  markCitationAt.at,
                  citation.long,
                ),
              },
              all
                ? occurrenceEnds(editor, citation.short ?? '', true).filter(
                    (pos) => pos <= markCitationAt.from || pos > markCitationAt.at,
                  )
                : [],
            )
          }
          onClose={() => setMarkCitationAt(null)}
        />
      )}
      {markEntryAt && editor && (
        <MarkIndexEntryDialog
          selected={markEntryAt.text}
          bookmarks={collectBookmarks(editor.state.doc).map((b) => b.name)}
          onMark={(entry, all) =>
            markIndexEntries(
              editor,
              all ? occurrenceEnds(editor, markEntryAt.text) : [markEntryAt.at],
              indexEntryTerm(entry),
              indexEntrySwitches(entry),
            )
          }
          onClose={() => setMarkEntryAt(null)}
        />
      )}
      {markTocAt && editor && (
        <MarkTocEntryDialog
          selected={markTocAt.text}
          onMark={(entry) => markTocEntry(editor, markTocAt.at, entry)}
          onClose={() => setMarkTocAt(null)}
        />
      )}
      {languageTarget && (
        <LanguageDialog
          current={proofingLanguageOf(languageTarget)}
          noProof={noProofOf(languageTarget)}
          onApply={namedApply('ribbonProofingLanguage', (tag, skip) =>
            setProofingLanguage(languageTarget, tag, skip),
          )}
          onClose={() => setLanguageTarget(null)}
        />
      )}
      {textEffectsTarget && (
        <TextEffectsDialog
          fx={textFxOf(textEffectsTarget)}
          color={textFillOf(textEffectsTarget)}
          shown={textFillShownOf(textEffectsTarget)}
          theme={themeColors}
          onApply={namedApply('ribbonTextEffects', (fx, color, fill) =>
            applyTextFx(textEffectsTarget, fx, color, fill),
          )}
          onClose={() => setTextEffectsTarget(null)}
        />
      )}
      {eaLayoutDialog &&
        (() => {
          const Dialog =
            eaLayoutDialog.kind === 'combine' ? TwoLinesInOneDialog : HorizontalInVerticalDialog
          return (
            <Dialog
              text={eaLayoutDialog.text}
              layout={eaLayoutOf(eaLayoutDialog.editor)}
              onApply={namedApply(
                eaLayoutDialog.kind === 'combine'
                  ? 'ribbonTwoLinesInOne'
                  : 'ribbonHorizontalInVertical',
                (choice) => setEaLayout(eaLayoutDialog.editor, choice),
              )}
              onClose={() => setEaLayoutDialog(null)}
            />
          )
        })()}
      {fitTextTarget && (
        <FitTextDialog
          width={fitTextOf(fitTextTarget)}
          natural={selectedTextWidth(fitTextTarget)}
          onApply={namedApply('ribbonFitText', (twips) => setFitText(fitTextTarget, twips))}
          onClose={() => setFitTextTarget(null)}
        />
      )}
      {eqLayoutDialog?.kind === 'enclose' && (
        <EncloseCharactersDialog
          text={eqLayoutDialog.target.existing?.b ?? eqLayoutDialog.target.text}
          enclosure={eqLayoutDialog.target.existing?.a ?? null}
          style={eqLayoutDialog.target.existing?.style ?? null}
          onApply={namedApply('ribbonEncloseCharacters', (layout) =>
            applyEqLayout(
              eqLayoutDialog.editor,
              eqLayoutDialog.target,
              layout && { kind: 'enclose', ...layout },
            ),
          )}
          onClose={() => setEqLayoutDialog(null)}
        />
      )}
      {eqLayoutDialog?.kind === 'combine' && (
        <CombineCharactersDialog
          text={eqLayoutDialog.target.text}
          combined={!!eqLayoutDialog.target.existing}
          {...eqLayoutFontOf(eqLayoutDialog.editor.state, eqLayoutDialog.target)}
          onApply={namedApply('ribbonCombineCharacters', (text, picked) =>
            applyEqLayout(
              eqLayoutDialog.editor,
              eqLayoutDialog.target,
              text === null ? null : { kind: 'combine', text },
              picked,
            ),
          )}
          onClose={() => setEqLayoutDialog(null)}
        />
      )}
      {phoneticGuide && (
        <PhoneticGuideDialog
          base={phoneticGuide.target.base}
          rt={phoneticGuide.target.rt}
          align={phoneticGuide.target.align}
          reading={phoneticGuide.target.reading}
          onApply={namedApply('ribbonPhoneticGuide', (edit) =>
            applyRuby(
              phoneticGuide.editor,
              phoneticGuide.target,
              edit,
              doc?.parsed.docDefaults?.eastAsiaLang ?? RUBY_LANGS[lang] ?? 'zh-CN',
            ),
          )}
          onClose={() => setPhoneticGuide(null)}
        />
      )}
      {tabsTarget && (
        <TabsDialog
          stops={parseTabStops(activeParaAttrs(tabsTarget).tabStops).stops}
          defaultStop={editor?.storage.tabStops.defaultTabStopTwips ?? 720}
          onApply={namedApply('ribbonTabsTitle', (stops, defaultStop) => {
            setParaAttrs(tabsTarget, {
              tabStops: tabStopsAttr(activeParaAttrs(tabsTarget).tabStops, stops),
            })
            if (editor && defaultStop !== (editor.storage.tabStops.defaultTabStopTwips ?? 720)) {
              editor.storage.tabStops.defaultTabStopTwips = defaultStop
              editor.storage.listNumbering.defaultTabTwips = defaultStop
              setDefaultTabStopEdit(defaultStop)
              document.dispatchEvent(new Event(DEFAULT_TAB_STOP_CHANGED_EVENT))
            }
          })}
          onClose={() => setTabsTarget(null)}
        />
      )}
      {mergeSource && showRecipients && (
        <RecipientsDialog
          source={mergeSource}
          excluded={mergeExcluded}
          onApply={setMergeExcluded}
          onClose={() => setShowRecipients(false)}
        />
      )}
      {mergeSource && showFilterRecipients && (
        <FilterRecipientsDialog
          fields={mergeSource.fields}
          query={mergeQuery}
          onApply={setMergeQuery}
          onClose={() => setShowFilterRecipients(false)}
        />
      )}
      {mergeRecipients && showFindRecipient && (
        <FindRecipientDialog
          fields={mergeRecipients.fields}
          onFind={(text, field) => {
            const found = findRecipient(mergeRecipients.records, mergeRecordIndex, text, field)
            if (found >= 0) setMergeRecordIndex(found)
            return found >= 0
          }}
          onClose={() => setShowFindRecipient(false)}
        />
      )}
      {mergeRule && (mergeSource || !ruleNeedsList(mergeRule)) && (
        <RuleDialog
          rule={mergeRule}
          fields={mergeSource?.fields ?? []}
          onInsert={insertField}
          onClose={() => setMergeRule(null)}
        />
      )}
      {doc && showFontSubstitution && (
        <FontSubstitutionDialog
          fonts={checkMissingFonts(
            [
              ...new Set([
                ...collectDocTextFonts(doc.parsed),
                ...fontsBeingRestored(fontConversions),
              ]),
            ],
            fontSubstituteOf,
          ).filter((font) => !(font.name in (fontConversions?.pending ?? {})))}
          onSubstitute={setFontSubstitute}
          onConvert={(fonts) => {
            convertFontsInEditor(editor, fonts)
            setFontConversions((state) => withFontsConverted(state, fonts))
          }}
          onClose={() => setShowFontSubstitution(false)}
        />
      )}
      {showBordersShading && (
        <BordersShadingDialog
          {...bordersShadingTarget(editor)}
          section={section}
          onCommand={runCommand}
          onPageBorder={(props, scope) => {
            if (scope === 'whole') return ribbonActions.onPageBorderAll(props)
            if (section) ribbonActions.onSection(sectionWithPageBorder(section, props))
          }}
          onHorizontalLine={
            editor.isEditable && !getActiveSubEditor()
              ? () => runCommand('insert-horizontal-line')
              : undefined
          }
          onClose={() => setShowBordersShading(false)}
        />
      )}
      {doc && showRename && (
        <RenameDialog
          fileName={doc.fileName}
          onRename={(name) => window.desktop.renameDoc(name)}
          onClose={() => setShowRename(false)}
        />
      )}
      {editor && showNumber && (
        <NumberDialog
          onInsert={(text) =>
            (getActiveSubEditor() ?? editor).chain().focus().insertContent(text).run()
          }
          onClose={() => setShowNumber(false)}
        />
      )}
      {editor && showSort && (
        <SortDialog
          loadScope={() => sortDialogScope(editor.state)}
          onSort={(options) => {
            const refused = sortSelection(editor, options)
            if (refused) setStatus(t(SORT_REFUSALS[refused]))
          }}
          onClose={() => setShowSort(false)}
        />
      )}
      {showSaveStyleSet && (
        <SaveStyleSetDialog
          onSave={(name) => runCommand('design-style-set-save', name)}
          onClose={() => setShowSaveStyleSet(false)}
        />
      )}
      {doc && editor && showStyleOrganizer && (
        <StyleOrganizerDialog
          docName={doc.fileName}
          docBytes={doc.parsed.internal.originalBytes}
          pending={styleUpserts}
          onUpsert={upsertStyleDef}
          onDelete={(styleId, type) => {
            unstyleDocument(editor, styleId, type)
            upsertStyleDef({ styleId, remove: true })
          }}
          onNotice={setStatus}
          onClose={() => setShowStyleOrganizer(false)}
        />
      )}
      {showParagraphSpacing && (
        <ParagraphSpacingDialog
          current={defaultParagraphSpacing()}
          onApply={(next) => runCommand('design-paragraph-spacing', JSON.stringify(next))}
          onClose={() => setShowParagraphSpacing(false)}
        />
      )}
      {showTemplateGallery && (
        <TemplateGalleryDialog
          // the gallery stays up when the picker is cancelled or the replace is declined
          onCreate={(name) =>
            newFromTemplate(name).then((made) => made && setShowTemplateGallery(false))
          }
          onBrowse={() => newFromTemplate().then((made) => made && setShowTemplateGallery(false))}
          onClose={() => setShowTemplateGallery(false)}
        />
      )}
      {insertFileRange && (
        <InsertFileRangeDialog
          fileName={insertFileRange.fileName}
          bookmarks={insertFileRange.bookmarks}
          onAnswer={(options) => {
            insertFileRange.answer(options)
            setInsertFileRange(null)
          }}
        />
      )}
      {insertPictureOptions && (
        <InsertPictureOptionsDialog
          fileName={insertPictureOptions.fileName}
          onAnswer={(options) => {
            insertPictureOptions.answer(options)
            setInsertPictureOptions(null)
          }}
        />
      )}
      {showLinks && editor && doc && (
        <LinksDialog
          editor={editor}
          blocks={doc.parsed.blocks}
          notes={insertFileNotes()}
          hf={{ rows: hfLinkRows, set: commitHfPictureLink }}
          parts={{ links: partFieldLinks, set: commitPartFieldLink }}
          onClose={() => setShowLinks(false)}
        />
      )}
      {doc && showReduceFileSize && (
        <ReduceFileSizeDialog
          selectedPictures={reduceSelection.length}
          onReduce={(ppi, deleteCropped, selectedOnly) =>
            reduceFileSize(fileCtxRef.current, {
              ppi,
              deleteCropped,
              ...(selectedOnly ? { only: reduceSelection } : {}),
            })
          }
          onClose={() => setShowReduceFileSize(false)}
        />
      )}
      {showLineNumbers && (
        <LineNumbersDialog
          current={(sections[activeSection]?.settings ?? section)?.lineNumbers}
          onApply={(next) =>
            runCommand('layout-line-numbers', next ? JSON.stringify(next) : 'none')
          }
          onClose={() => setShowLineNumbers(false)}
        />
      )}
      {editor && showAltText && (
        <AltTextDialog
          current={selectedPictureAlt(editor) ?? ''}
          onApply={namedApply('ribbonTabAltText', (alt) => setSelectedPictureAlt(editor, alt))}
          onClose={() => setShowAltText(false)}
        />
      )}
      {editor && showSizePosition && selectedPictureGeometry(editor) && (
        <SizePositionDialog
          current={selectedPictureGeometry(editor)!}
          onApply={namedApply('appSizeAndPosition', (next) => applyPictureGeometry(editor, next))}
          onClose={() => setShowSizePosition(false)}
        />
      )}
      {editor &&
        showSizePosition &&
        !selectedPictureGeometry(editor) &&
        selectedShapeSize(editor) && (
          <ShapeSizeDialog
            current={selectedShapeSize(editor)!}
            section={sections[activeSection]?.settings ?? section}
            title={t('appSizeAndPosition').replace(/(?:\u2026|\.{3})$/, '')}
            onApply={namedApply('appSizeAndPosition', (next) =>
              applyShapeSize(editor, next, sections[activeSection]?.settings ?? section),
            )}
            onClose={() => setShowSizePosition(false)}
          />
        )}
      {editor && showTextDirection && (
        <TextDirectionDialog
          context={textDirectionContext(
            editor,
            formatState.cellTextDirection,
            sections[activeSection]?.settings ?? section,
          )}
          onApply={(direction) => runCommand('format-text-direction', direction)}
          onClose={() => setShowTextDirection(false)}
        />
      )}
      {doc && showProperties && (
        <PropertiesDialog
          fileName={doc.fileName}
          properties={doc.parsed.properties}
          pending={propertyChanges}
          loadStats={documentStats}
          loadHeadings={() =>
            editor ? collectHeadings(editor.state.doc, editor.storage.listNumbering?.styles) : []
          }
          editable={formatState.editable}
          loadFileInfo={async () => (doc.filePath ? window.desktop.fileInfo() : null)}
          onApply={(changes) => {
            setPropertyChanges((pending) => ({
              core: { ...pending?.core, ...changes.core },
              app: { ...pending?.app, ...changes.app },
              custom: { ...pending?.custom, ...changes.custom },
              customKinds: { ...pending?.customKinds, ...changes.customKinds },
            }))
            dirtyRef.current = true
          }}
          onClose={() => setShowProperties(false)}
        />
      )}
      {showRevealFormatting && (
        <RevealFormattingDialog
          format={formatState}
          styleName={revealedStyleName(
            formatState.paraStyleId ?? defaultParagraphStyleId(ribbonStyles) ?? 'Normal',
            ribbonStyles,
          )}
          onClose={() => setShowRevealFormatting(false)}
        />
      )}
      {showHyphenation && (
        <HyphenationDialog
          auto={autoHyphenation}
          settings={hyphenationSettings}
          hasPatterns={hyphenatesSomeText(editor?.state.doc, doc?.parsed)}
          zoneApplies={hyphenationZoneApplies(doc?.parsed)}
          canEdit={editor?.isEditable === true}
          onApply={(next) => {
            armPageSetupUndo()
            applyHyphenation(next)
          }}
          onManual={(next) => {
            armPageSetupUndo()
            applyHyphenation({ ...next, auto: false }, true)
          }}
          onClose={() => setShowHyphenation(false)}
        />
      )}
      {manualHyphenation && editor && (
        <ManualHyphenationDialog
          editor={editor}
          stories={proofStories}
          onClose={() => applyHyphenation({ ...hyphenationSettings, auto: autoHyphenation })}
        />
      )}
      {showEquationOptions && (
        <EquationOptionsDialog
          current={mathPr}
          onApply={applyMathPr}
          onClose={() => setShowEquationOptions(false)}
        />
      )}
      {showIndexTables && (
        <IndexTablesDialog
          captionLabels={editor && doc ? captionLabels(editor, doc.parsed.blocks) : []}
          existing={indexTablesAtSelection(editor, doc?.parsed.blocks ?? [])}
          styles={ribbonStyles}
          pendingStyles={styleUpserts}
          onUpsertStyle={upsertStyleDef}
          onApply={(kind, spec, formatStyles) => {
            formatStyles.forEach(upsertStyleDef)
            runCommand(INDEX_TABLES_COMMAND[kind], tableSpecPayload(spec))
          }}
          onAutoMark={() => runCommand('index-automark')}
          onMarkCitation={() => runCommand('toa-mark-citation')}
          onMarkEntry={() => runCommand('mark-index-entry')}
          onClose={() => setShowIndexTables(false)}
        />
      )}
      {showTranslationLanguage && (
        <TranslationLanguageDialog
          current={translationLanguage(lang)}
          onApply={setTranslationLanguage}
          onClose={() => setShowTranslationLanguage(false)}
        />
      )}
      {showBulletsNumbering && (
        <BulletsNumberingDialog
          onApply={({ kind, levels }) =>
            levels
              ? runCommand('list-preset', JSON.stringify({ levels, recent: kind }))
              : runCommand('list-none')
          }
          onCustomize={(kind, card) =>
            runCommand('list-dialog', card === undefined ? kind : `${kind}#${card}`)
          }
          listStyles={listStyles}
          listStylesInUse={listStylesInUse(editor, doc?.parsed.numbering)}
          initialStyleId={addedListStyle}
          onAddListStyle={() => runCommand('list-dialog', 'style')}
          onModifyListStyle={(styleId) => runCommand('list-dialog', `styleModify#${styleId}`)}
          onDeleteListStyle={(styleId) => runCommand('list-style-delete', styleId)}
          onApplyListStyle={(styleId) =>
            styleId === NO_LIST_STYLE_ID
              ? runCommand('list-none')
              : runCommand('list-style', styleId)
          }
          numbering={listNumberingState(editor)}
          onNumbering={(mode) => (mode === 'restart' ? restartNumbering() : continueNumbering())}
          onClose={() => {
            setShowBulletsNumbering(false)
            setAddedListStyle(undefined)
          }}
        />
      )}
      {showPageNumbers && (
        <PageNumbersDialog
          showOnFirst={!activeTitlePg}
          firstLocked={activeSection < sections.length - 1}
          onApply={(place, align, showOnFirst) => {
            runCommand('page-number', `${place},${align}`)
            // Word hides the number on the first page by giving that page a header and footer of its own
            if (showOnFirst === activeTitlePg) toggleTitlePg(!showOnFirst)
          }}
          onFormat={() => runCommand('page-number-format')}
          onClose={() => setShowPageNumbers(false)}
        />
      )}
      {showIconsDialog && (
        <IconsDialog
          onInsert={async (names) => {
            await prepareLibraryIcons(names)
            setShowIconsDialog(false)
            runCommand('insert-icon', names.join(','))
          }}
          onClose={() => setShowIconsDialog(false)}
        />
      )}
      {showChangePictureIcon && (
        <IconsDialog
          single
          onInsert={async ([name]) => {
            await prepareLibraryIcons([name])
            setShowChangePictureIcon(false)
            runCommand('picture-replace-icon', name)
          }}
          onClose={() => setShowChangePictureIcon(false)}
        />
      )}
      {showSymbolDialog && (
        <SymbolDialog
          onInsert={(symbol, font) =>
            font
              ? runCommand('insert-font-symbol', fontSymbolPayload(font, symbol))
              : runCommand('insert-symbol', symbol)
          }
          onClose={() => setShowSymbolDialog(false)}
        />
      )}
      {showWatermarkDialog && (
        <WatermarkDialog
          current={{
            text: watermark,
            style: watermarkStyle,
            picture: watermarkPicture,
            docImage: watermarkDirty
              ? null
              : (doc?.parsed.headerImages?.find((img) => img.wordArt || img.watermark) ?? null),
          }}
          presets={watermarkPresetsOf(t, lang)}
          pageBox={watermarkPageBoxOf(sections[activeSection]?.settings ?? section)}
          onApply={ribbonActions.onWatermark}
          onClose={() => setShowWatermarkDialog(false)}
        />
      )}
      {showDropCap && editor && (
        <DropCapDialog
          current={dropCapValueOf(editor.getAttributes('docParagraph').dropCap)}
          font={(() => {
            const letter = dropCapFontOf(editor.state)
            const shown = letter.eastAsian ? formatState.fontEastAsia : formatState.fontLatin
            return letter.font || shown || ''
          })()}
          onApply={({ position, lines, gap }, font) =>
            runCommand(
              'drop-cap',
              position === 'none'
                ? NONE
                : `${position},${lines},${gap}${font === undefined ? '' : `,${font}`}`,
            )
          }
          onClose={() => setShowDropCap(false)}
        />
      )}
      {showDateTime && (
        <DateTimeDialog
          language={editor ? proofingLanguageOf(getActiveSubEditor() ?? editor) : ''}
          onInsert={({ picture, asField, lang, fullWidth }) => {
            if (!asField) {
              const text = formatDatePicture(new Date(), picture, lang)
              runCommand('insert-symbol', fullWidth ? toFullWidth(text) : text)
              return
            }
            const instr = `DATE \\@ "${picture}"${fullWidth ? ' \\* DBCHAR' : ''}`
            const marked = editor ? proofingLanguageOf(getActiveSubEditor() ?? editor) : ''
            if (lang === 'en-US' && !marked) runCommand('insert-field', instr)
            else runCommand('insert-date-field', `${lang},${instr}`)
          }}
          onClose={() => setShowDateTime(false)}
        />
      )}
      {showInsertField && (
        <FieldDialog
          instr=""
          pageIsLive={!!getActiveSubEditor()?.schema.nodes.hfField}
          onClose={() => setShowInsertField(false)}
          onSubmit={(instr) => runCommand('insert-field', instr)}
        />
      )}
      {pasteSpecialTarget && (
        <PasteSpecialDialog
          editor={pasteSpecialTarget}
          onClose={() => setPasteSpecialTarget(null)}
        />
      )}
      {fieldEdit && (
        <FieldDialog
          instr={fieldEdit.instr}
          onClose={() => setFieldEdit(null)}
          onSubmit={(instr) => {
            if (!editor || !setFieldInstr(editor, fieldEdit, instr, fieldValue(instr))) return
            // a formula or a caption number is computed here, so its new code needs no update by Word
            const tr = editor.state.tr
            const blocks = doc?.parsed.blocks ?? EMPTY_BLOCKS
            refreshTableFormulas(tr)
            const headings = numberingContextOf(editor)
            renumberSeqFields(tr, blocks, {
              skip: unreliableSeqLabelsOf(blocks, editor.schema, headings),
              headings,
            })
            if (tr.docChanged) editor.view.dispatch(tr.setMeta('appendedTransaction', tr))
          }}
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
      {showDocumentDialog && (sections[activeSection]?.settings ?? section) && (
        <DocumentDialog
          // the caret's section can settle after the dialog opens: it starts over on that section
          key={activeSection}
          sectionIndex={activeSection}
          section={(sections[activeSection]?.settings ?? section)!}
          startType={activeStartType}
          startLocked={!!sections[activeSection]?.pendingBreak}
          gutterAtTop={gutterAtTop}
          multiSection={sections.length > 1}
          mirror={mirrorMargins}
          titlePg={activeTitlePg}
          titlePgLocked={activeSection < sections.length - 1}
          evenOdd={evenOddHf}
          gridFont={gridFont}
          canApplyForward={canApplyForward}
          canSuppressEndnotes={
            noteSettings.endnote.pos === 'sectEnd' && activeSection < sections.length - 1
          }
          onApply={(changes) => {
            const {
              titlePg: _titlePg,
              evenOdd: _evenOdd,
              gridFont: fontChanges,
              ...sectionChanges
            } = changes
            // the font first: the character pitch that comes with it is counted from its size
            if (fontChanges) {
              const styleId = defaultParagraphStyleId(ribbonStyles) ?? 'Normal'
              const { latin, eastAsia, ...rest } = fontChanges
              upsertStyleDef({
                styleId,
                ...(ribbonStyles?.has(styleId) ? {} : { builtIn: true }),
                rPr: {
                  ...rest,
                  ...(latin !== undefined && { font: latin }),
                  ...(eastAsia !== undefined && { eastAsiaFont: eastAsia }),
                },
              })
              if (fontChanges.sizeHalfPoints) gridBasePtRef.current = fontChanges.sizeHalfPoints / 2
            }
            if (Object.keys(sectionChanges).length > 0)
              runCommand('document-settings', JSON.stringify(sectionChanges))
            if (changes.titlePg !== undefined) toggleTitlePg(changes.titlePg)
            if (changes.evenOdd !== undefined) toggleEvenOddHf(changes.evenOdd)
          }}
          drawingGrid={drawingGrid}
          snapToGrid={snapObjects}
          snapToObjects={snapToOthers}
          showGrid={showGrid}
          onDrawingGrid={({ grid, snap, snapObjects: others, show, asDefault }) => {
            if (grid) setDrawingGridEdit(grid)
            setSnapsToGrid(snap)
            setSnapObjects(snap)
            setSnapsToObjects(others)
            setSnapToOthers(others)
            setShowGrid(show)
            if (asDefault) {
              saveDrawingGridDefault(asDefault)
              setStatus(t('ribbonDrawGridDefaultDone'))
            }
          }}
          onDefault={(page) => {
            savePageDefault(page)
            setStatus(t('ribbonDocDefaultDone'))
          }}
          onPageSetup={() => runCommand('page-setup')}
          onBorders={() => runCommand('format-borders-shading')}
          onLineNumbers={() => runCommand('layout-line-numbering-options')}
          onClose={() => setShowDocumentDialog(false)}
        />
      )}
      {showHighlightChanges && (
        <HighlightChangesDialog
          trackChanges={trackChanges}
          trackLocked={isProtected || trackChangesForced}
          display={revisionDisplay}
          print={printHighlight}
          trackMoves={trackMoves}
          onApply={({ track, moves, display, print }) => {
            if (track !== trackChanges) setTrackChangesByUser(track)
            if (moves !== trackMoves) setTrackMovesEdit(moves)
            if (display) setRevisionDisplay(display)
            setPrintHighlight(print)
          }}
          onOptions={() => setShowTcOptions(true)}
          onClose={() => setShowHighlightChanges(false)}
        />
      )}
      {compareDialog && doc && (
        <CompareDocumentsDialog
          mode={compareDialog}
          currentName={doc.fileName}
          userName={authorName()}
          canWrite={!!editor?.isEditable}
          onPick={pickCompareFile}
          hasTracked={(side) => compareSideTracked(reviewCtxRef.current, side)}
          onRun={(request) => void runCompare(reviewCtxRef.current, request)}
          onClose={() => setCompareDialog(null)}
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
          onCommand={runCommand}
          onRedact={startRedaction}
          onUnredact={clearRedaction}
          onViewImage={setViewImage}
          onSaveImageAs={saveImageAs}
          onRestartNumbering={restartNumbering}
          onContinueNumbering={continueNumbering}
          onChangeListLevel={changeListLevel}
          onUpdateFields={updateFields}
          onEditField={setFieldEdit}
          onOpenLink={(href) => openLink(href, ctxMenu.link?.tocTitle)}
          onRespell={respell}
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
          comment={ctxComment}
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
        <FontDialog
          editor={editor}
          onDefault={(font) => {
            saveFontDefault(font)
            setStatus(t('appFontDefaultDone'))
          }}
          onTextEffects={() => openTextPane()}
          onClose={() => setShowFontDialog(false)}
        />
      )}
      {doc && showParaDialog && (
        <ParagraphDialog
          editor={editor}
          styles={ribbonStyles}
          pageWidth={section?.pageWidth}
          typography={{
            spacingControl: spacingControlEdit ?? spacingControlOf(doc?.parsed),
            strictKinsoku: strictKinsokuEdit ?? doc?.parsed.strictFirstAndLastChars === true,
            onChange: (control) => {
              armPageSetupUndo('paragraph')
              setSpacingControlEdit(control)
              // the switches the file's value sets on open; every paragraph re-measures
              setSpacingControl(editor.storage.cjkPunctShrink, control)
              document.dispatchEvent(new Event(DOC_CSS_COMMITTED_EVENT))
            },
            kinsokuCustom:
              kinsokuCustomEdit === null
                ? (doc?.parsed.kinsokuCustom ?? null)
                : kinsokuCustomEdit || null,
            onKinsoku: (strict, custom) => {
              armPageSetupUndo('paragraph')
              setStrictKinsokuEdit(strict)
              setKinsokuCustomEdit(custom ?? false)
              setKinsokuLevel(editor, strict, custom)
            },
          }}
          onClose={() => setShowParaDialog(false)}
          onTabs={() => runCommand('format-tabs')}
          onSetDefault={(pPr, newDocs) => {
            const kept = !!newDocs && Object.keys(newDocs).length > 0
            if (kept) saveParagraphDefault(newDocs)
            if (Object.keys(pPr).length > 0) {
              const styleId = defaultParagraphStyleId(ribbonStyles) ?? 'Normal'
              upsertStyleDef({
                styleId,
                ...(ribbonStyles?.has(styleId) ? {} : { builtIn: true }),
                pPr,
              })
            } else if (!kept) return
            setStatus(t(newDocs ? 'appParaDefaultNewDocs' : 'appParaDefaultDone'))
          }}
        />
      )}
      {doc && redactTarget && (
        <RedactDialog
          selection={redactTarget.selection}
          usedLabels={redactTarget.usedLabels}
          storedLabel={redactTarget.storedLabel}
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
      {doc && tableDialog === 'textToTable' && (
        <ConvertTextToTableDialog
          editor={editor}
          sectionContentWidthPx={tableSectionWidthPx}
          onClose={() => setTableDialog(null)}
        />
      )}
      {doc && tableDialog === 'tableToText' && (
        <ConvertTableToTextDialog editor={editor} onClose={() => setTableDialog(null)} />
      )}
      {doc && tableDialog === 'formula' && (
        <FormulaDialog editor={editor} onClose={() => setTableDialog(null)} />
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
          // a card is defined from its first level, whatever level the caret is on
          ilvl={listCard === null ? (listTarget?.ilvl ?? 0) : 0}
          initial={listCard === null ? undefined : listLibrary('bullets')[listCard]?.[0]}
          onApply={(levels, picture) => {
            if (picture) {
              const id = addPictureBullet(numberingCtxRef.current, picture)
              const at = listCard === null ? (listTarget?.ilvl ?? 0) : 0
              levels = levels.map((l, i) => (i === at ? { ...l, picBulletId: id } : l))
            } else if (listCard !== null) customizeLibraryCard('bullets', listCard, levels)
            withStepName('label:ribbonDefineNewBullet', () => applyDefinedList(levels, 'bullets'))
          }}
          onClose={() => setListDialog(null)}
        />
      )}
      {doc && listDialog === 'number' && (
        <DefineNumberFormatDialog
          ilvl={listCard === null ? (listTarget?.ilvl ?? 0) : 0}
          initial={listCard === null ? undefined : listLibrary('numbers')[listCard]?.[0]}
          onApply={(levels) => {
            if (listCard !== null) customizeLibraryCard('numbers', listCard, levels)
            withStepName('label:ribbonDefineNewNumber', () => applyDefinedList(levels, 'numbers'))
          }}
          onClose={() => setListDialog(null)}
        />
      )}
      {doc && listDialog === 'multi' && (
        <DefineMultilevelDialog
          styles={[...doc.parsed.styles.values()]}
          initial={listCard === null ? undefined : listLibrary('multi')[listCard]}
          onApply={(levels) => {
            if (listCard !== null) customizeLibraryCard('multi', listCard, levels)
            withStepName('label:ribbonDefineNewList', () => applyDefinedList(levels, 'multi'))
          }}
          onClose={() => setListDialog(null)}
        />
      )}
      {doc && listDialog === 'style' && (
        <DefineMultilevelDialog
          styles={[]}
          takenStyleNames={[
            ...listStyles.map((s) => s.name.toLowerCase()),
            ...[...doc.parsed.styles.values()].map((s) => s.name.toLowerCase()),
          ]}
          onApply={(levels, name) => runCommand('list-style-add', JSON.stringify({ name, levels }))}
          onClose={() => setListDialog(null)}
        />
      )}
      {doc &&
        listDialog === 'styleModify' &&
        (() => {
          const style = listStyles.find((s) => s.styleId === modifiedListStyle)
          if (!style) return null
          const own = style.name.toLowerCase()
          return (
            <DefineMultilevelDialog
              key={style.styleId}
              styles={[]}
              initial={style.levels}
              modify={{
                name: style.labelKey ? t(style.labelKey) : (style.label ?? style.name),
                builtIn: !style.custom,
              }}
              takenStyleNames={[
                ...listStyles.map((s) => s.name.toLowerCase()),
                ...[...doc.parsed.styles.values()].map((s) => s.name.toLowerCase()),
              ].filter((name) => name !== own)}
              onApply={(levels, name) =>
                runCommand(
                  'list-style-modify',
                  JSON.stringify({ styleId: style.styleId, name, levels }),
                )
              }
              onClose={() => setListDialog(null)}
            />
          )
        })()}
      {doc && listDialog === 'value' && listTarget && (
        <SetNumberingValueDialog
          numFmt={listTarget.level?.numFmt ?? 'decimal'}
          lvlText={listTarget.level?.lvlText ?? '%1.'}
          currentValue={currentListValue(editor, listTarget.numId, listTarget.ilvl)}
          canContinue={hasPreviousList(editor, listTarget.numId)}
          onApply={namedApply('ribbonSetNumberingValue', (mode, value) => {
            setNumberingValueImpl(numberingCtxRef.current, { mode, value })
            setListDialog(null)
            editor?.commands.focus()
          })}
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
          onApply={namedApply('ribbonAdjustListIndents', (patch) => {
            editListLevelImpl(numberingCtxRef.current, patch)
            setListDialog(null)
            editor?.commands.focus()
          })}
          onClose={() => setListDialog(null)}
        />
      )}

      {doc && showFootnoteDialog && (
        <FootnoteDialog
          settings={{
            footnote: activeNoteProps('footnote'),
            endnote: activeNoteProps('endnote'),
          }}
          columns={(() => {
            const at = noteSectionAtCaret()
            // the last section is written from its own state
            const own = (at === sections.length - 1 && section) || sections[at]?.settings
            return (own || section)?.footnoteColumns ?? null
          })()}
          columnsFixed={(compatibilityMode ?? 0) < 15}
          multiSection={sections.length > 1}
          counts={{ footnote: footnotes.length, endnote: endnotes.length }}
          onApply={(next, scope, columns) => {
            setShowFootnoteDialog(false)
            armPageSetupUndo()
            applyNoteSettings(next, scope, columns)
          }}
          onInsert={(kind, customMark) => {
            setShowFootnoteDialog(false)
            // the settings just applied wait for the note: one undo step with it
            if (pageSetupUndoRef.current) pageSetupUndoRef.current.held = 'note'
            setNotePrompt(customMark ? { kind, customMark } : { kind })
          }}
          onConvert={(mode) => convertNotesImpl(reviewCtxRef.current, mode)}
          onClose={() => {
            setShowFootnoteDialog(false)
            editor?.commands.focus()
          }}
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

      {doc && showPagePreview && section && (
        <PaginationPreview
          section={section}
          canvasTop={canvasTop}
          layout={layoutNow}
          layoutRev={layoutRev}
          sections={sections}
          mirrorMargins={mirrorMargins}
          delSectBreaks={delSectBreaks}
          hfParts={hfParsed?.hfParts ?? {}}
          legacyBands={legacyBands}
          colMode={viewMode === 'print' ? colMode : 'none'}
          hf={{
            header: hfPhantom ? hfWithPhantom(header, hfPhantom, hfParsed?.headerImages) : header,
            footer: hfPhantom ? hfFooterLine(footer, hfPhantom) : footer,
            ...hfVariants,
            ...(hfPhantom
              ? {
                  footerFirst: hfFooterLine(hfVariants.footerFirst, hfPhantom),
                  footerEven: hfFooterLine(hfVariants.footerEven, hfPhantom),
                  headerFirst: hfWithPhantom(
                    hfVariants.headerFirst,
                    hfPhantom,
                    hfParsed?.headerFirst?.images,
                  ),
                  headerEven: hfWithPhantom(
                    hfVariants.headerEven,
                    hfPhantom,
                    hfParsed?.headerEven?.images,
                  ),
                }
              : {}),
            titlePg,
            evenOddHf,
            images: {
              header: hfParsed?.headerImages ?? undefined,
              footer: hfParsed?.footerImages ?? undefined,
              headerFirst: hfParsed?.headerFirst?.images,
              footerFirst: hfParsed?.footerFirst?.images,
              headerEven: hfParsed?.headerEven?.images,
              footerEven: hfParsed?.footerEven?.images,
            },
          }}
          watermarkDirty={watermarkDirty}
          pendingWatermark={pendingWatermarkImage}
          blockMetaOf={blockMetaOf}
          noteColumnsOf={hasNoteColumns ? noteColumnsOf : undefined}
          footnotesBeneathText={noteSettings.footnote.pos === 'beneathText'}
          endnoteItems={endnoteItems}
          resolveHf={(secs, si, kind, variant) =>
            hfLayoutResolved(
              kind,
              resolveHf({ ...hfState, sections: secs }, si, kind, variant),
              hfPhantom,
            )
          }
          comments={commentsUi.cards ? comments : []}
          anchorBlocks={doc.parsed.blocks}
          revisionView={balloonsActive && balloonMode !== 'inline' ? editor?.view : null}
          balloonKinds={balloonRevKinds(balloonMode)}
          clearPageGaps={() => {
            // column-layout decorations stay: the preview measures with the block widths
            // (line boxes must keep column wrapping); transforms are neutralized by its
            // measuring-columns state. Row-fill heights stay too: a split declared-height
            // row keeps its stretched height as real layout for the preview measure.
            if (editor) {
              setPageGaps(editor.view, [])
              syncNestedTableGaps(editor.view, [])
            }
            const wrap = document.querySelector('.editor-scroll .page-wrap')
            if (wrap) {
              syncCutOverlays(wrap as HTMLElement, [], 1)
              syncPageBorders(wrap as HTMLElement, null, 1)
              syncLineNumbers(wrap as HTMLElement, wrap as HTMLElement, [], [], 1)
              syncColumnRules(wrap as HTMLElement, wrap as HTMLElement, [], [], 1)
              syncPageSheets(wrap as HTMLElement, 1, null)
              publishPageBoxes(null)
              clearMarginAnnotations(wrap as HTMLElement)
              clearFloatShifts(wrap as HTMLElement)
            }
          }}
          onExportPdf={() => void exportPdf()}
          onClose={() => {
            if (!exportLocksPreview) setShowPagePreview(false)
          }}
          suppressEscape={showPrintDialog || exportLocksPreview}
          behindPrintDialog={showPrintDialog}
        />
      )}

      {doc && showPrintDialog && (
        <PrintDialog editor={editor} onClose={closePrintDialog} setStatus={setStatus} />
      )}

      {showSpelling && doc && editor && (
        <SpellingDialog
          editor={editor}
          stories={proofStories}
          grammarAt={spellingGrammarAt}
          onClose={() => setShowSpelling(false)}
        />
      )}

      {stats && (
        <WordCountDialog stats={stats.body} notes={stats.notes} onClose={() => setStats(null)} />
      )}

      {showAutoCorrect && editor && (
        <AutoCorrectDialog
          onClose={() => setShowAutoCorrect(false)}
          selection={selectionClip(editor)}
          autoText={{
            entries: [...autoTextList, ...docAutoText],
            documentName: docAutoText.length > 0 ? (doc?.fileName ?? '') : null,
            suggestedName: selectionSnippet(editor),
            onAdd: (name) => {
              saveAutoText(editor, name)
              setAutoTextList(autoTextEntries())
            },
            onInsert: (entry) => {
              setShowAutoCorrect(false)
              insertAnyAutoText(entry)
            },
            onDelete: (name) => {
              deleteAutoText(name)
              setAutoTextList(autoTextEntries())
            },
          }}
        />
      )}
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
          // w:formProt counts only under a forms protection: a new one starts with every section in
          sectionsProtected={sections.map(
            (s) => editRestriction !== 'forms' || s.settings.formProt !== false,
          )}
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
        <ModalBackdrop onClose={() => setPgNumModal(null)}>
          <div
            className="modal pgnum-dialog dlg pg-dlg pg-one"
            role="dialog"
            aria-label={t('appPageNumFormatTitle')}
          >
            <h2>{t('appPageNumFormatTitle')}</h2>
            <div className="dlg-body">
              <div className="dlg-panel">
                <section className="dlg-group">
                  <div className="dlg-grid">
                    <label className="pgnum-row dlg-field">
                      <span className="dlg-label">{t('appNumberFormat')}</span>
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
                          { value: 'chineseCounting', label: '\u4e00, \u4e8c, \u4e09, …' },
                        ]}
                        onPick={(v) => setPgNumModal({ ...pgNumModal, fmt: v })}
                      />
                    </label>
                    <label className="pgnum-check dlg-check">
                      <input
                        type="checkbox"
                        name="pgnum-chapter"
                        checked={pgNumModal.chapStyle !== ''}
                        onChange={(e) =>
                          setPgNumModal({ ...pgNumModal, chapStyle: e.target.checked ? '1' : '' })
                        }
                      />
                      {t('appPgNumIncludeChapter')}
                    </label>
                    <label
                      className={`pgnum-row pgnum-sub dlg-field${pgNumModal.chapStyle ? '' : ' disabled'}`}
                    >
                      <span className="dlg-label">{t('appPgNumChapterStyle')}</span>
                      <select
                        name="pgnum-chapter-style"
                        disabled={!pgNumModal.chapStyle}
                        value={pgNumModal.chapStyle || '1'}
                        onChange={(e) =>
                          setPgNumModal({ ...pgNumModal, chapStyle: e.target.value })
                        }
                      >
                        {[1, 2, 3, 4, 5, 6, 7, 8, 9].map((level) => (
                          <option key={level} value={level}>
                            {t('ribbonStyleHeadingN', { n: level })}
                          </option>
                        ))}
                      </select>
                    </label>
                    <label
                      className={`pgnum-row pgnum-sub dlg-field${pgNumModal.chapStyle ? '' : ' disabled'}`}
                    >
                      <span className="dlg-label">{t('appPgNumSeparator')}</span>
                      <select
                        name="pgnum-chapter-sep"
                        disabled={!pgNumModal.chapStyle}
                        value={pgNumModal.chapSep}
                        onChange={(e) => setPgNumModal({ ...pgNumModal, chapSep: e.target.value })}
                      >
                        <option value="hyphen">-</option>
                        <option value="period">.</option>
                        <option value="colon">:</option>
                        <option value="emDash">—</option>
                        <option value="enDash">–</option>
                      </select>
                    </label>
                  </div>
                </section>
                <section className="dlg-group">
                  <h3 className="pgnum-title">{t('appPgNumbering')}</h3>
                  <label className="pgnum-check dlg-check">
                    <input
                      type="radio"
                      name="pgnum-restart"
                      checked={!pgNumModal.restart}
                      onChange={() => setPgNumModal({ ...pgNumModal, restart: false })}
                    />
                    {t('appContinueFromPrev')}
                  </label>
                  <div className="pgnum-row dlg-grid">
                    <label className="pgnum-check dlg-check">
                      <input
                        type="radio"
                        name="pgnum-restart"
                        checked={pgNumModal.restart}
                        onChange={() => setPgNumModal({ ...pgNumModal, restart: true })}
                      />
                      {t('appStartAt')}
                    </label>
                    <NumberSpin>
                      <input
                        type="number"
                        min={0}
                        aria-label={t('appStartAt')}
                        value={pgNumModal.start}
                        onChange={(e) =>
                          setPgNumModal({ ...pgNumModal, start: e.target.value, restart: true })
                        }
                      />
                    </NumberSpin>
                  </div>
                  {sections.length > 1 && (
                    <p className="pgnum-hint">
                      {t('appPgNumSectionN', {
                        n: Math.min(activeSection, sections.length - 1) + 1,
                      })}
                    </p>
                  )}
                </section>
              </div>
            </div>
            <div className="modal-actions">
              <button onClick={() => setPgNumModal(null)}>{t('appCancel')}</button>
              <button className="btn-primary" onClick={applyPgNumFormat}>
                {t('appOk')}
              </button>
            </div>
          </div>
        </ModalBackdrop>
      )}
    </div>
  )
}
