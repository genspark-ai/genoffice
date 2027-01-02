import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import type {
  GroupRenderNode,
  RenderNode,
  RenderSlide,
  ShapeRenderNode,
  ChartRenderNode,
  PictureRenderNode,
  TableRenderNode,
} from '@genoffice/pptx-render'
import { handleSlidesControl, type ControlRequest } from './control'
import { showRemote } from './show-remote'
import type {
  AiSettings,
  AnimEffectKind,
  AnimationItem,
  EditGroupMemberOp,
  AttachmentMeta,
  EditChartOp,
  EditParagraph,
  EditStrokeOp,
  EditTableStyleOp,
  GetLayoutsResult,
  GradientFillSpec,
  SchemeFillSpec,
  InsertKind,
  LinkTargetOp,
  MasterPartItem,
  MasterViewKind,
  NotesPageFrames,
  NotesPageText,
  PasteSlideMode,
  ReuseSource,
  SectionInfo,
  ShowSetup,
  DeckPropertiesInfo,
  PictureFormatPatch,
  SetEffectsPatch,
  ElementTarget,
  SlideComment,
  SlideObjectRow,
  TransitionInfo,
  TransitionKind,
  TransitionVariant,
} from '../shared/ipc'
import { baseName } from '../shared/base-name'
import { mergeBroadcastUpdate, mergeSlideUpdate, setDeckRefresh } from '../shared/slide-update'
import {
  SlideCanvas,
  selectionChromeColor,
  type SlideCanvasHandle,
  type SnapOptions,
} from './SlideCanvas'
import { tableCellOverlayBox } from './table-hit'
import { ZOOM_PREVIEW_EVENT } from './zoom-preview'
import { ZOOM_MAX, ZOOM_MIN, clampZoom, nextPreset, notchStep, prevPreset } from './zoom-steps'
import type { DrawRect } from './draw-shape'
import { paragraphsBlank } from './textbox-insert'
import { SlideThumb } from './SlideThumb'
import { GUIDE_STEP_EMU, NO_INHERITED_GUIDES, gridDrawStep, useGridGuides } from './use-grid-guides'
import { GuideLines } from './components/GuideLines'
import { outlineOf } from './outline'
import { effectiveAlignTarget, type AlignTarget, type ArrangeState } from './commands/arrange-menu'
import { GridOptionsDialog } from './components/GridOptionsDialog'
import {
  AutoCorrectDialog,
  fileMoveError,
  LanguageDialog,
  PropertiesDialog,
  ReadOnlyPrompt,
  RenameDialog,
  TemplateGalleryDialog,
  TranslateDialog,
} from './components/FileToolsDialogs'
import {
  autocorrectExceptions,
  autocorrectPrefs,
  replaceEntries,
  setAutocorrectExceptions,
  setAutocorrectPrefs,
  setReplaceEntries,
} from './autocorrect'
import { useFieldAutocorrect } from './autocorrect-field'
import { matchCase } from './thesaurus'
import { ThesaurusPane } from './components/ThesaurusPane'
import { ReorderObjectsView } from './components/ReorderObjectsView'
import { mergeLayerOrder } from './reorder-view'
import { useVisibleThumbs } from './use-visible-thumbs'
import { MasterView, masterFitWidth, type MasterGuideActions } from './MasterView'
import type { InheritedGuides, ShapeKey } from '../shared/ipc'
import type { HandoutPick } from '../shared/handout-page'
import {
  TextEditOverlay,
  firstFontFamily,
  insertAtEditSelection,
  editSelectionText,
  extractParagraphs,
  lookupWordAtSelection,
  liveAlign,
  markSelectionColorScheme,
  liveBulletChar,
  liveRtl,
  restoreEditSelection,
  saveEditSelection,
} from './TextEditOverlay'
import { CropOverlay } from './CropOverlay'
import { createImageLoader } from './image-loader'
import { runHeadlessPdfExport } from './headless-export'
import { syncPrivateFonts } from './doc-fonts'
import { toPickerHex } from './color-input'
import { InkOverlay } from './InkOverlay'
import { ActionSettingsDialog } from './components/ActionSettingsDialog'
import { KeepTimingsDialog } from './components/KeepTimingsDialog'
import { InsertObjectDialog } from './components/InsertObjectDialog'
import { RecordAudioDialog } from './components/RecordAudioDialog'
import { ScreenshotDialog } from './components/ScreenshotDialog'
import { inkNodesOf, isInkNode, type InkPoint, type InkStroke, type InkTool } from './ink'
import type { EraserKind } from './ink-erase'
import { loadInkPresets, saveInkPresets, type InkPreset } from './ink-presets'
import type { SlideThemePreset } from './themes'
import { Ribbon, TRANSLATE_TARGETS, type FormatCmd, type SlidesViewMode } from './components/Ribbon'
import { liveTextFmt, sameTextFmt, type TextFmtState } from './text-fmt-state'
import {
  contextElementTypeForNode,
  isDiagramNode,
  isShapeNode,
  contextElementTypeForNodes,
  type ContextElementType,
  type ContextTab,
  type ContextTabRequest,
} from './components/context-tabs'
import { MorphStage, morphOption } from './components/MorphStage'
import { SlideShowView } from './components/SlideShowView'
import type { NarrationTake } from './narration/use-recording'
import { WordGlyph } from '@genoffice/ui/word-glyph'
import { GALLERY_SMALL_GLYPHS } from './components/slides-gallery-glyphs'
import { Fl, Sg } from './components/ribbon-glyphs'
import { PresenterView } from './components/PresenterView'
import { CustomShowDialog } from './components/CustomShowDialog'
import { PrintDialog } from './components/PrintDialog'
import { ExportVideoDialog } from './components/ExportVideoDialog'
import { NarrationDialog, type NarrationDialogMode } from './components/NarrationDialog'
import { NarrationPane } from './components/NarrationPane'
import { FilmDialog } from './components/FilmDialog'
import type { Film } from './film/generate'
import { forgetNarrationPlan } from './narration/generate'
import { forgetVideoQuestions } from './narration/questions'
import { useNarration } from './narration/use-narration'
import { isModalOpen, openFindPanel } from './modal-open'
import { createIdRenewal } from './renewed-ids'
import { FindReplaceDialog } from './components/FindReplaceDialog'
import { formatClock, fromStoredShows, type CustomShow, type ShowSeqState } from './slideshow-utils'
import { ContextMenu } from './components/ContextMenu'
import { ShapeGalleryPopover } from './components/ShapeGalleryPopover'
import { PasteOptionsFloater } from './components/PasteOptionsFloater'
import {
  AiAskPopover,
  AiAskTrigger,
  type AnchorRect,
  type AskTarget,
} from './components/AiAskPopover'
import {
  anchorId,
  buildSelectionInstruction,
  describeNode,
  EDIT_QUEUE_MAX,
  resolveQueueItem,
  type EditQueueItem,
} from './ai/edit-queue'
import { FormatBackgroundPane, type BgPaneOp } from './components/FormatBackgroundPane'
import { FormatPane } from './components/FormatPane'
import { CommentsPane } from './components/CommentsPane'
import { SelectionPane } from './components/SelectionPane'
import { AnimationPane } from './components/AnimationPane'
import { AnimPreviewOverlay } from './components/AnimatedSlide'
import {
  EquationDialog,
  HeaderFooterDialog,
  LinkDialog,
  TableInsertDialog,
} from './components/InsertDialogs'
import { confirmAiRewrite } from './ai-rewrite-ack'
import {
  canEditDeck,
  canPaintAnimation,
  checkedMenuCommands,
  disabledMenuCommands,
  runMenuCommand,
  runRibbonCommand,
  type CommandHost,
} from './commands/menu-commands'
import { isCommandId } from '../shared/commands'
import { RedactDialog } from './components/RedactDialog'
import { ZoomDialog } from './components/ZoomDialog'
import { PasteSpecialDialog } from './components/PasteSpecialDialog'
import { AltTextDialog, CompressPicturesDialog } from './components/RibbonPictureMenus'
import { SlideSizeDialog } from './components/SlideSizeDialog'
import { NotesPageView } from './components/NotesPageView'
import { SetUpShowDialog } from './components/SetUpShowDialog'
import type { ShowInk } from './show-ink'
import type { LinkedShow } from './linked-show'
import { fitViewport } from './view-zoom'
import { ViewZoomDialog } from './components/ViewZoomDialog'
import { ThemeColorsDialog } from './components/ThemeColorsDialog'
import { variantsFor, type ThemeScheme } from './theme-variants'
import { SymbolDialog } from './components/SymbolDialog'
import { ReplaceFontsDialog } from './components/ReplaceFontsDialog'
import {
  CellMarginsDialog,
  ColumnsDialog,
  SplitCellsDialog,
  FontDialog,
  ParagraphDialog,
  type CellTextLayoutChange,
  type CellTextLayoutValues,
} from './components/TextDialogs'
import {
  applyColumns,
  applyFontPatch,
  applyParagraphPatch,
  applyProofingScope,
  columnTargets,
  readColumns,
  readFontValues,
  readParagraphValues,
  readProofingScopes,
  type ColumnsValues,
  type FontDialogValues,
  type ParagraphDialogValues,
} from './text-dialogs'
import { applyTextAnchor, applyTextDirection, readTextBody } from './text-direction'
import { convertSource } from './smartart-convert'
import { SmartArtTextPane } from './components/SmartArtTextPane'
import { diagramOf, smartArtEdit, smartArtInlineTarget, type SmartArtPick } from './smartart-design'
import { SmartArtInlineEdit, type SmartArtInlineTarget } from './components/SmartArtInlineEdit'
import { fillSmartArtPicture } from './smartart-picture'
import { ReuseSlidesPane } from './components/ReuseSlidesPane'
import { collectSlideImageUrls } from './slide-image-urls'
import * as reuseSlides from './reuse-slides'
import { defaultNewSlideSize } from './slide-size'
import { defaultNewGrid } from './use-grid-guides'
import { CutoutDialog } from './components/CutoutDialog'
import {
  createWheelPager,
  createZoomWheelClassifier,
  useAutoSavePref,
  type AiScopeQuoteData,
  type WordArtPreset,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  useAiSidebarEnabled,
  ImageViewer,
  ColorPickerThemeContext,
  type ThemeColorPick,
  type ThemePaletteCell,
} from '@genoffice/ui'
import type { ChartPresetDef, IconDef, SmartArtDef } from './insert-presets'
import { ToastHost } from './components/toast'
import { showToast } from './components/toast-bus'
import { t, useI18n } from './i18n/locale'
import { transitionPlay, type TransitionPlay } from './transition-options'
import { TransitionCanvas, type StageShot } from './components/TransitionCanvas'
import { WHOLE_PAGE } from './video-export/transitions'
import { AiPanel } from './ai/AiPanel'
import type { PageDraft } from './ai/page-draft'
import { ChartDataDialog } from './components/ChartDataDialog'
import { readsColumnsByPosition } from './components/ChartTypeDialog'
import type { BrushFormat } from './format-brush'
import { isTextUndoTarget, shouldRouteHistoryToDeck } from './undo-routing'
import type {
  ActionCtx,
  CropTargetState,
  CtxMenuState,
  CutoutTargetState,
  EditingCellState,
  EditCaret,
  EditSelection,
  EditingState,
  HfDialogState,
  ActionDialogState,
  LinkDialogState,
  RedactDialogState,
  PresenterState,
  SlideShowState,
  EditPointsState,
  UngroupedSet,
  FormatSection,
} from './action-context'
import { canEditPoints, type PathCmd } from './edit-points'
import { createPreviewTracker, type EditPointsCommit } from './edit-points-actions'
import { FIT_WIDTH } from './app-constants'
import { StageRuler } from './components/StageRuler'
import { formatRulerValue, type RulerUnit } from './ruler-ticks'
import { useMeasurementUnit } from './measurement-unit'
import {
  afterActiveEdit,
  editCommitted,
  flushActiveEdit,
  forgetWayBack,
  historyInEdit,
  holdHistoryStep,
  trackInlineCommit,
} from './active-edit'
import * as fileActions from './file-actions'
import { restoreHistorySelection } from './history-selection'
import * as clipboardActions from './clipboard-actions'
import * as insertActions from './insert-actions'
import * as model3dActions from './model3d/actions'
import { Model3dTurnHandle } from './model3d/Model3dTurnHandle'
import type { Model3dRotation } from '@genoffice/pptx-engine/model3d'
import { bytesToBase64 } from './insert-actions'
import { classifyDroppedFile, fileExt } from '../shared/media-kinds'
import * as animationActions from './animation-actions'
import type { AnimSequence } from './animation-actions'
import { canvasMotionPathsOf, type PathDrawKind } from './motion-path-edit'
import * as showActions from './show-actions'
import * as slideActions from './slide-actions'
import * as zoomActions from './zoom-actions'
import { groupSections, sectionOfSlide } from './section-groups'
import * as pictureEditActions from './picture-edit-actions'
import * as pictureFormatActions from './picture-format-actions'
import { TransparentColorOverlay } from './TransparentColorOverlay'
import { naturalSize, resetSize } from './picture-presets'
import * as redactActions from './redact-actions'
import * as arrangeActions from './arrange-actions'
import { applyStylePreview, type StylePreview } from './style-preview'
import * as tableActions from './table-actions'
import { canMergeRange, cellsInRange, wholeTable, type TableRange } from './table-range'
import { pickTakesFill, recolorPickOp, type ChartSelection } from './chart-pick'
import { chartSchemeKey, pictureStyleKey, readTextMarks } from './menu-marks'
import * as styleActions from './style-actions'
import * as effectsActions from './effects-actions'
import { accentColors } from './effect-presets'
import { selectionTargets, takesEffects } from './selection-targets'
import {
  findMember,
  findOnSlide,
  leafMembers,
  memberCorners,
  memberOnSlide,
  memberSlideBox,
} from './group-members'
import { handleGlobalKeydown, inEditorOverlay, slideRailHasFocus } from './keyboard-actions'
import { pasteFormats, type PasteFormat } from './paste-special'
import { clickSelection, currentAfterHistory, normalizeSelection } from '../shared/slide-selection'
import {
  notesBaselineAfterFlush,
  notesDraftIndex,
  notesLoadedFor,
  retargetNotesDraft,
  startNotesDraft,
  type LoadedNotes,
  type NotesDraft,
} from '../shared/notes-draft'
import { useEscOverlay, useEscOverlayOpen } from './esc-overlay'
import { notesMathOf } from './notes-math'
import { NotesText } from './components/NotesText'
import type { NotesMath } from '../shared/notes-math'
import { buildCtxItems } from './context-menu-items'
import { isMac, nextSelection } from './platform-modifiers'
import * as placeholderNav from './placeholder-nav'

const AUTO_PREVIEW_KEY = 'ai-slides-anim-autopreview'

/** Resizable thumbnail sidebar: drag the right edge; width persisted, clamped to a sane range */
const THUMBS_W_KEY = 'ai-slides-thumbs-width'
const THUMBS_W_DEFAULT = 120
const THUMBS_W_MIN = 110

function clampThumbsW(w: number): number {
  return Math.min(Math.max(w, THUMBS_W_MIN), Math.min(400, Math.round(window.innerWidth * 0.4)))
}

function loadThumbsW(): number {
  const saved = Number(localStorage.getItem(THUMBS_W_KEY))
  return Number.isFinite(saved) && saved > 0 ? clampThumbsW(saved) : THUMBS_W_DEFAULT
}

/** Collect fonts/sizes (pt) of all text runs in a node (including group children, table cells) for ribbon display.
 * fontSizePx includes viewport scale and autofit fontScale; divide them out to get pt. */
/** a run's on/off character formats, for the ribbon's pressed B / I / U / ab / x² / x₂ */
type RunFmt = {
  bold: boolean
  italic: boolean
  underline: boolean
  strike: boolean
  baseline: number
}

function collectFontRuns(
  node: RenderNode,
  scale: number,
  out: Array<{ family: string; sizePt: number; fmt?: RunFmt }>,
) {
  const pushLayout = (text?: {
    lines: Array<{
      runs: Array<{
        fontFamily: string
        srcFontFamily?: string
        fontSizePx: number
        bold?: boolean
        italic?: boolean
        underline?: boolean
        strike?: boolean
        baselinePct?: number
        text?: string
        isBullet?: boolean
      }>
    }>
    fontScale?: number
  }) => {
    const norm = scale * (text?.fontScale ?? 1) || 1
    for (const line of text?.lines ?? [])
      for (const run of line.runs)
        out.push({
          // Prefer the model's font name: fontFamily may be a missing-font substitution product
          // (DengXian on mac shows Arial otherwise, even though the file says DengXian)
          family: run.srcFontFamily ?? run.fontFamily,
          sizePt: Math.round((((run.fontSizePx / norm) * 72) / 96) * 2) / 2,
          // a bullet glyph is laid out upright and unmarked whatever its text
          // carries: it has no say in whether I / U / ab show pressed
          ...(run.isBullet
            ? {}
            : {
                fmt: {
                  bold: !!run.bold,
                  italic: !!run.italic,
                  underline: !!run.underline,
                  strike: !!run.strike,
                  baseline: run.baselinePct ?? 0,
                },
              }),
        })
  }
  if (node.type === 'shape' || node.type === 'text') pushLayout(node.text)
  else if (node.type === 'table') for (const cell of node.cells) pushLayout(cell.text)
  else if (node.type === 'group')
    for (const child of node.children) collectFontRuns(child, scale, out)
}

/** Per-paragraph bullet chars of one laid-out text body for the ribbon bullet gallery: '' for a
 * paragraph with no bullet, '#img' for a picture bullet, '#num:<scheme>' for numbered. Lines group into
 * paragraphs on paraStart so wrap continuations don't count. */
function collectBodyBulletChars(
  text:
    | {
        lines: Array<{
          runs: Array<{ text: string; isBullet?: boolean; image?: string; numType?: string }>
          paraStart?: boolean
        }>
      }
    | undefined,
  out: Set<string>,
) {
  if (!text) return
  if (!text.lines.length) {
    out.add('')
    return
  }
  for (let i = 0; i < text.lines.length;) {
    let j = i + 1
    while (j < text.lines.length && !text.lines[j]!.paraStart) j++
    const bullet = text.lines
      .slice(i, j)
      .flatMap((l) => l.runs)
      .find((r) => r.isBullet)
    out.add(
      bullet
        ? bullet.image
          ? '#img'
          : bullet.numType
            ? `#num:${bullet.numType}`
            : bullet.text.trim()
        : '',
    )
    i = j
  }
}

/** Same collection across a node's text bodies (group children, all table cells). */
function collectBulletChars(node: RenderNode, out: Set<string>) {
  if (node.type === 'shape' || node.type === 'text') collectBodyBulletChars(node.text, out)
  else if (node.type === 'table')
    for (const cell of node.cells) collectBodyBulletChars(cell.text, out)
  else if (node.type === 'group') for (const child of node.children) collectBulletChars(child, out)
}

type ParaAlign = 'left' | 'center' | 'right' | 'justify'

/** Per-paragraph alignment of one laid-out text body: layout stamps `align` on every line
 * of a paragraph only when explicit, so an unset line reads as 'left' (the engine default —
 * some alignment is always current). Only paragraph-start lines count (wrap continuations
 * repeat the same value). */
function collectBodyAligns(
  text: { lines: Array<{ align?: ParaAlign; paraStart?: boolean }> } | undefined,
  out: Set<ParaAlign>,
) {
  if (!text) return
  if (!text.lines.length) {
    out.add('left')
    return
  }
  for (const line of text.lines) if (line.paraStart) out.add(line.align ?? 'left')
}

/** Same collection across a node's text bodies (group children, all table cells). */
function collectAligns(node: RenderNode, out: Set<ParaAlign>) {
  if (node.type === 'shape' || node.type === 'text') collectBodyAligns(node.text, out)
  else if (node.type === 'table') for (const cell of node.cells) collectBodyAligns(cell.text, out)
  else if (node.type === 'group') for (const child of node.children) collectAligns(child, out)
}

function collectBodyRtls(
  text: { lines: Array<{ rtl?: boolean; paraStart?: boolean }> } | undefined,
  out: Set<boolean>,
) {
  if (!text) return
  if (!text.lines.length) {
    out.add(false)
    return
  }
  for (const line of text.lines) if (line.paraStart) out.add(line.rtl === true)
}

/** Effective paragraph base direction across a node's text bodies (mirrors collectAligns). */
function collectRtls(node: RenderNode, out: Set<boolean>) {
  if (node.type === 'shape' || node.type === 'text') collectBodyRtls(node.text, out)
  else if (node.type === 'table') for (const cell of node.cells) collectBodyRtls(cell.text, out)
  else if (node.type === 'group') for (const child of node.children) collectRtls(child, out)
}

/** Same box a SlideThumb Stage would occupy, so an unmounted thumbnail keeps the list's scroll geometry */
function thumbBox(slide: RenderSlide, width: number) {
  return { width, height: (slide.heightPx * width) / slide.widthPx }
}

export function App() {
  const { lang } = useI18n()
  const [slides, setSlides] = useState<RenderSlide[]>([])
  // Layouts may reference Office-private fonts (resolved in main); register them as FontFaces
  useEffect(() => {
    if (slides.length) void syncPrivateFonts()
  }, [slides])
  const [path, setPath] = useState<string | null>(null)
  // Deck references catalog fonts that are missing locally → one-click download banner
  const [missingFonts, setMissingFonts] = useState<string[]>([])
  const [fontBannerBusy, setFontBannerBusy] = useState(false)
  const missingFontsDismissed = useRef(false)
  const refreshMissingFonts = useCallback(() => {
    if (missingFontsDismissed.current) return
    window.slidesApi
      .fontMissing?.()
      .then((m) => setMissingFonts(m ?? []))
      .catch(() => {})
  }, [])
  const hasSlides = slides.length > 0
  useEffect(() => {
    missingFontsDismissed.current = false
    if (hasSlides) refreshMissingFonts()
  }, [path, hasSlides, refreshMissingFonts])
  // Font store changed (download / local install): re-register FontFaces, refresh the banner
  useEffect(
    () =>
      window.slidesApi.onFontsChanged?.(() => {
        void syncPrivateFonts()
        refreshMissingFonts()
      }),
    [refreshMissingFonts],
  )
  const downloadMissingFonts = useCallback(async () => {
    setFontBannerBusy(true)
    try {
      for (const f of missingFonts) await window.slidesApi.fontDownload?.(f)
    } finally {
      setFontBannerBusy(false)
      refreshMissingFonts()
    }
  }, [missingFonts, refreshMissingFonts])
  /** AiPanel reset key: incremented only on applyOpen (open/new file), not on draft path updates */
  const [aiPanelKey, setAiPanelKey] = useState(0)
  /** Theme body default font (fallback for the font box when the selection has no text element) */
  const [defaultFont, setDefaultFont] = useState<string | null>(null)
  const [current, setCurrent] = useState(0)
  const [slideSelRaw, setSelectedSlides] = useState<number[]>([0])
  const [selectedIds, setSelectedIds] = useState<string[]>([])
  /** Group being edited from inside (double-click to enter, click outside/Esc to exit); the selection may contain its children */
  const [enteredGroupId, setEnteredGroupId] = useState<string | null>(null)
  const [ungroupedSets, setUngroupedSets] = useState<UngroupedSet[]>([])
  const [contextTabRequest, setContextTabRequest] = useState<ContextTabRequest | null>(null)
  const openContextTab = useCallback(
    (tab: ContextTab) => setContextTabRequest((prev) => ({ tab, seq: (prev?.seq ?? 0) + 1 })),
    [],
  )
  const [editing, setEditing] = useState<EditingState | null>(null)
  const [editingCell, setEditingCell] = useState<EditingCellState | null>(null)
  const [tableRangeRaw, setTableRange] = useState<TableRange | null>(null)
  const [chartPickRaw, setChartPick] = useState<ChartSelection | null>(null)
  const [smartArtPickRaw, setSmartArtPick] = useState<SmartArtPick | null>(null)
  const [smartArtPaneOpen, setSmartArtPaneOpen] = useState(false)
  const [smartArtInline, setSmartArtInline] = useState<
    (SmartArtInlineTarget & { slideIndex: number }) | null
  >(null)
  // asked once, of the pane of one diagram: that pane puts the caret there and clears it
  const [smartArtFocus, setSmartArtFocus] = useState<{ key: string; path: number[] } | null>(null)
  /** Element-scoped AI edits waiting to be submitted (session-only, see the queue helpers below) */
  const [editQueue, setEditQueue] = useState<EditQueueItem[]>([])
  const [pageDraft, setPageDraft] = useState<PageDraft | null>(null)
  // Armed shape draw mode (ribbon gallery pick); null = normal selection behavior
  const [drawKind, setDrawKind] = useState<InsertKind | null>(null)
  /** Latest-state bundle for the extracted action modules; refreshed every render (see action-context.ts). */
  const ctxRef = useRef<ActionCtx>(null as unknown as ActionCtx)
  const [zoom, setZoom] = useState(1)
  /** unscaled layout size of .stage-scale — its transform-scaled visual size is
   * scaleBox * zoom, which the wrapper zoom-box adopts so scrolling can reach it all */
  const stageScaleRef = useRef<HTMLDivElement | null>(null)
  const stageRelRef = useRef<HTMLDivElement | null>(null)
  const zoomBoxRef = useRef<HTMLDivElement | null>(null)
  const [scaleBox, setScaleBox] = useState<{ w: number; h: number } | null>(null)
  const [dirty, setDirty] = useState(false)
  const [status, setStatus] = useState('')
  // Status messages auto-dismiss after 4s: operation feedback needs only a brief showing; persistent info (page number/file name) lives on the left and in the title bar
  useEffect(() => {
    if (!status) return
    const t = window.setTimeout(() => setStatus(''), 4000)
    return () => window.clearTimeout(t)
  }, [status])
  const [showThumbs, setShowThumbs] = useState(true)
  // ── Thumbnail sidebar width (drag the divider to resize; persisted) ─────────
  const [thumbsW, setThumbsW] = useState(loadThumbsW)
  const thumbsListRef = useRef<HTMLDivElement | null>(null)
  // Re-clamp when the window shrinks (max is 40% of the window), like the AI panel
  useEffect(() => {
    const onResize = () => setThumbsW((w) => clampThumbsW(w))
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])
  /** Drag to resize: width state follows the pointer (rAF-throttled so the Konva
   * thumbnails re-render at most once per frame); persisted on release. */
  const startThumbsResize = (e: React.PointerEvent<HTMLDivElement>) => {
    e.preventDefault()
    const list = thumbsListRef.current
    if (!list) return
    const left = list.getBoundingClientRect().left
    document.body.style.cursor = 'col-resize'
    document.body.style.userSelect = 'none'
    let w = thumbsW
    let raf = 0
    const onMove = (ev: PointerEvent) => {
      w = clampThumbsW(ev.clientX - left)
      if (!raf)
        raf = requestAnimationFrame(() => {
          raf = 0
          setThumbsW(w)
        })
    }
    const onUp = () => {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerup', onUp)
      if (raf) cancelAnimationFrame(raf)
      document.body.style.cursor = ''
      document.body.style.userSelect = ''
      setThumbsW(w)
      localStorage.setItem(THUMBS_W_KEY, String(Math.round(w)))
    }
    window.addEventListener('pointermove', onMove)
    window.addEventListener('pointerup', onUp)
  }
  const [autoSave, setAutoSave] = useAutoSavePref('ai-slides-auto-save', window.slidesApi)
  useEffect(() => {
    window.slidesApi.setAutoSavePref?.(autoSave)
  }, [autoSave])
  const [showAi, setShowAi] = useState(() => aiPanelInitiallyOpen('ai-slides-show-ai'))
  // Settings › "show the AI sidebar" off hides the panel and its rail (Word's
  // Copilot-pane model): an explicit Ask-AI action still opens the panel for
  // this deck, and closing it returns to hidden. The dock stays mounted; the
  // hook closes it when the switch itself goes off.
  // the setting still closes the panel when turned off; collapsed, it leaves no rail either way
  useAiSidebarEnabled(setShowAi)
  const [showFormat, setShowFormat] = useState(false)
  const [showBgFormat, setShowBgFormat] = useState(false)
  const [aiSettings, setAiSettings] = useState<AiSettings | null>(null)
  const [aiPreset, setAiPreset] = useState<{
    text: string
    nonce: number
    autoRun?: boolean
    displayText?: string
    attachments?: AttachmentMeta[]
    slideShot?: boolean
  } | null>(null)
  const [_recent, setRecent] = useState<string[]>([])
  const consumePendingRef = useRef<ReturnType<typeof window.slidesApi.consumePendingOpen> | null>(
    null,
  )
  const bootHandledRef = useRef(false)
  const [images, setImages] = useState<Map<string, HTMLImageElement>>(new Map())
  const imageLoaderRef = useRef<ReturnType<typeof createImageLoader> | null>(null)
  const [hasClipboard, setHasClipboard] = useState(false)
  // The clipboard is app-wide (copies land from other windows) and external content counts too
  useEffect(() => {
    const probe = () => void window.slidesApi.clipboardProbe().then(setHasClipboard)
    probe()
    window.addEventListener('focus', probe)
    return () => window.removeEventListener('focus', probe)
  }, [])
  const [transition, setTransition] = useState<TransitionKind>('none')
  const [transInfo, setTransInfo] = useState<TransitionInfo>({
    kind: 'none',
    variant: null,
    durationMs: null,
    advanceOnClick: true,
    advanceMs: null,
  })
  // ── Animations tab: current page's animation list + pane/preview ─────────────
  const [animations, setAnimations] = useState<AnimationItem[]>([])
  const [showAnimPane, setShowAnimPane] = useState(false)
  // PowerPoint moves a path drawn for a shape to the shape's centre only once the document has shown its Animation Pane
  const animPaneShownRef = useRef(false)
  if (showAnimPane) animPaneShownRef.current = true
  /** Effect Options > Path > Edit Points is on for the picked path effect */
  const [pathEdit, setPathEdit] = useState<number | null>(null)
  /**
   * Path Animation > Custom: the path being drawn on the slide, for the selected objects or,
   * with `rows`, for the effects selected in the pane
   */
  const [pathDraw, setPathDraw] = useState<{
    sourceIds: string[]
    rows: number[] | null
    kind: PathDrawKind
    fromCentre: boolean
  } | null>(null)
  const [animTabOpen, setAnimTabOpen] = useState(false)
  const onRibbonTab = useCallback((tab: string) => {
    setAnimTabOpen(tab === 'animations')
    setNarrTabOpen(tab === 'narrate')
  }, [])
  /** Animation pane selection, the row the timing controls bind to last */
  const [selAnims, setSelAnims] = useState<number[]>([])
  const selAnim = selAnims.at(-1) ?? -1
  const setSelAnim = useCallback((value: React.SetStateAction<number>) => {
    setSelAnims((sel) => {
      const cur = sel.at(-1) ?? -1
      const next = typeof value === 'function' ? value(cur) : value
      return next === cur ? sel : next < 0 ? [] : [next]
    })
  }, [])
  /** Canvas animation preview (plays when nonce>0; re-entering +1) */
  const [animPreview, setAnimPreview] = useState(0)
  /** AutoPreview: the effect just applied, played on its objects */
  const [hoverAnim, setHoverAnim] = useState<{
    nonce: number
    items: AnimationItem[]
    applied?: boolean
  } | null>(null)
  const [inkTool, setInkTool] = useState<InkTool>('select')
  const [inkEraser, setInkEraser] = useState<EraserKind>('stroke')
  // Review > Hide Ink: a view setting of this window; the ink stays in the file
  const [inkHidden, setInkHidden] = useState(false)
  /** hover preview of a ribbon style/colour pick (visual only; dropped on mouse-leave/click) */
  const [stylePreview, setStylePreview] = useState<StylePreview | null>(null)
  const inkEraserRef = useRef(inkEraser)
  inkEraserRef.current = inkEraser
  const [inkPresets, setInkPresets] = useState<InkPreset[]>(loadInkPresets)
  const [inkActiveId, setInkActiveId] = useState(() => loadInkPresets()[0]!.id)
  const inkActive = inkPresets.find((p) => p.id === inkActiveId) ?? inkPresets[0]!
  const onInkPresets = useCallback((next: InkPreset[]) => {
    setInkPresets(next)
    saveInkPresets(next)
  }, [])
  const [ctxMenu, setCtxMenu] = useState<CtxMenuState>(null)
  /** "Change Shape" gallery popover: anchor point + the shape it retargets */
  const [shapeGalleryAt, setShapeGalleryAt] = useState<{
    targetId: string
    x: number
    y: number
  } | null>(null)
  // ── Sections: grouping data + collapsed state + renaming state ────────────────
  const [sections, setSections] = useState<SectionInfo[]>([])
  const [collapsedSecs, setCollapsedSecs] = useState<Set<string>>(new Set())
  const [renamingSec, setRenamingSec] = useState<{ id: string; value: string } | null>(null)
  const stageWrapRef = useRef<HTMLDivElement | null>(null)
  const [stageViewportSize, setStageViewportSize] = useState({ w: 0, h: 0 })
  // ── View tab: view mode + display toggles ─────────────────────────────
  const [viewMode, setViewMode] = useState<SlidesViewMode>('normal')
  // Follow slide changes made outside the list (arrow keys, canvas paging); viewMode/showThumbs
  // re-run it because the list remounts at scroll 0 when the normal view returns
  useEffect(() => {
    thumbsListRef.current?.querySelector('.thumb.active')?.scrollIntoView({ block: 'nearest' })
  }, [current, showThumbs, viewMode])
  const [masterItems, setMasterItems] = useState<MasterPartItem[] | null>(null)
  const [masterView, setMasterView] = useState<MasterViewKind>('slide')
  // Handout Master's Slides Per Page lives for the session: PowerPoint does not store it either
  const [handoutPerPage, setHandoutPerPage] = useState<HandoutPick | null>(null)
  const [notesFrames, setNotesFrames] = useState<NotesPageFrames | null>(null)
  const [notesTexts, setNotesTexts] = useState<{ index: number; texts: NotesPageText[] } | null>(
    null,
  )
  // ── Slide show: when non-null, covers the whole window (startAt is the start page index;
  //    customOrder = custom show playback sequence; rehearse = rehearsal timing mode) ────────
  const [slideShow, setSlideShow] = useState<SlideShowState | null>(null)
  /** Presenter view (single-window version; mutually exclusive with slideShow) */
  const [presenter, setPresenter] = useState<PresenterState | null>(null)
  // ── Custom shows: document-level list (persisted to localStorage by file path) + management dialog ──
  const [customShows, setCustomShows] = useState<CustomShow[]>([])
  const [customShowDlgOpen, setCustomShowDlgOpen] = useState(false)
  const [findOpen, setFindOpen] = useState(false)
  /** Per-page dwell seconds awaiting confirmation after rehearsal (non-null shows the "save?" confirmation dialog) */
  const [pendingRehearse, setPendingRehearse] = useState<number[] | null>(null)
  const [pendingRecording, setPendingRecording] = useState<NarrationTake | null>(null)
  const [showRuler, setShowRuler] = useState(false)
  const grid = useGridGuides(() => setDirty(true))
  const { showGrid, showGuides, guides } = grid
  const masterGuides = useRef<MasterGuideActions | null>(null)
  const [inherited, setInherited] = useState<InheritedGuides>(NO_INHERITED_GUIDES)
  const [gridDlgOpen, setGridDlgOpen] = useState(false)
  /** Align to Slide / Align Selected Objects as last picked; null follows the selection */
  const [alignPref, setAlignPref] = useState<AlignTarget | null>(null)
  /** Reorder Objects: the layered view, over every object or only those overlapping the picked one */
  const [reorderView, setReorderView] = useState<{ overlapOnly: boolean } | null>(null)
  const [formatSection, setFormatSection] = useState<{
    section: FormatSection
    nonce: number
  } | null>(null)
  // PowerPoint model: the notes pane is SHOWN by default (type in place); the
  // Notes buttons hide/show it entirely; drag its top edge to any height, all
  // the way down to hide.
  const [showNotes, setShowNotes] = useState(true)
  const [notesText, setNotesText] = useState('')
  /** The equations in the current page's notes, drawn in place of their readings */
  const [notesMaths, setNotesMaths] = useState<NotesMath[]>([])
  /** The slide `notesText` was read for; behind `current` while a page's notes load */
  const [notesFor, setNotesFor] = useState(-1)
  /** Unsaved notes draft (flushed before page switch/save) */
  const notesDraftRef = useRef<NotesDraft | null>(null)
  /** Notes as last read from the document, so a draft knows what it started from */
  const notesLoadedRef = useRef<LoadedNotes | null>(null)
  /** Notes pane height (px): default shows ~4 lines (PowerPoint-like), drag-resizable */
  const [notesHeight, setNotesHeight] = useState(100)
  const notesDragRef = useRef<{ startY: number; startH: number } | null>(null)
  /** Splitter drag shared by the pane's top handle (startH = current height) and
   * the invisible pull-zone when hidden (startH = 0): below 20px = hidden
   * (restoring the pre-drag height for the Notes button), else live-resize. */
  const startNotesDrag = useCallback((e: React.MouseEvent, startH: number) => {
    e.preventDefault()
    notesDragRef.current = { startY: e.clientY, startH }
    const onMove = (ev: MouseEvent) => {
      const d = notesDragRef.current
      if (!d) return
      const raw = d.startH - (ev.clientY - d.startY)
      if (raw < 20) {
        setShowNotes(false)
        if (d.startH >= 30) setNotesHeight(Math.max(30, Math.min(480, d.startH)))
      } else {
        setShowNotes(true)
        setNotesHeight(Math.max(30, Math.min(480, raw)))
      }
    }
    const onUp = () => {
      notesDragRef.current = null
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', onUp)
    }
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', onUp)
  }, [])
  // ── Review tab: comments ────────────────────────────────────────────────
  const [comments, setComments] = useState<SlideComment[]>([])
  const [showComments, setShowComments] = useState(false)
  const [showSelPane, setShowSelPane] = useState(false)
  const [showNarrPane, setShowNarrPane] = useState(false)
  const [narrDlg, setNarrDlg] = useState<NarrationDialogMode | null>(null)
  const [narrTabOpen, setNarrTabOpen] = useState(false)
  const [videoTabRequest, setVideoTabRequest] = useState(0)
  const [filmDlgOpen, setFilmDlgOpen] = useState(false)
  /** The short film made of the open deck this session */
  const [film, setFilm] = useState<Film | null>(null)
  const generateNarratedVideo = useCallback(() => {
    window.slidesApi.reportVideoGenerate('narrated')
    setNarrDlg({})
  }, [])
  const generateShortFilm = useCallback(() => {
    window.slidesApi.reportVideoGenerate('film')
    setFilmDlgOpen(true)
  }, [])
  const [objectRows, setObjectRows] = useState<SlideObjectRow[]>([])
  const [commentsFocusNonce, setCommentsFocusNonce] = useState(0)
  /** Notes/comments must be re-fetched after undo/redo (they're not in RenderSlide) */
  const [annotationsNonce, setAnnotationsNonce] = useState(0)
  // ── Insert tab extensions: dialogs + screen recording ──────────────────────
  const [linkDialog, setLinkDialog] = useState<LinkDialogState | null>(null)
  const [actionDialog, setActionDialog] = useState<ActionDialogState | null>(null)
  const [recordAudioOpen, setRecordAudioOpen] = useState(false)
  const [insertObjectOpen, setInsertObjectOpen] = useState(false)
  const [screenshotOpen, setScreenshotOpen] = useState(false)
  const [redactDialog, setRedactDialog] = useState<RedactDialogState | null>(null)
  const [hfDialog, setHfDialog] = useState<HfDialogState | null>(null)
  // the dialog, with the text an equation goes into (captured before the dialog takes focus)
  // and, when one is being changed, its formula
  const [eqDialog, setEqDialog] = useState<{
    target?: insertActions.EquationTarget
    latex?: string
  } | null>(null)
  const eqTargetRef = useRef<insertActions.EquationTarget | undefined>(undefined)
  const noteEquationTarget = useCallback(() => {
    eqTargetRef.current = insertActions.equationTargetNow(ctxRef.current)
  }, [])
  const setEqDialogOpen = useCallback((open: React.SetStateAction<boolean>) => {
    if (open === false) return setEqDialog(null)
    setEqDialog({ target: insertActions.equationTargetNow(ctxRef.current) ?? eqTargetRef.current })
    eqTargetRef.current = undefined
  }, [])
  const [viewZoomOpen, setViewZoomOpen] = useState(false)
  /** Set Up Show dialog, open on the setup read from the deck */
  const [showSetupDialog, setShowSetupDialog] = useState<ShowSetup | null>(null)
  /** The deck's Set Up Show, held so a show starts without waiting on it */
  const [showSetup, setShowSetup] = useState<ShowSetup | null>(null)
  /** Ticks when a window on the same file changed the deck: what is not in RenderSlide is read again */
  const [sharedEditNonce, setSharedEditNonce] = useState(0)
  const [renameOpen, setRenameOpen] = useState(false)
  const [propsDialog, setPropsDialog] = useState<DeckPropertiesInfo | null>(null)
  const [templateGalleryOpen, setTemplateGalleryOpen] = useState(false)
  const [readOnly, setReadOnly] = useState(false)
  const [readOnlyRecommended, setReadOnlyRecommended] = useState(false)
  const [readOnlyPrompt, setReadOnlyPrompt] = useState(false)
  const [languageDialog, setLanguageDialog] = useState<ReturnType<
    typeof readProofingScopes
  > | null>(null)
  const [autoCorrectOpen, setAutoCorrectOpen] = useState(false)
  const [translateDlgOpen, setTranslateDlgOpen] = useState(false)
  const [thesaurus, setThesaurus] = useState<{ word: string; seq: number } | null>(null)
  // what the file says about opening read-only, and what this session answered
  const loadReadOnly = useCallback(() => {
    void Promise.resolve(window.slidesApi.getReadOnly?.())
      .catch(() => null)
      .then((state) => {
        setReadOnlyRecommended(!!state?.recommended)
        setReadOnly(!!state?.readOnly)
        setReadOnlyPrompt(!!state?.recommended && !state.asked)
      })
  }, [])
  /** The read of the open deck's setup now under way; a newer read (another deck, an undo) replaces it */
  const showSetupLoadRef = useRef<Promise<ShowSetup | null> | null>(null)
  const loadShowSetup = useCallback(() => {
    const load = window.slidesApi.getShowSetup().catch(() => null)
    showSetupLoadRef.current = load
    void load.then((setup) => {
      if (showSetupLoadRef.current === load) setShowSetup(setup)
    })
  }, [])
  const [symbolOpen, setSymbolOpen] = useState(false)
  const [replaceFontsOpen, setReplaceFontsOpen] = useState(false)
  const [themeColorsOpen, setThemeColorsOpen] = useState(false)
  const [themeScheme, setThemeScheme] = useState<ThemeScheme | null>(null)
  const [reuseSource, setReuseSource] = useState<ReuseSource | null>(null)
  const [tableDialogOpen, setTableDialogOpen] = useState(false)
  const [zoomDialog, setZoomDialog] = useState<zoomActions.ZoomMode | null>(null)
  /** Design › Slide Size › Custom Size… open, with the deck size it opened on */
  const [slideSizeDialog, setSlideSizeDialog] = useState<{ cx: number; cy: number } | null>(null)
  const [fontDialog, setFontDialog] = useState<FontDialogValues | null>(null)
  const [paragraphDialog, setParagraphDialog] = useState<ParagraphDialogValues | null>(null)
  const [columnsDialog, setColumnsDialog] = useState<ColumnsValues | null>(null)
  const [cellMarginsDialog, setCellMarginsDialog] = useState<CellTextLayoutValues | null>(null)
  const [splitCellsOpen, setSplitCellsOpen] = useState(false)
  // View Gridlines (Table Layout): dashed lines on the editing canvas where a table has no border
  const [tableGridlines, setTableGridlines] = useState(false)
  const recorderRef = useRef<{ rec: MediaRecorder; stream: MediaStream } | null>(null)
  const [recording, setRecording] = useState(false)
  // ── Layout picking: layout list + slide size (loaded after the file opens) ─────────────────
  const [layoutsResult, setLayoutsResult] = useState<GetLayoutsResult | null>(null)
  // ── Picture crop mode ─────────────────────────────────────────────────────
  /** Non-null enters crop mode */
  const [cropTarget, setCropTarget] = useState<CropTargetState | null>(null)
  const [editPointsTarget, setEditPointsTarget] = useState<EditPointsState | null>(null)
  // ── Picture cutout (background removal) mode ───────────────────────────────
  /** Non-null opens the cutout dialog (dataUrl is the full original image data) */
  const [cutoutTarget, setCutoutTarget] = useState<CutoutTargetState | null>(null)
  // ── Format painter ───────────────────────────────────────────────────────
  /** Copied format (null = nothing copied yet) */
  const [brushFormat, setBrushFormat] = useState<BrushFormat | null>(null)
  /**
   * Format painter mode:
   *  - null    = not in format painter mode
   *  - 'once'  = paste format once (exits after one click)
   *  - 'continuous' = continuous mode (double-click the button to enter, Esc to exit)
   */
  const [brushMode, setBrushMode] = useState<'once' | 'continuous' | null>(null)
  const [animPainter, setAnimPainter] = useState<AnimationItem[] | null>(null)
  const [pasteSpecial, setPasteSpecial] = useState<PasteFormat[] | null>(null)

  const slide = slides[current]
  // Rail multi-selection: stale entries (page deleted, anchor moved elsewhere) collapse to the anchor
  const selectedSlides = useMemo(
    () => normalizeSelection(slideSelRaw, current, slides.length),
    [slideSelRaw, current, slides.length],
  )
  useEffect(() => {
    // Compare by content: with no deck the normalizer yields a fresh [0] every render
    const same =
      selectedSlides.length === slideSelRaw.length &&
      selectedSlides.every((v, k) => v === slideSelRaw[k])
    if (!same) setSelectedSlides(selectedSlides)
  }, [selectedSlides, slideSelRaw])
  const hasDoc = !!slide

  /// True when no slide carries real content (only master decorations and
  /// untouched empty placeholders) — the ribbon's one-click AI actions grey out.
  const deckEmpty = useMemo(() => {
    const nodesHaveContent = (nodes: RenderNode[]): boolean =>
      nodes.some((n) => {
        if (n.decoration) return false
        if (n.type === 'group') return nodesHaveContent(n.children)
        if (n.type === 'picture' || n.type === 'table' || n.type === 'chart') return true
        if (n.type === 'shape' || n.type === 'text') {
          const hasText = (n.text?.lines ?? []).some((line) =>
            line.runs.some((run) => run.text.trim() !== ''),
          )
          // A drawn shape counts even without text; an untouched placeholder doesn't.
          return hasText || (n.type === 'shape' && !n.placeholder)
        }
        return false
      })
    return slides.every((s) => !nodesHaveContent(s.nodes))
  }, [slides])

  /** Write the notes draft back to the main process (called on page switch / blur / before save). */
  const flushNotes = useCallback(async () => {
    const pending = notesDraftRef.current
    if (!pending) return
    notesDraftRef.current = null
    const ok = await window.slidesApi.setNotes({ slideIndex: pending.index, text: pending.text })
    if (!ok) return
    setDirty(true)
    // read back: the document normalizes what it stores (trailing empty paragraphs), and the
    // baseline must match what a later getNotes returns
    const stored = await window.slidesApi.getNotes(pending.index)
    notesLoadedRef.current = notesBaselineAfterFlush(notesLoadedRef.current, pending.index, stored)
    // an equation whose reading was typed over is plain text now
    const maths = notesMathOf(await window.slidesApi.getNotesEquations(pending.index))
    if (notesLoadedRef.current?.index === pending.index) setNotesMaths(maths)
  }, [])

  // Uncapped proportional fit ratio from the stage container's measured size
  // (fall back to a window estimate before mount)
  const rawFit = useCallback(
    (s?: RenderSlide) => {
      if (!s) return 1
      const el = stageWrapRef.current
      const box = el ? fitViewport(el) : null
      const viewportW =
        box?.w ||
        stageViewportSize.w ||
        window.innerWidth - (showThumbs ? thumbsW : 0) - (showAi ? 360 : 34)
      const viewportH = box?.h || stageViewportSize.h || window.innerHeight - 150
      const availW = viewportW - 56
      // -72: vertical padding is 48 (rotate-handle headroom) + 32, minus the same 8px slack as width
      const availH = viewportH - 72
      return Math.min(availW / s.widthPx, availH / s.heightPx)
    },
    [showThumbs, showAi, stageViewportSize.h, stageViewportSize.w, thumbsW],
  )
  /** Fit zoom for display: rawFit clamped to the 0.1–1.5 auto-fit range */
  const fitZoom = useCallback(
    (s?: RenderSlide) => Math.min(1.5, Math.max(0.1, rawFit(s))),
    [rawFit],
  )
  // The Konva stage includes a transparent bleed around the slide for editing
  // off-page objects. That bleed must not create scrollbars while the slide
  // itself still fits; once the nominal slide overflows, normal panning resumes.
  const stageFitsViewport = !slide || zoom <= rawFit(slide) + 0.001
  /** Fit-pending flag after open: consumed when the editor's first frame mounts (stage container measurable) */
  const needsFitRef = useRef(false)
  /** Last auto-fit value: if current zoom still equals it → treated as "fit mode", re-fit on size changes */
  const lastFitRef = useRef<number | null>(null)
  const zoomLiveRef = useRef(1)
  // Layout effect, not passive: committing a zoom step past fit makes scrollbars
  // appear, and the fit-keeper ResizeObserver fires BEFORE passive effects run.
  // With a stale ref it still reads the old fit value, decides "fit mode", and
  // snaps the fresh zoom straight back — a single +/− step from fit never sticks.
  useLayoutEffect(() => {
    zoomLiveRef.current = zoom
  }, [zoom])
  const slideLiveRef = useRef<RenderSlide | undefined>(undefined)
  useEffect(() => {
    slideLiveRef.current = slide
  }, [slide])
  // Live rawFit for the zoom-gesture code (previewZoom is dependency-free)
  const rawFitRef = useRef(rawFit)
  useEffect(() => {
    rawFitRef.current = rawFit
  }, [rawFit])

  /** While the slide fits the viewport, the centered position is the only valid one —
   * overflow is hidden, so the user cannot correct a stray scroll offset, and the
   * Konva bleed keeps scrollHeight above clientHeight so the browser never clamps
   * it back to 0 on its own. A zoom gesture's anchoring math can leave such an
   * offset behind (large Ctrl+wheel steps on Windows made the slide sit clipped
   * under the ribbon); zero it whenever the target zoom is at/below fit. */
  const resetFitScroll = useCallback((z: number) => {
    if (z > rawFitRef.current(slideLiveRef.current) + 0.001) return
    const wrap = stageWrapRef.current
    if (wrap && (wrap.scrollLeft !== 0 || wrap.scrollTop !== 0)) {
      wrap.scrollLeft = 0
      wrap.scrollTop = 0
    }
  }, [])

  // Non-gesture zoom paths (zoom-to-fit button, open-time fit, resize re-fit) land here
  useLayoutEffect(() => {
    if (stageFitsViewport) resetFitScroll(zoom)
  }, [stageFitsViewport, zoom, resetFitScroll])

  useLayoutEffect(() => {
    if (!slide || !needsFitRef.current) return
    needsFitRef.current = false
    const z = fitZoom(slide)
    lastFitRef.current = z
    setZoom(z)
  }, [slide, fitZoom])

  // measure the stage content's unscaled layout size (offsetWidth ignores the
  // transform); slide-size changes are the only thing that alters it
  useLayoutEffect(() => {
    const el = stageScaleRef.current
    if (!el) {
      setScaleBox(null)
      return
    }
    setScaleBox({ w: el.offsetWidth, h: el.offsetHeight })
  }, [slide?.widthPx, slide?.heightPx])

  // ── Stage rulers (PowerPoint-style fixed chrome outside the zoomed canvas) ──
  /** ruler unit: the app-wide measurement unit (Settings ▸ General) */
  const rulerUnit: RulerUnit = useMeasurementUnit()
  /** where slide coordinate 0 falls, in px relative to the stage viewport
   * (= ruler-local px, since each ruler strip is flush with .stage-wrap) */
  const [rulerOrigin, setRulerOrigin] = useState<{ x: number; y: number } | null>(null)
  useLayoutEffect(() => {
    if (!showRuler) return
    const wrap = stageWrapRef.current
    const rel = stageRelRef.current
    if (!wrap || !rel) return
    let raf = 0
    const measure = () => {
      raf = 0
      const w = wrap.getBoundingClientRect()
      const r = rel.getBoundingClientRect()
      const next = { x: r.left - w.left, y: r.top - w.top }
      setRulerOrigin((prev) =>
        prev && Math.abs(prev.x - next.x) < 0.5 && Math.abs(prev.y - next.y) < 0.5 ? prev : next,
      )
    }
    const queue = () => {
      if (!raf) raf = requestAnimationFrame(measure)
    }
    measure()
    wrap.addEventListener('scroll', queue, { passive: true })
    return () => {
      wrap.removeEventListener('scroll', queue)
      if (raf) cancelAnimationFrame(raf)
    }
    // stageViewportSize covers window/pane resizes; scaleBox covers slide-size changes
  }, [showRuler, zoom, stageViewportSize, scaleBox, viewMode, hasDoc])
  /** live guide being pulled off a ruler (slide fraction along its axis) */
  const [guidePreview, setGuidePreview] = useState<{ axis: 'v' | 'h'; pos: number } | null>(null)
  /** coordinate readout bubble during any guide drag (fixed viewport coords) */
  const [guideBubble, setGuideBubble] = useState<{ x: number; y: number; text: string } | null>(
    null,
  )
  /** pointer → slide fraction on the guide's cross axis ('h' guide ↔ y, 'v' guide ↔ x), unclamped */
  const guideFracAt = useCallback((axis: 'v' | 'h', client: { x: number; y: number }) => {
    const rect = stageRelRef.current?.getBoundingClientRect()
    if (!rect) return 0
    return axis === 'v' ? (client.x - rect.left) / rect.width : (client.y - rect.top) / rect.height
  }, [])

  // On container size changes (window/sidebar/thumbnail toggles): follow with a
  // re-fit while in fit mode, and clamp any manual zoom back down to fit whenever
  // the container gets too small — the canvas must never overflow the pane. A
  // manual zoom smaller than fit is left alone.
  useEffect(() => {
    const el = stageWrapRef.current
    if (!hasDoc || !el) return
    // Border-box size at the previous callback. Zooming past fit makes classic
    // scrollbars appear, which shrinks the observed content box without touching
    // the border box; treating that as "container got smaller" snapped every
    // zoom-in above fit straight back to fit. Only a border-box change is a real
    // window/pane resize allowed to clamp a manual zoom.
    let outerBox: { w: number; h: number } | null = null
    const ro = new ResizeObserver(() => {
      const nextSize = { w: el.clientWidth, h: el.clientHeight }
      setStageViewportSize((previous) =>
        previous.w === nextSize.w && previous.h === nextSize.h ? previous : nextSize,
      )
      const prevOuter = outerBox
      outerBox = { w: el.offsetWidth, h: el.offsetHeight }
      const z = fitZoom(slideLiveRef.current)
      const lf = lastFitRef.current
      const inFitMode = lf != null && Math.abs(zoomLiveRef.current - lf) <= 0.001
      if (!inFitMode) {
        // The overflow test uses the uncapped ratio: on large windows a manual
        // zoom above the 1.5 fit cap can still fit and must not be wiped
        if (zoomLiveRef.current <= rawFit(slideLiveRef.current) + 0.001) return
        const outerResized =
          prevOuter != null && (outerBox.w !== prevOuter.w || outerBox.h !== prevOuter.h)
        if (!outerResized) return
      }
      lastFitRef.current = z
      setZoom(z)
    })
    ro.observe(el)
    return () => ro.disconnect()
    // viewMode: reading/sorter unmount the editor, so the observer must re-bind
    // to the remounted .stage-wrap or window resizes stop re-fitting the canvas
  }, [hasDoc, fitZoom, rawFit, viewMode])

  // counts the files opened here: a rename keeps it, a second untitled deck does not
  const [openedDeck, setOpenedDeck] = useState(0)
  const applyOpen = useCallback(
    (result: { path: string; slides: RenderSlide[]; defaultFont?: string } | null) => {
      if (!result) return
      setSlides(result.slides)
      setDefaultFont(result.defaultFont ?? null)
      setPath(result.path)
      setOpenedDeck((n) => n + 1)
      animPaneShownRef.current = false
      setCurrent(0)
      setSelectedSlides([0])
      setSelectedIds([])
      setEditing(null)
      setDirty(false)
      setInkTool('select')
      setUngroupedSets([])
      setAiPanelKey((k) => k + 1)
      setFilm(null)
      setFilmDlgOpen(false)
      forgetVideoQuestions()
      forgetNarrationPlan()
      // Queue anchors belong to the deck that was open; another file invalidates them all
      setEditQueue([])
      setAskState(null)
      askDraftRef.current = ''
      // nothing of the previous deck's show setup survives; a show started before this arrives waits for it
      setShowSetup(null)
      setHandoutPerPage(null)
      loadShowSetup()
      loadReadOnly()
      grid.reload()
      needsFitRef.current = true
      setStatus(
        result.path
          ? t('appStatusOpened', {
              name: baseName(result.path),
              count: result.slides.length,
            })
          : t('appStatusNewBlank'),
      )
      // Fetch the layout list asynchronously (doesn't block opening)
      void window.slidesApi.getLayouts().then((r) => setLayoutsResult(r))
    },
    [fitZoom],
  )

  const setSelectedId = useCallback((id: string | null, additive = false) => {
    setSelectedIds((prev) => nextSelection(prev, id, additive))
  }, [])

  /** Group node being edited from inside (the group may no longer exist after page switch/undo; the effect exits as a fallback) */
  const enteredGroupNode = useMemo(() => {
    if (!enteredGroupId) return null
    const n = slides[current]?.nodes.find((x) => x.sourceId === enteredGroupId)
    return n?.type === 'group' ? (n as GroupRenderNode) : null
  }, [enteredGroupId, slides, current])
  useEffect(() => {
    if (enteredGroupId && !enteredGroupNode) setEnteredGroupId(null)
  }, [enteredGroupId, enteredGroupNode])

  /**
   * Find a node by id: top level, or during in-group editing a member of the group at any
   * depth. A member carries groupId (the top-level group, for commits) and the groups above it.
   */
  const findNodeCtx = useCallback(
    (id: string): { node: RenderNode; groupId?: string; groups?: GroupRenderNode[] } | null => {
      const top = slides[current]?.nodes.find((n) => n.sourceId === id)
      if (top) return { node: top }
      const m = enteredGroupNode && findMember(enteredGroupNode, id)
      return m ? { node: m.node, groupId: enteredGroupNode.sourceId, groups: m.groups } : null
    },
    [slides, current, enteredGroupNode],
  )

  /** When id is a member of the group being edited, provide groupId (format ops go through the in-group patch pipeline) */
  const groupIdOf = useCallback(
    (id: string): string | undefined =>
      enteredGroupNode && findMember(enteredGroupNode, id) ? enteredGroupNode.sourceId : undefined,
    [enteredGroupNode],
  )

  const openDialog = useCallback(async () => {
    const r = await window.slidesApi.openPptx(FIT_WIDTH)
    applyOpen(r)
  }, [applyOpen])

  // Save/export flows live in file-actions.ts; the editing-active flag lets ⌘S wait for the edit overlay to commit
  const editingActiveRef = useRef(false)
  editingActiveRef.current = !!editing || !!editingCell
  /** Set while the AI annotation popover is open (assigned below, next to askState) */
  const askOpenRef = useRef(false)

  const save = useCallback(
    (quiet = false): Promise<boolean> => fileActions.save(() => ctxRef.current, quiet),
    [],
  )

  // Close guard (closing tab/window) chose "Save": run the full save flow and report the result
  useEffect(() => {
    return window.slidesApi.onCloseSaveRequest?.(() => {
      void save().then(
        (ok) => window.slidesApi.reportCloseSaveResult(ok),
        () => window.slidesApi.reportCloseSaveResult(false),
      )
    })
  }, [save])

  // Undo/redo stack occupancy pushed by the main process: the QAT buttons grey out when empty
  const [histState, setHistState] = useState({ canUndo: false, canRedo: false })
  useEffect(() => window.slidesApi.onHistoryChanged?.(setHistState), [])

  // Shared session (a second window on the same file): apply the other window's
  // edits without touching local selection or an open editor — the ids are stable,
  // so the selection stays valid; a same-element conflict resolves last-write-wins.
  const refreshDeck = useCallback(() => {
    void window.slidesApi
      .getRenderSlides()
      .then((slides) => {
        if (slides) setSlides(slides)
      })
      .catch((error) => console.error('Failed to refresh deck:', error))
  }, [])
  useEffect(() => {
    setDeckRefresh(refreshDeck)
    return () => setDeckRefresh(null)
  }, [refreshDeck])
  useEffect(
    () =>
      window.slidesApi.onDeckChanged?.(({ slides: all, order }) => {
        setSlides((current) =>
          order
            ? (mergeBroadcastUpdate(current, { slides: all, order }, refreshDeck) ?? current)
            : all,
        )
        setCurrent((c) => Math.min(c, Math.max(0, (order?.length ?? all.length) - 1)))
        // The broadcast also fires for undo back to a clean state — ask the
        // session instead of assuming the change dirtied it
        void window.slidesApi.isDirty?.().then((d) => setDirty(!!d))
        setSharedEditNonce((n) => n + 1)
      }),
    [refreshDeck],
  )

  // Auto-save (off by default): when on and a file path exists, silently write back every 30s + on blur.
  // Saving rebuilds element ids; skipped during text editing/mouse-down (dragging) to avoid interrupting the current operation.
  const mouseDownRef = useRef(false)
  useEffect(() => {
    const down = () => {
      mouseDownRef.current = true
    }
    const up = () => {
      mouseDownRef.current = false
    }
    window.addEventListener('mousedown', down)
    window.addEventListener('mouseup', up)
    return () => {
      window.removeEventListener('mousedown', down)
      window.removeEventListener('mouseup', up)
    }
  }, [])
  useEffect(() => {
    if (!autoSave || !path) return
    let saving = false
    const tick = () => {
      // an item being typed into in place is an edit in progress too
      if (saving || editing || editingCell || smartArtInline || mouseDownRef.current) return
      void window.slidesApi.isDirty().then((d) => {
        // notes typed into the pane reach the deck only when flushed, which save() does first
        if ((!d && !notesDraftRef.current) || saving) return
        saving = true
        void save(true).finally(() => {
          saving = false
        })
      })
    }
    const id = window.setInterval(tick, 30_000)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      window.removeEventListener('blur', tick)
    }
  }, [autoSave, path, editing, editingCell, smartArtInline, save])

  const saveAs = useCallback(() => fileActions.saveAs(() => ctxRef.current), [])

  /**
   * A Save the user asked for: a write the file or its folder refuses goes on
   * to Save As (not from the master views, which have no Save As). Autosave
   * and the close guard stay on `save` and only report.
   */
  const saveByUser = useCallback(async (): Promise<void> => {
    fileActions.takeRefusedSave()
    if ((await save()) || !fileActions.takeRefusedSave()) return
    if (!ctxRef.current.masterItems) await saveAs()
  }, [save, saveAs])
  const nameWithAi = useCallback(() => fileActions.nameWithAi(() => ctxRef.current), [])
  const exportImages = useCallback(
    (format: 'png' | 'jpg' = 'png') => fileActions.exportImages(ctxRef.current, format),
    [],
  )
  const exportPdf = useCallback(() => void fileActions.exportPdf(ctxRef.current), [])
  const [videoDlgOpen, setVideoDlgOpen] = useState(false)

  // Headless export mode (--headless-export): this renderer lives in a hidden
  // window whose only job is to run the File menu's PDF export against a path
  // the CLI chose, then report back so the main process can quit.
  const headlessExportStartedRef = useRef(false)
  useEffect(() => {
    if (headlessExportStartedRef.current) return
    headlessExportStartedRef.current = true
    void (async () => {
      const outPath = await window.slidesApi.consumeHeadlessExport()
      if (!outPath) return
      const report = await runHeadlessPdfExport(
        outPath,
        () => {
          // A failed open falls back to an untitled blank deck (path ''), and
          // exporting that would hand the CLI a blank PDF and call it success.
          const deck = ctxRef.current
          const fromFile = typeof deck?.path === 'string' && deck.path !== ''
          return {
            slideCount: fromFile ? deck.slides.length : 0,
            // no loader yet = the deck's image effect has not run; -1 keeps waiting
            pendingImages: imageLoaderRef.current?.pending() ?? -1,
            failed: deck?.path === '',
          }
        },
        (target) => fileActions.exportPdf(ctxRef.current, target),
      )
      window.slidesApi.headlessExportDone(report)
    })()
  }, [])

  const [printDlgOpen, setPrintDlgOpen] = useState(false)

  /** Whether focus is in a text input (input/textarea/contentEditable) — these cases use native undo/delete */
  const inTextField = () => {
    const el = document.activeElement as HTMLElement | null
    return !!el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.isContentEditable)
  }

  // Text dragged in plain DOM (e.g. AI panel) focuses body; canvas shape selection stays collapsed
  const hasDomTextSelection = () => {
    const sel = window.getSelection()
    return !!sel && !sel.isCollapsed
  }

  /** Apply the full slides set after undo/redo, keeping the current slide and, when
   *  the undone/redone object still exists, its selection (so the contextual ribbon
   *  tab stays on the object instead of dropping back to Home, genoffice#3520). */
  const applyHistoryResult = useCallback(
    (
      r: RenderSlide[] | null,
      current: number,
      partPath?: string,
      restoreIds?: readonly string[],
    ) => {
      if (!r) return
      const nextCurrent = currentAfterHistory(r, current, partPath)
      setSlides(r)
      setCurrent(nextCurrent)
      setSelectedSlides([])
      setSelectedIds(restoreIds?.length ? restoreHistorySelection(r[nextCurrent], restoreIds) : [])
      setEditing(null)
      setPasteFloater(null) // The paste the floater refers to may have just been undone
      notesDraftRef.current = null // Undo overrides the unsaved draft, avoiding writing an old draft back
      setAnnotationsNonce((n) => n + 1) // Notes/comments aren't in RenderSlide; re-fetch
      void window.slidesApi.isDirty().then(setDirty)
    },
    [],
  )

  const stepHistory = useCallback(
    async (kind: 'undo' | 'redo') => {
      if (holdHistoryStep(() => ctxRef.current[kind]())) return
      const deckStep = async () => {
        const { current, slide, selectedIds } = ctxRef.current
        // Reparse can reassign sourceId, so carry durableId too when matching
        // the object back after undo/redo.
        const selectedDurable = (slide?.nodes ?? [])
          .filter((n) => selectedIds.includes(n.sourceId) && n.durableId)
          .map((n) => n.durableId!)
        const r = await window.slidesApi[kind]()
        applyHistoryResult(r, current, slide?.partPath, [...selectedIds, ...selectedDurable])
        return r && r[currentAfterHistory(r, current, slide?.partPath)]
      }
      // Preserve native undo while typing. The cleared AI composer explicitly yields to deck undo.
      const target = document.activeElement as HTMLElement | null
      if (editing) {
        const { sourceId, groupId } = editing
        historyInEdit(
          () => ctxRef.current,
          kind,
          async (undone) => {
            // typed after the last step and taken back: kept as redo steps of the deck
            const slideIndex = ctxRef.current.current
            const kept = { slideIndex, sourceId, ...(groupId ? { groupId } : {}) }
            if (undone.length) {
              await window.slidesApi.keepUndoneText({ ...kept, states: undone }).catch(() => false)
            }
            const shown = await deckStep()
            // no step left: the text and its object are as they were
            if (shown === null) return true
            const stays = !!shown && !!findOnSlide(shown.nodes, sourceId)
            if (stays) setSelectedIds([sourceId])
            return stays
          },
          (root) => extractParagraphs(root, parseFloat(root.dataset.norm ?? '') || 1),
        )
      } else if (isTextUndoTarget(target) && !shouldRouteHistoryToDeck(target)) {
        document.execCommand(kind)
      } else {
        forgetWayBack()
        await deckStep()
      }
    },
    [editing, applyHistoryResult],
  )
  const undo = useCallback(() => stepHistory('undo'), [stepHistory])
  const redo = useCallback(() => stepHistory('redo'), [stepHistory])

  // Global shortcuts (keyboard-actions.ts): the handler reads the latest state via ctxRef, so attach once
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => handleGlobalKeydown(ctxRef.current, e)
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  // Zoom preview shared by trackpad pinch and the status-bar slider: a setZoom per event
  // re-renders the whole App (thumbnails included) dozens of times per gesture and froze
  // the pinch for seconds; instead the gesture only touches the CSS transform (rAF-batched)
  // and the state commit is debounced to the gesture's end.
  const zoomGestureRef = useRef<{
    raf: number
    timer: number
    pending: number | null
    anchor: { x: number; y: number } | null
  }>({
    raf: 0,
    timer: 0,
    pending: null,
    anchor: null,
  })
  /** `next` may be a functional updater (based on the pending gesture value, so rapid
   * steps compound correctly). `anchor` (client coords) is the screen point the zoom
   * pivots around — the cursor for wheel/pinch; defaults to the viewport center. */
  const previewZoom = useCallback(
    (next: number | ((current: number) => number), anchor?: { x: number; y: number }) => {
      const g = zoomGestureRef.current
      const target = typeof next === 'function' ? next(g.pending ?? zoomLiveRef.current) : next
      g.pending = clampZoom(target)
      g.anchor = anchor ?? null
      if (!g.raf) {
        g.raf = requestAnimationFrame(() => {
          g.raf = 0
          const scaleEl = stageScaleRef.current
          if (g.pending == null || !scaleEl) return
          const wrap = stageWrapRef.current
          // Content point (unscaled coords) currently under the anchor, measured from the
          // applied transform itself so it stays correct regardless of commit timing
          let ax = 0
          let ay = 0
          let px = 0
          let py = 0
          if (wrap) {
            const wr = wrap.getBoundingClientRect()
            ax = anchorClamp(g.anchor?.x, wr.left, wr.right) ?? wr.left + wr.width / 2
            ay = anchorClamp(g.anchor?.y, wr.top, wr.bottom) ?? wr.top + wr.height / 2
            const r = scaleEl.getBoundingClientRect()
            const applied = scaleEl.offsetWidth ? r.width / scaleEl.offsetWidth : 1
            px = (ax - r.left) / applied
            py = (ay - r.top) / applied
          }
          scaleEl.style.transform = `scale(${g.pending})`
          const box = zoomBoxRef.current
          if (box) {
            // offsetWidth ignores the transform = unscaled layout size (same basis as scaleBox)
            box.style.width = `${scaleEl.offsetWidth * g.pending}px`
            box.style.height = `${scaleEl.offsetHeight * g.pending}px`
          }
          // Scroll so the anchored content point stays under the anchor (the browser
          // clamps at the scroll edges; while the content still fits it stays centered)
          if (wrap) {
            const r = scaleEl.getBoundingClientRect()
            wrap.scrollLeft += px * g.pending - (ax - r.left)
            wrap.scrollTop += py * g.pending - (ay - r.top)
            // At/below fit the anchoring must not win over centering: the bleed's
            // scroll range would keep the offset alive after overflow turns hidden
            resetFitScroll(g.pending)
          }
          // Selection chrome counter-scales per frame so it holds a constant on-screen size
          window.dispatchEvent(new CustomEvent(ZOOM_PREVIEW_EVENT, { detail: g.pending }))
        })
      }
      window.clearTimeout(g.timer)
      g.timer = window.setTimeout(() => {
        if (g.pending == null) return
        setZoom(g.pending)
        // The commit may not change `zoom` (gesture ended where it started), so the
        // layout-effect reset would not re-run; clear any residue here as well
        resetFitScroll(g.pending)
        g.pending = null
        g.anchor = null
      }, 150)
    },
    [resetFitScroll],
  )
  useEffect(() => {
    const g = zoomGestureRef.current
    return () => {
      cancelAnimationFrame(g.raf)
      window.clearTimeout(g.timer)
    }
  }, [])

  // Trackpad pinch zoom: Chromium synthesizes pinch gestures as ctrlKey+wheel events;
  // Ctrl/⌘ + wheel zoom also supported. Needs passive:false to preventDefault.
  // Plain wheel/trackpad scroll turns pages (PowerPoint/WPS behavior) — but only
  // while the slide fits the viewport; zoomed-in overflow keeps native panning.
  useEffect(() => {
    const el = stageWrapRef.current
    if (!el) return
    const pager = createWheelPager()
    const zoomWheel = createZoomWheelClassifier()
    const onWheel = (ev: WheelEvent) => {
      if (ev.ctrlKey || ev.metaKey) {
        ev.preventDefault()
        const intent = zoomWheel.feed(ev, ev.timeStamp)
        if (!intent) return
        const anchor = { x: ev.clientX, y: ev.clientY }
        if (intent === 'pinch') {
          const factor = Math.exp(-ev.deltaY * 0.01)
          previewZoom((z) => z * factor, anchor)
        } else {
          const dir = intent === 'zoom-in' ? 1 : -1
          previewZoom((z) => notchStep(z, dir), anchor)
        }
        return
      }
      // Never flip out from under a live text edit — the overlay's commit
      // must not depend on an unmount blur (same guard as autosave/⌘S).
      // The ask popover needs it too: it is anchored to an element on this page,
      // so a flip would tear it down before it can commit what was typed.
      if (editingActiveRef.current || askOpenRef.current) return
      const fits = zoomLiveRef.current <= rawFitRef.current(slideLiveRef.current) + 0.001
      if (!fits) return
      const flip = pager.feed(ev.deltaY, ev.timeStamp)
      if (flip) setCurrent((c) => Math.min(Math.max(c + flip, 0), slides.length - 1))
    }
    el.addEventListener('wheel', onWheel, { passive: false })
    return () => el.removeEventListener('wheel', onWheel)
  }, [hasDoc, viewMode, previewZoom, slides.length])

  const newBlank = useCallback(async () => {
    const r = await window.slidesApi.newBlank(
      FIT_WIDTH,
      defaultNewSlideSize() ?? undefined,
      defaultNewGrid() ?? undefined,
    )
    applyOpen(r)
    return r
  }, [applyOpen])

  // Files are pushed open by the main process (double-click/command line); with no pending file the
  // window lands directly in the editor on a fresh blank deck (the AI panel carries the generate-from-prompt flow).
  // StrictMode runs the mount effect twice, but the pending queue can only be consumed once, so the
  // consume Promise is stored in a shared ref and its result is processed only once.
  useEffect(() => {
    // newBlank itself can fail (IPC/main-process error); one retry for transient
    // hiccups, then surface the error — otherwise the tab silently sticks on
    // "Opening…" forever and the click that created it looks like a no-op
    const bootBlank = () =>
      newBlank().catch((err: unknown) => {
        void newBlank().catch(() => {
          showToast(err instanceof Error ? err.message : String(err), 'error')
        })
      })
    const off = window.slidesApi.onOpened((r) => applyOpen(r))
    consumePendingRef.current ??= window.slidesApi.consumePendingOpen(FIT_WIDTH)
    void consumePendingRef.current
      .then((r) => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        if (r) applyOpen(r)
        else void bootBlank()
      })
      // Open failures (corrupt file etc.) also land on a blank deck, or it stays at "Opening…" forever
      .catch(() => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        void bootBlank()
      })
    return off
  }, [applyOpen, newBlank])

  // Path changed outside this renderer (shell Home list rename, or an MCP save that
  // wrote the session to disk) → sync the title-bar path and ask the session
  // whether it is still dirty rather than assuming
  useEffect(
    () =>
      window.slidesApi.onRenamed((p) => {
        setPath(p)
        void window.slidesApi.isDirty().then(setDirty)
      }),
    [],
  )

  useEffect(() => window.slidesApi.onReadOnly(setReadOnly), [])
  useEffect(
    () => window.slidesApi.onReadOnlyBlocked(() => showToast(t('appReadOnlyBlocked'), 'error')),
    [],
  )

  useEffect(() => {
    const loadSettings = () => void window.slidesApi.getAiSettings().then(setAiSettings)
    loadSettings()
    return window.slidesApi.onAiSettingsChanged?.(loadSettings)
  }, [])

  // Recent files for the start screen
  useEffect(() => {
    if (slides.length === 0) void window.slidesApi.getRecentFiles().then(setRecent)
  }, [slides.length])

  const toggleAi = useCallback(() => {
    setShowAi((v) => {
      rememberAiPanelOpen('ai-slides-show-ai', !v)
      return !v
    })
  }, [])

  const pushAiPreset = useCallback(
    (
      text: string,
      autoRun = true,
      displayText?: string,
      attachments?: AttachmentMeta[],
      slideShot?: boolean,
      scope?: AiScopeQuoteData,
    ) => {
      setShowAi(() => {
        rememberAiPanelOpen('ai-slides-show-ai', true)
        return true
      })
      setAiPreset({
        text,
        nonce: Date.now(),
        autoRun,
        displayText,
        ...(attachments && attachments.length > 0 ? { attachments } : {}),
        ...(slideShot ? { slideShot } : {}),
        ...(scope ? { scope } : {}),
      })
    },
    [],
  )

  // experimental voice control hands a request to the panel from the main process
  useEffect(() => {
    const ask = (event: Event): void => {
      const detail = (event as CustomEvent<unknown>).detail
      const request =
        typeof detail === 'string'
          ? { text: detail }
          : (detail as { text?: string; attachments?: AttachmentMeta[] } | null)
      if (request?.text?.trim()) {
        pushAiPreset(request.text, true, undefined, request.attachments)
      }
    }
    window.addEventListener('genoffice:ask-assistant', ask)
    return () => window.removeEventListener('genoffice:ask-assistant', ask)
  }, [pushAiPreset])

  // ── AI element edit queue ──────────────────────────────────────────────
  // Session-only: annotations are a scratchpad for the next AI submission, not
  // document content, so nothing here is persisted with the file.

  /** Open annotation popover; ids are the canvas selection it was opened on */
  const [askState, setAskState] = useState<{ ids: string[] } | null>(null)
  askOpenRef.current = askState !== null
  /** When the popover last dismissed itself — see the guard in openAskPopover */
  const askClosedAtRef = useRef(0)
  /** A request left unsent in the popover, back in the field the next time; this deck only */
  const askDraftRef = useRef('')

  // A deliberate page change (thumbnail, outline, queue row) leaves the popover
  // anchored to elements that are no longer rendered, which would unmount it
  // without committing; drop it rather than strand askState
  useEffect(() => {
    setAskState(null)
  }, [current])

  const askTargets = useMemo((): AskTarget[] => {
    if (!askState) return []
    return askState.ids.flatMap((id) => {
      const node = findNodeCtx(id)?.node
      return node ? [{ id: anchorId(node), sourceId: node.sourceId, desc: describeNode(node) }] : []
    })
  }, [askState, findNodeCtx])
  /** what a Send-now bubble quotes: the page, the element count and their leading text */
  const askScopeQuote = (): AiScopeQuoteData => {
    const text = askTargets
      .map((target) => target.desc.text?.trim() ?? '')
      .filter(Boolean)
      .join(' / ')
    return {
      label: `${t('aiScopeSlide', { n: current + 1 })} · ${t('aiScopeSelection', { count: askTargets.length })}`,
      ...(text ? { text } : {}),
    }
  }

  /** Viewport rect of a set of element ids; re-measured while the canvas scrolls or zooms */
  const selectionRect = useCallback(
    (ids: string[]): AnchorRect | null => {
      const rel = stageRelRef.current
      const slide = slides[current]
      if (!rel || !slide) return null
      const r = rel.getBoundingClientRect()
      const scale = slide.widthPx > 0 ? r.width / slide.widthPx : 1
      let minX = Infinity
      let minY = Infinity
      let maxX = -Infinity
      let maxY = -Infinity
      for (const id of ids) {
        const ctx = findNodeCtx(id)
        if (!ctx) continue
        // A member of the entered group lies in the px of the group it sits in
        const b = ctx.node.box
        const corners: Array<[number, number]> = ctx.groups
          ? memberCorners({ node: ctx.node, groups: ctx.groups })
          : [
              [b.x, b.y],
              [b.x + b.w, b.y + b.h],
            ]
        for (const [x, y] of corners) {
          minX = Math.min(minX, x)
          minY = Math.min(minY, y)
          maxX = Math.max(maxX, x)
          maxY = Math.max(maxY, y)
        }
      }
      if (!Number.isFinite(minX)) return null
      // Anchor to the visible part of the element and hand the canvas band along:
      // a full-bleed picture would otherwise push the popover over the ribbon
      const view = stageRelRef.current?.closest('.stage-wrap')?.getBoundingClientRect()
      const rect = {
        left: Math.max(r.left + minX * scale, view?.left ?? -Infinity),
        top: Math.max(r.top + minY * scale, view?.top ?? -Infinity),
        right: Math.min(r.left + maxX * scale, view?.right ?? Infinity),
        bottom: Math.min(r.top + maxY * scale, view?.bottom ?? Infinity),
        viewTop: view?.top ?? 0,
        viewBottom: view?.bottom ?? window.innerHeight,
      }
      return rect.right <= rect.left || rect.bottom <= rect.top ? null : rect
    },
    [findNodeCtx, slides, current],
  )

  const getAskAnchorRect = useCallback(
    (): AnchorRect | null => (askState ? selectionRect(askState.ids) : null),
    [askState, selectionRect],
  )

  /** Anchor for the floating Ask AI chip that follows the live selection */
  const getAskTriggerRect = useCallback(
    (): AnchorRect | null => (selectedIds.length > 0 ? selectionRect(selectedIds) : null),
    [selectedIds, selectionRect],
  )

  const openAskPopover = useCallback(() => {
    if (editing || editingCell || selectedIds.length === 0) return
    // Clicking the trigger while the popover is open dismisses it through
    // the capture-phase outside-click handler before onClick runs.
    if (Date.now() - askClosedAtRef.current < 250) return
    // A full queue only disables "Add to queue" inside the popover; "Send now"
    // never touches the queue, so the popover still opens
    setAskState({ ids: selectedIds })
  }, [editing, editingCell, selectedIds])

  const commitAsk = useCallback(
    (instruction: string) => {
      const state = askState
      setAskState(null)
      if (!state) return
      setEditQueue((prev) => {
        if (prev.length >= EDIT_QUEUE_MAX || askTargets.length === 0) return prev
        const item: EditQueueItem = {
          key: globalThis.crypto.randomUUID(),
          slideIndex: current,
          targets: askTargets.map((tg) => ({
            id: tg.id,
            sourceId: tg.sourceId,
            type: tg.desc.type,
          })),
          instruction,
          status: 'pending',
        }
        return [...prev, item]
      })
      // The queue lives in the panel; annotating with it collapsed would look like nothing happened
      setShowAi(() => {
        rememberAiPanelOpen('ai-slides-show-ai', true)
        return true
      })
    },
    [askState, askTargets, current],
  )

  const focusQueueItem = useCallback(
    (key: string) => {
      const item = editQueue.find((it) => it.key === key)
      if (!item) return
      const resolved = resolveQueueItem(slides, item)
      if (!resolved.ok) return
      if (resolved.slideIndex !== current) setCurrent(resolved.slideIndex)
      setEditing(null)
      setSelectedIds(resolved.nodes.map((n) => n.sourceId))
    },
    [editQueue, slides, current],
  )

  const applySlide = useCallback((slideIndex: number, updated: RenderSlide) => {
    setSlides((s) => s.map((sl, i) => (i === slideIndex ? updated : sl)))
    setDirty(true)
  }, [])

  // Effect sliders fire continuously while dragging; each tick costs an IPC round trip
  // (XML patch + full slide relayout). Keep exactly one request in flight and remember
  // only the LATEST pending value — without the gate, requests pile up faster than the
  // main process can serve them and the drag lags further and further behind.
  const effectsInFlight = useRef(false)
  const effectsPending = useRef<{
    slideIndex: number
    targets: ElementTarget[]
    effects: SetEffectsPatch
  } | null>(null)
  // every effects entry point ends here: one request, so one undo step, for all the targets
  const sendEffects = useCallback(
    (slideIndex: number, targets: ElementTarget[], effects: SetEffectsPatch): Promise<void> => {
      if (!targets.length) return Promise.resolve()
      if (effectsInFlight.current) {
        effectsPending.current = { slideIndex, targets, effects }
        return Promise.resolve()
      }
      effectsInFlight.current = true
      return window.slidesApi
        .setEffects({ slideIndex, sourceId: targets[0]!.sourceId, effects, targets })
        .then((r) => {
          if (r) applySlide(slideIndex, r)
        })
        .finally(() => {
          effectsInFlight.current = false
          const p = effectsPending.current
          effectsPending.current = null
          if (p) void sendEffects(p.slideIndex, p.targets, p.effects)
        })
    },
    [applySlide],
  )

  // Shape draw mode (PowerPoint/WPS parity): gallery pick arms the crosshair, the canvas commits the box.
  // The armed kind lives in a ref too: the commit side effect must stay out of the
  // setState updater (StrictMode double-invokes updaters → double insert).
  const drawKindRef = useRef<InsertKind | null>(null)
  const pickShape = useCallback((kind: InsertKind) => {
    setEditing(null)
    setEditingCell(null)
    setSelectedIds([])
    drawKindRef.current = kind
    setDrawKind(kind)
  }, [])
  const commitDraw = useCallback((rect: DrawRect) => {
    const kind = drawKindRef.current
    drawKindRef.current = null
    setDrawKind(null)
    if (kind === 'textbox') void insertActions.insertTextBoxAt(ctxRef.current, rect)
    else if (kind) void insertActions.insertShapeAt(ctxRef.current, kind, rect)
  }, [])
  const insertImage = useCallback(() => insertActions.insertImage(ctxRef.current), [])

  const onBackground = useCallback((op: BgPaneOp, allSlides?: boolean) => {
    const cur = ctxRef.current.current
    return styleActions.onBackground(ctxRef.current, {
      ...op,
      slideIndex: allSlides ? -1 : cur,
      // Mode change / apply-to-all reuses the current slide's background image
      ...(op.kind === 'image' && op.pick === false ? { sourceSlideIndex: cur } : {}),
    })
  }, [])
  // any change of the deck can be a theme change (a variant, a theme, an undo of either)
  useEffect(() => {
    let live = true
    void window.slidesApi.getThemeColors().then((scheme) => {
      if (live) setThemeScheme(scheme)
    })
    return () => {
      live = false
    }
  }, [slides])
  const [themePalette, setThemePalette] = useState<ThemePaletteCell[][] | null>(null)
  useEffect(() => {
    let live = true
    void window.slidesApi.getThemePalette(current).then((grid) => {
      if (live) setThemePalette(grid)
    })
    return () => {
      live = false
    }
  }, [slides, current])
  const applyThemeVariant = useCallback(
    (scheme: ThemeScheme) => styleActions.applyThemeVariant(ctxRef.current, scheme),
    [],
  )
  const applyThemePreset = useCallback(
    (preset: SlideThemePreset) => styleActions.applyThemePreset(ctxRef.current, preset),
    [],
  )
  const onStroke = useCallback(
    (sourceId: string, stroke: EditStrokeOp['stroke'], sameStep?: boolean) =>
      styleActions.onStroke(ctxRef.current, sourceId, stroke, sameStep),
    [],
  )

  const applyDeck = useCallback((all: RenderSlide[], goTo?: number) => {
    setSlides(all)
    if (goTo != null) setCurrent(goTo)
    setSelectedIds([])
    setEditing(null)
    setDirty(true)
    // Notes/comments aren't part of RenderSlide, so the re-fetch below reads them back. A
    // notes draft the user is typing survives unless the batch rewrote that slide's notes
    // (or removed the slide): park it while the stored text is compared, so the re-fetch's
    // flush can't write a stale draft over what the batch wrote via setNotes.
    const draft = notesDraftRef.current
    notesDraftRef.current = null
    if (!draft) {
      setAnnotationsNonce((n) => n + 1)
      return
    }
    const index = notesDraftIndex(draft, all)
    void (index < 0 ? Promise.resolve('') : window.slidesApi.getNotes(index)).then((stored) => {
      const kept = retargetNotesDraft(draft, all, stored)
      const typedSince = notesDraftRef.current
      if (kept && (!typedSince || typedSince.index === draft.index)) {
        notesDraftRef.current = typedSince ? { ...typedSince, index: kept.index } : kept
      }
      setAnnotationsNonce((n) => n + 1)
    })
  }, [])

  const addSlide = useCallback(() => slideActions.addSlide(ctxRef.current), [])
  const addSlideWithLayout = useCallback(
    (layoutPath: string) => slideActions.addSlideWithLayout(ctxRef.current, layoutPath),
    [],
  )

  const copySelected = useCallback(() => clipboardActions.copySelected(ctxRef.current), [])
  const cutSelected = useCallback(() => clipboardActions.cutSelected(ctxRef.current), [])

  /** Insert an external image at PowerPoint's dpi-aware size, centered on the page or drop point. */
  const insertExternalImage = useCallback(
    (base64: string, ext: string, atPx?: { x: number; y: number }) =>
      clipboardActions.insertExternalImage(ctxRef.current, base64, ext, atPx),
    [],
  )

  const insertDroppedMedia = useCallback(
    (file: File, kind: 'video' | 'audio', atPx: { x: number; y: number }) =>
      insertActions.insertDroppedMedia(ctxRef.current, file, kind, atPx),
    [],
  )

  // The clipboard lives in the main process, so a slide copied here can be pasted
  // into any other open deck.
  const [canPasteSlide, setCanPasteSlide] = useState(false)

  // Paste-options floater on the just-pasted slide's thumbnail (PowerPoint-style);
  // clicking an option undoes that paste and redoes it with the chosen mode
  const [pasteFloater, setPasteFloater] = useState<{
    index: number
    mode: PasteSlideMode
  } | null>(null)
  const repasteSlideAs = useCallback(
    (mode: PasteSlideMode) => void clipboardActions.repasteSlideAs(ctxRef.current, mode),
    [],
  )

  const pasteClipboard = useCallback(() => clipboardActions.pasteClipboard(ctxRef.current), [])
  const duplicateSelected = useCallback(
    (ids: string[], dxPx: number, dyPx: number) =>
      clipboardActions.duplicateSelected(ctxRef.current, ids, { dxPx, dyPx, dragged: true }),
    [],
  )

  // ── Format painter operations (clipboard-actions.ts) ────────────────────────
  const onFormatBrushClick = useCallback(
    () => clipboardActions.onFormatBrushClick(ctxRef.current),
    [],
  )
  const onFormatBrushDoubleClick = useCallback(
    () => clipboardActions.onFormatBrushDoubleClick(ctxRef.current),
    [],
  )
  const applyBrushToElement = useCallback(
    (targetId: string) => clipboardActions.applyBrushToElement(ctxRef.current, targetId),
    [],
  )

  /**
   * Format-painter-aware select handler: while the painter is active, intercept clicks →
   * applyBrushToElement, without changing the selection (existing selection preserved).
   */
  const handleCanvasSelect = useCallback(
    (id: string | null, additive = false) => {
      if (brushMode && id) {
        void applyBrushToElement(id)
        return
      }
      if (animPainter && id) animationActions.applyAnimPainter(ctxRef.current, id)
      // Clicking blank/an element outside the group during in-group editing = exit the group
      if (enteredGroupId && (id == null || !groupIdOf(id))) setEnteredGroupId(null)
      setSelAnims([])
      setSelectedId(id, additive)
    },
    [brushMode, animPainter, applyBrushToElement, setSelectedId, enteredGroupId, groupIdOf],
  )

  const handleEnterGroup = useCallback(
    (groupId: string, childId: string | null) => {
      // the format painter and the animation painter take the click for the object itself
      if (brushMode || animPainter) return handleCanvasSelect(groupId)
      setEnteredGroupId(groupId)
      setSelectedIds(childId ? [childId] : [])
    },
    [brushMode, animPainter, handleCanvasSelect],
  )

  const insertTable = useCallback(
    (rows: number, cols: number) => insertActions.insertTable(ctxRef.current, rows, cols),
    [],
  )

  // ── Insert tab extensions (insert-actions.ts): icons / charts / SmartArt / WordArt / fields / links / Zoom / footer / equations / media ──
  const insertIcon = useCallback(
    (def: IconDef, color: string) => insertActions.insertIcon(ctxRef.current, def, color),
    [],
  )
  const insertChart = useCallback(
    (kind: ChartPresetDef['kind']) => insertActions.insertChart(ctxRef.current, kind),
    [],
  )
  const insertSmartArt = useCallback(
    (def: SmartArtDef) => insertActions.insertSmartArt(ctxRef.current, def),
    [],
  )
  const insertWordArt = useCallback(
    (preset: WordArtPreset) => insertActions.insertWordArt(ctxRef.current, preset),
    [],
  )
  const insertField = useCallback(
    (type: 'datetime' | 'slidenum') => insertActions.insertField(ctxRef.current, type),
    [],
  )
  const openLinkDialog = useCallback(() => insertActions.openLinkDialog(ctxRef.current), [])
  const applyLink = useCallback(
    (target: LinkTargetOp | null) => insertActions.applyLink(ctxRef.current, target),
    [],
  )
  const applyRedaction = useCallback(
    (label: string | null) => redactActions.applyRedaction(ctxRef.current, label),
    [],
  )
  const insertZooms = useCallback((mode: zoomActions.ZoomMode, keys: number[]) => {
    setZoomDialog(null)
    if (mode === 'summary') return zoomActions.insertSummaryZoom(ctxRef.current, keys)
    if (mode === 'section') return zoomActions.insertSectionZooms(ctxRef.current, keys)
    return zoomActions.insertSlideZooms(ctxRef.current, keys)
  }, [])
  const openHeaderFooter = useCallback(() => insertActions.openHeaderFooter(ctxRef.current), [])
  const applyHf = useCallback(
    (opts: { footer: string | null; slideNum: boolean; date: string | null; dateAuto: boolean }) =>
      insertActions.applyHf(ctxRef.current, opts),
    [],
  )
  const insertEquation = useCallback(
    (latex: string, target?: insertActions.EquationTarget) =>
      insertActions.insertEquation(ctxRef.current, latex, target),
    [],
  )
  const insertBuiltInEquation = useCallback(
    (latex: string) => {
      const target = eqTargetRef.current
      eqTargetRef.current = undefined
      void insertEquation(latex, target)
    },
    [insertEquation],
  )
  // a double-click on an equation in the open text: its formula, when it has one that can be written back
  const editEquation = useCallback(async (para: number, run: number) => {
    const ctx = ctxRef.current
    const cell = ctx.editingCell && { row: ctx.editingCell.row, col: ctx.editingCell.col }
    const sourceId = ctx.editingCell?.sourceId ?? ctx.editing?.sourceId
    if (!sourceId) return
    const groupId = cell ? undefined : ctx.editing?.groupId
    const latex = await window.slidesApi.equationLatex(ctx.current, sourceId, para, run, {
      ...(cell ? { cell } : {}),
      ...(groupId ? { groupId } : {}),
    })
    if (latex == null) return ctx.setStatus(t('appStatusEquationDisplayOnly'))
    setEqDialog({
      target: { sourceId, replace: { para, run }, ...(cell ? { cell } : {}) },
      latex,
    })
  }, [])
  const insertMediaFile = useCallback(
    (kind: 'video' | 'audio') => insertActions.insertMediaFile(ctxRef.current, kind),
    [],
  )
  const insertModel3dFile = useCallback(() => model3dActions.insertModel3dFile(ctxRef.current), [])
  const toggleScreenRecord = useCallback(() => insertActions.toggleScreenRecord(ctxRef.current), [])

  // Reflect the current page's transition on page/document changes and after edits (undo included)
  const refreshTransition = useCallback(async () => {
    const info = await window.slidesApi.getTransitionInfo(ctxRef.current.current)
    // nothing comes back once the document is gone
    if (!info) return
    setTransition(info.kind)
    setTransInfo(info)
  }, [])
  useEffect(() => {
    if (hasDoc) void refreshTransition()
  }, [hasDoc, current, path, slide, annotationsNonce, refreshTransition])

  const applyTransition = useCallback(
    (kind: TransitionKind, allSlides: boolean) =>
      animationActions.applyTransition(ctxRef.current, kind, allSlides).then(refreshTransition),
    [refreshTransition],
  )
  const setTransitionOptions = useCallback(
    async (patch: {
      variant?: TransitionVariant
      durationMs?: number
      advanceOnClick?: boolean
      advanceMs?: number | null
    }) => {
      const ok = await window.slidesApi.setTransitionOptions({
        slideIndex: ctxRef.current.current,
        ...patch,
      })
      if (!ok) return
      setDirty(true)
      await refreshTransition()
    },
    [refreshTransition],
  )
  const setTransitionSound = useCallback(
    async (choice: 'none' | 'stop' | 'other' | { loop: boolean }) => {
      const slideIndex = ctxRef.current.current
      const sound =
        typeof choice === 'object'
          ? undefined
          : choice === 'other'
            ? await window.slidesApi.pickSoundFile(t('ribbonTransSoundOther').replace(/…$/, ''))
            : choice
      const op = typeof choice === 'object' ? choice : sound ? { sound } : null
      if (!op || !(await window.slidesApi.setTransitionSound({ slideIndex, ...op }))) return
      setDirty(true)
      await refreshTransition()
    },
    [refreshTransition],
  )
  const applyTransitionToAll = useCallback(async () => {
    if (!(await window.slidesApi.applyTransitionToAll(ctxRef.current.current))) return
    setDirty(true)
    setStatus(t('appStatusTransitionAll'))
  }, [])

  // ── Transitions tab: one-shot canvas preview when an effect is clicked (PPT-style) ──
  const [transPreview, setTransPreview] = useState<{
    play: TransitionPlay
    nonce: number
    /** the slide before this one and this one, drawn off screen; left out for Morph */
    frames?: { prev: StageShot | null; next: StageShot }
    /** Morph from the slide before: the show's own tween, over the canvas */
    morph?: {
      from: RenderSlide
      to: RenderSlide
      fromKeys: ShapeKey[]
      toKeys: ShapeKey[]
      durationMs?: number
    }
  } | null>(null)
  const transPreviewRun = useRef(0)
  const previewTransitionOnCanvas = useCallback(async () => {
    const run = ++transPreviewRun.current
    const page = slides[current]
    // what the file has now: a kind or choice just applied is already there
    const info = await window.slidesApi.getTransitionInfo(current)
    const play = transitionPlay(info, Math.random())
    if (!play || !page || run !== transPreviewRun.current) return
    if (play.kind === 'morph') {
      const from = slides[current - 1]
      if (from) {
        const [fromKeys, toKeys] = await Promise.all([
          window.slidesApi.getShapeKeys(current - 1),
          window.slidesApi.getShapeKeys(current),
        ])
        if (run !== transPreviewRun.current) return
        setTransPreview({
          play,
          nonce: run,
          // unset, the tween runs for as long as the show's does
          morph: { from, to: page, fromKeys, toKeys, durationMs: info?.durationMs ?? undefined },
        })
        return
      }
      // the first slide has nothing to morph from
      // drop the class for one frame so previewing again restarts the animation
      setTransPreview(null)
      requestAnimationFrame(() => setTransPreview({ play, nonce: run }))
      return
    }
    // Loaded on demand: the Konva stages pull react-konva into every importer otherwise
    const { FrameRenderer } = await import('./video-export/frames')
    if (run !== transPreviewRun.current) return
    const ratio = window.devicePixelRatio || 1
    const renderer = new FrameRenderer(
      Math.round(page.widthPx * ratio),
      Math.round(page.heightPx * ratio),
      images,
    )
    try {
      const before = slides[current - 1]
      // a Dynamic Content transition needs each page's background and content apart
      const shot = (s: RenderSlide): StageShot =>
        Object.assign(
          renderer.slideFrame(s, new Map()),
          WHOLE_PAGE.includes(play.kind as TransitionKind) ? renderer.slideParts(s, new Map()) : {},
        )
      setTransPreview({
        play,
        nonce: run,
        frames: { prev: before ? shot(before) : null, next: shot(page) },
      })
    } finally {
      renderer.dispose()
    }
  }, [slides, current, images])

  // ── Animations tab: current page's animation list (refreshed after page switch/edit/undo; re-fetched whenever the slide identity changes) ──
  useEffect(() => {
    if (!hasDoc) {
      setAnimations([])
      return
    }
    let cancelled = false
    void window.slidesApi.getAnimations(current).then((items) => {
      if (!cancelled) setAnimations(items)
    })
    return () => {
      cancelled = true
    }
  }, [hasDoc, current, path, slide, annotationsNonce])

  // Clear pane selection and preview on page switch
  useEffect(() => {
    setSelAnims([])
    setAnimPreview(0)
    setHoverAnim(null)
  }, [current, path])

  // selecting on the slide lets go of the pane's effect: the next gallery pick adds
  const selectionKey = selectedIds.join('\n')
  // rows that arrive late, read back after a shape was picked, do not join that shape
  useEffect(() => {
    if (selectionKey && selAnims.length) setSelAnims([])
  }, [selectionKey, selAnims])

  // PowerPoint: rows picked in the pane are the selection, the shapes on the slide are let go of
  const selectAnimRows = useCallback(
    (rows: number[]) => {
      setSelAnims(rows)
      if (rows.length) setSelectedIds([])
    },
    [setSelectedIds],
  )

  const pickMotionPath = useCallback((row: number) => selectAnimRows([row]), [selectAnimRows])

  // Effect Options > Sequence: how the next effect applied to a text shape is laid out
  const [animSequence, setAnimSequence] = useState<AnimSequence>('asOne')
  // Preview > AutoPreview: play an effect when it is applied (PowerPoint has it on)
  const [autoPreview, setAutoPreview] = useState(
    () => localStorage.getItem(AUTO_PREVIEW_KEY) !== '0',
  )

  const applyAnimation = useCallback(
    (effect: AnimEffectKind) => animationActions.applyAnimation(ctxRef.current, effect),
    [],
  )
  const addAnimation = useCallback(
    (effect: AnimEffectKind) => animationActions.addAnimation(ctxRef.current, effect),
    [],
  )
  const applyMotionPath = useCallback(
    (path: string) => animationActions.applyMotionPath(ctxRef.current, path),
    [],
  )
  const setAnimMotionPath = useCallback(
    (path: string) => animationActions.setAnimMotionPath(ctxRef.current, path),
    [],
  )
  const setAnimPathLocked = useCallback(
    (locked: boolean) => animationActions.setAnimPathLocked(ctxRef.current, locked),
    [],
  )
  const startPathDraw = useCallback((kind: PathDrawKind) => {
    const draw = animationActions.pathDrawTargets(ctxRef.current)
    if (draw) setPathDraw({ ...draw, kind, fromCentre: animPaneShownRef.current })
  }, [])
  const pathDrawRef = useRef(pathDraw)
  pathDrawRef.current = pathDraw
  const endPathDraw = useCallback((paths: Record<string, string> | null) => {
    const draw = pathDrawRef.current
    setPathDraw(null)
    if (draw && paths) animationActions.applyDrawnMotionPath(ctxRef.current, paths)
  }, [])
  const reverseAnimMotionPath = useCallback(
    () => animationActions.reverseAnimMotionPath(ctxRef.current),
    [],
  )
  const reshapeAnimMotionPath = useCallback(
    (path: string) => animationActions.setAnimMotionPath(ctxRef.current, path, false),
    [],
  )

  // a selected member stands for its top-level group on the Animations tab
  const animSubjectIds = useMemo(
    () => animationActions.animSubjects({ slides, current, selectedIds }),
    [slides, current, selectedIds],
  )
  const animSubjectId = animSubjectIds[0]

  const timingIdx = useMemo(
    () => animationActions.timingRowOf({ animations, selAnims }, animSubjectId),
    [selAnims, animations, animSubjectId],
  )

  const canDrawPath = useMemo(
    () =>
      !!animationActions.pathDrawTargets({ slides, current, selectedIds, animations, selAnims }),
    [slides, current, selectedIds, animations, selAnims],
  )

  const timingMixed = useMemo(
    () => animationActions.mixedAnimTiming({ animations, selAnims }),
    [animations, selAnims],
  )

  // the slide's motion paths are drawn on it while the Animations tab or the pane is open
  const canvasMotionPaths = useMemo(
    () => canvasMotionPathsOf(animations, timingIdx, animTabOpen || showAnimPane, pathEdit),
    [animations, timingIdx, animTabOpen, showAnimPane, pathEdit],
  )
  const pathEditing = canvasMotionPaths.some((p) => p.editing)
  useEffect(() => {
    if (!pathEditing) setPathEdit(null)
  }, [pathEditing])
  useEscOverlay(pathEditing, () => setPathEdit(null))
  // the drawing belongs to the object or the effects it was started for, on the slide it is on
  useEffect(() => {
    if (!pathDraw) return
    const kept = pathDraw.rows
      ? selectedIds.length === 0 &&
        pathDraw.rows.join() === animationActions.selectedAnimRows({ animations, selAnims }).join()
      : pathDraw.sourceIds.join('\n') === animSubjectIds.join('\n')
    if (!kept || editing) setPathDraw(null)
  }, [pathDraw, selectedIds, animations, selAnims, animSubjectIds, editing])
  useEffect(() => setPathDraw(null), [current, path, viewMode])
  useEscOverlay(!!pathDraw, () => setPathDraw(null))

  // a hidden object has no node to click in the show
  const listTriggerObjects = useCallback(
    async () => (await window.slidesApi.listObjects(current)).filter((row) => !row.hidden),
    [current],
  )

  const patchAnimTiming = useCallback(
    (patch: Parameters<typeof animationActions.patchAnimTiming>[1]) =>
      animationActions.patchAnimTiming(ctxRef.current, patch),
    [],
  )
  const moveAnimation = useCallback(
    (idx: number, dir: -1 | 1, lineOf?: animationActions.AnimLineOf) =>
      animationActions.moveAnimation(ctxRef.current, idx, dir, lineOf),
    [],
  )
  const deleteAnimation = useCallback(
    (idx: number, lineOf?: animationActions.AnimLineOf) =>
      animationActions.deleteAnimation(ctxRef.current, idx, lineOf),
    [],
  )

  /** Selected shape's current animation effect (gallery highlight: first match). */
  const selectedAnimEffect = useMemo(
    () => animationActions.galleryEffectOf({ animations, selAnims }, animSubjectId),
    [animSubjectId, animations, selAnims],
  )

  // with no shape selected the galleries list what the shapes of the selected rows can take
  const selectionAnimText = useMemo(
    () =>
      animationActions.animSelectionText({
        slides,
        current,
        selectedIds: selectedIds.length
          ? selectedIds
          : animationActions
              .selectedAnimRows({ animations, selAnims })
              .map((i) => animations[i]!.sourceId),
      }),
    [slides, current, selectedIds, animations, selAnims],
  )

  const toggleAnimPane = useCallback(() => {
    setShowAnimPane((v) => {
      if (!v) {
        setShowFormat(false)
        setShowBgFormat(false)
        setShowComments(false)
        setShowNarrPane(false)
      }
      return !v
    })
  }, [])

  const narration = useNarration({
    slides,
    current,
    active: hasDoc && (showNarrPane || narrTabOpen || !!narrDlg || videoDlgOpen),
    applyDeck,
    aiSettings,
    flush: flushNotes,
  })

  /** Open the format-background pane (Design tab button / canvas context menu) */
  const openBgFormat = useCallback(() => {
    setShowBgFormat(true)
    setShowFormat(false)
    setShowAnimPane(false)
    setShowComments(false)
    setShowNarrPane(false)
  }, [])

  /** Open the format pane (Home ribbon toggle / element context menu); never auto-opens on selection */
  const openFormat = useCallback((section?: FormatSection) => {
    setShowFormat(true)
    setShowBgFormat(false)
    setShowAnimPane(false)
    setShowComments(false)
    setShowNarrPane(false)
    if (section) setFormatSection((cur) => ({ section, nonce: (cur?.nonce ?? 0) + 1 }))
  }, [])

  // ── Slide show tab (show-actions.ts): start show / presenter view / hide slide ──
  const startSlideShow = useCallback(
    (fromStart: boolean) => showActions.startSlideShow(ctxRef.current, fromStart),
    [],
  )
  const exitSlideShow = useCallback(
    (lastIndex: number, ink?: ShowInk) => showActions.exitSlideShow(ctxRef.current, lastIndex, ink),
    [],
  )

  // ── Custom shows: the file's list, re-read when the deck, its history or its slide count changes ──
  const fileCustomShows = useRef('[]')
  const sharedShowsSeen = useRef(0)
  useEffect(() => {
    setCustomShowDlgOpen(false)
  }, [hasDoc, path, annotationsNonce, slides.length])
  useEffect(() => {
    if (!hasDoc) {
      setCustomShows([])
      return
    }
    let stale = false
    const shared = sharedShowsSeen.current !== sharedEditNonce
    sharedShowsSeen.current = sharedEditNonce
    void window.slidesApi.getCustomShows().then((answer) => {
      if (stale) return
      const stored = answer ?? []
      // this window's own write comes back too: the list on screen may already be ahead of it
      if (shared && JSON.stringify(stored) === fileCustomShows.current) return
      fileCustomShows.current = JSON.stringify(stored)
      if (stored.length > 0 || !path) {
        setCustomShows(fromStoredShows(stored))
        return
      }
      // shows made before they were kept in the file: shown here, written at the next change
      try {
        const parsed: unknown = JSON.parse(
          localStorage.getItem(`ai-slides-custom-shows:${path}`) ?? '[]',
        )
        setCustomShows(Array.isArray(parsed) ? (parsed as CustomShow[]) : [])
      } catch {
        setCustomShows([])
      }
    })
    return () => {
      stale = true
    }
  }, [hasDoc, path, annotationsNonce, sharedEditNonce, slides.length])

  const commitCustomShows = useCallback(
    () => void showActions.commitCustomShows(ctxRef.current, fileCustomShows),
    [],
  )
  const playCustomShow = useCallback(
    (show: CustomShow) => {
      commitCustomShows()
      showActions.playCustomShow(ctxRef.current, show)
    },
    [commitCustomShows],
  )
  const startRehearseShow = useCallback(() => showActions.startRehearseShow(ctxRef.current), [])
  const onRehearseDone = useCallback(
    (perPageSec: number[]) => showActions.onRehearseDone(ctxRef.current, perPageSec),
    [],
  )
  const saveRehearseTimings = useCallback(() => showActions.saveRehearseTimings(ctxRef.current), [])
  const startRecordShow = useCallback(
    (fromStart: boolean) => showActions.startRecordShow(ctxRef.current, fromStart),
    [],
  )
  const onRecordDone = useCallback(
    (take: Promise<NarrationTake | null>) => showActions.onRecordDone(ctxRef.current, take),
    [],
  )
  const saveRecording = useCallback(() => showActions.saveRecording(ctxRef.current), [])
  const clearNarration = useCallback(
    (all: boolean) => void showActions.clearNarration(ctxRef.current, all),
    [],
  )
  const startPresenterView = useCallback(
    (fromStart: boolean) => showActions.startPresenterView(ctxRef.current, fromStart),
    [],
  )
  const exitPresenterView = useCallback(
    (lastIndex: number, ink?: ShowInk) =>
      showActions.exitPresenterView(ctxRef.current, lastIndex, ink),
    [],
  )
  const switchShowToPresenter = useCallback(
    (lastIndex: number, ink?: ShowInk, linked?: LinkedShow, sequence?: ShowSeqState) =>
      showActions.switchShowToPresenter(ctxRef.current, lastIndex, ink, linked, sequence),
    [],
  )
  const switchPresenterToShow = useCallback(
    (lastIndex: number, sequence?: ShowSeqState) =>
      showActions.switchPresenterToShow(ctxRef.current, lastIndex, sequence),
    [],
  )
  const toggleHidden = useCallback(
    () =>
      showActions.setSlidesHidden(
        ctxRef.current,
        ctxRef.current.selectedSlides,
        !ctxRef.current.slide?.hidden,
      ),
    [],
  )

  // Picture crop / cutout (picture-edit-actions.ts)
  const startCrop = useCallback(() => pictureEditActions.startCrop(ctxRef.current), [])
  const commitCrop = useCallback(
    (
      rect: { l: number; t: number; r: number; b: number } | null,
      frame: { x: number; y: number; w: number; h: number },
    ) => pictureEditActions.commitCrop(ctxRef.current, rect, frame),
    [],
  )
  const cancelCrop = useCallback(() => pictureEditActions.cancelCrop(ctxRef.current), [])
  const startCutout = useCallback(() => pictureEditActions.startCutout(ctxRef.current), [])
  const replacePicture = useCallback(() => pictureEditActions.replacePicture(ctxRef.current), [])
  const applyCutout = useCallback(
    (pngDataUrl: string) => pictureEditActions.applyCutout(ctxRef.current, pngDataUrl),
    [],
  )

  // Grouping / alignment (arrange-actions.ts)
  const alignSelected = useCallback(
    (op: Parameters<typeof arrangeActions.alignSelected>[1]) =>
      arrangeActions.alignSelected(ctxRef.current, op),
    [],
  )
  const flipSelected = useCallback(
    (axis: 'h' | 'v') => arrangeActions.flipSelected(ctxRef.current, axis),
    [],
  )
  const rotateSelected = useCallback(
    (deltaDeg: number) => arrangeActions.rotateSelected(ctxRef.current, deltaDeg),
    [],
  )

  // Loaded on every slide switch (not just while the pane is open): the
  // collapsed add-notes bar shows the current slide's first note line
  useEffect(() => {
    if (!hasDoc) return
    let cancelled = false
    void flushNotes()
      .then(() =>
        Promise.all([
          window.slidesApi.getNotes(current),
          window.slidesApi.getNotesEquations(current),
        ]),
      )
      .then(([t, equations]) => {
        if (cancelled) return
        notesLoadedRef.current = { index: current, text: t }
        setNotesText(t)
        setNotesMaths(notesMathOf(equations))
        setNotesFor(current)
      })
    return () => {
      cancelled = true
    }
  }, [hasDoc, current, path, annotationsNonce, flushNotes])

  // Set Up Show is not in RenderSlide either: read it with the deck, and again after undo/redo
  useEffect(() => {
    if (hasDoc) loadShowSetup()
  }, [hasDoc, path, annotationsNonce, sharedEditNonce, loadShowSetup])
  // an undo, a redo or another window of the deck can take Always Open Read-Only back or put it on again
  useEffect(() => {
    if (!hasDoc || annotationsNonce + sharedEditNonce === 0) return
    void Promise.resolve(window.slidesApi.getReadOnly?.())
      .catch(() => null)
      .then((state) => state && setReadOnlyRecommended(state.recommended))
  }, [hasDoc, annotationsNonce, sharedEditNonce])
  const reloadGrid = grid.reload
  useEffect(() => {
    if (hasDoc) reloadGrid()
  }, [hasDoc, path, reloadGrid])

  const onNotesChange = useCallback(
    (text: string) => {
      // the box still shows the slide just left: what is typed now would be stored against this one
      if (!notesLoadedFor(notesLoadedRef.current, current)) return
      setNotesText(text)
      notesDraftRef.current = startNotesDraft(
        notesDraftRef.current,
        notesLoadedRef.current,
        current,
        text,
        ctxRef.current.slides[current]?.partPath,
      )
    },
    [current],
  )

  // ── Comments: fetch the current page's list on page switch/document change/undo (the ribbon badge uses it too) ──────────
  useEffect(() => {
    if (!hasDoc) {
      setComments([])
      return
    }
    let cancelled = false
    void window.slidesApi.getComments(current).then((c) => {
      if (!cancelled) setComments(c)
    })
    return () => {
      cancelled = true
    }
  }, [hasDoc, current, path, annotationsNonce])

  const addComment = useCallback(
    async (text: string) => {
      const r = await window.slidesApi.addComment({ slideIndex: current, text })
      if (r) {
        setComments(r)
        setDirty(true)
        setStatus(t('appStatusCommentAdded'))
      }
    },
    [current],
  )

  const deleteComment = useCallback(
    async (c: SlideComment) => {
      const r = await window.slidesApi.deleteComment({
        slideIndex: current,
        authorId: c.authorId,
        idx: c.idx,
      })
      if (r) {
        setComments(r)
        setDirty(true)
      }
    },
    [current],
  )

  const openComments = useCallback((focus: boolean) => {
    setShowComments(true)
    setShowFormat(false)
    setShowBgFormat(false)
    setShowAnimPane(false)
    setShowNarrPane(false)
    if (focus) setCommentsFocusNonce((n) => n + 1)
  }, [])

  // The pane's rows follow the slide: any edit that redraws it may have added, removed or reordered objects
  useEffect(() => {
    if (!showSelPane || !slide) {
      setObjectRows([])
      return
    }
    let stale = false
    void window.slidesApi.listObjects(current).then((rows) => {
      if (!stale) setObjectRows(rows)
    })
    return () => {
      stale = true
    }
  }, [showSelPane, slide, current])

  // Hiding, showing and renaming reparse the slide, which renews every element id on it
  const setObjectsHidden = async (sourceIds: string[], hidden: boolean): Promise<void> => {
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    const r = await window.slidesApi.setObjectsHidden({ slideIndex: current, sourceIds, hidden })
    if (!r) return
    setSelectedIds([])
    applySlide(current, r)
  }
  const renameObject = async (sourceId: string, name: string): Promise<void> => {
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    const wasSelected = selectedIds.includes(sourceId)
    const r = await window.slidesApi.renameObject({ slideIndex: current, sourceId, name })
    if (!r) return
    setSelectedIds(wasSelected ? [r.sourceId] : [])
    applySlide(current, r.slide)
  }

  const setObjectsLocked = async (sourceIds: string[], locked: boolean): Promise<void> => {
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    await arrangeActions.setObjectsLocked(ctxRef.current, sourceIds, locked)
  }
  // a group member's lock list is in its group's bytes: the pane keeps its tick for the session
  const [idRenewal] = useState(createIdRenewal)
  const setAspectLocked = async (sourceId: string, locked: boolean): Promise<void> => {
    if (!slide?.nodes.some((n) => n.sourceId === sourceId)) return
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    await idRenewal.track(arrangeActions.setObjectsLocked(ctxRef.current, [sourceId], locked, true))
  }
  const editGroupMember = async (
    groupId: string,
    nvId: string,
    edit: EditGroupMemberOp['edit'],
  ): Promise<void> => {
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    await arrangeActions.editGroupMembers(ctxRef.current, groupId, [nvId], edit)
  }
  const moveObject = async (sourceId: string, toIndex: number): Promise<void> => {
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    const r = await window.slidesApi.moveObject({ slideIndex: current, sourceId, toIndex })
    if (!r) return
    applySlide(current, r)
    setDirty(true)
  }

  // Reorder Objects: the visible top-level objects back to front, or only those overlapping the picked one
  const reorderLayers = useMemo(() => {
    if (!reorderView || !slide) return []
    const nodes = slide.nodes.filter((n) => !n.decoration)
    if (!reorderView.overlapOnly) return nodes
    const around = selectedIds[0] ? arrangeActions.overlappingIds(slide, selectedIds[0]) : []
    return nodes.filter((n) => around.includes(n.sourceId))
  }, [reorderView, slide, selectedIds])
  const applyLayerOrder = async (order: string[]): Promise<void> => {
    // the pane lists frontmost first and includes the hidden objects, which keep their places
    const all = objectRows.map((row) => row.sourceId).reverse()
    const r = await window.slidesApi.setObjectOrder({
      slideIndex: current,
      sourceIds: mergeLayerOrder(all, order),
    })
    if (!r) return
    applySlide(current, r)
    setDirty(true)
  }
  const canvasSnap = useMemo<SnapOptions>(() => {
    const shown = showGuides ? [...guides, ...inherited.layout, ...inherited.master] : []
    const w = slide?.widthPx ?? 0
    const h = slide?.heightPx ?? 0
    return {
      smart: grid.smartGuides,
      gridStep: grid.snapToGrid ? grid.gridSpacing * w : null,
      guideV: shown.filter((g) => g.axis === 'v').map((g) => g.pos * w),
      guideH: shown.filter((g) => g.axis === 'h').map((g) => g.pos * h),
    }
  }, [
    showGuides,
    guides,
    inherited,
    slide?.widthPx,
    slide?.heightPx,
    grid.smartGuides,
    grid.snapToGrid,
    grid.gridSpacing,
  ])
  const arrangeState: ArrangeState = {
    hasDoc,
    editing: !!editing || !!editingCell,
    hasSelection: selectedIds.length > 0,
    picked: selectedIds.length,
    alignTo: effectiveAlignTarget(alignPref, selectedIds.length),
    canDistribute:
      selectedIds.length >= 3 ||
      (selectedIds.length > 0 && effectiveAlignTarget(alignPref, selectedIds.length) === 'slide'),
    canReorder: (slide?.nodes.filter((n) => !n.decoration).length ?? 0) >= 2,
    canReorderOverlap:
      !!slide &&
      selectedIds.length === 1 &&
      arrangeActions.overlappingIds(slide, selectedIds[0]!).length >= 2,
  }

  // the source deck is dropped with the pane
  const closeReusePane = useCallback(() => {
    setReuseSource(null)
    void window.slidesApi.reuseClose()
  }, [])
  const reuseOpenRef = useRef(false)
  reuseOpenRef.current = !!reuseSource
  // another pane opened beside the slide, or the deck went away: Reuse Slides gives way
  const reuseOpen = !!reuseSource
  useEffect(() => {
    if (!reuseOpen) return
    if (
      !hasDoc ||
      showFormat ||
      showBgFormat ||
      showAnimPane ||
      showComments ||
      showSelPane ||
      showNarrPane
    )
      closeReusePane()
  }, [
    reuseOpen,
    hasDoc,
    showFormat,
    showBgFormat,
    showAnimPane,
    showComments,
    showSelPane,
    showNarrPane,
    closeReusePane,
  ])
  const otherPaneOpen =
    reuseOpen ||
    showFormat ||
    showBgFormat ||
    showAnimPane ||
    showComments ||
    showSelPane ||
    showNarrPane
  useEffect(() => {
    if (otherPaneOpen || !hasDoc) setThesaurus(null)
  }, [otherPaneOpen, hasDoc])

  const toggleNarrPane = useCallback(() => {
    setShowNarrPane((v) => {
      if (!v) {
        setShowFormat(false)
        setShowBgFormat(false)
        setShowAnimPane(false)
        setShowComments(false)
        setShowSelPane(false)
      }
      return !v
    })
  }, [])

  const toggleSelPane = useCallback(() => {
    setShowSelPane((v) => {
      if (!v) {
        setShowFormat(false)
        setShowBgFormat(false)
        setShowAnimPane(false)
        setShowComments(false)
        setShowNarrPane(false)
      }
      return !v
    })
  }, [])

  // ── View modes ──────────────────────────────────────────────────────────
  const onViewMode = useCallback((mode: SlidesViewMode) => {
    setViewMode(mode)
    setEditing(null)
    setSelectedIds([])
    setCtxMenu(null)
  }, [])

  // ── Master editing view (full-screen overlay; edits go through slides:master-* IPC) ────────────
  const enterMasterView = useCallback(
    async (view: MasterViewKind = 'slide') => {
      if (!hasDoc) return
      // text being typed is kept: the master view opens over a committed slide
      await flushActiveEdit(ctxRef.current)
      await editCommitted(ctxRef.current)
      // switching from another master: text being typed there commits as its editor loses the focus
      if (ctxRef.current.masterItems && document.activeElement instanceof HTMLElement)
        document.activeElement.blur()
      setEditing(null)
      setEditingCell(null)
      setSelectedIds([])
      setCtxMenu(null)
      const r = await window.slidesApi.masterEnter(masterFitWidth(view), view)
      if (!r?.items.length) return
      setMasterView(r.view)
      setMasterItems(r.items)
    },
    [hasDoc],
  )

  // The Notes Page view follows the notes master; undo and redo can change it under the view
  useEffect(() => {
    if (!hasDoc || viewMode !== 'notes') return
    let cancelled = false
    void window.slidesApi.notesPageFrames().then((info) => {
      if (!cancelled) setNotesFrames(info?.frames ?? null)
    })
    void window.slidesApi.notesPageTexts([current]).then(([texts]) => {
      if (!cancelled) setNotesTexts({ index: current, texts: texts ?? [] })
    })
    return () => {
      cancelled = true
    }
  }, [hasDoc, viewMode, slides, current, annotationsNonce])

  // Cell Text Layout's OK: the same commands the ribbon runs, as one undo step
  const applyCellTextLayout = async (change: CellTextLayoutChange): Promise<void> => {
    const steps = [
      change.margins && (() => tableActions.marginsTarget(ctxRef.current, change.margins!)),
      change.anchor &&
        (() => tableActions.anchorTarget(ctxRef.current, change.anchor!, change.centered)),
      change.vert && (() => applyTextDirection(() => ctxRef.current, change.vert!)),
    ].filter((step): step is () => Promise<void> => !!step)
    if (!steps.length) return
    await flushActiveEdit(ctxRef.current)
    const batch = steps.length > 1 && (await window.slidesApi.beginHistoryBatch())
    try {
      for (const step of steps) {
        const before = ctxRef.current.slide
        await step()
        // the next command reads the table as this one left it
        for (let i = 0; i < 40 && ctxRef.current.slide === before; i++) {
          await new Promise((r) => setTimeout(r, 25))
        }
      }
    } finally {
      if (batch) await window.slidesApi.endHistoryBatch()
    }
  }

  // the guides the slide shows from its layout and master; read again when the slide changes
  // (another layout) and when Slide Master view closes
  const masterOpen = !!masterItems
  useEffect(() => {
    if (!slide || !showGuides || masterOpen) {
      setInherited(NO_INHERITED_GUIDES)
      return
    }
    let live = true
    void window.slidesApi
      .inheritedGuides(current)
      .catch(() => NO_INHERITED_GUIDES)
      .then((found) => live && setInherited(found))
    return () => {
      live = false
    }
  }, [slide, current, showGuides, masterOpen])

  // what a printout is made from: a new value whenever an edit has landed in the slides or in
  // what RenderSlide does not carry (notes, the notes and handout headers and footers)
  const printContent = useMemo(
    () => ({ slides, pages: annotationsNonce }),
    [slides, annotationsNonce],
  )

  const closeMasterView = useCallback(async () => {
    const all = await window.slidesApi.masterClose()
    setMasterItems(null)
    if (all) {
      // The inheritance chain changed: replace the whole render tree (all-new element ids)
      setSlides(all)
      setSelectedIds([])
    }
    void window.slidesApi.isDirty().then(setDirty)
    void window.slidesApi.notesPageFrames().then((info) => setNotesFrames(info?.frames ?? null))
  }, [])

  const zoomToFit = useCallback(() => {
    const z = fitZoom(slide)
    lastFitRef.current = z
    setZoom(z)
  }, [fitZoom, slide])

  // Reading view: ←/→/↑/↓/space page turn, Esc exit (capture beats the generic shortcuts)
  useEffect(() => {
    if (viewMode !== 'reading') return
    const onKey = (e: KeyboardEvent) => {
      if (isModalOpen()) return
      if (e.key === 'Escape') {
        e.preventDefault()
        setViewMode('normal')
      } else if (
        e.key === 'ArrowRight' ||
        e.key === 'ArrowDown' ||
        e.key === ' ' ||
        e.key === 'PageDown' ||
        e.key === 'Enter'
      ) {
        e.preventDefault()
        setCurrent((c) => Math.min(c + 1, slides.length - 1))
      } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp' || e.key === 'PageUp') {
        e.preventDefault()
        setCurrent((c) => Math.max(c - 1, 0))
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [viewMode, slides.length])

  // Reading view follows window size
  const [winSize, setWinSize] = useState({ w: window.innerWidth, h: window.innerHeight })
  useEffect(() => {
    if (viewMode !== 'reading') return
    const onResize = () => setWinSize({ w: window.innerWidth, h: window.innerHeight })
    onResize()
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [viewMode])

  // ── Section management ─────────────────────────────────────────────────
  // Section data follows document refreshes: open/edit/undo/save all swap the slides array reference; re-fetch here in one place
  useEffect(() => {
    if (!hasDoc) {
      setSections([])
      return
    }
    let alive = true
    void window.slidesApi.getSections().then((r) => {
      if (alive) setSections(r ?? [])
    })
    return () => {
      alive = false
    }
  }, [hasDoc, slides])

  const addSectionAt = useCallback(
    (index: number) => slideActions.addSectionAt(ctxRef.current, index),
    [],
  )

  // ── Thumbnail drag reorder ────────────────────────────────────────────────
  const [dragThumb, setDragThumb] = useState<number | null>(null)
  /** Insert position: 0..slides.length, value k means insert before page k */
  const [dropPos, setDropPos] = useState<number | null>(null)

  const moveSlidesTo = useCallback(
    (indexes: number[], insertAt: number) =>
      slideActions.moveSlidesTo(ctxRef.current, indexes, insertAt),
    [],
  )

  /** Click / Shift-click / Ctrl-click on a thumbnail (PowerPoint selection model) */
  const selectThumb = (i: number, e?: React.MouseEvent) => {
    const next = clickSelection({ selected: selectedSlides, current }, i, {
      shift: !!e?.shiftKey,
      toggle: !!e && (e.metaKey || e.ctrlKey),
    })
    setCurrent(next.current)
    setSelectedSlides(next.selected)
    setSelectedIds([])
    setEditing(null)
  }

  /** Right-click inside the selection keeps it; elsewhere it selects the clicked slide alone */
  const openThumbMenu = (i: number, e: React.MouseEvent) => {
    e.preventDefault()
    if (!selectedSlides.includes(i)) selectThumb(i)
    else {
      setSelectedIds([])
      setEditing(null)
    }
    void window.slidesApi.hasSlideClipboard().then(setCanPasteSlide)
    setCtxMenu({ kind: 'thumb', x: e.clientX, y: e.clientY, index: i })
  }

  /** Grabbing a selected thumbnail drags the whole selection */
  const dragBlock = (grabbed: number) =>
    selectedSlides.includes(grabbed) ? selectedSlides : [grabbed]

  /** Drag props shared by the thumbnail list / sorter view; horizontal = sorter grid (front/back half decided by X) */
  const thumbDragProps = (i: number, horizontal = false) => ({
    draggable: true,
    onDragStart: (e: React.DragEvent) => {
      e.dataTransfer.effectAllowed = 'move'
      if (!selectedSlides.includes(i)) selectThumb(i)
      setDragThumb(i)
    },
    onDragOver: (e: React.DragEvent) => {
      if (dragThumb == null) return
      e.preventDefault()
      e.dataTransfer.dropEffect = 'move'
      const r = e.currentTarget.getBoundingClientRect()
      const before = horizontal
        ? e.clientX < r.left + r.width / 2
        : e.clientY < r.top + r.height / 2
      setDropPos(before ? i : i + 1)
    },
    onDrop: (e: React.DragEvent) => {
      // no reorder in flight: an OS file drop — leave it to the drop-open bridge
      if (dragThumb == null) return
      e.preventDefault()
      // Recompute at the drop point (don't read dropPos state: the last dragover's setState may not have committed yet)
      const r = e.currentTarget.getBoundingClientRect()
      const before = horizontal
        ? e.clientX < r.left + r.width / 2
        : e.clientY < r.top + r.height / 2
      void moveSlidesTo(dragBlock(dragThumb), before ? i : i + 1)
      setDragThumb(null)
      setDropPos(null)
    },
    onDragEnd: () => {
      setDragThumb(null)
      setDropPos(null)
    },
  })

  const gapPos = ctxMenu?.kind === 'gap' ? ctxMenu.pos : null

  /** Drag visual state classes: source page dragging; drop point k draws a line on page k's top edge, the end drop point on the last page's bottom edge */
  const thumbDragCls = (i: number) => {
    const mark = dropPos ?? gapPos
    const dragging = dragThumb != null && dragBlock(dragThumb).includes(i)
    return `${dragging ? ' dragging' : ''}${
      mark === i ? ' drop-before' : mark === i + 1 && i === slides.length - 1 ? ' drop-after' : ''
    }`
  }

  /** Right-click on the rail / sorter blank space: insertion point = first page whose centre lies past the pointer (reading order) */
  const onGapContextMenu = (e: React.MouseEvent<HTMLDivElement>, horizontal = false) => {
    if ((e.target as Element).closest('.thumb, .sorter-item, .section-header')) return
    e.preventDefault()
    let pos = -1
    let last = -1
    for (const el of e.currentTarget.querySelectorAll<HTMLElement>('[data-index]')) {
      const i = Number(el.dataset.index)
      last = Math.max(last, i)
      if (pos >= 0) continue
      const r = el.getBoundingClientRect()
      const after = horizontal
        ? r.top > e.clientY || (e.clientY <= r.bottom && e.clientX < r.left + r.width / 2)
        : e.clientY < r.top + r.height / 2
      if (after) pos = i
    }
    if (pos < 0) pos = last + 1
    void window.slidesApi.hasSlideClipboard().then(setCanPasteSlide)
    setCtxMenu({ kind: 'gap', x: e.clientX, y: e.clientY, pos })
  }
  const commitRenameSection = useCallback(
    () => slideActions.commitRenameSection(ctxRef.current),
    [],
  )

  const toggleSection = useCallback((id: string) => {
    setCollapsedSecs((prev) => {
      const next = new Set(prev)
      if (next.has(id)) next.delete(id)
      else next.add(id)
      return next
    })
  }, [])

  const sectionGroups = useMemo(
    () => groupSections(sections, slides.length),
    [sections, slides.length],
  )
  const sorterViewRef = useRef<HTMLDivElement | null>(null)
  const visibleThumbs = useVisibleThumbs(thumbsListRef, '.thumb', [
    slides.length,
    sectionGroups,
    collapsedSecs,
    showThumbs,
    viewMode,
  ])
  const visibleSorterItems = useVisibleThumbs(sorterViewRef, '.sorter-item', [
    slides.length,
    viewMode,
  ])

  /** Canvas right-click: select the hit element first (replace the selection if it isn't in it), clear selection on blank */
  const onCanvasContextMenu = useCallback(
    (sourceId: string | null, x: number, y: number, cell?: { row: number; col: number }) => {
      if (editing) return
      // The clipboard may have been filled from another window (or externally) since our last copy
      void window.slidesApi.clipboardProbe().then(setHasClipboard)
      if (sourceId) {
        setSelectedIds((prev) => (prev.includes(sourceId) ? prev : [sourceId]))
        if (cell) {
          setTableRange((prev) => {
            const node = ctxRef.current.slide?.nodes.find((n) => n.sourceId === sourceId)
            const inside =
              prev?.sourceId === sourceId &&
              node?.type === 'table' &&
              cellsInRange(node.cells, prev).some((c) => c.row === cell.row && c.col === cell.col)
            return inside ? prev : { sourceId, anchor: cell, focus: cell }
          })
        }
        setCtxMenu({ kind: 'element', x, y, targetId: sourceId, ...(cell ? { cell } : {}) })
      } else {
        setSelectedIds([])
        setCtxMenu({ kind: 'canvas', x, y })
      }
    },
    [editing],
  )

  const onTextContextMenu = useCallback((x: number, y: number, collapsed: boolean) => {
    void window.slidesApi.clipboardProbe().then(setHasClipboard)
    setCtxMenu({ kind: 'text', x, y, collapsed })
  }, [])

  // Load images (dataUrl → HTMLImageElement): picture elements + picture fills + background images
  // (recursing into group children and decoration nodes). Walk all pages so thumbnails get
  // background images/pictures of non-current pages (otherwise unvisited pages' thumbnails are blank).
  useEffect(() => {
    if (slides.length === 0) return
    const urls = collectSlideImageUrls(slides)
    if (!imageLoaderRef.current) {
      imageLoaderRef.current = createImageLoader((entries) => {
        setImages((prev) => {
          const m = new Map(prev)
          for (const [k, v] of entries) m.set(k, v)
          return m
        })
      })
    }
    imageLoaderRef.current.load(urls)
  }, [slides])
  // Dispose on unmount and clear the ref so a remount (e.g. React Strict Mode's
  // dev double-mount) lazily recreates a fresh loader instead of reusing a disposed one.
  useEffect(
    () => () => {
      imageLoaderRef.current?.dispose()
      imageLoaderRef.current = null
    },
    [],
  )

  const canvasRef = useRef<SlideCanvasHandle>(null)
  const editNode = useMemo(() => {
    if (!editing || !slide) return null
    // A member of the entered group: its box as it stands on the slide (the canvas only
    // lets a member be typed in when no group above it is flipped)
    if (editing.groupId) {
      const g = slide.nodes.find((n) => n.sourceId === editing.groupId)
      const m = g?.type === 'group' ? findMember(g, editing.sourceId) : null
      return m ? memberSlideBox(m.node as ShapeRenderNode, m.groups) : null
    }
    return slide.nodes.find((n) => n.sourceId === editing.sourceId) as ShapeRenderNode | undefined
  }, [editing, slide])

  const startEdit = useCallback(
    (sourceId: string, caret?: EditCaret, selection?: EditSelection) => {
      if (brushMode || animPainter) return // the click already applied the brush or the painter
      const groupId = groupIdOf(sourceId)
      setEditing({ sourceId, caret, selection, ...(groupId ? { groupId } : {}) })
    },
    [groupIdOf, brushMode, animPainter],
  )

  // Audio/video playback overlay: triggered by double-clicking a media element, closed on page switch/Escape
  const [mediaPlay, setMediaPlay] = useState<{
    sourceId: string
    kind: 'video' | 'audio'
    dataUrl: string
  } | null>(null)
  useEffect(() => setMediaPlay(null), [current])
  const startMediaPlayback = useCallback(
    async (sourceId: string) => {
      const r = await window.slidesApi.getMediaData(current, sourceId)
      if (r) setMediaPlay({ sourceId, ...r })
    },
    [current],
  )
  const mediaPlayNode = useMemo(() => {
    const at = mediaPlay && slide ? findOnSlide(slide.nodes, mediaPlay.sourceId) : null
    return at && memberOnSlide(at.node, at.groups)
  }, [mediaPlay, slide])
  useEffect(() => {
    if (!mediaPlay) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setMediaPlay(null)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [mediaPlay])
  // Picture viewer overlay: the picture's right-click menu, closed on page switch/Escape
  const [viewImage, setViewImage] = useState<{ sourceId: string; dataUrl: string } | null>(null)
  useEffect(() => setViewImage(null), [current])
  useEffect(() => {
    if (!viewImage) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setViewImage(null)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [viewImage])
  useEscOverlay(!!mediaPlay || !!viewImage || !!drawKind || viewMode === 'reading')
  const overlayOpen = useEscOverlayOpen()
  const notesAutocorrectRef = useFieldAutocorrect()
  const thesaurusPane = thesaurus && (
    <ThesaurusPane
      key={thesaurus.seq}
      word={thesaurus.word}
      canInsert={!!(editing || editingCell)}
      onInsert={(synonym) => insertAtEditSelection(matchCase(editSelectionText(), synonym))}
      onCollapse={() => {
        setThesaurus(null)
        restoreEditSelection()
      }}
    />
  )

  const startEditCell = useCallback((sourceId: string, row: number, col: number) => {
    setEditing(null)
    setEditingCell({ sourceId, row, col })
  }, [])
  // the cell being edited is also the picked one, so the table tabs keep their
  // target when the edit ends (a click on a ribbon field takes the focus)
  useEffect(() => {
    if (!editingCell) return
    const ref = { row: editingCell.row, col: editingCell.col }
    setTableRange((prev) =>
      prev?.sourceId === editingCell.sourceId &&
      prev.anchor.row === ref.row &&
      prev.anchor.col === ref.col &&
      prev.focus.row === ref.row &&
      prev.focus.col === ref.col
        ? prev
        : { sourceId: editingCell.sourceId, anchor: ref, focus: ref },
    )
  }, [editingCell])

  /** Pseudo-node for the cell edit overlay: table box + cell local box → absolute page box */
  const cellEditNode = useMemo(() => {
    if (!editingCell || !slide) return null
    const tbl = slide.nodes.find((n) => n.sourceId === editingCell.sourceId)
    if (!tbl || tbl.type !== 'table') return null
    const cell = tbl.cells.find((c) => c.row === editingCell.row && c.col === editingCell.col)
    if (!cell) return null
    return {
      id: `cellEdit_${tbl.sourceId}_${cell.row}_${cell.col}`,
      type: 'shape',
      sourceId: tbl.sourceId,
      box: {
        ...tableCellOverlayBox(tbl.box, cell),
      },
      fill: { kind: 'none' },
      ...(cell.text ? { text: cell.text } : {}),
    } as unknown as ShapeRenderNode
  }, [editingCell, slide])

  // Table editing (table-actions.ts)
  const onTableColResize = useCallback(
    (sourceId: string, col: number, wPx: number) =>
      tableActions.onTableColResize(ctxRef.current, sourceId, col, wPx),
    [],
  )
  const onTableRowResize = useCallback(
    (sourceId: string, row: number, hPx: number) =>
      tableActions.onTableRowResize(ctxRef.current, sourceId, row, hPx),
    [],
  )
  const commitCellEdit = useCallback(
    (paragraphs: EditParagraph[]) => tableActions.commitCellEdit(ctxRef.current, paragraphs),
    [],
  )
  const navigateCell = useCallback(
    (paragraphs: EditParagraph[] | null, dir: 1 | -1) =>
      tableActions.navigateCell(ctxRef.current, paragraphs, dir),
    [],
  )
  const nextPlaceholder = useCallback(
    (paragraphs: EditParagraph[] | null) =>
      placeholderNav.nextPlaceholder(ctxRef.current, paragraphs),
    [],
  )

  // PowerPoint drops a click-to-type text box the user leaves without typing
  const discardEmptyTextBox = useCallback(async () => {
    if (!editing) return
    const updated = await window.slidesApi.deleteElement({
      slideIndex: current,
      sourceId: editing.sourceId,
    })
    if (updated) applySlide(current, updated)
    setEditing(null)
    setSelectedIds([])
  }, [editing, current, applySlide])

  const commitEdit = useCallback(
    async (paragraphs: EditParagraph[]) => {
      if (!editing) return
      if (editing.discardIfEmpty && paragraphsBlank(paragraphs)) return discardEmptyTextBox()
      const updated = await window.slidesApi.editText({
        slideIndex: current,
        sourceId: editing.sourceId,
        paragraphs,
        ...(editing.groupId ? { groupId: editing.groupId } : {}),
      })
      if (updated) {
        setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
        setDirty(true)
      }
      setEditing(null)
      setSelectedIds([editing.sourceId]) // Back to shape-selected state after committing
    },
    [editing, current, discardEmptyTextBox],
  )

  // ⌘+click on a linked run while editing: jump in the editor / open externally (same routing as the show)
  const followRunLink = useCallback(
    (target: LinkTargetOp) => {
      if (target.kind === 'slide') {
        if (target.slideIndex >= 0 && target.slideIndex < slides.length) {
          setCurrent(target.slideIndex)
        }
        return
      }
      if (target.kind === 'action') {
        // Show-only actions (last viewed / end show) have no editor meaning
        const last = slides.length - 1
        const to = {
          nextslide: Math.min(current + 1, last),
          previousslide: Math.max(current - 1, 0),
          firstslide: 0,
          lastslide: last,
          lastslideviewed: null,
          endshow: null,
        }[target.action]
        if (to != null) setCurrent(to)
        return
      }
      window.open(target.url, '_blank', 'noreferrer')
    },
    [slides.length, current],
  )

  const onTransform = useCallback(
    async (
      sourceId: string,
      box: {
        x: number
        y: number
        w: number
        h: number
        rotationDeg: number
        flipH?: boolean
        flipV?: boolean
      },
      preview?: boolean,
      groupId?: string,
    ) => {
      const updated = await window.slidesApi.editTransform({
        slideIndex: current,
        sourceId,
        xPx: box.x,
        yPx: box.y,
        wPx: box.w,
        hPx: box.h,
        rotationDeg: box.rotationDeg,
        ...(box.flipH !== undefined ? { flipH: box.flipH } : {}),
        ...(box.flipV !== undefined ? { flipV: box.flipV } : {}),
        fitWidthPx: FIT_WIDTH,
        ...(preview ? { preview: true } : {}),
        ...(groupId ? { groupId } : {}),
      })
      if (updated) {
        setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
        setDirty(true)
      }
    },
    [current],
  )

  const onTransformMulti = useCallback(
    async (
      items: Array<{
        sourceId: string
        groupId?: string
        box: { x: number; y: number; w: number; h: number; rotationDeg: number }
      }>,
      preview?: boolean,
    ) => {
      const updated = await window.slidesApi.editTransformMulti({
        slideIndex: current,
        fitWidthPx: FIT_WIDTH,
        ...(preview ? { preview: true } : {}),
        items: items.map((it) => ({
          sourceId: it.sourceId,
          ...(it.groupId ? { groupId: it.groupId } : {}),
          xPx: it.box.x,
          yPx: it.box.y,
          wPx: it.box.w,
          hPx: it.box.h,
          rotationDeg: it.box.rotationDeg,
        })),
      })
      if (updated) {
        setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
        setDirty(true)
      }
    },
    [current],
  )

  const onTransformCancel = useCallback(async () => {
    const updated = await window.slidesApi.cancelTransformPreview({ slideIndex: current })
    if (updated) setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
    // Preview frames marked the deck dirty; the rollback may have made it clean again
    void window.slidesApi.isDirty().then(setDirty)
  }, [current])

  // Yellow adjust-handle drag: throttled preview commits keep the geometry live,
  // the release commit is never dropped (edit-transform gesture undo semantics)
  const adjustLastSent = useRef(0)
  const onAdjust = useCallback(
    (sourceId: string, adjust: Record<string, number>, preview: boolean) => {
      const now = performance.now()
      if (preview && now - adjustLastSent.current < 80) return
      adjustLastSent.current = now
      void window.slidesApi
        .setShapeAdjust({
          slideIndex: current,
          sourceId,
          adjust,
          ...(preview ? { preview: true } : {}),
        })
        .then((r) => {
          if (r) {
            setSlides((s) => s.map((sl, i) => (i === current ? r : sl)))
            setDirty(true)
          }
        })
    },
    [current],
  )

  // Edit Points drag: same throttled preview / final commit contract as the adjust handles
  const editPointsLastSent = useRef(0)
  const editPointsPreview = useRef(createPreviewTracker())
  const sendEditPoints = useCallback((commit: EditPointsCommit, preview: boolean) => {
    editPointsPreview.current.note(commit, preview)
    const { slideIndex } = commit
    void window.slidesApi
      .setShapeGeometry({
        slideIndex,
        sourceId: commit.sourceId,
        pathPx: commit.path,
        fitWidthPx: FIT_WIDTH,
        ...(preview ? { preview: true } : {}),
      })
      .then((r) => {
        if (r) {
          setSlides((s) => s.map((sl, i) => (i === slideIndex ? r : sl)))
          setDirty(true)
        }
      })
  }, [])
  const commitEditPoints = useCallback(
    (sourceId: string, path: { w: number; h: number; cmds: PathCmd[] }, preview: boolean) => {
      const now = performance.now()
      if (preview && now - editPointsLastSent.current < 80) return
      editPointsLastSent.current = now
      sendEditPoints({ slideIndex: current, sourceId, path }, preview)
    },
    [current, sendEditPoints],
  )

  // Edit Points mode ends with the selection: click-away, another element, a page switch or text editing
  useEffect(() => {
    if (!editPointsTarget) return
    const alive =
      !editing &&
      selectedIds.length === 1 &&
      selectedIds[0] === editPointsTarget.sourceId &&
      slides[current]?.nodes.some((n) => n.sourceId === editPointsTarget.sourceId)
    if (!alive) setEditPointsTarget(null)
  }, [editPointsTarget, selectedIds, slides, current, editing])

  // Leaving the mode mid-drag (Esc, click-away, page switch) unmounts the handles before
  // their release commit: close the open gesture so later edits get their own undo step
  useEffect(() => {
    if (editPointsTarget) return
    const open = editPointsPreview.current.flush()
    if (open) sendEditPoints(open, false)
  }, [editPointsTarget, sendEditPoints])

  // Connector endpoint drag: new endpoints + attach/detach for the dragged end
  const onEditConnectorEndpoints = useCallback(
    async (
      sourceId: string,
      ep: {
        x1: number
        y1: number
        x2: number
        y2: number
        start?: { targetId: string; idx: number } | null
        end?: { targetId: string; idx: number } | null
      },
    ) => {
      const updated = await window.slidesApi.editConnectorEndpoints({
        slideIndex: current,
        sourceId,
        x1Px: ep.x1,
        y1Px: ep.y1,
        x2Px: ep.x2,
        y2Px: ep.y2,
        fitWidthPx: FIT_WIDTH,
        ...(ep.start !== undefined ? { start: ep.start } : {}),
        ...(ep.end !== undefined ? { end: ep.end } : {}),
      })
      if (updated) {
        setSlides((s) => s.map((sl, i) => (i === current ? updated : sl)))
        setDirty(true)
      }
    },
    [current],
  )

  // Text / element styling (style-actions.ts)
  const onFormat = useCallback((cmd: FormatCmd) => styleActions.onFormat(cmd), [])
  const onFontFamily = useCallback(
    (family: string) => styleActions.onFontFamily(ctxRef.current, family),
    [],
  )
  const onFontSize = useCallback((pt: number) => styleActions.onFontSize(ctxRef.current, pt), [])

  // While editing, track font and size at the caret/selection (ribbon font group display)
  const [selFont, setSelFont] = useState<{ family: string; sizePt: number } | null>(null)
  // Paragraph alignment at the editing caret/selection (overlay DOM); null outside editing
  const [selAlign, setSelAlign] = useState<ParaAlign | null>(null)
  // Effective base direction at the editing caret/selection; null outside editing / mixed
  const [selRtl, setSelRtl] = useState<boolean | null>(null)
  // Character formats at the editing caret/selection (the ribbon's pressed B / I / U...)
  const [selFmt, setSelFmt] = useState<TextFmtState | null>(null)
  const inTextEdit = !!editing || !!editingCell
  useEffect(() => {
    if (!inTextEdit) {
      setSelFont(null)
      setSelAlign(null)
      setSelRtl(null)
      setSelFmt(null)
      return
    }
    const update = () => {
      const focus = window.getSelection()?.focusNode
      const el = focus instanceof HTMLElement ? focus : focus?.parentElement
      if (!el?.isContentEditable) return
      setSelAlign(liveAlign() ?? null)
      setSelRtl(liveRtl() ?? null)
      const fmt = liveTextFmt()
      setSelFmt((v) => (v && sameTextFmt(v, fmt) ? v : fmt))
      const cs = window.getComputedStyle(el)
      // Prefer the model font name baked into the run container (data-font) when the display font
      // is unchanged; the computed style may be a fallback/substitution product (e.g. Arial for DengXian)
      const container = el.closest('[data-display-font]') as HTMLElement | null
      const displayed = firstFontFamily(cs.fontFamily)
      const family =
        container?.dataset.font &&
        container.dataset.displayFont?.toLowerCase() === displayed.toLowerCase()
          ? container.dataset.font
          : displayed
      // The editor DOM is in viewport px (including scale/autofit fontScale); divide by norm to get model pt
      const root = el.closest('[contenteditable="true"]') as HTMLElement | null
      const norm = parseFloat(root?.dataset.norm ?? '') || 1
      const sizePt = Math.round(((parseFloat(cs.fontSize) * 72) / (96 * norm)) * 2) / 2
      setSelFont((v) => (v && v.family === family && v.sizePt === sizePt ? v : { family, sizePt }))
    }
    update()
    document.addEventListener('selectionchange', update)
    return () => document.removeEventListener('selectionchange', update)
  }, [inTextEdit])

  const onTextColor = useCallback((hex: string, theme?: ThemeColorPick) => {
    document.execCommand('styleWithCSS', false, 'true')
    document.execCommand('foreColor', false, hex)
    if (theme) markSelectionColorScheme(hex, theme)
  }, [])

  // the pressed B / I / U / ab / x² / x₂: at the caret while editing, else on when every
  // run of the selected objects has it (PowerPoint shows a mixed selection unpressed)
  const curTextFmt = useMemo((): TextFmtState | null => {
    if (inTextEdit) return selFmt
    if (!selectedIds.length) return null
    const runs: Array<{ family: string; sizePt: number; fmt?: RunFmt }> = []
    for (const n of slide?.nodes ?? [])
      if (selectedIds.includes(n.sourceId)) collectFontRuns(n, slide?.scale ?? 1, runs)
    const fmts = runs.map((r) => r.fmt).filter((f): f is RunFmt => !!f)
    if (!fmts.length) return null
    const all = (on: (f: RunFmt) => boolean) => fmts.every(on)
    return {
      bold: all((f) => f.bold),
      italic: all((f) => f.italic),
      underline: all((f) => f.underline),
      strike: all((f) => f.strike),
      superscript: all((f) => f.baseline > 0),
      subscript: all((f) => f.baseline < 0),
    }
  }, [inTextEdit, selFmt, selectedIds, slide])
  // re-read after a toggle: execCommand changes only the overlay DOM
  const refreshSelFmt = useCallback(() => {
    if (ctxRef.current.editing || ctxRef.current.editingCell) setSelFmt(liveTextFmt())
  }, [])

  const onAlign = useCallback((align: ParaAlign) => {
    styleActions.onAlign(ctxRef.current, align)
    // execCommand mutates only the overlay DOM (no state change, selectionchange isn't
    // guaranteed) — re-read so the ribbon highlight follows the click immediately
    if (ctxRef.current.editing || ctxRef.current.editingCell) setSelAlign(liveAlign() ?? null)
  }, [])
  const onTextToggle = useCallback(
    (kind: 'bold' | 'italic' | 'underline' | 'strike') =>
      styleActions.onTextToggle(ctxRef.current, kind),
    [],
  )
  const onStrike = useCallback(() => onTextToggle('strike'), [onTextToggle])
  const onElementTextColor = useCallback(
    (hex: string, theme?: ThemeColorPick) =>
      styleActions.onElementTextColor(ctxRef.current, hex, theme),
    [],
  )
  // In-edit paragraph formats mutate the overlay DOM without a state change; the tick
  // re-runs curBulletChar so the gallery highlight follows the live marks
  const [paraFmtTick, setParaFmtTick] = useState(0)
  const onParagraphFormat = useCallback(
    (patch: Parameters<typeof styleActions.onParagraphFormat>[1]) => {
      styleActions.onParagraphFormat(ctxRef.current, patch)
      if (ctxRef.current.editing || ctxRef.current.editingCell) setParaFmtTick((n) => n + 1)
    },
    [],
  )
  const onDirection = useCallback((rtl: boolean) => {
    styleActions.onParagraphFormat(ctxRef.current, { rtl })
    // The in-edit path mutates only the overlay DOM — re-read so the ribbon toggle follows the click
    if (ctxRef.current.editing || ctxRef.current.editingCell) setSelRtl(liveRtl() ?? null)
  }, [])
  const onFill = useCallback(
    (sourceId: string, fill: string | GradientFillSpec | SchemeFillSpec, sameStep?: boolean) =>
      styleActions.onFill(ctxRef.current, sourceId, fill, sameStep),
    [],
  )

  const selectedNode = useMemo(
    () => (selectedIds.length === 1 ? (findNodeCtx(selectedIds[0]!)?.node ?? null) : null),
    [selectedIds, findNodeCtx],
  )

  /** What the format pane's Effects show for a group or a multiple selection: its first member that takes them */
  const effectsStandIn = useMemo(() => {
    if (selectedNode && selectedNode.type !== 'group') return null
    const first = selectionTargets({ selectedIds, findNodeCtx }, takesEffects)[0]
    const within = (nodes: RenderNode[]): RenderNode | null => {
      for (const n of nodes) {
        if (n.sourceId === first?.sourceId) return n
        const inner = n.type === 'group' ? within(n.children) : null
        if (inner) return inner
      }
      return null
    }
    return first ? within(selectedIds.flatMap((id) => findNodeCtx(id)?.node ?? [])) : null
  }, [selectedNode, selectedIds, findNodeCtx])

  const model3dNode = useMemo(
    () =>
      // the model tools reach top-level models only: one read inside a group is its picture there
      selectedNode?.type === 'picture' && selectedNode.model3d && !enteredGroupId
        ? (selectedNode as PictureRenderNode & { model3d: Model3dRotation })
        : null,
    [selectedNode, enteredGroupId],
  )

  const [selectedChartData, setSelectedChartData] = useState<Awaited<
    ReturnType<typeof window.slidesApi.getChartData>
  > | null>(null)
  useEffect(() => {
    if (selectedNode?.type !== 'chart') {
      setSelectedChartData(null)
      return
    }
    let alive = true
    const { sourceId } = selectedNode
    void window.slidesApi.getChartData(current, sourceId, groupIdOf(sourceId)).then((d) => {
      if (alive) setSelectedChartData(d)
    })
    return () => {
      alive = false
    }
  }, [selectedNode, current, slides, groupIdOf])

  // Contextual tabs: expose the element type to the Ribbon for single selection
  const contextElementType = useMemo((): ContextElementType => {
    if (selectedNode) {
      const type = contextElementTypeForNode(selectedNode)
      return type === 'model3d' && enteredGroupId ? null : type
    }
    return contextElementTypeForNodes(selectedIds.map((id) => findNodeCtx(id)?.node))
  }, [selectedNode, selectedIds, findNodeCtx, enteredGroupId])

  /** Whether the selected picture supports background removal (audio/video poster frames / no data don't) */
  const contextPictureCanCutout = useMemo(() => {
    if (selectedNode?.type !== 'picture') return false
    const pic = selectedNode as PictureRenderNode
    return !pic.media && !!pic.dataUrl
  }, [selectedNode])

  /** The one selected top-level picture the Picture Format galleries and size fields act on */
  const mergeable = useMemo(
    () => !!effectsActions.mergeTargets({ selectedIds, findNodeCtx }),
    [selectedIds, findNodeCtx],
  )
  const reroutable = useMemo(
    () => effectsActions.rerouteTargets({ selectedIds, findNodeCtx }).length > 0,
    [selectedIds, findNodeCtx],
  )
  /** what a Shape Effects or Picture Effects pick reaches */
  const effectTargets = useMemo(
    () => selectionTargets({ selectedIds, findNodeCtx }, takesEffects),
    [selectedIds, findNodeCtx],
  )

  /** every picture a Picture Format pick reaches: the selected ones and those inside selected groups */
  const pictureTargets = useMemo(
    () => pictureFormatActions.pictureTargets({ selectedIds, findNodeCtx }),
    [selectedIds, findNodeCtx],
  )
  const contextPicture = useMemo(() => {
    const first = pictureTargets[0]
    const pic = first ? pictureFormatActions.pictureNode(slide, first) : null
    if (!pic) return null
    // what the crop commands reach: pictures on the slide, or members of the entered group
    const crops = pictureFormatActions.cropPictures({
      slide,
      selectedIds,
      enteredGroupId,
    } as ActionCtx)
    return {
      sourceId: pic.sourceId,
      ...(pic.dataUrl ? { url: pic.dataUrl } : {}),
      ...(pic.lum ? { lum: pic.lum } : {}),
      ...(pic.duotone ? { duotone: pic.duotone } : {}),
      ...(pic.biLevel != null ? { biLevel: pic.biLevel } : {}),
      styleKey: pictureStyleKey(pic, slide?.scale ?? 1),
      ...(pic.opacity != null ? { opacity: pic.opacity } : {}),
      ...(pic.imgEffects ? { imgEffects: pic.imgEffects } : {}),
      cropped: enteredGroupId
        ? crops.some((x) => !!x.srcRect)
        : pictureTargets.some(
            (x) => !x.groupId && !!pictureFormatActions.pictureNode(slide, x)?.srcRect,
          ),
      single: selectedIds.length === 1 && !first!.groupId && selectedIds[0] === pic.sourceId,
      cropSingle: selectedIds.length === 1 && crops.length === 1,
      croppable: crops.length > 0,
      box: pic.box,
      scale: slide?.scale ?? 1,
      aspectLocked: !!pic.aspectLocked,
    }
  }, [pictureTargets, slide, selectedIds, enteredGroupId])

  // This reparses the slide, so the object comes back under a new id: an open
  // crop would be left holding the old one
  const reparsePicture = async (
    edit: (sourceId: string) => Promise<{ slide: RenderSlide; sourceId: string } | null>,
    sourceId = contextPicture?.sourceId,
  ): Promise<void> => {
    if (!sourceId) return
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    const r = await edit(sourceId)
    if (!r) return
    if (cropTarget) cancelCrop()
    setSelectedIds([r.sourceId])
    applySlide(current, r.slide)
  }
  const formatPicture = (patch: PictureFormatPatch, sizeFromImage = false): Promise<boolean> =>
    pictureFormatActions.formatSelectedPictures(() => ctxRef.current, patch, { sizeFromImage })
  const resetPictureSize = async (): Promise<void> => {
    if (!contextPicture?.single) return
    const { url, box, scale } = contextPicture
    const emu = (px: number) => (px / scale) * 9525
    const natural = await naturalSize(url, url ? images.get(url) : undefined)
    // an image the canvas cannot measure (a metafile not yet drawn) is measured from its part
    await formatPicture(
      { reset: true, size: resetSize({ cx: emu(box.w), cy: emu(box.h) }, natural) },
      !natural,
    )
  }
  const pictureEffectHost = useMemo(
    () => ({
      loadBase: () => {
        const first = pictureFormatActions.pictureTargets(ctxRef.current)[0]
        return first
          ? pictureFormatActions.loadEffectBase(ctxRef.current.current, first)
          : Promise.resolve(null)
      },
      onPick: (change: Parameters<typeof pictureFormatActions.mergeEffects>[1]) =>
        void pictureFormatActions.setImageEffects(() => ctxRef.current, change),
      onPreview: (change: Parameters<typeof pictureFormatActions.mergeEffects>[1] | null) =>
        void pictureFormatActions.previewImageEffects(ctxRef.current, change),
    }),
    [],
  )
  /** Transparency ▾ on every selected picture on the slide itself (the op does not reach into groups) */
  const setPictureOpacity = async (opacity: number): Promise<void> => {
    const targets = pictureTargets.filter((x) => !x.groupId)
    let last: RenderSlide | null = null
    // several pictures are one step to undo
    const batch = targets.length > 1 && (await window.slidesApi.beginHistoryBatch())
    try {
      for (const target of targets) {
        last =
          (await window.slidesApi.editPictureOpacity({
            slideIndex: current,
            sourceId: target.sourceId,
            opacity,
          })) ?? last
      }
    } finally {
      if (batch) await window.slidesApi.endHistoryBatch()
    }
    if (last) applySlide(current, last)
  }
  const pickTransparentColor = async (fx: number, fy: number): Promise<void> => {
    const pic = pictureFormatActions.cropPicture(ctxRef.current)
    setTransparentPick(null)
    const img = pic?.dataUrl ? images.get(pic.dataUrl) : undefined
    const color = pic && img ? pictureFormatActions.pictureColorAt(pic, img, fx, fy) : null
    if (!color) {
      setStatus(t('appStatusTransparentNone'))
      return
    }
    await formatPicture({ transparent: color })
  }
  /** Set Transparent Color: armed until the next click on the picture, or Esc */
  const [transparentPick, setTransparentPick] = useState<string | null>(null)
  useEffect(() => {
    if (transparentPick && !selectedIds.includes(transparentPick)) setTransparentPick(null)
  }, [transparentPick, selectedIds])
  const [compressOpen, setCompressOpen] = useState(false)
  const compressTargets = useMemo(
    () => pictureFormatActions.compressTargets({ selectedIds, findNodeCtx }),
    [selectedIds, findNodeCtx],
  )
  const compressPictures = async (choice: {
    ppi: number | null
    deleteCropped: boolean
    selectedOnly: boolean
    original?: true
  }): Promise<void> => {
    setCompressOpen(false)
    await flushActiveEdit(ctxRef.current)
    await editCommitted(ctxRef.current)
    const r = await window.slidesApi.compressPictures({
      slideIndex: current,
      ppi: choice.ppi,
      deleteCropped: choice.deleteCropped,
      ...(choice.original ? { original: true } : {}),
      ...(choice.selectedOnly ? { sourceIds: compressTargets.map((x) => x.sourceId) } : {}),
    })
    if (!r) return
    if (!r.slides) {
      setStatus(t('appStatusPicturesCompressNone'))
      return
    }
    if (cropTarget) cancelCrop()
    setSlides(r.slides)
    if (r.reparsed) setSelectedIds([])
    setDirty(true)
    const mb = r.savedBytes / 1048576
    setStatus(
      t('appStatusPicturesCompressed', {
        n: String(r.changed),
        size:
          mb >= 1 ? `${mb.toFixed(1)} MB` : `${Math.max(1, Math.round(r.savedBytes / 1024))} KB`,
      }),
    )
  }
  /** The one selected top-level object the Shape Format size fields and Alt Text act on */
  const contextObject = useMemo(() => {
    if (!selectedNode || selectedIds.length !== 1 || enteredGroupId) return null
    return {
      sourceId: selectedNode.sourceId,
      box: selectedNode.box,
      scale: slide?.scale ?? 1,
      aspectLocked: !!selectedNode.aspectLocked,
    }
  }, [selectedNode, selectedIds.length, enteredGroupId, slide?.scale])
  const [altText, setAltText] = useState<{ sourceId: string; text: string } | null>(null)
  // the Text Pane of a real diagram, opened on one of its items
  const openSmartArtText = useCallback(
    (sourceId: string, path?: number[], point?: { x: number; y: number }) => {
      const node = slide?.nodes.find((n) => n.sourceId === sourceId)
      const diagram = diagramOf(node)
      if (!diagram) return
      setSelectedIds([sourceId])
      const at = path ?? (smartArtPickRaw?.sourceId === sourceId ? smartArtPickRaw.path : [0])
      setSmartArtPick({ sourceId, path: at })
      // a double-click on an item's own shape edits its text there, as in PowerPoint (the
      // line under the pointer, in a shape that lists several); with the Text Pane already
      // open the pane takes it
      const inline = path && !smartArtPaneOpen ? smartArtInlineTarget(diagram, path, point) : null
      if (inline) {
        setSmartArtPick({ sourceId, path: inline.path })
        setSmartArtInline({ ...inline, slideIndex: current })
        return
      }
      setSmartArtPaneOpen(true)
      setSmartArtFocus({ key: `${current}:${sourceId}`, path: at })
    },
    [slide, smartArtPickRaw, current, smartArtPaneOpen],
  )
  const openAltText = async (sourceId = contextObject?.sourceId): Promise<void> => {
    if (!sourceId) return
    const text = await window.slidesApi.getAltText({ slideIndex: current, sourceId })
    setAltText({ sourceId, text })
  }

  const contextPictureStroke = useMemo(() => {
    // Multi-select shows the first shape/picture's current outline as the panel state
    // (for a group, the first strokeable child stands in)
    const strokeable = (n: RenderNode | undefined): PictureRenderNode | undefined => {
      if (!n) return undefined
      if (n.type === 'picture' || isShapeNode(n)) return n as PictureRenderNode
      if (n.type === 'group')
        return (n as GroupRenderNode).children.find(
          (c) => c.type === 'picture' || isShapeNode(c),
        ) as PictureRenderNode | undefined
      return undefined
    }
    let s: PictureRenderNode['stroke']
    for (const id of selectedIds) {
      s = strokeable(findNodeCtx(id)?.node)?.stroke
      if (s) break
    }
    return s ? { color: s.color, widthPt: s.widthPt, dashPreset: s.dashPreset } : null
  }, [selectedIds, findNodeCtx])

  const contextChartStyle = useMemo(
    () =>
      selectedNode?.type === 'chart' ? ((selectedNode as ChartRenderNode).styleInfo ?? null) : null,
    [selectedNode],
  )

  const tableStyleFlags = useMemo(() => {
    if (selectedNode?.type !== 'table') return null
    const tbl = selectedNode as TableRenderNode
    const flags = tbl.styleFlags ?? { firstRow: false, bandRow: false }
    return { ...flags, rtl: tbl.rtl === true }
  }, [selectedNode])

  // a pick inside a chart only counts while that chart is the one selected object
  const chartPick =
    chartPickRaw &&
    selectedNode?.type === 'chart' &&
    selectedNode.sourceId === chartPickRaw.sourceId
      ? chartPickRaw
      : null
  useEffect(() => {
    if (chartPickRaw && !chartPick) setChartPick(null)
  }, [chartPickRaw, chartPick])
  // an item picked inside a diagram only counts while that diagram is the one selected object
  const smartArtNode = diagramOf(selectedNode)
  const smartArtPick =
    smartArtPickRaw && smartArtNode?.sourceId === smartArtPickRaw.sourceId ? smartArtPickRaw : null
  useEffect(() => {
    if (smartArtPickRaw && !smartArtPick) setSmartArtPick(null)
  }, [smartArtPickRaw, smartArtPick])
  const chartPickFills =
    !!chartPick && selectedNode?.type === 'chart' && pickTakesFill(selectedNode, chartPick)
  // the picked cells only count while their table is the one selected object
  const tableRange =
    tableRangeRaw &&
    selectedNode?.type === 'table' &&
    selectedNode.sourceId === tableRangeRaw.sourceId
      ? tableRangeRaw
      : null
  // a pick left behind on a table that is no longer the selection must not come back with it
  useEffect(() => {
    if (tableRangeRaw && !tableRange) setTableRange(null)
  }, [tableRangeRaw, tableRange])
  const tableTargetRange = useMemo<TableRange | null>(() => {
    if (selectedNode?.type !== 'table') return null
    if (editingCell?.sourceId === selectedNode.sourceId) {
      const ref = { row: editingCell.row, col: editingCell.col }
      return { sourceId: editingCell.sourceId, anchor: ref, focus: ref }
    }
    return tableRange
  }, [editingCell, selectedNode, tableRange])
  const tableActiveCell = tableTargetRange?.anchor ?? null
  const tableInfo = useMemo(() => {
    if (selectedNode?.type !== 'table') return null
    const tbl = selectedNode as TableRenderNode
    const range = tableTargetRange ?? wholeTable(tbl.sourceId, tbl.cells)
    return {
      cells: tableTargetRange
        ? cellsInRange(tbl.cells, tableTargetRange).map((c) => ({ row: c.row, col: c.col }))
        : null,
      canMerge: !!tableTargetRange && canMergeRange(tbl.cells, tableTargetRange),
      ...tableActions.targetSize(tbl, range),
      cellMargins: tableActions.cellMarginPresetOf(
        cellsInRange(tbl.cells, range),
        slide?.scale ?? 1,
      ),
      cellMarginsEmu: tableActions.cellMarginsOf(cellsInRange(tbl.cells, range), slide?.scale ?? 1),
    }
  }, [selectedNode, tableTargetRange, slide?.scale])

  // Theme-derived chart colors (fetched when a chart is selected; re-selecting after applying a theme refreshes)
  const [chartColorSchemes, setChartColorSchemes] = useState<Array<{
    key: string
    label: string
    colors: string[]
  }> | null>(null)
  useEffect(() => {
    if (selectedNode?.type !== 'chart') return
    let stale = false
    // Optional call: degrade to the fixed palette when the preload build is too old, no blank screen
    void window.slidesApi.getChartColorSchemes?.().then((r) => {
      if (!stale && r) setChartColorSchemes(r)
    })
    return () => {
      stale = true
    }
  }, [selectedNode])

  const onEditTableStyle = useCallback(
    (op: Omit<EditTableStyleOp, 'slideIndex' | 'sourceId'>) =>
      styleActions.onEditTableStyle(ctxRef.current, op),
    [],
  )
  const onEditChart = useCallback(
    (op: Omit<EditChartOp, 'slideIndex' | 'sourceId'>) =>
      styleActions.onEditChart(ctxRef.current, op),
    [],
  )
  /** Fill the picked series or point; the chart is reparsed under a new id, which the pick follows */
  const recolorChartPick = async (pick: ChartSelection, color: string) => {
    if (!selectedChartData) return
    const sourceId = await onEditChart(recolorPickOp(pick, selectedChartData, color))
    if (sourceId) setChartPick({ ...pick, sourceId })
  }

  /** Open the chart data edit dialog */
  const [chartDataDialogOpen, setChartDataDialogOpen] = useState(false)
  const [chartDataDialogInit, setChartDataDialogInit] = useState<{
    kind: string
    title: string
    categories: string[]
    series: Array<{ name: string; values: number[] }>
  } | null>(null)

  const openChartDataDialog = useCallback(
    () => styleActions.openChartDataDialog(ctxRef.current),
    [],
  )
  // While editing, measure from the selection; with elements selected (incl. multi-select/groups/tables), aggregate all runs —
  // mixed fonts show empty, mixed sizes show the minimum plus "+"; elements without text (pictures/charts etc.) keep the last display;
  // final fallback is the theme body default font.
  // Whether the selection contains text-capable elements (text boxes/shapes/tables) — font group availability (pictures/charts etc. grayed)
  const hasTextSelection = useMemo(
    () =>
      selectedIds.some((id) => {
        const n = slide?.nodes.find((x) => x.sourceId === id)
        return !!n && (n.type === 'shape' || n.type === 'text' || n.type === 'table')
      }),
    [selectedIds, slide],
  )

  const lastFontRef = useRef<{ family: string; sizePt: number; sizeMixed?: boolean } | null>(null)
  const fontStatus = useMemo(() => {
    let st: { family: string; sizePt: number; sizeMixed?: boolean } | null = null
    if (inTextEdit) {
      st = selFont
    } else if (selectedIds.length) {
      const runs: Array<{ family: string; sizePt: number }> = []
      for (const n of slide?.nodes ?? []) {
        if (selectedIds.includes(n.sourceId)) collectFontRuns(n, slide?.scale ?? 1, runs)
      }
      if (runs.length) {
        const families = new Set(runs.map((r) => r.family))
        const sizes = runs.map((r) => r.sizePt)
        const minSize = Math.min(...sizes)
        st = {
          family: families.size === 1 ? runs[0]!.family : '',
          sizePt: minSize,
          sizeMixed: sizes.some((s) => s !== minSize),
        }
      } else {
        st = lastFontRef.current // Textless elements like pictures/charts: keep the last value
      }
    }
    if (!st && defaultFont) st = { family: defaultFont, sizePt: 18 }
    if (st) lastFontRef.current = st
    return st
  }, [inTextEdit, selFont, selectedIds, slide, defaultFont])

  // Current bullet char for the ribbon bullet gallery highlight: '' = no bullet
  // (None tile), a glyph = its preset tile, null = mixed/unknown (no highlight)
  const curBulletChar = useMemo(() => {
    void paraFmtTick // re-read the overlay DOM after an in-edit paragraph format
    if (inTextEdit) {
      // Uncommitted paragraph formats exist only in the overlay DOM, not the slide tree
      const live = liveBulletChar()
      if (live !== undefined) return live
    }
    if (editingCell) {
      // Cell edits scope to the one cell — the whole table would read as mixed
      const tbl = findNodeCtx(editingCell.sourceId)?.node
      if (tbl?.type !== 'table') return null
      const cell = tbl.cells.find((c) => c.row === editingCell.row && c.col === editingCell.col)
      if (!cell) return null
      const cellFound = new Set<string>()
      collectBodyBulletChars(cell.text, cellFound)
      return cellFound.size === 1 ? [...cellFound][0]! : null
    }
    const ids = selectedIds.length ? selectedIds : editing ? [editing.sourceId] : []
    if (!ids.length) return null
    const found = new Set<string>()
    // findNodeCtx also resolves children of the group being edited, not just top-level nodes
    for (const id of ids) {
      const node = findNodeCtx(id)?.node
      if (node) collectBulletChars(node, found)
    }
    if (found.size !== 1) return null
    return [...found][0]!
  }, [selectedIds, editing, editingCell, inTextEdit, findNodeCtx, paraFmtTick])

  // Current paragraph alignment for the ribbon highlight: unset text defaults to 'left',
  // so text always has exactly one alignment current; null = mixed/no text (no highlight)
  const curAlign = useMemo((): ParaAlign | null => {
    if (inTextEdit) return selAlign
    if (!selectedIds.length) return null
    const found = new Set<ParaAlign>()
    for (const id of selectedIds) {
      const node = findNodeCtx(id)?.node
      if (node) collectAligns(node, found)
    }
    return found.size === 1 ? [...found][0]! : null
  }, [inTextEdit, selAlign, selectedIds, findNodeCtx])

  // Effective base direction for the ribbon LTR/RTL toggle; null = mixed/no text
  const curRtl = useMemo((): boolean | null => {
    if (inTextEdit) return selRtl
    if (!selectedIds.length) return null
    const found = new Set<boolean>()
    for (const id of selectedIds) {
      const node = findNodeCtx(id)?.node
      if (node) collectRtls(node, found)
    }
    return found.size === 1 ? [...found][0]! : null
  }, [inTextEdit, selRtl, selectedIds, findNodeCtx])

  // Refresh the action-module context every render so extracted actions never see stale state
  ctxRef.current = {
    latest: () => ctxRef.current,
    slides,
    setSlides,
    current,
    setCurrent,
    selectedSlides,
    setSelectedSlides,
    slide,
    path,
    setPath,
    setDirty,
    setStatus,
    images,
    selectedIds,
    setSelectedIds,
    editing,
    setEditing,
    editingCell,
    setEditingCell,
    tableRange,
    setTableRange,
    chartPick,
    setChartPick,
    smartArtPick,
    setSmartArtPick,
    smartArtPaneOpen,
    setSmartArtPaneOpen,
    enteredGroupId,
    setEnteredGroupId,
    enteredGroupNode,
    selectedNode,
    ungroupedSets,
    setUngroupedSets,
    hasClipboard,
    setHasClipboard,
    canPasteSlide,
    setCanPasteSlide,
    pasteFloater,
    setPasteFloater,
    brushFormat,
    setBrushFormat,
    brushMode,
    setBrushMode,
    inkTool,
    setInkTool,
    viewMode,
    showSetup,
    setShowSetup,
    showSetupLoadRef,
    animations,
    setAnimations,
    selAnims,
    setSelAnims,
    animSelectionShown: animTabOpen || showAnimPane,
    selAnim,
    setSelAnim,
    setHoverAnim,
    setTransition,
    animPainter,
    setAnimPainter,
    animSequence,
    setAnimSequence,
    autoPreview,
    themeColors: themeScheme?.colors ?? null,
    timingIdx,
    slideShow,
    setSlideShow,
    presenter,
    setPresenter,
    customShows,
    setCustomShows,
    setCustomShowDlgOpen,
    pendingRehearse,
    setPendingRehearse,
    pendingRecording,
    setPendingRecording,
    sections,
    setSections,
    renamingSec,
    setRenamingSec,
    setCollapsedSecs,
    ctxMenu,
    setCtxMenu,
    cropTarget,
    setCropTarget,
    overlayOpen,
    readOnly,
    readOnlyRecommended,
    cutoutTarget,
    setCutoutTarget,
    editPointsTarget,
    setEditPointsTarget,
    commitEditPoints,
    setActionDialog,
    linkDialog,
    setLinkDialog,
    redactDialog,
    setRedactDialog,
    setHfDialog,
    setEqDialogOpen,
    setChartDataDialogInit,
    setChartDataDialogOpen,
    setFindOpen,
    setPrintDlgOpen,
    openAskPopover,
    zoom,
    setZoom,
    masterItems,
    masterView,
    layouts: layoutsResult?.layouts ?? null,
    showRuler,
    showGrid,
    showGuides,
    toggleRuler: () => setShowRuler((v) => !v),
    toggleGrid: grid.toggleGrid,
    toggleGuides: grid.toggleGuides,
    smartGuides: grid.smartGuides,
    snapToGrid: grid.snapToGrid,
    gridStepPx: canvasSnap.gridStep,
    toggleSmartGuides: grid.toggleSmartGuides,
    toggleSnapToGrid: grid.toggleSnapToGrid,
    // in Slide Master view the guides are the open master's or layout's own
    addGuide: (axis) => {
      // the grid keeps its spacing both in EMU and as a fraction of the slide's width
      const widthEmu = grid.gridSpacing > 0 ? grid.gridSpacingEmu / grid.gridSpacing : 0
      const sideEmu =
        axis === 'v' || !slide ? widthEmu : (widthEmu * slide.heightPx) / slide.widthPx
      const step = sideEmu > 0 ? GUIDE_STEP_EMU / sideEmu : 0
      if (!masterGuides.current) return grid.addGuide(axis, undefined, step)
      masterGuides.current.add(axis, step)
      grid.revealGuides()
    },
    deleteGuide: (index) => (masterGuides.current ?? grid).deleteGuide(index),
    setGuideColor: (index, color) => (masterGuides.current ?? grid).setGuideColor(index, color),
    alignTo: effectiveAlignTarget(alignPref, selectedIds.length),
    setAlignPref,
    recorderRef,
    setRecording,
    editingActiveRef,
    applySlide,
    applyDeck,
    flushNotes,
    findNodeCtx,
    groupIdOf,
    startEdit,
    undo,
    redo,
    onTransform,
    openBgFormat,
    openFormat,
    newComment: () => openComments(true),
    openChangeShape: (targetId, x, y) => setShapeGalleryAt({ targetId, x, y }),
    openAltText: (sourceId) => void openAltText(sourceId),
    openPictureViewer: (sourceId, dataUrl) => setViewImage({ sourceId, dataUrl }),
    openSmartArtText,
  }

  const getActionCtx = () => ctxRef.current
  const textBody = readTextBody(ctxRef.current)
  const textMarks = readTextMarks(ctxRef.current)

  // Menu commands. Cut/copy/paste dispatch by context: text mode goes back to the native clipboard, canvas mode uses the element clipboard
  const commandHostRef = useRef<CommandHost>(null as unknown as CommandHost)
  commandHostRef.current = {
    open: () => void openDialog(),
    save: () => void saveByUser(),
    saveAs: () => void saveAs(),
    nameWithAi: () => void nameWithAi(),
    exportPdf: () => void exportPdf(),
    exportImages: (format) => void exportImages(format),
    openVideoExport: () => setVideoDlgOpen(true),
    openPrint: () => setPrintDlgOpen(true),
    // Through the preview path so the zoom pivots on the viewport center, not the scroll origin
    zoomIn: () => previewZoom(nextPreset),
    zoomOut: () => previewZoom(prevPreset),
    zoomReset: () => previewZoom(1),
    cut: () => {
      if (editing || inTextField() || hasDomTextSelection())
        void window.slidesApi.nativeClipboard('cut')
      else void cutSelected()
    },
    copy: () => {
      if (editing || inTextField() || hasDomTextSelection())
        void window.slidesApi.nativeClipboard('copy')
      else void copySelected()
    },
    paste: () => {
      if (editing || inTextField()) void window.slidesApi.nativeClipboard('paste')
      else void pasteClipboard()
    },
    // on the slide every paste already takes the destination's formatting
    pasteMatchFormatting: () => {
      if (editing || inTextField()) void window.slidesApi.nativeClipboard('pasteAndMatchStyle')
      else void pasteClipboard()
    },
    openPasteSpecial: () => {
      const inText = (!!editing || !!editingCell) && inEditorOverlay()
      if (!inText && inTextField()) return
      if (inText) saveEditSelection()
      void window.slidesApi.clipboardContents().then((clip) => {
        const formats = pasteFormats(clip, inText)
        if (formats.length > 0) setPasteSpecial(formats)
      })
    },
    previewTransition: () => void previewTransitionOnCanvas(),
    openPageSetup: () =>
      void window.slidesApi.getSlideSize().then((size) => {
        if (size) setSlideSizeDialog(size)
      }),
    setViewMode: onViewMode,
    enterMasterView: (view) => void enterMasterView(view),
    zoomToFit,
    pickShape,
    openTableDialog: () => setTableDialogOpen(true),
    openInsertZoom: setZoomDialog,
    alignText: onAlign,
    spelling: () => {
      if (confirmAiRewrite(t('ribbonAiRewriteConfirm')))
        pushAiPreset(t('ribbonSpellCheckPrompt'), true)
    },
    toggleSelectionPane: toggleSelPane,
    openViewZoom: () => setViewZoomOpen(true),
    openGridOptions: () => setGridDlgOpen(true),
    openActionSettings: () => void insertActions.openActionSettings(ctxRef.current),
    openInsertObject: () => setInsertObjectOpen(true),
    openRecordAudio: () => setRecordAudioOpen(true),
    openScreenshot: () => setScreenshotOpen(true),
    setEraser: (kind) => {
      setInkEraser(kind)
      onInkTool('eraser')
    },
    toggleLasso: () => onInkTool(ctxRef.current.inkTool === 'lasso' ? 'select' : 'lasso'),
    toggleHideInk: () => {
      setInkHidden((hidden) => !hidden)
      setInkTool('select')
      // hidden ink cannot stay selected: a Delete would remove what is not shown
      const ink = new Set(
        (ctxRef.current.slide ? inkNodesOf(ctxRef.current.slide) : []).map((e) => e.node.sourceId),
      )
      setSelectedIds((ids) => ids.filter((id) => !ink.has(id)))
    },
    actionCtx: getActionCtx,
    openReorder: (overlapOnly) => {
      // the layers are named from the Selection Pane's rows
      void window.slidesApi.listObjects(ctxRef.current.current).then((rows) => {
        setObjectRows(rows)
        setReorderView({ overlapOnly })
      })
    },
    openSetUpShow: () =>
      void window.slidesApi.getShowSetup().then((setup) => setup && setShowSetupDialog(setup)),
    // PowerPoint for Mac opens the system Character Viewer, which types at the caret
    openSymbol: () => {
      const dialog = () => {
        saveEditSelection()
        setSymbolOpen(true)
      }
      if (!isMac) dialog()
      else void window.slidesApi.showCharacterViewer().then((shown) => shown || dialog())
    },
    openReplaceFonts: () => setReplaceFontsOpen(true),
    openThemeColors: () => setThemeColorsOpen(true),
    saveAsTemplate: () => void fileActions.saveAsTemplate(() => ctxRef.current),
    newFromTemplate: () => setTemplateGalleryOpen(true),
    moveFile: () =>
      void fileActions
        .afterSaves(() => window.slidesApi.moveFile())
        .then((r) => {
          const error = r && fileMoveError(r)
          if (error) showToast(t(error), 'error')
        }),
    openRename: () => setRenameOpen(true),
    toggleReadOnlyRecommended: () =>
      void window.slidesApi.setReadOnlyRecommended(!readOnlyRecommended).then((ok) => {
        if (!ok) return
        setReadOnlyRecommended((on) => !on)
        setDirty(true)
      }),
    openProperties: () =>
      void window.slidesApi.getProperties().then((props) => props && setPropsDialog(props)),
    // the word looked up is the editor's selection (a caret: the word it is in), kept for Insert
    openThesaurus: () => {
      const editingText = !!(ctxRef.current.editing || ctxRef.current.editingCell)
      const word = editingText ? lookupWordAtSelection() : ''
      // one pane beside the slide at a time
      setShowFormat(false)
      setShowBgFormat(false)
      setShowAnimPane(false)
      setShowComments(false)
      setShowSelPane(false)
      setShowNarrPane(false)
      if (reuseOpenRef.current) closeReusePane()
      setThesaurus((open) => ({ word, seq: (open?.seq ?? 0) + 1 }))
    },
    openTranslate: () => setTranslateDlgOpen(true),
    openProofingLanguage: () => {
      saveEditSelection()
      setLanguageDialog(readProofingScopes(ctxRef.current))
    },
    openAutoCorrect: () => setAutoCorrectOpen(true),
    // the dialog takes the focus: the text selection it acts on is kept aside first
    openFontDialog: () => {
      saveEditSelection()
      setFontDialog(readFontValues(ctxRef.current, fontStatus))
    },
    openParagraphDialog: () => {
      saveEditSelection()
      setParagraphDialog(readParagraphValues(ctxRef.current, curAlign ?? ''))
    },
    openCellMarginsDialog: () => {
      if (!tableInfo) return
      const body = readTextBody(ctxRef.current)
      setCellMarginsDialog({
        margins: tableInfo.cellMarginsEmu,
        anchor: body.anchor,
        centered: body.centered,
        vert: body.vert,
      })
    },
    openSplitCells: () => setSplitCellsOpen(true),
    toggleTableGridlines: () => setTableGridlines((v) => !v),
    setTextDirection: (vert) => {
      restoreEditSelection()
      applyTextDirection(getActionCtx, vert)
    },
    setTextAnchor: (anchor) => {
      restoreEditSelection()
      applyTextAnchor(getActionCtx, anchor)
    },
    openTextBoxOptions: () => openFormat('textbox'),
    openColumnsDialog: () => {
      if (!columnTargets(ctxRef.current).length) return
      saveEditSelection()
      setColumnsDialog(readColumns(ctxRef.current))
    },
    setColumns: (count) => {
      // the Paragraph panel holds the focus: back to the text being typed, which is committed first
      restoreEditSelection()
      applyColumns(getActionCtx, { count })
    },
    openPath: (path) => void window.slidesApi.openPptxPath(path, FIT_WIDTH).then(applyOpen),
    openReuseSlides: () =>
      void reuseSlides.pickReuseSource(ctxRef.current, reuseOpenRef.current).then((source) => {
        if (!source) return
        // one pane beside the slide at a time
        setShowFormat(false)
        setShowBgFormat(false)
        setShowAnimPane(false)
        setShowComments(false)
        setShowSelPane(false)
        setShowNarrPane(false)
        setReuseSource(source)
      }),
  }
  useEffect(
    () =>
      window.slidesApi.onMenuCommand((cmd, payload, viaKey) =>
        runMenuCommand(cmd, ctxRef.current, commandHostRef.current, payload, viaKey),
      ),
    [],
  )

  useEffect(
    () =>
      window.slidesApi.onExternalPicture?.((request) => {
        void (async () => {
          // a tab opened for this picture is still loading its blank deck
          for (let tries = 0; !ctxRef.current.slide && tries < 100; tries++) {
            await new Promise((resolve) => setTimeout(resolve, 50))
          }
          const ctx = ctxRef.current
          return canEditDeck(ctx) && (await insertActions.insertFittedPicture(ctx, request))
        })()
          .catch(() => false)
          .then((ok) => window.slidesApi.reportExternalPicture(request.requestId, ok))
      }),
    [],
  )

  const checkedCommands = checkedMenuCommands(ctxRef.current).join(' ')
  const disabledCommands = disabledMenuCommands(ctxRef.current).join(' ')
  useEffect(() => {
    window.slidesApi.reportCommandState?.({
      checked: checkedCommands.split(' ').filter(isCommandId),
      disabled: disabledCommands.split(' ').filter(Boolean),
    })
  }, [checkedCommands, disabledCommands])

  // Context menu items (context-menu-items.ts); the deps list covers all state the builder reads
  const ctxItems = useMemo(
    () =>
      buildCtxItems(ctxRef.current, (id, payload) =>
        runRibbonCommand(id, ctxRef.current, commandHostRef.current, payload),
      ),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [
      ctxMenu,
      slides,
      sections,
      hasClipboard,
      canPasteSlide,
      selectedIds,
      slide,
      lang,
      layoutsResult,
      showRuler,
      showGrid,
      showGuides,
      grid.smartGuides,
      grid.snapToGrid,
      guides,
    ],
  )

  // ---- Draw (freehand ink): one stroke = one transparent PNG picture element; undo/save use the existing pipeline ----

  const onInkTool = useCallback((tool: InkTool) => {
    setInkTool(tool)
    if (tool !== 'select') {
      setSelectedIds([])
      setEditing(null)
      // ink being drawn or erased has to be seen
      setInkHidden(false)
    }
  }, [])

  const commitInk = useCallback(
    (stroke: InkStroke) => arrangeActions.commitInk(ctxRef.current, stroke),
    [],
  )
  const eraseInk = useCallback(
    (sourceIds: string[], keep: InkStroke[]) =>
      arrangeActions.eraseInk(ctxRef.current, sourceIds, keep),
    [],
  )
  const eraseInkPath = useCallback((path: InkPoint[]) => {
    const kind = inkEraserRef.current
    if (kind !== 'stroke') void arrangeActions.eraseInkPath(ctxRef.current, kind, path)
  }, [])
  const lassoInk = useCallback(
    (loop: InkPoint[]) => arrangeActions.lassoInk(ctxRef.current, loop),
    [],
  )
  const inkCount = useMemo(() => (slide ? inkNodesOf(slide).length : 0), [slide])
  const inkTotal = useMemo(() => slides.reduce((n, s) => n + inkNodesOf(s).length, 0), [slides])
  // Hover preview and Hide Ink are both display-only layers over the committed slides.
  const shownSlides = useMemo(() => {
    const previewed = stylePreview
      ? slides.map((s, i) => (i === current ? applyStylePreview(s, selectedIds, stylePreview) : s))
      : slides
    return inkHidden
      ? previewed.map((s) => ({ ...s, nodes: s.nodes.filter((n) => !isInkNode(n)) }))
      : previewed
  }, [slides, inkHidden, stylePreview, current, selectedIds])
  // A preview belongs to the selection it was hovered for; drop it when that changes.
  useEffect(() => setStylePreview(null), [current, selectedIds, editing])
  const shownSlide = shownSlides[current]
  const draftAt = pageDraft ? (pageDraft.at ?? slides.length) : -1
  const draftOnCanvas =
    !!pageDraft &&
    !editing &&
    !editingCell &&
    selectedIds.length === 0 &&
    current === Math.min(draftAt, slides.length - 1)
  const draftIsNewPage = draftAt === slides.length
  // A page being written past the last slide gets its own thumbnail: keep it in view
  useEffect(() => {
    if (draftIsNewPage && draftOnCanvas)
      thumbsListRef.current?.querySelector('.thumb-draft')?.scrollIntoView({ block: 'nearest' })
  }, [draftIsNewPage, draftOnCanvas, slides.length])

  const _fileName = slide ? path?.split('/').pop() || t('appUntitledPresentation') : undefined

  const controlSlideRef = useRef(current)
  controlSlideRef.current = current
  // genoffice CLI (`open --slide/--el`, `selection`): the shell evaluates this hook
  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__genofficeControl = (req: ControlRequest) =>
      handleSlidesControl(req, {
        slides,
        path,
        // a second request can arrive before the render the first one asked for
        get current() {
          return controlSlideRef.current
        },
        selectedIds,
        setCurrent: (index) => {
          controlSlideRef.current = index
          setCurrent(index)
        },
        setSelectedIds,
        clearEditing: () => setEditing(null),
        showRunning: Boolean(slideShow || presenter),
        masterOpen,
        get show() {
          return showRemote()
        },
        showSettled: () => new Promise((resolve) => setTimeout(resolve, 150)),
        zoom: (to) => {
          const now = zoomGestureRef.current.pending ?? zoomLiveRef.current
          const next =
            to === 'fit'
              ? fitZoom(slide)
              : clampZoom(to === 'in' ? nextPreset(now) : to === 'out' ? prevPreset(now) : to / 100)
          if (to === 'fit') zoomToFit()
          else previewZoom(next)
          return { percent: Math.round(next * 100), changed: Math.abs(next - now) > 0.001 }
        },
      })
  })

  const applySlideSize = (cx: number, cy: number) =>
    void window.slidesApi.setSlideSize({ cx, cy }).then((all) => {
      if (all) {
        setSlides(all)
        // Every slide re-materializes with fresh element ids
        setSelectedIds([])
        setEditing(null)
        setDirty(true)
      }
    })

  const ui = (
    <div className="app">
      <ToastHost />
      <Ribbon
        readOnlyRecommended={readOnlyRecommended}
        locked={readOnly}
        hasDoc={!!slide}
        deckEmpty={deckEmpty}
        canUndo={histState.canUndo}
        canRedo={histState.canRedo}
        dirty={dirty}
        editing={!!editing || !!editingCell}
        autoSave={autoSave}
        onAutoSaveChange={setAutoSave}
        onOpen={() => void openDialog()}
        onSave={() => void saveByUser()}
        onUndo={() => void undo()}
        onRedo={() => void redo()}
        onSaveAs={() => void saveAs()}
        onNameWithAi={() => void nameWithAi()}
        onExportPdf={() => void exportPdf()}
        onPrint={() => setPrintDlgOpen(true)}
        onExportImages={() => void exportImages('png')}
        onExportImagesJpg={() => void exportImages('jpg')}
        onExportVideo={() => setVideoDlgOpen(true)}
        onFormat={onFormat}
        zoom={zoom}
        onZoom={previewZoom}
        showThumbs={showThumbs}
        onToggleThumbs={() => setShowThumbs((v) => !v)}
        aiOpen={showAi}
        onToggleAi={toggleAi}
        onAiPreset={(text, opts) => pushAiPreset(text, true, undefined, undefined, opts?.slideShot)}
        onPickShape={pickShape}
        onInsertImage={() => void insertImage()}
        onFormatBackground={openBgFormat}
        onApplyTheme={(preset) => void applyThemePreset(preset)}
        themeScheme={themeScheme}
        onApplyVariant={(scheme) => void applyThemeVariant(scheme)}
        onAddSlide={() => void addSlide()}
        onAddSection={() => void addSectionAt(current)}
        onAddSlideWithLayout={(lp) => void addSlideWithLayout(lp)}
        layouts={layoutsResult?.layouts ?? null}
        layoutSize={layoutsResult?.size ?? null}
        formatOpen={showFormat}
        onToggleFormat={() =>
          setShowFormat((v) => {
            if (!v) {
              setShowAnimPane(false)
              setShowBgFormat(false)
              setShowNarrPane(false)
            }
            return !v
          })
        }
        hasSelection={selectedIds.length > 0}
        hasTextSelection={hasTextSelection}
        canPaste={hasClipboard}
        onCopy={() => void copySelected()}
        onCut={() => void cutSelected()}
        onPaste={() => void pasteClipboard()}
        hasBrushFormat={brushFormat !== null}
        brushMode={brushMode}
        onFormatBrushClick={onFormatBrushClick}
        onFormatBrushDoubleClick={onFormatBrushDoubleClick}
        onPreviewStyle={setStylePreview}
        onTextColor={onTextColor}
        onAlign={onAlign}
        onStrike={onStrike}
        onTextToggle={onTextToggle}
        onElementTextColor={onElementTextColor}
        onFindReplace={() => openFindPanel(setFindOpen)}
        animSequence={animationActions.shownAnimSequence({ animations, timingIdx, animSequence })}
        onAnimSequence={(mode) => animationActions.setAnimSequence(ctxRef.current, mode)}
        animHasText={
          animationActions.paraCountOf(
            ctxRef.current,
            animations[timingIdx]?.sourceId ?? animSubjectId ?? '',
          ) > 0
        }
        autoPreview={autoPreview}
        onToggleAutoPreview={() =>
          setAutoPreview((on) => {
            localStorage.setItem(AUTO_PREVIEW_KEY, on ? '0' : '1')
            return !on
          })
        }
        onSetLayout={(layoutPath) =>
          void slideActions.setSlideLayoutAt(ctxRef.current, current, layoutPath)
        }
        onSlideSize={applySlideSize}
        getSlideSize={() => window.slidesApi.getSlideSize()}
        onCustomSlideSize={() =>
          void window.slidesApi.getSlideSize().then((size) => {
            if (size) setSlideSizeDialog(size)
          })
        }
        onParagraphFormat={onParagraphFormat}
        onDirection={onDirection}
        curBulletChar={curBulletChar}
        curAlign={curAlign}
        curRtl={curRtl}
        curTextFmt={curTextFmt}
        onTextFmtChanged={refreshSelFmt}
        curFontFamily={fontStatus?.family ?? null}
        curFontSizePt={fontStatus?.sizePt ?? null}
        curFontSizeMixed={fontStatus?.sizeMixed ?? false}
        onFontFamily={onFontFamily}
        onFontSize={onFontSize}
        onInsertTable={(rows, cols) => void insertTable(rows, cols)}
        transition={transition}
        onTransition={(kind, all) => {
          void applyTransition(kind, all).then(() => {
            if (!all) void previewTransitionOnCanvas()
          })
        }}
        transitionInfo={transInfo}
        onTransitionSound={(choice) => void setTransitionSound(choice)}
        onTransitionOptions={(patch) =>
          void setTransitionOptions(patch).then(() => {
            if (patch.variant || patch.durationMs != null) void previewTransitionOnCanvas()
          })
        }
        onTransitionApplyAll={() => void applyTransitionToAll()}
        selectedAnimEffect={selectedAnimEffect}
        animRowsSelected={animationActions.selectedAnimRows({ animations, selAnims }).length > 0}
        selectionIsMedia={
          selectedNode?.type === 'picture' &&
          !!(selectedNode as PictureRenderNode).media &&
          selectedNode.sourceId === animSubjectId
        }
        selectionAnimText={selectionAnimText}
        timingAnim={timingIdx >= 0 ? animations[timingIdx]! : null}
        timingMixed={timingMixed}
        onApplyAnimation={applyAnimation}
        onAddAnimation={addAnimation}
        onApplyMotionPath={applyMotionPath}
        onAnimMotionPath={setAnimMotionPath}
        onAnimReversePath={reverseAnimMotionPath}
        onAnimPathLocked={setAnimPathLocked}
        onDrawMotionPath={canDrawPath ? startPathDraw : undefined}
        pathDrawing={pathDraw?.kind ?? null}
        animPathEditing={pathEditing}
        onAnimEditPath={() => setPathEdit((on) => (on === timingIdx ? null : timingIdx))}
        onActiveTab={onRibbonTab}
        onAnimTiming={patchAnimTiming}
        animPaneOpen={showAnimPane}
        onToggleAnimPane={toggleAnimPane}
        onAnimTrigger={(id) => animationActions.setAnimTrigger(ctxRef.current, id)}
        onListObjects={listTriggerObjects}
        animCount={animations.length}
        animPainterOn={animPainter !== null}
        canPaintAnimation={canPaintAnimation(ctxRef.current)}
        onAnimPreview={() => setAnimPreview((n) => n + 1)}
        onSlideShow={startSlideShow}
        onPresenterView={startPresenterView}
        onCustomShow={() => setCustomShowDlgOpen(true)}
        onRehearse={startRehearseShow}
        onRecord={startRecordShow}
        onClearNarration={clearNarration}
        narration={narration}
        narrPaneOpen={showNarrPane}
        onToggleNarrPane={toggleNarrPane}
        onNarrGenerate={generateNarratedVideo}
        onFilm={generateShortFilm}
        currentHidden={!!slide?.hidden}
        onToggleHidden={() => void toggleHidden()}
        inkTool={inkTool}
        onInkTool={onInkTool}
        inkPresets={inkPresets}
        inkActiveId={inkActive.id}
        onInkPresets={onInkPresets}
        onInkActivate={setInkActiveId}
        inkCount={inkCount}
        inkTotal={inkTotal}
        inkEraser={inkEraser}
        inkHidden={inkHidden}
        viewMode={viewMode}
        onViewMode={onViewMode}
        onSlideMaster={() => void enterMasterView()}
        onPageMaster={(kind) => void enterMasterView(kind)}
        onZoomFit={zoomToFit}
        showRuler={showRuler}
        onToggleRuler={() => setShowRuler((v) => !v)}
        showGrid={showGrid}
        onToggleGrid={grid.toggleGrid}
        showGuides={showGuides}
        onToggleGuides={grid.toggleGuides}
        showNotes={showNotes}
        onToggleNotes={() => setShowNotes((v) => !v)}
        commentsOpen={showComments}
        onToggleComments={() => (showComments ? setShowComments(false) : openComments(false))}
        onNewComment={() => openComments(true)}
        commentCount={comments.length}
        onInsertIcon={(def, color) => void insertIcon(def, color)}
        onInsertChart={(kind) => void insertChart(kind)}
        onInsertSmartArt={(def) => void insertSmartArt(def)}
        onInsertWordArt={(preset) => void insertWordArt(preset)}
        onInsertField={(type) => void insertField(type)}
        onOpenLink={() => void openLinkDialog()}
        onOpenZoom={setZoomDialog}
        hasSections={sections.length > 0}
        currentInSection={sectionOfSlide(sections, slides.length, current)?.id != null}
        slideCount={slides.length}
        currentSlide={current}
        onOpenHeaderFooter={() => void openHeaderFooter()}
        onOpenEquation={() => setEqDialogOpen(true)}
        onInsertEquation={insertBuiltInEquation}
        onEquationPress={noteEquationTarget}
        onInsertMedia={(kind) => void insertMediaFile(kind)}
        onInsertModel3d={() => void insertModel3dFile()}
        recording={recording}
        onToggleScreenRecord={() => void toggleScreenRecord()}
        contextElementType={contextElementType}
        smartArt={smartArtNode}
        smartArtPick={smartArtPick}
        smartArtPaneOpen={smartArtPaneOpen}
        chartPickActive={chartPickFills}
        onModel3dView={
          model3dNode
            ? (rot) =>
                void model3dActions.storeModel3dView(
                  ctxRef.current,
                  model3dNode.sourceId,
                  model3dNode.box,
                  rot,
                )
            : undefined
        }
        tabRequest={contextTabRequest}
        videoTabRequest={videoTabRequest}
        contextElementId={selectedNode?.sourceId}
        contextSlideIndex={current}
        contextChartStyle={contextChartStyle}
        chartColorSchemes={chartColorSchemes}
        chartScheme={chartSchemeKey(selectedChartData, chartColorSchemes)}
        contextPictureCanCutout={contextPictureCanCutout}
        contextPictureStroke={contextPictureStroke}
        onPictureStroke={afterActiveEdit(getActionCtx, (stroke) => {
          // applies to every selected shape/picture; a selected group passes it on to its
          // shape/picture members, through the groups inside it (PowerPoint semantics)
          const jobs: Promise<unknown>[] = []
          for (const id of selectedIds) {
            const n = findNodeCtx(id)?.node
            if (!n) continue
            // a diagram takes the pick on its own parts, for every step
            if (n.type === 'picture' || isShapeNode(n) || isDiagramNode(n)) {
              jobs.push(onStroke(id, stroke))
            } else if (n.type === 'group') {
              for (const c of leafMembers(n)) {
                if (c.type === 'picture' || isShapeNode(c))
                  jobs.push(
                    window.slidesApi
                      .editStroke({
                        slideIndex: current,
                        sourceId: c.sourceId,
                        stroke,
                        groupId: groupIdOf(id) ?? id,
                      })
                      .then((r) => r && applySlide(current, r)),
                  )
              }
            }
          }
          return Promise.all(jobs)
        })}
        onChangeShape={
          selectedNode?.type === 'shape' && !selectedNode.line
            ? (prst) => {
                void window.slidesApi
                  .changeShape({
                    slideIndex: current,
                    sourceId: selectedNode.sourceId,
                    prst,
                    groupId: groupIdOf(selectedNode.sourceId),
                  })
                  .then((r) => r && applySlide(current, r))
              }
            : undefined
        }
        onShapeStyle={afterActiveEdit(getActionCtx, (s) => {
          // fill + outline together, applied to every selected shape (sequentially: both
          // edits rewrite the same slide XML in the main process); a selected group passes
          // it on to its shape members, through the groups inside it (PowerPoint semantics)
          return (async () => {
            // the whole pick is one step to undo
            let begun = false
            const applyTo = async (shape: ShapeRenderNode, groupId?: string) => {
              const st = shape.stroke
              const stroke = { color: s.stroke, widthPt: st?.widthPt ?? 1, dash: s.dash ?? 'solid' }
              if (groupId) {
                const r1 = await window.slidesApi.editFill({
                  slideIndex: current,
                  sourceId: shape.sourceId,
                  fill: s.fill,
                  groupId,
                  sameStep: begun,
                })
                if (r1) applySlide(current, r1)
                begun ||= !!r1
                const r2 = await window.slidesApi.editStroke({
                  slideIndex: current,
                  sourceId: shape.sourceId,
                  stroke,
                  groupId,
                  sameStep: begun,
                })
                if (r2) applySlide(current, r2)
                begun ||= !!r2
              } else {
                begun = (await onFill(shape.sourceId, s.fill, begun)) || begun
                begun = (await onStroke(shape.sourceId, stroke, begun)) || begun
              }
            }
            for (const id of selectedIds) {
              const n = findNodeCtx(id)?.node
              if (isShapeNode(n)) {
                await applyTo(n as ShapeRenderNode)
              } else if (isDiagramNode(n)) {
                const stroke = { color: s.stroke, widthPt: 1, dash: s.dash ?? 'solid' }
                begun = (await onFill(id, s.fill, begun)) || begun
                begun = (await onStroke(id, stroke, begun)) || begun
              } else if (n?.type === 'group') {
                for (const c of leafMembers(n)) {
                  if (isShapeNode(c)) await applyTo(c as ShapeRenderNode, groupIdOf(id) ?? id)
                }
              }
            }
          })()
        })}
        onShapeFill={afterActiveEdit(getActionCtx, (fill) => {
          return (async () => {
            if (chartPick) {
              const hex = typeof fill === 'object' && 'scheme' in fill ? fill.hex : fill
              if (chartPickFills && typeof hex === 'string' && hex !== 'none')
                await recolorChartPick(chartPick, hex)
              return
            }
            for (const id of selectedIds) {
              const n = findNodeCtx(id)?.node
              if (isShapeNode(n) || isDiagramNode(n)) {
                await onFill(id, fill)
              } else if (n?.type === 'group') {
                for (const c of leafMembers(n)) {
                  if (!isShapeNode(c)) continue
                  const r = await window.slidesApi.editFill({
                    slideIndex: current,
                    sourceId: c.sourceId,
                    fill,
                    groupId: groupIdOf(id) ?? id,
                  })
                  if (r) applySlide(current, r)
                }
              }
            }
          })()
        })}
        onShapeFillImage={afterActiveEdit(getActionCtx, (mode, source) => {
          return (async () => {
            const targets: Array<{ sourceId: string; groupId?: string }> = []
            for (const id of selectedIds) {
              const n = findNodeCtx(id)?.node
              if (isShapeNode(n)) {
                targets.push({ sourceId: id })
              } else if (n?.type === 'group' && !isDiagramNode(n)) {
                // (a diagram's steps take a colour, not a picture: nothing is asked for it)
                for (const c of leafMembers(n)) {
                  if (isShapeNode(c))
                    targets.push({ sourceId: c.sourceId, groupId: groupIdOf(id) ?? id })
                }
              }
            }
            if (targets.length === 0) return
            const r = await window.slidesApi.editImageFill({
              slideIndex: current,
              targets,
              mode,
              ...(source ? { source } : {}),
            })
            if (r) applySlide(current, r)
          })()
        })}
        contextShapeFill={
          isShapeNode(selectedNode)
            ? (selectedNode as ShapeRenderNode).fill.kind === 'solid'
              ? toPickerHex(
                  (selectedNode as ShapeRenderNode & { fill: { color: string } }).fill.color,
                )
              : (selectedNode as ShapeRenderNode).fill.kind === 'none'
                ? 'none'
                : null
            : null
        }
        onPictureCropCommand={(cmd) =>
          void pictureFormatActions.runCropCommand(() => ctxRef.current, cmd)
        }
        onPictureTransparentColor={() => {
          if (!contextPicture?.single) return
          setTransparentPick(contextPicture.sourceId)
          setStatus(t('appStatusTransparentPick'))
        }}
        onPictureOptions={openFormat}
        onPictureCompress={hasDoc ? () => setCompressOpen(true) : undefined}
        pictureFillSelected={compressTargets.length > pictureTargets.length}
        pictureEffectHost={pictureEffectHost}
        cropActive={cropTarget != null}
        onPictureCutout={startCutout}
        onPictureReplace={(from) =>
          void (from === 'file'
            ? replacePicture()
            : pictureFormatActions.replacePictureFromClipboard(ctxRef.current))
        }
        onPictureRotate={(delta) => void rotateSelected(delta)}
        contextPicture={contextPicture}
        onPictureFormat={(patch) => void formatPicture(patch)}
        onPictureResetSize={() => void resetPictureSize()}
        hasEffectTargets={effectTargets.length > 0}
        onPictureEffects={afterActiveEdit(getActionCtx, (effects) =>
          // read after the open text edit has been committed
          sendEffects(
            ctxRef.current.current,
            selectionTargets(ctxRef.current, takesEffects),
            effects,
          ),
        )}
        onPictureAltText={() => void openAltText()}
        contextObject={contextObject}
        onAspectLock={(id, locked) => void setAspectLocked(id, locked)}
        onEditPoints={
          selectedIds.length === 1 &&
          isShapeNode(selectedNode) &&
          canEditPoints(selectedNode ?? undefined)
            ? () => setEditPointsTarget({ sourceId: selectedNode!.sourceId, vertex: null })
            : undefined
        }
        onObjectAltText={() => void openAltText()}
        onObjectSize={(size) =>
          contextObject &&
          void onTransform(contextObject.sourceId, { ...contextObject.box, ...size })
        }
        onShapeEffects={afterActiveEdit(getActionCtx, (effects) =>
          // read after the open text edit has been committed
          sendEffects(
            ctxRef.current.current,
            selectionTargets(ctxRef.current, takesEffects),
            effects,
          ),
        )}
        onTextOutline={afterActiveEdit(getActionCtx, (outline) =>
          styleActions.onElementTextOutline(ctxRef.current, outline),
        )}
        onTextEffects={afterActiveEdit(getActionCtx, (effects) =>
          effectsActions.applyTextEffects(ctxRef.current, effects),
        )}
        onEffectOptions={(pane, text) => openFormat(text ? `text-${pane}` : pane)}
        onMergeShapes={
          mergeable
            ? afterActiveEdit(getActionCtx, (mode) =>
                effectsActions.mergeShapes(ctxRef.current, mode),
              )
            : undefined
        }
        onRerouteConnectors={
          reroutable ? () => void effectsActions.rerouteConnectors(ctxRef.current) : undefined
        }
        onPictureSize={(size) =>
          contextPicture &&
          void onTransform(contextPicture.sourceId, { ...contextPicture.box, ...size })
        }
        onPictureOpacity={(opacity) => void setPictureOpacity(opacity)}
        onEditTableStyle={(op) => void onEditTableStyle(op)}
        tableStyleFlags={tableStyleFlags}
        tableActiveCell={tableActiveCell}
        tableInfo={tableInfo}
        tableGridlines={tableGridlines}
        textBody={textBody}
        textMarks={textMarks}
        canConvertSmartArt={!!convertSource(ctxRef.current)}
        viewScale={slide?.scale ?? 1}
        onTableSize={(axis, px) => void tableActions.sizeTarget(ctxRef.current, axis, px)}
        onEditChart={(op) => void onEditChart(op)}
        onOpenChartDataDialog={() => void openChartDataDialog()}
        onArrange={(op) => void alignSelected(op)}
        onCommand={(id, payload) =>
          runRibbonCommand(id, ctxRef.current, commandHostRef.current, payload)
        }
        onFlip={(axis) => void flipSelected(axis)}
        arrange={arrangeState}
      />
      {readOnly && (
        <div className="read-only-bar" role="status">
          <span>{t('appReadOnlyBanner')}</span>
          <button
            name="edit-anyway"
            onClick={() => {
              setReadOnly(false)
              void window.slidesApi.setReadOnly(false)
            }}
          >
            {t('appReadOnlyEditAnyway')}
          </button>
        </div>
      )}

      <div className="app-main">
        {slide && viewMode !== 'reading' && viewMode !== 'sorter' && (
          // collapsed, the panel leaves no rail behind: the ribbon's Genspark AI button reopens it
          <div className={`ai-dock${showAi && aiSettings ? '' : ' collapsed ai-dock-off'}`}>
            {/* always mounted once settings load: collapse must not drop state or in-flight runs */}
            {aiSettings ? (
              <AiPanel
                key={aiPanelKey}
                slides={slides}
                current={current}
                selectedIds={selectedIds}
                deckEmpty={deckEmpty}
                onNarrate={generateNarratedVideo}
                onFilm={generateShortFilm}
                images={images}
                applySlide={applySlide}
                applyDeck={applyDeck}
                fitWidthPx={FIT_WIDTH}
                settings={aiSettings}
                preset={aiPreset}
                open={showAi}
                hideRail
                onExpand={toggleAi}
                onCollapse={toggleAi}
                onUndo={() => void undo()}
                onPathChange={(p) => {
                  setPath(p)
                  setDirty(false)
                }}
                onPageDraft={setPageDraft}
                onBeforeRun={flushNotes}
                currentFilePath={path}
                editQueue={editQueue}
                onQueueEditInstruction={(key, instruction) =>
                  setEditQueue((prev) =>
                    prev.map((it) => (it.key === key ? { ...it, instruction } : it)),
                  )
                }
                onQueueRemove={(key) => setEditQueue((prev) => prev.filter((it) => it.key !== key))}
                onQueueClear={() => setEditQueue([])}
                onQueueFocus={focusQueueItem}
                onQueueConsume={(keys) =>
                  setEditQueue((prev) => prev.filter((it) => !keys.includes(it.key)))
                }
              />
            ) : null}
          </div>
        )}
        <div className="app-content">
          {missingFonts.length > 0 && (
            <div className="font-missing-banner">
              <span className="fmb-text">
                {t('fontMissingBanner')}
                <span className="fmb-fonts">{missingFonts.join(', ')}</span>
              </span>
              <button
                className="fmb-download"
                disabled={fontBannerBusy}
                onClick={() => void downloadMissingFonts()}
              >
                {fontBannerBusy ? t('ribbonFontDownloading') : t('fontMissingDownloadAll')}
              </button>
              <button
                className="fmb-dismiss"
                onClick={() => {
                  missingFontsDismissed.current = true
                  setMissingFonts([])
                }}
              >
                {t('fontMissingDismiss')}
              </button>
            </div>
          )}
          <div className="workspace">
            {!slide ? (
              <div className="start-screen start-booting">{t('appStartOpening')}</div>
            ) : viewMode === 'reading' ? (
              (() => {
                // Reading view: page fills the available area, click/arrow keys to turn pages, Esc to exit
                const availH = Math.max(240, winSize.h - 40 - 112 - 24 - 76)
                const availW = Math.max(320, winSize.w - 120)
                const readW = Math.round(
                  Math.min(availW, availH * (slide.widthPx / slide.heightPx)),
                )
                return (
                  <div className="reading-view">
                    <div
                      className="reading-slide"
                      data-tip={t('appReadingSlideTitle')}
                      onClick={() => setCurrent((c) => Math.min(c + 1, slides.length - 1))}
                    >
                      <SlideThumb slide={shownSlide ?? slide} images={images} width={readW} />
                    </div>
                    <div className="reading-bar">
                      <button
                        disabled={current === 0}
                        onClick={() => setCurrent((c) => Math.max(c - 1, 0))}
                      >
                        {t('appReadingPrev')}
                      </button>
                      <span className="reading-page">
                        {current + 1} / {slides.length}
                      </span>
                      <button
                        disabled={current === slides.length - 1}
                        onClick={() => setCurrent((c) => Math.min(c + 1, slides.length - 1))}
                      >
                        {t('appReadingNext')}
                      </button>
                      <button className="reading-exit" onClick={() => onViewMode('normal')}>
                        {t('appReadingExit')}
                      </button>
                    </div>
                  </div>
                )
              })()
            ) : viewMode === 'notes' ? (
              <NotesPageView
                slide={slide}
                frames={notesFrames}
                texts={notesTexts?.index === current ? notesTexts.texts : []}
                images={images}
                notes={notesFor === current ? notesText : null}
                notesMaths={notesMaths}
                onNotesChange={onNotesChange}
                onNotesBlur={() => void flushNotes()}
                overlayOpen={overlayOpen}
                onStep={(delta) =>
                  setCurrent((c) => Math.max(0, Math.min(c + delta, slides.length - 1)))
                }
              />
            ) : viewMode === 'sorter' ? (
              <div
                className="sorter-view"
                role="listbox"
                tabIndex={0}
                ref={sorterViewRef}
                onContextMenu={(e) => onGapContextMenu(e, true)}
              >
                {slides.map((s, i) => (
                  <div
                    key={i}
                    data-index={i}
                    role="option"
                    aria-selected={selectedSlides.includes(i)}
                    className={`sorter-item ${i === current ? 'active' : selectedSlides.includes(i) ? 'selected' : ''} ${s.hidden ? 'thumb-hidden' : ''}${thumbDragCls(i)}`}
                    data-tip={s.hidden ? t('appSorterHiddenTitle') : t('appSorterItemTitle')}
                    {...thumbDragProps(i, true)}
                    onClick={(e) => selectThumb(i, e)}
                    onDoubleClick={() => {
                      selectThumb(i)
                      onViewMode('normal')
                    }}
                    onContextMenu={(e) => openThumbMenu(i, e)}
                  >
                    {visibleSorterItems.has(i) ? (
                      <SlideThumb slide={shownSlides[i] ?? s} images={images} width={208} />
                    ) : (
                      <div className="thumb-placeholder" style={thumbBox(s, 208)} />
                    )}
                    <span className="sorter-num">{i + 1}</span>
                    {pasteFloater?.index === i && (
                      <PasteOptionsFloater
                        mode={pasteFloater.mode}
                        onSelect={repasteSlideAs}
                        onDismiss={() => setPasteFloater(null)}
                      />
                    )}
                  </div>
                ))}
              </div>
            ) : (
              <>
                {viewMode === 'outline' ? (
                  <div className="outline-pane" role="listbox" tabIndex={0}>
                    {slides.map((s, i) => {
                      const o = outlineOf(s)
                      return (
                        <div
                          key={i}
                          role="option"
                          aria-selected={i === current}
                          className={`outline-item ${i === current ? 'active' : ''}`}
                          onClick={() => selectThumb(i)}
                        >
                          <span className="outline-num">{i + 1}</span>
                          <div className="outline-body">
                            <div className="outline-title">{o.title || t('appOutlineNoText')}</div>
                            {o.lines.slice(0, 5).map((t, j) => (
                              <div key={j} className="outline-line">
                                {t}
                              </div>
                            ))}
                            {o.lines.length > 5 && (
                              <div className="outline-line outline-more">…</div>
                            )}
                          </div>
                        </div>
                      )
                    })}
                  </div>
                ) : (
                  showThumbs && (
                    <>
                      <div
                        className="slide-list"
                        role="listbox"
                        tabIndex={0}
                        ref={thumbsListRef}
                        style={{ width: thumbsW }}
                        onContextMenu={(e) => onGapContextMenu(e)}
                      >
                        {(() => {
                          // width = sidebar minus horizontal padding (20) and .thumb border (4)
                          const thumbW = Math.max(60, thumbsW - 24)
                          const thumbItem = (s: RenderSlide, i: number) => (
                            <div
                              key={i}
                              data-index={i}
                              role="option"
                              aria-selected={selectedSlides.includes(i)}
                              className={`thumb ${i === current && !(draftIsNewPage && draftOnCanvas) ? 'active' : selectedSlides.includes(i) ? 'selected' : ''} ${s.hidden ? 'thumb-hidden' : ''}${thumbDragCls(i)}`}
                              data-tip={s.hidden ? t('appThumbHiddenTitle') : undefined}
                              {...thumbDragProps(i)}
                              onClick={(e) => selectThumb(i, e)}
                              onContextMenu={(e) => openThumbMenu(i, e)}
                            >
                              {visibleThumbs.has(i) ? (
                                <SlideThumb
                                  slide={i === draftAt ? pageDraft!.slide : (shownSlides[i] ?? s)}
                                  images={images}
                                  width={thumbW}
                                />
                              ) : (
                                <div className="thumb-placeholder" style={thumbBox(s, thumbW)} />
                              )}
                              <span className="thumb-num">{i + 1}</span>
                              {pasteFloater?.index === i && (
                                <PasteOptionsFloater
                                  mode={pasteFloater.mode}
                                  onSelect={repasteSlideAs}
                                  onDismiss={() => setPasteFloater(null)}
                                />
                              )}
                            </div>
                          )
                          if (!sectionGroups) return slides.map((s, i) => thumbItem(s, i))
                          return sectionGroups.map((g, gi) => {
                            const collapsed = g.id != null && collapsedSecs.has(g.id)
                            return (
                              <div key={g.id ?? `lead-${gi}`} className="section-group">
                                <div
                                  className={`section-header${g.id == null ? ' section-header-none' : ''}`}
                                  onClick={g.id != null ? () => toggleSection(g.id!) : undefined}
                                  onContextMenu={(e) => {
                                    e.preventDefault()
                                    setCtxMenu({
                                      kind: 'section',
                                      x: e.clientX,
                                      y: e.clientY,
                                      sectionId: g.id,
                                    })
                                  }}
                                  title={g.id != null ? t('appSectionHeaderTitle') : undefined}
                                >
                                  {g.id != null && (
                                    <span className={`section-arrow${collapsed ? '' : ' open'}`}>
                                      ▸
                                    </span>
                                  )}
                                  {renamingSec && g.id != null && renamingSec.id === g.id ? (
                                    <input
                                      className="section-rename-input"
                                      autoFocus
                                      value={renamingSec.value}
                                      onClick={(e) => e.stopPropagation()}
                                      onChange={(e) =>
                                        setRenamingSec({ id: g.id!, value: e.target.value })
                                      }
                                      onKeyDown={(e) => {
                                        if (e.key === 'Enter') commitRenameSection()
                                        else if (e.key === 'Escape') setRenamingSec(null)
                                      }}
                                      onBlur={commitRenameSection}
                                    />
                                  ) : (
                                    <span
                                      className="section-name"
                                      onDoubleClick={
                                        g.id != null
                                          ? () => setRenamingSec({ id: g.id!, value: g.name })
                                          : undefined
                                      }
                                    >
                                      {g.id == null ? t('appSectionDefault') : g.name}
                                    </span>
                                  )}
                                  <span className="section-count">{g.end - g.start}</span>
                                </div>
                                {!collapsed &&
                                  slides
                                    .slice(g.start, g.end)
                                    .map((s, k) => thumbItem(s, g.start + k))}
                              </div>
                            )
                          })
                        })()}
                        {pageDraft && draftIsNewPage && (
                          <div
                            className={`thumb-draft${draftOnCanvas ? ' active' : ''}`}
                            data-testid="page-draft-thumb"
                          >
                            <SlideThumb
                              slide={pageDraft.slide}
                              images={images}
                              width={Math.max(60, thumbsW - 24)}
                            />
                            <span className="thumb-num">{slides.length + 1}</span>
                          </div>
                        )}
                      </div>
                      <div className="thumb-resizer" onPointerDown={startThumbsResize} />
                    </>
                  )
                )}
                <div className="stage-col">
                  {showRuler && (
                    <div className="ruler-row" inert={readOnly}>
                      <div className="ruler-corner" />
                      <StageRuler
                        unit={rulerUnit}
                        zoom={zoom}
                        slideLen={slide.widthPx}
                        origin={rulerOrigin?.x ?? 0}
                        wrapRef={stageWrapRef}
                        onGuidePreview={(client) => {
                          const pos = Math.min(1, Math.max(0, guideFracAt('h', client)))
                          setGuidePreview({ axis: 'h', pos })
                          setGuideBubble({
                            x: client.x,
                            y: client.y,
                            text: formatRulerValue(pos, slide.heightPx, rulerUnit),
                          })
                        }}
                        onGuideCommit={(client) => {
                          setGuidePreview(null)
                          setGuideBubble(null)
                          // released back over the chrome (outside the slide) = cancel
                          const raw = guideFracAt('h', client)
                          if (raw < -0.02 || raw > 1.02) return
                          grid.addGuide('h', Math.min(1, Math.max(0, raw)))
                        }}
                      />
                    </div>
                  )}
                  <div className="ruler-track">
                    {showRuler && (
                      <StageRuler
                        vertical
                        locked={readOnly}
                        unit={rulerUnit}
                        zoom={zoom}
                        slideLen={slide.heightPx}
                        origin={rulerOrigin?.y ?? 0}
                        wrapRef={stageWrapRef}
                        onGuidePreview={(client) => {
                          const pos = Math.min(1, Math.max(0, guideFracAt('v', client)))
                          setGuidePreview({ axis: 'v', pos })
                          setGuideBubble({
                            x: client.x,
                            y: client.y,
                            text: formatRulerValue(pos, slide.widthPx, rulerUnit),
                          })
                        }}
                        onGuideCommit={(client) => {
                          setGuidePreview(null)
                          setGuideBubble(null)
                          // released back over the chrome (outside the slide) = cancel
                          const raw = guideFracAt('v', client)
                          if (raw < -0.02 || raw > 1.02) return
                          grid.addGuide('v', Math.min(1, Math.max(0, raw)))
                        }}
                      />
                    )}
                    <div
                      className={`stage-wrap${stageFitsViewport ? ' stage-fits-viewport' : ''}${brushMode || animPainter ? ' format-brush-mode' : ''}`}
                      ref={stageWrapRef}
                      onMouseDownCapture={() => {
                        // Focus leaves the rail so slide-level Delete/cut/copy stop applying
                        if (slideRailHasFocus()) (document.activeElement as HTMLElement).blur()
                      }}
                    >
                      {/* transform: scale() doesn't grow layout, so the scroll range ignores the
                    zoomed size and the left/top overflow becomes unreachable; the zoom-box
                    is sized to the scaled dimensions to give the scroller the real extent */}
                      <div
                        ref={zoomBoxRef}
                        className="stage-zoom-box"
                        inert={readOnly}
                        style={
                          scaleBox
                            ? { width: scaleBox.w * zoom, height: scaleBox.h * zoom }
                            : undefined
                        }
                      >
                        <div
                          ref={stageScaleRef}
                          className="stage-scale"
                          style={{ transform: `scale(${zoom})`, transformOrigin: 'top left' }}
                        >
                          <div
                            ref={stageRelRef}
                            className={`stage-rel${transPreview && !transPreview.frames && !transPreview.morph ? ' tp-morph' : ''}`}
                            data-transition-preview={transPreview?.play.kind}
                            data-chart-pick={
                              chartPick &&
                              [chartPick.row, chartPick.pt].filter((v) => v != null).join(':')
                            }
                            data-variant={transPreview?.play.variant ?? undefined}
                            onAnimationEnd={(e) => {
                              if (e.target === e.currentTarget) setTransPreview(null)
                            }}
                            style={{
                              position: 'relative',
                              width: slide.widthPx,
                              height: slide.heightPx,
                            }}
                            onDragOver={(e) => {
                              if (e.dataTransfer.types.includes('Files')) e.preventDefault()
                            }}
                            onDrop={(e) => {
                              // Images and media land on the slide; anything else falls
                              // through to the shell's drop-open bridge
                              const files = Array.from(e.dataTransfer.files)
                                .map((f) => ({ f, kind: classifyDroppedFile(f.name, f.type) }))
                                .filter(
                                  (x): x is { f: File; kind: 'image' | 'video' | 'audio' } =>
                                    x.kind !== 'other',
                                )
                              if (!files.length) return
                              e.preventDefault()
                              const rect = e.currentTarget.getBoundingClientRect()
                              const at = {
                                x: ((e.clientX - rect.left) / rect.width) * slide.widthPx,
                                y: ((e.clientY - rect.top) / rect.height) * slide.heightPx,
                              }
                              for (const { f, kind } of files) {
                                if (kind !== 'image') {
                                  void insertDroppedMedia(f, kind, at)
                                  continue
                                }
                                void f.arrayBuffer().then((buf) => {
                                  const ext = fileExt(f.name) || 'png'
                                  void insertExternalImage(
                                    bytesToBase64(new Uint8Array(buf)),
                                    ext === 'jpeg' ? 'jpg' : ext,
                                    at,
                                  )
                                })
                              }
                            }}
                          >
                            <SlideCanvas
                              ref={canvasRef}
                              slide={shownSlide ?? slide}
                              selectedIds={selectedIds}
                              onSelect={handleCanvasSelect}
                              onEditText={startEdit}
                              onTransform={onTransform}
                              onEditTableCell={startEditCell}
                              tableRange={editingCell ? null : tableRange}
                              tableGridlines={tableGridlines}
                              onTableRange={setTableRange}
                              chartPick={chartPick}
                              onChartPick={setChartPick}
                              smartArtPick={smartArtPick}
                              onSmartArtPick={setSmartArtPick}
                              onSmartArtPicture={(sourceId, path) =>
                                void fillSmartArtPicture(ctxRef.current, sourceId, path)
                              }
                              onTableColResize={onTableColResize}
                              onTableRowResize={(id, row, hPx) =>
                                void onTableRowResize(id, row, hPx)
                              }
                              onPlayMedia={(id) => void startMediaPlayback(id)}
                              onOpenObject={(id) =>
                                void insertActions.openEmbeddedObject(ctxRef.current, id)
                              }
                              onEditSmartArt={openSmartArtText}
                              onOpenContextTab={(tab, formatPane) => {
                                openContextTab(tab)
                                if (formatPane) openFormat()
                              }}
                              onContextMenu={onCanvasContextMenu}
                              onMarqueeSelect={setSelectedIds}
                              onDuplicateTo={(ids, dx, dy) => void duplicateSelected(ids, dx, dy)}
                              onTransformMulti={onTransformMulti}
                              onTransformCancel={onTransformCancel}
                              images={images}
                              zoom={zoom}
                              enteredGroupId={enteredGroupId}
                              snap={canvasSnap}
                              onEnterGroup={handleEnterGroup}
                              onEditConnectorEndpoints={onEditConnectorEndpoints}
                              drawMode={drawKind ? { kind: drawKind } : null}
                              onDrawCommit={commitDraw}
                              onDrawCancel={() => {
                                drawKindRef.current = null
                                setDrawKind(null)
                              }}
                              onAdjust={onAdjust}
                              editPoints={editPointsTarget}
                              onEditPoints={commitEditPoints}
                              motionPaths={canvasMotionPaths}
                              onMotionPath={reshapeAnimMotionPath}
                              onMotionPathPick={pickMotionPath}
                              onMotionPathMenu={(rows, x, y) =>
                                setCtxMenu({
                                  kind: 'pathPoint',
                                  x,
                                  y,
                                  rows,
                                  exit: () => setPathEdit(null),
                                })
                              }
                              pathDraw={pathDraw}
                              onPathDraw={endPathDraw}
                              onEditPointsVertex={(vertex) =>
                                setEditPointsTarget((prev) => (prev ? { ...prev, vertex } : prev))
                              }
                              onEditPointsDragging={(dragging) =>
                                setEditPointsTarget((prev) => (prev ? { ...prev, dragging } : prev))
                              }
                              editingText={
                                editing
                                  ? { sourceId: editing.sourceId }
                                  : editingCell
                                    ? {
                                        sourceId: editingCell.sourceId,
                                        cell: { row: editingCell.row, col: editingCell.col },
                                      }
                                    : null
                              }
                            />
                            {pageDraft && draftOnCanvas && (
                              <div className="page-draft-overlay" data-testid="page-draft">
                                <SlideThumb
                                  slide={pageDraft.slide}
                                  images={images}
                                  width={slide.widthPx}
                                />
                              </div>
                            )}
                            {showGrid && (
                              <div
                                className="grid-overlay"
                                style={
                                  {
                                    '--slides-grid-step': `${gridDrawStep(grid.gridSpacing * slide.widthPx, zoom)}px`,
                                  } as React.CSSProperties
                                }
                              />
                            )}
                            {showGuides && (
                              <>
                                <GuideLines guides={inherited.master} kind="master" />
                                <GuideLines guides={inherited.layout} kind="layout" />
                                <GuideLines
                                  guides={guides}
                                  kind="slide"
                                  edit={{
                                    tip: t('appGuideDragTip'),
                                    preview: grid.previewGuides,
                                    commit: grid.commitGuides,
                                    remove: grid.deleteGuide,
                                    menu: (guide, x, y) =>
                                      setCtxMenu({ kind: 'canvas', x, y, guide }),
                                    readout: (at) =>
                                      setGuideBubble(
                                        at && {
                                          x: at.x,
                                          y: at.y,
                                          text: formatRulerValue(
                                            at.pos,
                                            at.axis === 'v' ? slide.widthPx : slide.heightPx,
                                            rulerUnit,
                                          ),
                                        },
                                      ),
                                  }}
                                />
                              </>
                            )}
                            {guidePreview && (
                              <div
                                className={`guide-line guide-${guidePreview.axis}`}
                                style={
                                  guidePreview.axis === 'v'
                                    ? { left: `${guidePreview.pos * 100}%` }
                                    : { top: `${guidePreview.pos * 100}%` }
                                }
                              />
                            )}
                            {editing && editNode && (
                              <TextEditOverlay
                                node={editNode}
                                scale={slide.scale}
                                caretPoint={editing.caret}
                                selection={editing.selection}
                                replaceWith={editing.replaceWith}
                                selectAll={editing.selectAll}
                                onCommit={commitEdit}
                                onCancel={() => {
                                  if (editing.discardIfEmpty) void discardEmptyTextBox()
                                  else setEditing(null)
                                }}
                                onNextPlaceholder={
                                  isMac
                                    ? undefined
                                    : (paragraphs) => void nextPlaceholder(paragraphs)
                                }
                                onFollowLink={followRunLink}
                                frameColor={selectionChromeColor(slide, images, editNode.box)}
                                zoom={zoom}
                                onContextMenu={onTextContextMenu}
                                onEditEquation={(para, run) => void editEquation(para, run)}
                                onFrameDrag={(ev) => {
                                  // Drop the overlay now; the text commit above lands via setSlides on its own
                                  setEditing(null)
                                  canvasRef.current?.startNodeDrag(editing.sourceId, ev)
                                }}
                              />
                            )}
                            {editingCell && cellEditNode && (
                              <TextEditOverlay
                                node={cellEditNode}
                                scale={slide.scale}
                                replaceWith={editingCell.replaceWith}
                                onCommit={commitCellEdit}
                                onCancel={() => setEditingCell(null)}
                                onTabNav={(paragraphs, dir) => void navigateCell(paragraphs, dir)}
                                onEditEquation={(para, run) => void editEquation(para, run)}
                                onFollowLink={followRunLink}
                                frameColor={selectionChromeColor(slide, images, cellEditNode.box)}
                                zoom={zoom}
                                onContextMenu={onTextContextMenu}
                              />
                            )}
                            {model3dNode && !mediaPlay && !cropTarget && (
                              <Model3dTurnHandle
                                key={model3dNode.sourceId}
                                node={model3dNode}
                                slideIndex={current}
                                onTurn={(rot, view) =>
                                  model3dActions.storeModel3dView(
                                    ctxRef.current,
                                    model3dNode.sourceId,
                                    model3dNode.box,
                                    rot,
                                    view,
                                  )
                                }
                              />
                            )}
                            {mediaPlay && mediaPlayNode && (
                              <div
                                style={{
                                  position: 'absolute',
                                  left: mediaPlayNode.box.x,
                                  top: mediaPlayNode.box.y,
                                  width: mediaPlayNode.box.w,
                                  height:
                                    mediaPlay.kind === 'video'
                                      ? mediaPlayNode.box.h
                                      : Math.max(mediaPlayNode.box.h, 40),
                                  zIndex: 20,
                                  background: mediaPlay.kind === 'video' ? '#000' : 'transparent',
                                  borderRadius: 4,
                                  overflow: 'hidden',
                                  boxShadow: '0 2px 12px rgba(0,0,0,.35)',
                                }}
                              >
                                {mediaPlay.kind === 'video' ? (
                                  <video
                                    src={mediaPlay.dataUrl}
                                    controls
                                    autoPlay
                                    style={{ width: '100%', height: '100%', objectFit: 'contain' }}
                                  />
                                ) : (
                                  <audio
                                    src={mediaPlay.dataUrl}
                                    controls
                                    autoPlay
                                    style={{ width: '100%' }}
                                  />
                                )}
                                <button
                                  onClick={() => setMediaPlay(null)}
                                  data-tip={t('appMediaCloseTitle')}
                                  aria-label={t('appMediaCloseTitle')}
                                  style={{
                                    position: 'absolute',
                                    top: 4,
                                    right: 4,
                                    width: 22,
                                    height: 22,
                                    lineHeight: '20px',
                                    padding: 0,
                                    border: 'none',
                                    borderRadius: '50%',
                                    background: 'rgba(0,0,0,.55)',
                                    color: '#fff',
                                    cursor: 'pointer',
                                  }}
                                >
                                  ×
                                </button>
                              </div>
                            )}
                            {transPreview?.frames && (
                              <TransitionCanvas
                                key={transPreview.nonce}
                                play={transPreview.play}
                                prev={transPreview.frames.prev}
                                nextFrame={() => transPreview.frames!.next}
                                width={slide.widthPx}
                                height={slide.heightPx}
                                onDone={() => setTransPreview(null)}
                              />
                            )}
                            {transPreview?.morph && (
                              <div className="ss-transition">
                                <MorphStage
                                  key={transPreview.nonce}
                                  from={transPreview.morph.from}
                                  to={transPreview.morph.to}
                                  fromKeys={transPreview.morph.fromKeys}
                                  toKeys={transPreview.morph.toKeys}
                                  images={images}
                                  width={slide.widthPx}
                                  durationMs={transPreview.morph.durationMs}
                                  option={morphOption(transPreview.play.variant)}
                                  onDone={() => setTransPreview(null)}
                                />
                              </div>
                            )}
                            {animPreview > 0 && (
                              <AnimPreviewOverlay
                                key={animPreview}
                                slide={slide}
                                images={images}
                                items={animations}
                                onDone={() => setAnimPreview(0)}
                              />
                            )}
                            {hoverAnim && animPreview === 0 && (
                              <AnimPreviewOverlay
                                key={`hover-${hoverAnim.nonce}`}
                                slide={slide}
                                images={images}
                                items={hoverAnim.items}
                                passive={hoverAnim.applied}
                                onDone={() => setHoverAnim(null)}
                              />
                            )}
                            {transparentPick && selectedNode?.sourceId === transparentPick && (
                              <TransparentColorOverlay
                                box={selectedNode.box}
                                onPick={(fx, fy) => void pickTransparentColor(fx, fy)}
                                onCancel={() => setTransparentPick(null)}
                              />
                            )}
                            {smartArtInline && (
                              <SmartArtInlineEdit
                                key={`${smartArtInline.sourceId}:${smartArtInline.path.join('.')}`}
                                target={smartArtInline}
                                onCancel={() => setSmartArtInline(null)}
                                onCommit={(text) => {
                                  const {
                                    sourceId,
                                    path,
                                    id,
                                    text: was,
                                    slideIndex,
                                  } = smartArtInline
                                  setSmartArtInline(null)
                                  if (text === was) return
                                  trackInlineCommit(
                                    smartArtEdit(
                                      ctxRef.current,
                                      sourceId,
                                      {
                                        kind: 'node',
                                        action: 'setText',
                                        node: path,
                                        ...(id ? { id } : {}),
                                        text,
                                      },
                                      slideIndex,
                                    ),
                                  )
                                }}
                              />
                            )}
                            {cropTarget && (
                              <CropOverlay
                                box={cropTarget.box}
                                fullBox={cropTarget.fullBox}
                                imgSrc={cropTarget.dataUrl}
                                {...(cropTarget.matrix ? { matrix: cropTarget.matrix } : {})}
                                onConfirm={(rect, frame) => void commitCrop(rect, frame)}
                                onCancel={cancelCrop}
                              />
                            )}
                            {inkTool !== 'select' && !editing && (
                              <InkOverlay
                                slide={slide}
                                tool={inkTool}
                                color={inkActive.color}
                                width={inkActive.width}
                                onCommit={(stroke) => void commitInk(stroke)}
                                onErase={(ids, keep) => void eraseInk(ids, keep)}
                                eraser={inkEraser}
                                onErasePath={eraseInkPath}
                                onLasso={lassoInk}
                              />
                            )}
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>
                  {guideBubble && (
                    <div
                      className="ruler-bubble"
                      style={{ left: guideBubble.x + 14, top: guideBubble.y + 16 }}
                    >
                      {guideBubble.text}
                    </div>
                  )}
                  {/* Notes pane, PowerPoint-style: shown by default at a few
                      lines tall, typed into directly; drag the top edge to any
                      height (dragging to the very bottom hides it); the
                      ribbon/status Notes buttons hide/show it entirely. When
                      hidden, an invisible strip along the bottom edge stays
                      grabbable to pull the pane back out, like PPT's splitter. */}
                  {!showNotes && (
                    <div
                      className="notes-pull-zone"
                      inert={readOnly}
                      onMouseDown={(e) => startNotesDrag(e, 0)}
                    />
                  )}
                  {showNotes && (
                    <div
                      className={`notes-pane${notesHeight < 60 ? ' notes-thin' : ''}`}
                      style={{ height: notesHeight }}
                      inert={readOnly}
                    >
                      <div
                        className="notes-resize-handle"
                        onMouseDown={(e) => startNotesDrag(e, notesHeight)}
                      />
                      {notesMaths.length > 0 ? (
                        <NotesText
                          text={notesText}
                          maths={notesMaths}
                          label={t('appNotesLabel')}
                          onChange={onNotesChange}
                          onBlur={() => void flushNotes()}
                        />
                      ) : (
                        <textarea
                          ref={notesAutocorrectRef}
                          value={notesText}
                          placeholder={
                            notesHeight < 60 ? t('appNotesClickToAdd') : t('appNotesPlaceholder')
                          }
                          onChange={(e) => onNotesChange(e.target.value)}
                          onBlur={() => void flushNotes()}
                        />
                      )}
                    </div>
                  )}
                </div>
                {reuseSource ? (
                  <ReuseSlidesPane
                    key={reuseSource.path}
                    path={reuseSource.path}
                    slides={reuseSource.slides}
                    onInsert={async (indexes, keepSource) => {
                      await flushActiveEdit(ctxRef.current)
                      await editCommitted(ctxRef.current)
                      await reuseSlides.insertReusedSlides(ctxRef.current, indexes, keepSource)
                    }}
                    onClose={closeReusePane}
                  />
                ) : thesaurus ? (
                  thesaurusPane
                ) : showBgFormat ? (
                  <FormatBackgroundPane
                    key={current}
                    slide={slide}
                    onApply={(op, all) => void onBackground(op, all)}
                    onCollapse={() => setShowBgFormat(false)}
                  />
                ) : showFormat ? (
                  <FormatPane
                    node={selectedNode ?? effectsStandIn}
                    effectsOnly={!selectedNode && !!effectsStandIn}
                    effectsNode={effectsStandIn}
                    viewScale={slide?.scale}
                    slideSizePx={slide ? { w: slide.widthPx, h: slide.heightPx } : undefined}
                    onTransform={(id, box) =>
                      void idRenewal.resolve(id).then((now) => onTransform(now, box))
                    }
                    onAspectLock={(id, locked) => void setAspectLocked(id, locked)}
                    sectionRequest={formatSection}
                    onSectionRequestDone={() => setFormatSection(null)}
                    accents={accentColors(themeScheme)}
                    onTextEffects={afterActiveEdit(getActionCtx, (id, effects) =>
                      // read after the open text edit has been committed
                      effectsActions.applyTextEffects(
                        ctxRef.current,
                        effects,
                        effectsActions.textEffectTargets({
                          selectedIds: [id],
                          findNodeCtx: ctxRef.current.findNodeCtx,
                        }),
                      ),
                    )}
                    onFill={(id, fill) => void onFill(id, fill)}
                    onImageFill={(id) =>
                      void window.slidesApi
                        .editImageFill({
                          slideIndex: current,
                          targets: [{ sourceId: id }],
                          mode: 'stretch',
                        })
                        .then((r) => r && applySlide(current, r))
                    }
                    onTextAnchor={(id, anchor) => {
                      const groupId = groupIdOf(id)
                      void window.slidesApi
                        .setTextAnchor({
                          slideIndex: current,
                          sourceId: id,
                          ...(groupId
                            ? { sourceIds: [], members: [{ sourceId: id, groupId }] }
                            : {}),
                          anchor,
                        })
                        .then((r) => r && applySlide(current, r))
                    }}
                    onTextBodyProps={(id, props) =>
                      void window.slidesApi
                        .setTextBodyProps({ slideIndex: current, sourceId: id, props })
                        .then((r) => r && applySlide(current, r))
                    }
                    onEffects={(id, effects) =>
                      void sendEffects(
                        current,
                        selectionTargets(
                          { selectedIds: selectedIds.length > 1 ? selectedIds : [id], findNodeCtx },
                          takesEffects,
                        ),
                        effects,
                      )
                    }
                    onStroke={(id, stroke) => void onStroke(id, stroke)}
                    onCollapse={() => setShowFormat(false)}
                    onPictureCrop={startCrop}
                    pictureAdjust={{
                      onOpacity: (opacity) => void setPictureOpacity(opacity),
                      onEffects: pictureEffectHost.onPick,
                    }}
                    onPictureCutout={startCutout}
                    pictureCanCutout={contextPictureCanCutout}
                    chartData={selectedChartData}
                    chartPick={chartPick}
                    onChartPointColor={(si, pi, color) =>
                      void (chartPick
                        ? recolorChartPick(chartPick, color)
                        : onEditChart({ pointColors: { [si]: { [pi]: color } } }))
                    }
                    onChartSeriesShape={(si, shape) =>
                      void onEditChart({ seriesShapes: { [si]: shape } }).then((sourceId) => {
                        if (sourceId && chartPick) setChartPick({ ...chartPick, sourceId })
                      })
                    }
                  />
                ) : showNarrPane ? (
                  <NarrationPane
                    slideIndex={current}
                    narration={narration}
                    selectedIds={selectedIds}
                    nameOf={(id) => objectRows.find((r) => r.sourceId === id)?.name ?? ''}
                    canWrite={!!aiSettings}
                    onSelect={(ids) => {
                      setEditing(null)
                      setEditingCell(null)
                      setEnteredGroupId(null)
                      setSelectedIds(ids)
                    }}
                    onWrite={() => setNarrDlg({ slide: current })}
                    onCollapse={() => setShowNarrPane(false)}
                  />
                ) : showAnimPane ? (
                  <AnimationPane
                    // each slide of each file starts with its effects closed
                    key={`${openedDeck}/${current}`}
                    slideIndex={current}
                    items={animations}
                    selected={selAnims}
                    onSelect={selectAnimRows}
                    onMove={moveAnimation}
                    onDelete={deleteAnimation}
                    onPreview={() => setAnimPreview((n) => n + 1)}
                    onCollapse={() => setShowAnimPane(false)}
                  />
                ) : showComments ? (
                  <CommentsPane
                    slideIndex={current}
                    comments={comments}
                    focusNonce={commentsFocusNonce}
                    onAdd={(text) => void addComment(text)}
                    onDelete={(c) => void deleteComment(c)}
                    onCollapse={() => setShowComments(false)}
                  />
                ) : showSelPane ? (
                  <SelectionPane
                    rows={objectRows}
                    selectedIds={selectedIds}
                    enteredGroupId={enteredGroupId}
                    onSelectMember={(groupId, memberId) => {
                      const top = slide?.nodes.find((n) => n.sourceId === groupId)
                      // a member inside a hidden group has nothing on the slide to select
                      if (top?.type !== 'group' || !findMember(top, memberId)) return
                      setEditing(null)
                      setEditingCell(null)
                      setEnteredGroupId(groupId)
                      setSelectedIds([memberId])
                    }}
                    onSetLocked={(sourceIds, locked) => void setObjectsLocked(sourceIds, locked)}
                    onMove={(sourceId, toIndex) => void moveObject(sourceId, toIndex)}
                    onEditMember={(groupId, nvId, edit) =>
                      void editGroupMember(groupId, nvId, edit)
                    }
                    onSelect={(ids) => {
                      setEditing(null)
                      setEditingCell(null)
                      setEnteredGroupId(null)
                      setSelectedIds(ids)
                    }}
                    onSetHidden={(sourceIds, hidden) => void setObjectsHidden(sourceIds, hidden)}
                    onRename={(sourceId, name) => void renameObject(sourceId, name)}
                    onReorder={(dir) =>
                      runRibbonCommand(
                        dir === 'forward' ? 'bring-forward' : 'send-backward',
                        ctxRef.current,
                        commandHostRef.current,
                      )
                    }
                    onCollapse={() => setShowSelPane(false)}
                  />
                ) : null}
              </>
            )}
            {thesaurus && (viewMode === 'sorter' || viewMode === 'notes') && thesaurusPane}
          </div>

          <footer className="status-bar">
            <div className="status-left">
              {slide ? (
                <span className="status-item">
                  {t('appStatusBarSlide', { current: current + 1, total: slides.length })}
                </span>
              ) : (
                t('appStatusBarReady')
              )}
              {status && <span className="status-msg"> — {status}</span>}
            </div>
            <div className="status-right">
              {hasDoc && (
                <button
                  className={`status-notes-btn${showNotes ? ' on' : ''}`}
                  data-tip={showNotes ? t('appNotesHide') : t('appNotesShow')}
                  onClick={() => setShowNotes((v) => !v)}
                >
                  <WordGlyph glyph={GALLERY_SMALL_GLYPHS.notes} />
                  <span>{t('appNotesLabel')}</span>
                </button>
              )}
              {hasDoc && (
                <button
                  className="status-play-btn"
                  data-tip={t('ribbonFromCurrentTip')}
                  aria-label={t('ribbonFromCurrentTip')}
                  onClick={() => startSlideShow(false)}
                >
                  <Sg name="playFromCurrent16" size={16} />
                </button>
              )}
              <ZoomControls zoom={zoom} onPreview={previewZoom} />
            </div>
          </footer>
        </div>
      </div>

      {masterItems && (
        <MasterView
          key={masterItems[0]?.partPath}
          view={masterView}
          slideRatio={slide ? slide.widthPx / slide.heightPx : 16 / 9}
          slidesPerPage={handoutPerPage ?? 6}
          onSlidesPerPage={setHandoutPerPage}
          initialItems={masterItems}
          showGuides={showGuides}
          guideActions={masterGuides}
          runCommand={(id, payload) =>
            runRibbonCommand(id, ctxRef.current, commandHostRef.current, payload)
          }
          onClose={() => void closeMasterView()}
          onSwitch={isMac ? undefined : (view) => void enterMasterView(view)}
        />
      )}

      {slideShow && slides.length > 0 && (
        <SlideShowView
          slides={shownSlides}
          images={images}
          startAt={slideShow.startAt}
          customOrder={slideShow.customOrder}
          customShows={customShows}
          rehearseMode={slideShow.rehearse}
          onRehearseDone={onRehearseDone}
          recordMode={slideShow.record}
          onRecordDone={onRecordDone}
          setup={slideShow.setup}
          resumeSequence={slideShow.sequence}
          onExit={exitSlideShow}
          onUsePresenterView={switchShowToPresenter}
        />
      )}

      {presenter && slides.length > 0 && (
        <PresenterView
          slides={shownSlides}
          images={images}
          startAt={presenter.startAt}
          customOrder={presenter.customOrder}
          customShows={customShows}
          setup={presenter.setup}
          resumeLinked={presenter.linked}
          resumeSequence={presenter.sequence}
          onExit={exitPresenterView}
          onUseSlideShow={switchPresenterToShow}
        />
      )}

      {chartDataDialogOpen && chartDataDialogInit && (
        <ChartDataDialog
          init={chartDataDialogInit}
          fixedSeries={readsColumnsByPosition(contextChartStyle?.presetKind)}
          onClose={() => setChartDataDialogOpen(false)}
          onConfirm={(categories, series) => {
            setChartDataDialogOpen(false)
            void onEditChart({ categories, series })
          }}
        />
      )}

      {linkDialog && (
        <LinkDialog
          initial={linkDialog.initial}
          slideCount={slides.length}
          slideTitles={slides.map(zoomActions.slideTitleText)}
          currentSlide={current}
          onApply={(target) => void applyLink(target)}
          onClose={() => setLinkDialog(null)}
        />
      )}
      {redactDialog && (
        <RedactDialog
          selection={redactDialog.selection}
          usedLabels={redactDialog.usedLabels}
          onSubmit={(label) => void applyRedaction(label)}
          onCancel={() => setRedactDialog(null)}
        />
      )}
      {hfDialog && (
        <HeaderFooterDialog
          initial={hfDialog}
          onApply={(opts) => void applyHf(opts)}
          onApplyPages={(settings) =>
            // the notes page's header and footer are not in RenderSlide: read them again
            void insertActions
              .applyPageHf(ctxRef.current, settings)
              .then(() => setAnnotationsNonce((n) => n + 1))
          }
          onClose={() => setHfDialog(null)}
        />
      )}
      {tableDialogOpen && (
        <TableInsertDialog
          onInsert={(rows, cols) => {
            setTableDialogOpen(false)
            void insertTable(rows, cols)
          }}
          onClose={() => setTableDialogOpen(false)}
        />
      )}
      {actionDialog && (
        <ActionSettingsDialog
          initial={actionDialog.initial}
          slideCount={slides.length}
          slideTitles={slides.map(zoomActions.slideTitleText)}
          customShows={customShows}
          currentSlide={current}
          onApply={(op) =>
            void insertActions.applyActions(
              ctxRef.current,
              actionDialog.sourceId,
              op,
              actionDialog.groupId,
            )
          }
          onClose={() => setActionDialog(null)}
        />
      )}
      {insertObjectOpen && (
        <InsertObjectDialog
          onCreate={(type, displayAsIcon) => {
            setInsertObjectOpen(false)
            void insertActions.insertObject(ctxRef.current, displayAsIcon, type)
          }}
          onFromFile={(displayAsIcon) => {
            setInsertObjectOpen(false)
            void insertActions.insertObject(ctxRef.current, displayAsIcon)
          }}
          onClose={() => setInsertObjectOpen(false)}
        />
      )}
      {recordAudioOpen && (
        <RecordAudioDialog
          onInsert={(name, wav) => {
            setRecordAudioOpen(false)
            void insertActions.insertRecordedAudio(ctxRef.current, name, wav)
          }}
          onClose={() => setRecordAudioOpen(false)}
        />
      )}
      {screenshotOpen && (
        <ScreenshotDialog
          onInsert={(shot) => void insertActions.insertScreenshot(ctxRef.current, shot)}
          onClose={() => setScreenshotOpen(false)}
        />
      )}
      {eqDialog && (
        <EquationDialog
          {...(eqDialog.latex != null ? { initial: eqDialog.latex } : {})}
          onInsert={(latex) => void insertEquation(latex, eqDialog.target)}
          onClose={() => setEqDialog(null)}
        />
      )}
      {showSetupDialog && (
        <SetUpShowDialog
          initial={showSetupDialog}
          slideCount={slides.length}
          customShows={customShows}
          onClose={() => setShowSetupDialog(null)}
          onApply={(setup) => {
            setShowSetupDialog(null)
            // held at once: a show started right after OK already follows it
            setShowSetup(setup)
            void window.slidesApi.setShowSetup(setup).then((ok) => ok && setDirty(true))
          }}
        />
      )}

      {gridDlgOpen && (
        <GridOptionsDialog
          options={{
            snapToGrid: grid.snapToGrid,
            gridSpacingEmu: grid.gridSpacingEmu,
            showGrid,
            showGuides,
            smartGuides: grid.smartGuides,
          }}
          onApply={(options) => {
            setGridDlgOpen(false)
            grid.applyOptions(options)
          }}
          onClose={() => setGridDlgOpen(false)}
        />
      )}
      {reorderView && slide && reorderLayers.length >= 2 && (
        <ReorderObjectsView
          slide={slide}
          images={images}
          layers={reorderLayers}
          names={new Map(objectRows.map((row) => [row.sourceId, row.name]))}
          focusId={selectedIds[0]}
          onClose={() => setReorderView(null)}
          onApply={(order) => {
            setReorderView(null)
            void applyLayerOrder(order)
          }}
        />
      )}
      {viewZoomOpen && (
        <ViewZoomDialog
          zoom={zoom}
          fitted={lastFitRef.current != null && Math.abs(zoom - lastFitRef.current) <= 0.001}
          onApply={(choice) => {
            setViewZoomOpen(false)
            if (choice === 'fit') zoomToFit()
            else previewZoom(choice / 100)
          }}
          onClose={() => setViewZoomOpen(false)}
        />
      )}
      {symbolOpen && (editing || editingCell) && (
        <SymbolDialog onInsert={insertAtEditSelection} onClose={() => setSymbolOpen(false)} />
      )}

      {themeColorsOpen && themeScheme && (
        <ThemeColorsDialog
          current={themeScheme}
          schemes={variantsFor(themeScheme)}
          onApply={(scheme) => {
            setThemeColorsOpen(false)
            void applyThemeVariant(scheme)
          }}
          onClose={() => setThemeColorsOpen(false)}
        />
      )}
      {replaceFontsOpen && (
        <ReplaceFontsDialog
          onReplace={(from, to) => styleActions.replaceFont(ctxRef.current, from, to)}
          onClose={() => setReplaceFontsOpen(false)}
        />
      )}
      {zoomDialog && (
        <ZoomDialog
          mode={zoomDialog}
          slides={slides}
          images={images}
          sections={sections}
          currentSlide={current}
          onInsert={(keys) => void insertZooms(zoomDialog, keys)}
          onClose={() => setZoomDialog(null)}
        />
      )}

      {pasteSpecial && (
        <PasteSpecialDialog
          formats={pasteSpecial}
          onPaste={(format) => {
            setPasteSpecial(null)
            void clipboardActions.pasteAs(ctxRef.current, format)
          }}
          onClose={() => {
            setPasteSpecial(null)
            restoreEditSelection()
          }}
        />
      )}
      {renameOpen && path && (
        <RenameDialog
          name={baseName(path).replace(/\.[^.]+$/, '')}
          onRename={(name) => fileActions.afterSaves(() => window.slidesApi.renameFile(name))}
          onClose={() => setRenameOpen(false)}
        />
      )}
      {propsDialog && (
        <PropertiesDialog
          props={propsDialog}
          fileName={path ? baseName(path) : t('appStatusNewBlank')}
          slideCount={slides.length}
          hiddenCount={slides.filter((s) => s.hidden).length}
          onClose={() => setPropsDialog(null)}
          onApply={(changes) => {
            setPropsDialog(null)
            if (!Object.keys(changes).length) return
            void window.slidesApi.setProperties(changes).then((ok) => ok && setDirty(true))
          }}
        />
      )}
      {templateGalleryOpen && (
        <TemplateGalleryDialog
          onClose={() => setTemplateGalleryOpen(false)}
          onCreate={(name) =>
            window.slidesApi.newFromTemplate(FIT_WIDTH, name).then((r) => (applyOpen(r), !!r))
          }
          onBrowse={() =>
            window.slidesApi.newFromTemplate(FIT_WIDTH).then((r) => (applyOpen(r), !!r))
          }
        />
      )}
      {readOnlyPrompt && (
        <ReadOnlyPrompt
          name={path ? baseName(path) : ''}
          onAnswer={(yes) => {
            setReadOnlyPrompt(false)
            setReadOnly(yes)
            if (yes) {
              setSelectedIds([])
              setEditing(null)
            }
            void window.slidesApi.setReadOnly(yes)
          }}
        />
      )}
      {languageDialog && (
        <LanguageDialog
          initial={languageDialog}
          onApply={(scope, lang, noProof) => {
            setLanguageDialog(null)
            void applyProofingScope(getActionCtx, scope, lang, noProof)
          }}
          onClose={() => {
            setLanguageDialog(null)
            restoreEditSelection()
          }}
        />
      )}
      {autoCorrectOpen && (
        <AutoCorrectDialog
          prefs={autocorrectPrefs()}
          entries={replaceEntries()}
          exceptions={autocorrectExceptions()}
          onClose={() => setAutoCorrectOpen(false)}
          onApply={(prefs, entries, exceptions) => {
            setAutoCorrectOpen(false)
            setAutocorrectPrefs(prefs)
            setReplaceEntries(entries)
            setAutocorrectExceptions(exceptions)
          }}
        />
      )}
      {translateDlgOpen && (
        <TranslateDialog
          targets={TRANSLATE_TARGETS}
          onClose={() => setTranslateDlgOpen(false)}
          onTranslate={(target) => {
            setTranslateDlgOpen(false)
            if (confirmAiRewrite(t('ribbonAiRewriteConfirm')))
              pushAiPreset(t('ribbonTranslatePrompt', { lang: t(target) }), true)
          }}
        />
      )}
      {fontDialog && (
        <FontDialog
          initial={fontDialog}
          onApply={(patch) => {
            applyFontPatch(ctxRef.current, patch)
            setFontDialog(null)
          }}
          onClose={() => {
            setFontDialog(null)
            restoreEditSelection()
          }}
        />
      )}
      {cellMarginsDialog && (
        <CellMarginsDialog
          initial={cellMarginsDialog}
          onApply={(change) => {
            setCellMarginsDialog(null)
            void applyCellTextLayout(change)
          }}
          onClose={() => setCellMarginsDialog(null)}
        />
      )}
      {splitCellsOpen && (
        <SplitCellsDialog
          onApply={(cols, rows) => {
            setSplitCellsOpen(false)
            void flushActiveEdit(ctxRef.current).then(() =>
              tableActions.splitTarget(ctxRef.current, cols, rows),
            )
          }}
          onClose={() => setSplitCellsOpen(false)}
        />
      )}
      {paragraphDialog && (
        <ParagraphDialog
          initial={paragraphDialog}
          onApply={(patch) => {
            applyParagraphPatch(ctxRef.current, patch)
            setParagraphDialog(null)
          }}
          onClose={() => {
            setParagraphDialog(null)
            restoreEditSelection()
          }}
        />
      )}
      {columnsDialog && (
        <ColumnsDialog
          initial={columnsDialog}
          onApply={(cols) => {
            setColumnsDialog(null)
            // back in the text being typed, so it is committed before the columns change
            restoreEditSelection()
            applyColumns(getActionCtx, cols)
          }}
          onClose={() => {
            setColumnsDialog(null)
            restoreEditSelection()
          }}
        />
      )}

      {compressOpen && (
        <CompressPicturesDialog
          hasSelection={compressTargets.length > 0}
          onApply={(choice) => void compressPictures(choice)}
          onClose={() => setCompressOpen(false)}
        />
      )}
      {smartArtPaneOpen && smartArtNode && !slideShow && !presenter && !masterItems && (
        <SmartArtTextPane
          key={`${current}:${smartArtNode.sourceId}`}
          queueKey={`${current}:${smartArtNode.sourceId}`}
          node={smartArtNode}
          pick={smartArtPick}
          focusRequest={smartArtFocus}
          onFocusHandled={() => setSmartArtFocus(null)}
          frameRect={() => {
            const rel = stageRelRef.current?.getBoundingClientRect()
            if (!rel || !slide) return null
            const k = rel.width / slide.widthPx
            const { x, y, w, h } = smartArtNode.box
            return new DOMRect(rel.left + x * k, rel.top + y * k, w * k, h * k)
          }}
          onPick={(path) =>
            setSmartArtPick(path ? { sourceId: smartArtNode.sourceId, path } : null)
          }
          edit={(edit) => smartArtEdit(ctxRef.current, smartArtNode.sourceId, edit, current)}
          onClose={() => setSmartArtPaneOpen(false)}
        />
      )}
      {altText && (
        <AltTextDialog
          initial={altText.text}
          onClose={() => setAltText(null)}
          onSave={(text) => {
            const { sourceId } = altText
            setAltText(null)
            void reparsePicture(
              (id) => window.slidesApi.setAltText({ slideIndex: current, sourceId: id, text }),
              sourceId,
            )
          }}
        />
      )}
      {slideSizeDialog && (
        <SlideSizeDialog
          initial={slideSizeDialog}
          defaultUnit={rulerUnit}
          onApply={(cx, cy) => {
            setSlideSizeDialog(null)
            if (cx !== slideSizeDialog.cx || cy !== slideSizeDialog.cy) applySlideSize(cx, cy)
          }}
          onClose={() => setSlideSizeDialog(null)}
        />
      )}

      {cutoutTarget && (
        <CutoutDialog
          dataUrl={cutoutTarget.dataUrl}
          size={cutoutTarget.size}
          onApply={(png) => void applyCutout(png)}
          onCancel={() => setCutoutTarget(null)}
        />
      )}

      {viewImage && (
        <ImageViewer
          src={viewImage.dataUrl}
          lang={lang}
          labels={{
            zoomIn: t('appImageZoomIn'),
            zoomOut: t('appImageZoomOut'),
            actualSize: t('appImageActualSize'),
            fitToWindow: t('appImageFitWindow'),
            save: '',
            close: t('appImageCloseEsc'),
          }}
          onClose={() => setViewImage(null)}
        />
      )}

      {customShowDlgOpen && (
        <CustomShowDialog
          shows={customShows}
          slideCount={slides.length}
          slideTitles={slides.map(zoomActions.slideTitleText)}
          onChange={setCustomShows}
          onPlay={playCustomShow}
          onClose={() => {
            setCustomShowDlgOpen(false)
            commitCustomShows()
          }}
        />
      )}

      {printDlgOpen && (
        <PrintDialog
          slides={slides}
          images={images}
          current={current}
          selectedSlides={selectedSlides}
          customShows={customShows}
          handoutPerPage={handoutPerPage}
          content={printContent}
          covered={!!hfDialog}
          onHeaderFooter={() => void insertActions.openHeaderFooter(ctxRef.current)}
          onClose={() => setPrintDlgOpen(false)}
          setStatus={setStatus}
        />
      )}

      {findOpen && (
        <FindReplaceDialog
          slides={slides}
          onNavigate={(si, id) => {
            setCurrent(si)
            setSelectedIds([id])
          }}
          onReplaced={(update) => {
            setSlides((current) => mergeSlideUpdate(current, update))
            setDirty(true)
          }}
          onClose={() => setFindOpen(false)}
        />
      )}

      {narrDlg && (
        <NarrationDialog
          mode={narrDlg}
          slides={slides}
          aiSettings={aiSettings}
          narration={narration}
          onDone={() => {
            setNarrDlg(null)
            // one slide written from the script pane leaves the ribbon where it is
            if (narrDlg.slide == null) setVideoTabRequest((n) => n + 1)
            if (!showNarrPane) toggleNarrPane()
          }}
          onClose={() => setNarrDlg(null)}
        />
      )}

      {filmDlgOpen && (
        <FilmDialog
          film={film}
          slides={slides}
          images={images}
          aiSettings={aiSettings}
          narration={narration}
          onFilm={setFilm}
          runExport={(made, pictures, height, onProgress, signal) =>
            fileActions.exportFilmFile(ctxRef.current, made, pictures, height, onProgress, signal)
          }
          onClose={() => setFilmDlgOpen(false)}
        />
      )}

      {videoDlgOpen && (
        <ExportVideoDialog
          slideCount={slides.length}
          narration={narration.prefs}
          run={(opts, onProgress, signal) =>
            fileActions.exportVideoFile(ctxRef.current, opts, onProgress, signal)
          }
          onClose={() => setVideoDlgOpen(false)}
        />
      )}

      {pendingRehearse && (
        <KeepTimingsDialog
          title={t('appRehearseTitle')}
          summary={t('appRehearseSummary', {
            duration: formatClock(pendingRehearse.reduce((a, b) => a + b, 0) * 1000),
          })}
          discardLabel={t('appPropsNo')}
          saveLabel={t('appPropsYes')}
          onDiscard={() => setPendingRehearse(null)}
          onSave={() => void saveRehearseTimings()}
        />
      )}

      {pendingRecording && (
        <KeepTimingsDialog
          title={t('appRecordTitle')}
          summary={t('appRecordSummary', { duration: formatClock(pendingRecording.endMs) })}
          discardLabel={t('appRecordDiscard')}
          saveLabel={t('appRecordSave')}
          onDiscard={() => setPendingRecording(null)}
          // the only copy of the narration: a stray Escape must not throw it away
          onEscape={() => {}}
          onSave={() => void saveRecording()}
        />
      )}

      {!askState &&
        !editing &&
        !editingCell &&
        !cropTarget &&
        !cutoutTarget &&
        inkTool === 'select' &&
        selectedIds.length > 0 && (
          <AiAskTrigger getAnchorRect={getAskTriggerRect} onOpen={openAskPopover} />
        )}

      {askState && askTargets.length > 0 && (
        <AiAskPopover
          targets={askTargets}
          getAnchorRect={getAskAnchorRect}
          draft={askDraftRef.current}
          onDraft={(text) => {
            askDraftRef.current = text
          }}
          queueFull={editQueue.length >= EDIT_QUEUE_MAX}
          onQueueAdd={(instruction) => {
            askClosedAtRef.current = Date.now()
            commitAsk(instruction)
          }}
          onClose={() => {
            askClosedAtRef.current = Date.now()
            setAskState(null)
          }}
          onSendNow={(instruction) => {
            askClosedAtRef.current = Date.now()
            setAskState(null)
            // Carry the popover's frozen durable targets into the run.
            // The canvas keeps parse-time source ids for rendering, while
            // the AI inventory and edit tools speak durable ids.
            pushAiPreset(
              buildSelectionInstruction(current, askTargets, instruction),
              true,
              instruction,
              undefined,
              undefined,
              askScopeQuote(),
            )
          }}
        />
      )}

      {ctxMenu && (
        <ContextMenu
          x={ctxMenu.x}
          y={ctxMenu.y}
          items={ctxItems}
          onClose={() => setCtxMenu(null)}
          keepEdit={ctxMenu.kind === 'text'}
        />
      )}

      {shapeGalleryAt && (
        <ShapeGalleryPopover
          x={shapeGalleryAt.x}
          y={shapeGalleryAt.y}
          onPick={(prst) => {
            const { targetId } = shapeGalleryAt
            void window.slidesApi
              .changeShape({
                slideIndex: current,
                sourceId: targetId,
                prst,
                groupId: groupIdOf(targetId),
              })
              .then((r) => r && applySlide(current, r))
          }}
          onClose={() => setShapeGalleryAt(null)}
        />
      )}
    </div>
  )
  return (
    <ColorPickerThemeContext.Provider value={themePalette}>{ui}</ColorPickerThemeContext.Provider>
  )
}

/** Clamp a zoom-anchor coordinate into the viewport span; undefined passes through (→ center). */
function anchorClamp(v: number | undefined, min: number, max: number): number | undefined {
  return v == null ? undefined : Math.min(Math.max(v, min), max)
}

/** Status-bar zoom controls. The slider keeps a local live value so the thumb and the %
 * label track mid-drag while only this tiny component re-renders per tick; the drag goes
 * through the shared preview path (CSS transform now, debounced App-level commit at the
 * gesture's end) — a setZoom per tick re-renders the whole App and stutters. */
function ZoomControls({
  zoom,
  onPreview,
}: {
  readonly zoom: number
  readonly onPreview: (z: number | ((current: number) => number)) => void
}) {
  const { t } = useI18n()
  const [live, setLive] = useState(() => Math.round(zoom * 100))
  // adopt outside commits (fit, pinch, menu) once they land
  useEffect(() => setLive(Math.round(zoom * 100)), [zoom])
  // Buttons go through the preview path too: the zoom pivots on the viewport center and
  // rapid clicks compound on the pending value; `live` mirrors it so the % keeps up
  const step = (dir: 1 | -1) => {
    setLive((v) => Math.round(notchStep(v / 100, dir) * 100))
    onPreview((z) => notchStep(z, dir))
  }
  return (
    <>
      {/* the Docs status bar's − / +: the same Fluent glyphs, named for the tip and reader */}
      <button
        className="zoom-btn"
        data-tip={t('ribbonZoomOut')}
        aria-label={t('ribbonZoomOut')}
        onClick={() => step(-1)}
      >
        <Fl name="zoomOut" size={12} />
      </button>
      <input
        className="zoom-slider"
        type="range"
        min={ZOOM_MIN * 100}
        max={ZOOM_MAX * 100}
        step={5}
        style={
          {
            '--zoom-pct': `${((live - ZOOM_MIN * 100) / ((ZOOM_MAX - ZOOM_MIN) * 100)) * 100}%`,
          } as React.CSSProperties
        }
        value={live}
        onChange={(e) => {
          const v = Number(e.target.value)
          setLive(v)
          onPreview(v / 100)
        }}
      />
      <button
        className="zoom-btn"
        data-tip={t('ribbonZoomIn')}
        aria-label={t('ribbonZoomIn')}
        onClick={() => step(1)}
      >
        <Fl name="zoomIn" size={12} />
      </button>
      <span className="zoom-value">{live}%</span>
    </>
  )
}
