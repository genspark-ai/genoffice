/**
 * GenOffice Slides main process — pptx parsing/render-tree building/edit application/saving all live
 * here (Node side). The renderer only gets plain-data RenderSlide; edit intents are sent back
 * here to apply. Structure mirrors apps/docs: exports embeddable configure/register/start for
 * future shell reuse.
 */
import {
  clipboard,
  app,
  BrowserWindow,
  desktopCapturer,
  dialog,
  ipcMain,
  Menu,
  nativeImage,
  session as electronSession,
  shell,
  systemPreferences,
  webContents,
  WebContentsView,
} from 'electron'
import type { WebContents } from 'electron'
import { execFile } from 'node:child_process'
import { readFile, readdir, writeFile, rm, stat, mkdir, open } from 'node:fs/promises'
import { createHash, randomUUID } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, watch } from 'node:fs'
import { basename, dirname, extname, join, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import { cleanupExpiredGeneratedPages } from './generated-page-temp'
import { buildExportImagePaths } from './export-images'
import { moveFile, renamedDeckPath, sameFile } from './file-move'
import { registerVideoExportIpc } from './video-export'
import { isSlidesScreenRecordingSource } from './display-media-gate'
import { exportSlidesPdf } from './pdf-export'
import { printSlidesHtml } from './print-window'
import { loadPrintHtml } from '@genoffice/electron-utils/print-window'
import { printOutcome, printJobOptions } from '@genoffice/electron-utils/print-job'
import { printPdfViaCups, printToPdfOptionsFor } from '@genoffice/electron-utils/print-cups'
import { queryPrinterOptions, DRIVER_OPTION_NAMES } from '@genoffice/electron-utils/printer-options'
import { setGskProxyUrl } from '@genoffice/ai-search'
import {
  appMenuLabels,
  appMenuTemplate,
  configuredDefaultSaveDir,
  contextMenuLabels,
  fetchRemoteImage,
  installContextMenu,
  installNavigationGuard,
  isHeadlessMode,
  isHiddenExportPath,
  safeExternalUrl,
  saveAsSuggestion,
  showOpenDialogWithMemory,
  showSaveDialogWithMemory,
  helpMenuTemplate,
  toggleDevToolsItem,
  settingsMenuItem,
  installRendererProtocol,
  registerRendererScheme,
  rendererUrl,
  MAX_REMOTE_IMAGE_BYTES,
  readBodyCapped,
  recoveryCopyDiskNewer,
  configuredAuthorName,
  readLegacyImportSkip,
  writeLegacyImportSkip,
  sharedPathGrants,
  captureScreenSource,
  listScreenSources,
} from '@genoffice/electron-utils'
import { createMainProcessProxyDispatcher } from '@genoffice/electron-utils/main-proxy'
import {
  equationLatex,
  readDeckProperties,
  resolveGroupChildId,
  runTxn,
  type Op,
  type OpRecord,
  type TxnRequest,
  type TxnResult,
  mapScriptOps,
} from '@genoffice/pptx-ops'
import { docxToText } from '@genoffice/file-parse'
import { insertOutlineSlides } from './outline-slides'
import { elementDurableId, matchesElementRef } from '@genoffice/pptx-engine/identity'
import { animSchemeColors, parProgram, presetProgram } from '@genoffice/pptx-engine/anim-behaviors'
import { animBuildOf, animTextStyles, animTextVariants } from './anim-text'
import type { SlideAnimation } from '@genoffice/pptx-engine'
import { animRefs, diagramPartOf } from './anim-targets'
import {
  buildPagePptx,
  draftPageSpecJson,
  withPicturePlaces,
  canvasForSlideSize,
  applyDeckStyle,
  expandPageLayout,
  extractPageSpecJson,
  parseDeckStyle,
  pagePatchFirst,
  pageRepairIssues,
  parsePageSpecObject,
  reviewBuiltPage,
  validSlideSize,
} from '@genoffice/pipelines/slides'
import { convertOdpToPptx } from '../../../../packages/odf2ooxml/src'
import { convertPptToPptx, LegacyPptError } from '../../../../packages/ppt2pptx/src'
import {
  embeddedFileName,
  readPackageObject,
  rewritePackageObject,
  writePackageObject,
} from '../../../../packages/compound-file/src'
import { sniffImageMime } from './media-mime'
import {
  newPasteCascade,
  pageKey,
  pasteShiftPx,
  recordPaste,
  type PasteCascade,
} from './paste-cascade'
import {
  ELEMENT_CLIPBOARD_FORMAT,
  canWriteElementClipboardImage,
  elementClipboardMarkerMatches,
  isElementClipboardToken,
  writeElementClipboardImage,
} from './element-clipboard'
import { getUiLang, normalizeLang, setUiLang } from '@genoffice/i18n'
import { ProjectStore } from '@genoffice/project-store'
import {
  connectorGlue,
  followConnectors,
  copyElementData,
  findGroupChild,
  groupMemberScale,
  copyGroupMemberData,
  patchBodyPrAutofit,
  getElementLink,
  getElementActions,
  groupMemberRows,
  type GroupElement,
  type TableElement,
  type TextBody,
  type GroupMemberRow,
  getSlideActions,
  readActionSoundBytes,
  readOlePackage,
  oleShowsContent,
  findOleObject,
  blankOlePackage,
  isOlePackageExt,
  NEW_OLE_EXTS,
  OLE_PACKAGE_KINDS,
  type OleObjectExt,
  type OlePreview,
  getSlideLinks,
  getRunLinks,
  readHeaderFooter,
  createBlankPptx,
  setSlideSize,
  copySlide,
  type SlideBundle,
  listSlideLayouts,
  editChartElement,
  getChartElementData,
  materializeSlide,
  listMasterParts,
  parseMasterPart,
  ensurePageMaster,
  notesPageFrames,
  notesPageSize,
  pageMasterPath,
  defaultNotesPageFrames,
  firstSlideNumber,
  notesPageTexts,
  handoutPageTexts,
  readPageHeaderFooter,
  type PageHeaderFooter,
  notesPathForSlide,
  readHandoutSetup,
  type HandoutSetup,
  type NotesPageText,
  type PageMasterKind,
  EMU_PER_PT,
  slideDurableId,
  getSlideComments,
  getSlideNotes,
  getSlideNotesEquations,
  getSlideTransition,
  getSlideTransitionOptions,
  elementSpid,
  animTargets,
  animEffectSound,
  mediaCallSpids,
  narrationSpids,
  getSlideAdvanceTime,
  getSlideAnimations,
  type AnimTarget,
  listEmbeddedFonts,
  openPptx,
  mergeSlideFromPptx,
  extractMergeSlideSource,
  type MergeSlideSource,
  promoteSlideBackground,
  autofitGeneratedTextBoxes,
  parseTheme,
  reparseDeck,
  listReplaceableFonts,
  guideColour,
  guideColourXml,
  guidePartKind,
  parsePartGuides,
  readCustomShows,
  readThemeScheme,
  themePalette,
  saveTemplateToFile,
  readPackageThumbnail,
  readReadOnlyRecommended,
  setPackageKind,
  readShowSetup,
  readViewSettings,
  setViewSettings,
  type DeckGuide,
  type SlideElement,
  type ViewSettings,
  readSlideTransitionSoundBytes,
  readSlideSoundBytes,
  readSlideTransitionSoundXml,
  patchSlideXml,
  savePptx,
  savePptxToFile,
  commitSaved,
  elementAltText,
  elementNvProps,
  isAspectLockedXml,
  findGroupMember,
  isSupportedImageExt,
  pictureEffectBase,
  builtinLayoutInfos,
  ensureBuiltinLayout,
  shouldOfferBuiltinLayouts,
  BUILTIN_LAYOUT_PREFIX,
  getSections,
  normalizeSections,
  realDiagramLayout,
  type SectionInfo,
  type ElementClipboardItem,
  type OpenedPptx,
  type Paragraph,
  type Slide,
  type SlideSize,
  type TextElement,
} from '@genoffice/pptx-engine'
import {
  buildRenderSlide,
  layoutText,
  makeViewport,
  EMU_PER_PX_96,
  imageDpiFromBytes,
  formatDateField,
  type RenderSlide,
  type RenderTextLayout,
} from '@genoffice/pptx-render'
// From its own electron-utils subpath rather than the package barrel: the
// barrel drags Electron-only modules into headless bundles.
import { atomicWriteFile, atomicWriteVia } from '@genoffice/electron-utils/atomic-write'
import { versionCommit } from '@genoffice/doc-versioning'
import {
  DEFAULT_PICTURE_DPI,
  pictureFrame,
  pictureNaturalSize,
  thumbSourceFits,
} from './picture-frame'
import { compressOps } from './picture-compress'
import { actionFilePath, opensAsProgram } from './action-file'
import { refineComplexWidths, shapedMetricsReady } from './shaped-metrics'
import { cfbKind, isCfbHeader } from './cfb-sniff'
import { unplayableAudioCodec } from './mp4-audio-sniff'
import { audioFrame, videoFrame, videoSize, type Point, type Size } from './video-size'
import { AUDIO_EXTS, VIDEO_EXTS } from '../shared/media-kinds'
import { baseName } from '../shared/base-name'
import { loadWithAlternates, readPictureAlternates } from '../shared/picture-alternates'
import { OPENABLE_DECK_EXTENSIONS, deckExtension } from '../shared/deck-open-formats'
import type {
  AddChartOp,
  AddCommentOp,
  AddElementOp,
  InsertEquationOp,
  EquationPlace,
  AddImageBytesOp,
  AddInkOp,
  AddInkToSlidesOp,
  ReplacePictureBytesOp,
  AddModel3dOp,
  SetModel3dViewOp,
  AddMediaBytesOp,
  AddMediaResult,
  AddBlankSlideOp,
  AddSlideOp,
  ImportOutlineOp,
  ImportOutlineResult,
  PasteSlideOp,
  PasteSlideResult,
  ReuseInsertOp,
  ReuseSource,
  CopySlidesOp,
  DeleteSlidesOp,
  DuplicateSlidesOp,
  MoveSlidesOp,
  SetSlidesHiddenOp,
  RepasteSlideOp,
  AddSlideWithLayoutOp,
  AddSmartArtOp,
  SmartArtEditOp,
  AddTableOp,
  ApplyThemeOp,
  ReplaceFontOp,
  SetThemeColorsOp,
  DeckFileInfo,
  DeckPropertiesInfo,
  DeckPropertyChanges,
  FileMoveResult,
  ReadOnlyState,
  TemplateEntry,
  ShowSetup,
  StoredCustomShow,
  HeaderFooterOp,
  SetLinkOp,
  SetActionsOp,
  InsertObjectOp,
  InkPartOp,
  InkStrokeOp,
  ReplaceInkOp,
  ClipboardContents,
  CopyElementsOp,
  NativeClipboardOp,
  DeleteCommentOp,
  DeleteElementOp,
  DeleteElementsOp,
  EditBackgroundOp,
  EditFillOp,
  GradientFillSpec,
  EditFillImageOp,
  EditStrokeOp,
  FlipElementOp,
  EditPictureSrcRectOp,
  ActionFileLabels,
  LinkedDeck,
  LinkedDeckRef,
  LinkedInkKept,
  ActionFilePick,
  EditGroupMemberOp,
  EditPictureSrcRectsOp,
  GroupElementsOp,
  UngroupElementOp,
  UndoneTextOp,
  BatchEditTransformOp,
  EditTextOp,
  EditTransformOp,
  EditTransformMultiOp,
  EditConnectorEndpointsOp,
  SetShapeGeometryOp,
  SetElementFontOp,
  SetElementParagraphFormatOp,
  FindReplaceOp,
  TableMergeIpcOp,
  SetSlideLayoutOp,
  SetSlideSizeOp,
  MasterEditTextOp,
  MasterEditTransformOp,
  MasterEditFillOp,
  MasterEditStrokeOp,
  MasterDeleteElementOp,
  MasterAddElementOp,
  MasterEnterResult,
  MasterSetPlaceholderOp,
  NotesFramesInfo,
  MasterViewKind,
  PrintSlidesOp,
  EditPictureOpacityOp,
  ExportImagesOp,
  ExportImagesResult,
  SavePictureOp,
  SavePictureResult,
  ExportPdfOp,
  ExportPdfResult,
  OpenResult,
  PasteElementsOp,
  PastedElements,
  DuplicateElementsOp,
  EditTableCellOp,
  EditTableStyleOp,
  EditChartOp,
  SetTableColWidthOp,
  SetTableRowHeightOp,
  SetTableCellAnchorOp,
  SetTableCellMarginsOp,
  SetTableCellVertOp,
  DistributeTableOp,
  TableStructureIpcOp,
  ReorderElementOp,
  RenameObjectOp,
  MoveObjectOp,
  SetObjectOrderOp,
  SetObjectsLockedOp,
  SetViewSettingsOp,
  ViewGuide,
  InheritedGuides,
  DeckViewSettings,
  SlideObjectChildRow,
  FormatPictureOp,
  CompressPicturesOp,
  PictureTargetRef,
  SetAltTextOp,
  SetObjectsHiddenOp,
  SlideObjectRow,
  SaveRecordingOp,
  SetAdvanceTimesOp,
  ShowTiming,
  SetTransitionSoundOp,
  TransitionSound,
  SetAnimationsOp,
  SetNotesOp,
  SetSlideHiddenOp,
  SetTransitionOp,
  SetTransitionOptionsOp,
  TransitionInfo,
  AddSectionOp,
  RenameSectionOp,
  RemoveSectionOp,
  RemoveSectionSlidesOp,
  MoveSectionOp,
  MoveSlideOp,
  ApplyEditScriptOp,
  ApplyTxnOp,
  ApplyTxnResult,
  AnimationItem,
  ShapeKey,
  ElementTarget,
  SetEffectsOp,
  SetTextEffectsOp,
  MergeShapesMode,
  HandoutPageTexts,
  LocalPageResult,
} from '../shared/ipc'
import { DECK_LINK_PROTOCOLS } from '../shared/run-link'
import { planSlideDuplicates, planSlideMoves } from '../shared/slide-selection'
import {
  OUTLINE_EXTENSIONS,
  outlineKindFor,
  parseOutline,
  type OutlineSlide,
} from '../shared/outline-import'
import { buildPrintDocumentHtml, printPageSizeIn } from '../shared/print-html'

import { tm } from './i18n-main'
import { isMenuStringKey, tMenu } from './i18n/strings-menu'
import {
  applyMenuChecks,
  applyMenuEnabled,
  clickedByAccelerator,
  isMenuItemDisabled,
  menuItemId,
  restoreMenuCheck,
} from './menu-checks'
import {
  COMMANDS,
  acceleratorFor,
  toCommandMenuState,
  type CommandDef,
  type CommandId,
  type CommandMenuState,
} from '../shared/commands'
import { MENU_LAYOUT, type MenuNode, type MenuSlot, type MenuTop } from '../shared/menu-layout'
import { tiffToPng } from './tiff-decode'
import {
  attachedIds,
  editorAttachedIds,
  beginHistoryBatch,
  buildAllRenderSlides,
  buildSlideUpdate,
  carryHistoryForReplacement,
  dialogParent,
  endHistoryBatch,
  getFontMetrics,
  hostWindowFor,
  resetFontMetrics,
  journalOps,
  makeMediaResolver,
  markMetaDirty,
  pushHistory,
  rebuildSlide,
  readSlideMedia,
  rebuildSlideWithReparse,
  registerAiSnapshot,
  restoreAiSnapshot,
  restoreSnapshot,
  settleStaleHistoryBatch,
  runtime,
  scheduleDeckBroadcast,
  scheduleHistoryNotify,
  setActiveSlidesWebContents,
  sessions,
  showChrome,
  takeSnapshot,
  windowRefs,
  type HistorySnapshot,
  type OpLogEntry,
  type Session,
} from './session-state'
import { registerAiIpc, registerSlidesOnlyAiIpc } from './ai-ipc'
import { engineChartKind, isHorizontalBarKind } from '../shared/chart-kinds'
import { listPrivateFontFaces, getPrivateFontData, registerEmbeddedFonts } from './fonts'
import { listMetafileFonts } from './metafile-fonts'
import {
  downloadFontFamily,
  initFontStore,
  installLocalFontFiles,
  listFontCatalog,
  missingCatalogFonts,
} from './font-store'

/** One slide, copied from any deck open in this process, waiting to be pasted into another. */
let slideClipboard: { bundles: SlideBundle[]; pngs?: string[] } | null = null
const reuseSources = new Map<number, OpenedPptx>()
const reuseCleanup = new WeakSet<WebContents>()
const MAX_OUTLINE_BYTES = 20 * 1024 * 1024

/** The immediately preceding slide paste per webContents, so the paste-options floater can redo it with another mode. */
const lastSlidePaste = new Map<number, { afterIndex: number; undoLen: number; changed: number[] }>()

// Generated single-page pptx: marker strings travel in pageMarkers slots; only paths issued
// by slides:local-page-generate are readable (the renderer can't point the reader at arbitrary files)
const GENERATED_PAGE_PREFIX = 'genpptx:'
const issuedGeneratedPages = new Set<string>()
import { audiencePresenterId, registerPresenterIpc } from './presenter-show'
import { registerAttachmentIpc } from './attachments-ipc'

export {
  configureSlidesRuntime,
  setActiveSlidesWebContents,
  setSlidesShellWindow,
  setSlidesHostWindowHook,
  setSlidesShowBleed,
} from './session-state'

/** IPC gradient → engine stop list (full stop list wins over the two-color from/to form). */
const gradientStops = (g: GradientFillSpec['gradient']): Array<{ pos: number; color: string }> =>
  g.stops?.length
    ? g.stops
    : [
        { pos: 0, color: g.from },
        { pos: 1, color: g.to },
      ]

/** IPC gradient → path kind (radial is a legacy alias for circle; undefined = linear). */
const gradientPathKind = (
  g: GradientFillSpec['gradient'],
): 'circle' | 'rect' | 'shape' | undefined => g.path ?? (g.radial ? 'circle' : undefined)

/** IPC gradient focus point → <a:fillToRect> insets (undefined when unspecified). */
const gradientFillTo = (
  g: GradientFillSpec['gradient'],
): { l: number; t: number; r: number; b: number } | undefined =>
  g.center ? { l: g.center.x, t: g.center.y, r: 1 - g.center.x, b: 1 - g.center.y } : undefined
export { registerAiIpc } from './ai-ipc'

/** standalone: path queued before window creation (argv/open-file) */
let pendingOpenPath: string | null = null
/** tab mode: each view queues its own path; the renderer consumes it after mounting */
const pendingByWc = new Map<number, string>()
/**
 * Renderer freeze watchdog: the freeze is sporadic and has never
 * reproduced under instrumentation, so when it does happen, capture the
 * discriminating evidence (per-process CPU/RSS, GPU feature state, and on
 * macOS native thread stacks of the renderer/GPU processes) and give
 * the user a way out. Reload restores from the main-side session, and the
 * 30s recovery draft bounds the loss for a force-quit instead.
 */
const freezeDialogOpen = new Set<number>()

async function handleRendererFreeze(wc: WebContents): Promise<void> {
  const ts = Date.now()
  try {
    const appMetrics = app.getAppMetrics()
    const diagnostics = {
      at: new Date().toISOString(),
      webContentsId: wc.id,
      sessionPath: sessions.get(wc.id)?.path ?? null,
      dirty: slidesIsDirty(wc.id),
      appMetrics,
      gpuFeatureStatus: app.getGPUFeatureStatus(),
    }
    await writeFile(
      join(app.getPath('userData'), `freeze-diagnostics-${ts}.json`),
      JSON.stringify(diagnostics, null, 2),
    )
    // macOS: native thread stacks of the renderer + GPU processes, taken from
    // outside the frozen event loop (task_for_pid based, so it works even when
    // a CDP attach suppresses the hang monitor and Runtime.evaluate is stuck).
    // This is the discriminating evidence for the freeze: a renderer main thread
    // parked in gpu::CommandBufferProxyImpl::WaitFor* confirms the GPU
    // command-buffer-wait hypothesis. Best effort — `sample` is denied for
    // hardened-runtime builds without the get-task-allow entitlement.
    if (process.platform === 'darwin') {
      const gpuPid = appMetrics.find((m) => m.type === 'GPU')?.pid
      const targets: Array<[string, number | undefined]> = [
        ['renderer', wc.getOSProcessId()],
        ['gpu', gpuPid],
      ]
      for (const [label, pid] of targets) {
        if (!pid) continue
        const out = join(app.getPath('userData'), `freeze-stacks-${ts}-${label}-${pid}.txt`)
        // Fire and forget: sampling runs for ~3s and must not delay the dialog
        execFile('/usr/bin/sample', [String(pid), '3', '-file', out], () => {})
      }
    }
  } catch {
    /* diagnostics must never make the freeze worse */
  }
  if (freezeDialogOpen.has(wc.id)) return
  freezeDialogOpen.add(wc.id)
  try {
    const parent = hostWindowFor(wc)
    const options = {
      type: 'warning' as const,
      message: tm('freezeTitle'),
      detail: tm('freezeBody'),
      buttons: [tm('freezeWait'), tm('freezeReload')],
      defaultId: 0,
      cancelId: 0,
    }
    const { response } = parent
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
    if (response === 1 && !wc.isDestroyed()) {
      wc.forcefullyCrashRenderer()
      wc.reload()
    }
  } finally {
    freezeDialogOpen.delete(wc.id)
  }
}

function trackSlidesWebContents(wc: WebContents): void {
  windowRefs.activeWebContents = wc
  wc.on('unresponsive', () => void handleRendererFreeze(wc))
  // The AI panel opens links via window.open; route them to the system
  // browser instead of spawning an in-app window with remote content.
  wc.setWindowOpenHandler(({ url }) => {
    const target = safeExternalUrl(url)
    if (target) void shell.openExternal(target)
    return { action: 'deny' }
  })
  // a reloaded renderer is in no show: its reads are its own deck's again
  wc.on('did-navigate', () => {
    linkedDecks.delete(wc.id)
    pendingLinkedDecks.delete(wc.id)
  })
  wc.once('destroyed', () => {
    // Untitled recovery draft: cleaned up on a clean close, kept when the session died dirty
    const s = sessions.get(wc.id)
    if (s && !sessionDirty(s)) dropUntitledRecovery(wc.id)
    else untitledRecovery.delete(wc.id)
    sessions.delete(wc.id)
    linkedDecks.delete(wc.id)
    pendingLinkedDecks.delete(wc.id)
    pendingByWc.delete(wc.id)
    lastSlidePaste.delete(wc.id)
    closeSaveWaiters.get(wc.id)?.(false)
    closeSaveWaiters.delete(wc.id)
    autoSavePrefByWc.delete(wc.id)
    if (windowRefs.activeWebContents === wc) windowRefs.activeWebContents = null
  })
}

// ── In-app element clipboard (app-wide, so elements copied in one deck paste into any other open deck; the cascade decides the paste offset) ─
let elementClipboard: {
  items: ElementClipboardItem[]
  cascade: PasteCascade
  token: string
  senderId: number
} | null = null

/** Shell hook: the deck's file took a new name or folder; everything keyed on the path follows */
let slidesFileMovedHook: ((oldPath: string, newPath: string) => void) | null = null
export function setSlidesFileMovedHook(
  fn: ((oldPath: string, newPath: string) => void) | null,
): void {
  slidesFileMovedHook = fn
}

/** Shell hook: a view opened a file (including ⌘O inside a tab) — used to update tab titles and de-duplicate paths */
let slidesOpenedHook: ((wc: WebContents, path: string) => void) | null = null
export function setSlidesOpenedHook(fn: ((wc: WebContents, path: string) => void) | null): void {
  slidesOpenedHook = fn
}

/** Detached editor windows (createSlidesWindow), keyed by webContents id — their titles are owned here */
const standaloneWindows = new Map<number, BrowserWindow>()

/**
 * A shared session's path changed (Save As): sync every attached surface — the
 * shell tab title/path of tab-hosted windows (via the opened hook; a no-op for
 * non-tab webContents) and the window title of detached editors. Without this a
 * Save As from a detached window left the shell tab on the old path, breaking
 * open-by-path dedupe.
 */
function syncAttachedPaths(session: Session, path: string): void {
  for (const id of attachedIds(session)) {
    const wc = webContents.fromId(id)
    if (!wc || wc.isDestroyed()) continue
    slidesOpenedHook?.(wc, path)
    // Peer renderers keep the path in React state (Save As defaults, path-keyed
    // guides); the saver also gets it from its own IPC result — idempotent
    wc.send('slides:renamed', path)
    const win = standaloneWindows.get(id)
    if (win && !win.isDestroyed()) win.setTitle(basename(path))
  }
}

/**
 * savePptxToFile streams into whatever path it is given and truncates it
 * first, so the deck goes out through a sibling temp that is renamed over
 * `filePath` only once the stream has finished: a save that dies mid-way —
 * the app killed, power lost — leaves the previous deck on disk, not a
 * cut-off one. The password path already gets this from atomicWriteFile.
 */
const writeDeckFile = (opened: OpenedPptx, filePath: string) =>
  atomicWriteVia(filePath, (tmp) => savePptxToFile(opened, tmp)).then(async () => {
    // git-backed version history: snapshot the bytes that just landed before
    // anything can modify the file again — reading later could race an
    // external change and commit the wrong content under this save
    try {
      const bytes = await readFile(filePath)
      versionCommit(app.getPath('userData'), filePath, bytes, 'manual')
    } catch {
      /* versioning is best-effort */
    }
  })

/**
 * MCP save: write a visible session's deck to an explicit path with no dialogs
 * — the slides:save-as pipeline minus the dialog. Overwrite policy is the
 * caller's (the MCP tool layer guards clobbering); this commits the save side
 * effects: session path, recents, attached-surface titles, dirty-flag reset.
 */
export async function saveSessionDeckTo(session: Session, filePath: string): Promise<void> {
  // the caller supplies an arbitrary absolute path, so its parent may not exist
  // yet (the dialog-driven paths always land in an existing folder)
  await mkdir(dirname(filePath), { recursive: true })
  const metaRevAtSave = session.metaRev ?? 0
  await writeDeckFile(session.opened, filePath)
  session.path = filePath
  autosaveBackoff.delete(filePath)
  // mirror slides:save-as: a saved deck is no longer an unsaved untitled draft
  for (const id of attachedIds(session)) dropUntitledRecovery(id)
  await pushRecent(filePath)
  syncAttachedPaths(session, filePath)
  commitSaved(session.opened)
  if ((session.metaRev ?? 0) === metaRevAtSave) session.metaDirty = false
}

const RECENT_PATH = () => join(app.getPath('userData'), 'slides-recent.json')
const OPEN_RECENT_MENU_ID = 'slides:open-recent-menu'
const APP_SETTINGS_PATH = () => join(app.getPath('userData'), 'app-settings.json')

/** Settings → General author name, falling back to the OS account */
function commentAuthorName(): string {
  return configuredAuthorName(app)
}

async function readRecent(): Promise<string[]> {
  try {
    const raw = await readFile(RECENT_PATH(), 'utf8')
    return (JSON.parse(raw) as string[]).filter((p) => existsSync(p))
  } catch {
    return []
  }
}

/** the raw recent list, for the shell's folder bookkeeping (no existence filter) */
export function readSlidesRecentFiles(): string[] {
  try {
    const parsed: unknown = JSON.parse(readFileSync(RECENT_PATH(), 'utf8'))
    return Array.isArray(parsed) ? parsed.filter((p): p is string => typeof p === 'string') : []
  } catch {
    return []
  }
}

async function pushRecent(path: string): Promise<void> {
  // A headless export is not a document the user opened.
  if (isHeadlessMode() || isHiddenExportPath(path)) return
  const cur = await readRecent()
  const next = [path, ...cur.filter((p) => p !== path)].slice(0, 10)
  try {
    await writeFile(RECENT_PATH(), JSON.stringify(next), 'utf8')
  } catch {
    /* best-effort */
  }
  // Open Recent is built with the menu: rebuild it when the menu showing is ours
  if (Menu.getApplicationMenu()?.getMenuItemById(OPEN_RECENT_MENU_ID)) installSlidesMenu()
}

/** File renamed externally (shell Home list rename): swap the old path in the recent list for the new one (keeping its position). */
export async function replaceSlidesRecentFile(oldPath: string, newPath: string): Promise<void> {
  try {
    // Do not use readRecent(): it filters out old paths that no longer exist, so the map would miss
    const raw = await readFile(RECENT_PATH(), 'utf8')
    const cur = JSON.parse(raw) as string[]
    await writeFile(
      RECENT_PATH(),
      JSON.stringify(cur.map((p) => (p === oldPath ? newPath : p))),
      'utf8',
    )
  } catch {
    /* best-effort */
  }
}

/** Shell notification: an open view's file was renamed — sync the session path (subsequent
 *  saves write the new file) and push to the renderer to update the editor title bar. */
export function slidesFileRenamed(wc: WebContents, oldPath: string, newPath: string): void {
  const session = sessions.get(wc.id)
  if (session && session.path === oldPath) session.path = newPath
  wc.send('slides:renamed', newPath)
}

// ── Autosave (crash recovery): dirty sessions write a recovery copy every 30s; a normal save cleans it up ──
const autosaveDir = () => join(app.getPath('userData'), 'slides-autosave')
const autosavePathFor = (filePath: string) =>
  join(autosaveDir(), `${createHash('sha1').update(filePath).digest('hex').slice(0, 16)}.pptx`)

function sessionDirty(session: Session): boolean {
  return (
    !!session.metaDirty ||
    session.opened.deck.slides.some(
      (s) => s.structureDirty || s.elements.some((el) => el.dirty || el.dirtyTransform),
    )
  )
}

/**
 * Ticks to skip after a failed recovery copy, per deck. Retrying every 30s just
 * repeats an expensive failure, but disabling the safety net for the rest of the
 * session was worse: on a heavy deck one slow serialization used to remove crash
 * recovery permanently and silently. Back off instead, and keep the
 * skip count so a deck that always fails only pays for it every ~5 minutes.
 */
const autosaveBackoff = new Map<string, number>()
const AUTOSAVE_BACKOFF_TICKS = 10
let autosaveRunning = false

/**
 * Recovery drafts for never-saved decks (wcId → visible path in <Documents>/GenOffice):
 * the sha1-keyed recovery copy needs session.path, so before the first save a freeze or
 * crash used to lose everything. Removed on save, explicit discard, or clean close.
 */
const untitledRecovery = new Map<number, string>()

function dropUntitledRecovery(wcId: number): void {
  const draft = untitledRecovery.get(wcId)
  if (draft) void rm(draft, { force: true }).catch(() => {})
  untitledRecovery.delete(wcId)
}

setInterval(() => {
  if (autosaveRunning) return
  autosaveRunning = true
  void (async () => {
    const seen = new Set<Session>() // aliased entries share the session; save it once
    for (const [wcId, session] of sessions.entries()) {
      if (seen.has(session)) continue
      seen.add(session)
      if (session.masterEdit || !sessionDirty(session)) continue
      let target: string
      if (session.path) {
        target = autosavePathFor(session.path)
      } else {
        let draft = untitledRecovery.get(wcId)
        if (!draft) {
          draft = join(getDraftsDir(), newDraftFilename())
          untitledRecovery.set(wcId, draft)
        }
        target = draft
      }
      const backoffKey = session.path ?? target
      const skip = autosaveBackoff.get(backoffKey) ?? 0
      if (skip > 0) {
        autosaveBackoff.set(backoffKey, skip - 1)
        continue
      }
      try {
        await mkdir(dirname(target), { recursive: true })
        await writeDeckFile(session.opened, target)
        autosaveBackoff.delete(backoffKey)
      } catch (error) {
        autosaveBackoff.set(backoffKey, AUTOSAVE_BACKOFF_TICKS)
        console.warn('[slides] autosave failed, retrying in ~5 min:', error)
      }
    }
  })().finally(() => {
    autosaveRunning = false
  })
}, 30_000)

// ── Close guard (aligned with sheets/pdf): dirty sessions prompt Save/Don't Save/Cancel before closing a tab/window ──
const closeSaveWaiters = new Map<number, (ok: boolean) => void>()
/** Autosave toggle mirrored from the renderer: files with it on save silently on close and proceed, no dialog */
const autoSavePrefByWc = new Map<number, boolean>()

ipcMain.on('slides:autosave-pref', (event, on: unknown) => {
  autoSavePrefByWc.set(event.sender.id, on === true)
})

ipcMain.on('slides:close-save-result', (event, ok: unknown) => {
  const waiter = closeSaveWaiters.get(event.sender.id)
  if (!waiter) return
  closeSaveWaiters.delete(event.sender.id)
  waiter(ok === true)
})

/** Ask the renderer to run the full save flow and await the result (failure/timeout = false). */
function requestRendererSave(contents: WebContents): Promise<boolean> {
  return new Promise<boolean>((resolve) => {
    const timer = setTimeout(() => {
      closeSaveWaiters.delete(contents.id)
      resolve(false)
    }, 120_000)
    closeSaveWaiters.set(contents.id, (ok) => {
      clearTimeout(timer)
      resolve(ok)
    })
    contents.send('slides:close-save-request')
  })
}

export function slidesIsDirty(webContentsId: number): boolean {
  const session = sessions.get(webContentsId)
  return !!session && sessionDirty(session)
}

/**
 * Close guard for the slides renderer: true means proceed with closing.
 * Clean -> true; with changes -> Save/Don't Save/Cancel. Choosing Save asks the renderer to run
 * the existing save flow (flushNotes + adoptSavedSlides + Save As dialog for untitled) and
 * awaits the result; on failure/timeout stay open.
 */
export async function requestSlidesClose(
  contents: WebContents,
  parent?: BrowserWindow | null,
): Promise<boolean> {
  if (!slidesIsDirty(contents.id) || contents.isDestroyed()) return true
  // A shared session stays alive in another EDITOR window; this window can leave
  // without a save prompt — the changes are not being discarded. View-only
  // attachments (presenter audience) don't count: they cannot save.
  const shared = sessions.get(contents.id)
  if (shared && editorAttachedIds(shared).length > 1) return true
  // Autosave on and a path exists: save silently and proceed without bothering the user; only a failed save falls through to the dialog
  if (autoSavePrefByWc.get(contents.id) && sessions.get(contents.id)?.path) {
    if (await requestRendererSave(contents)) return true
  }
  const options = {
    type: 'warning' as const,
    message: tm('closeUnsavedMsg'),
    detail: tm('closeUnsavedDetail'),
    buttons: [tm('menuSave'), tm('btnDontSave'), tm('btnCancel')],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
  }
  const { response } =
    parent && !parent.isDestroyed()
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
  if (response === 2) return false
  if (response === 1) {
    // User explicitly discarded changes: also delete the recovery copy, so the next open does not show a pointless recovery prompt
    const session = sessions.get(contents.id)
    if (session?.path) void rm(autosavePathFor(session.path), { force: true }).catch(() => {})
    dropUntitledRecovery(contents.id)
    return true
  }
  return requestRendererSave(contents)
}

/**
 * Drop a session's crash-recovery copies without saving — the dialog-free
 * counterpart of answering "Don't Save" in `requestSlidesClose`, for the MCP
 * `open_documents` discard path (which must not raise a prompt the user did not
 * start). Without this the autosave copy survives, and the next open offers to
 * restore edits the caller explicitly discarded.
 */
export function discardSlidesRecovery(contents: WebContents): void {
  const session = sessions.get(contents.id)
  if (session?.path) void rm(autosavePathFor(session.path), { force: true }).catch(() => {})
  dropUntitledRecovery(contents.id)
}

/** On open, if a recovery copy exists, ask whether to restore (still points at the original path; only save persists it).
 * A newer original does not discard the copy — it may hold the only pre-crash edits — the prompt just says the disk file is newer. */
async function maybeRecoverBytes(
  path: string,
  original: Uint8Array,
): Promise<{ bytes: Uint8Array; recovered: boolean }> {
  const asPath = autosavePathFor(path)
  let diskNewer: boolean
  try {
    const [asStat, origStat] = await Promise.all([stat(asPath), stat(path)])
    diskNewer = recoveryCopyDiskNewer(asStat.mtimeMs, origStat.mtimeMs)
  } catch {
    return { bytes: original, recovered: false }
  }
  const parent = dialogParent()
  const options = {
    type: 'question' as const,
    buttons: [tm('autosaveRestore'), tm('autosaveDiscard')],
    defaultId: 0,
    cancelId: 1,
    message: tm('autosaveFoundTitle'),
    detail: diskNewer
      ? `${tm('autosaveFoundBody')}\n\n${tm('autosaveDiskNewer')}`
      : tm('autosaveFoundBody'),
  }
  const r = parent
    ? await dialog.showMessageBox(parent, options)
    : await dialog.showMessageBox(options)
  if (r.response === 0) {
    const bytes = await readFile(asPath)
    return { bytes: new Uint8Array(bytes), recovered: true }
  }
  await rm(asPath, { force: true })
  return { bytes: original, recovered: false }
}

/**
 * An .odp opens only as a converted .pptx deck: confirm the lossy import,
 * pick the destination (the sibling .pptx by default), convert, write the
 * file and open it — the explicit-destination flow the PDF "Export as
 * PowerPoint" path already uses, so every later Save lands in the copy the
 * user chose. Anything that is not an .odp passes through unchanged; null
 * cancels the open.
 */
async function preparePresentationForOpen(filePath: string): Promise<string | null> {
  const extension = deckExtension(filePath)
  if (extension !== 'odp' && extension !== 'otp' && extension !== 'ppt') return filePath
  // a legacy .ppt rides the same flow as the ODF decks: confirm the lossy
  // import, pick the destination, convert, write atomically and open the copy
  const legacyPpt = extension === 'ppt'
  const detailKey = legacyPpt ? 'pptImportDetail' : 'odpImportDetail'
  const failedTitleKey = legacyPpt ? 'pptImportFailedTitle' : 'odpImportFailedTitle'
  const failedBodyKey = legacyPpt ? 'pptImportFailedBody' : 'odpImportFailedBody'
  const skipFormat = legacyPpt ? 'ppt' : 'odp'
  const parent = dialogParent()
  if (!readLegacyImportSkip(APP_SETTINGS_PATH(), skipFormat)) {
    const options = {
      type: 'warning' as const,
      message: tm('odpImportMsg', { ext: extension }),
      detail: tm(detailKey),
      buttons: [tm('odpImportConvertBtn'), tm('btnCancel')],
      defaultId: 0,
      cancelId: 1,
      noLink: true,
      checkboxLabel: tm('importSkipConfirm'),
    }
    const { response, checkboxChecked } = parent
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
    if (response !== 0) return null
    if (checkboxChecked) {
      try {
        writeLegacyImportSkip(APP_SETTINGS_PATH(), skipFormat, true)
      } catch {
        /* unwritable settings: ask again next time */
      }
    }
  }
  const r = await showSaveDialogWithMemory(
    dialog,
    parent,
    {
      defaultPath: join(
        dirname(filePath),
        basename(filePath).replace(/\.(odp|otp|ppt)$/i, '.pptx'),
      ),
      filters: [{ name: 'PowerPoint', extensions: ['pptx'] }],
    },
    getDraftsDir(),
  )
  if (r.canceled || !r.filePath) return null
  try {
    const source = new Uint8Array(await readFile(filePath))
    const out = legacyPpt
      ? (await convertPptToPptx(source)).bytes
      : (await convertOdpToPptx(source)).pptx
    // atomic like the Docs and shell copies: a plain write leaves a truncated
    // .pptx where the user expects a deck if the process dies mid-write
    await atomicWriteFile(r.filePath, Buffer.from(out))
  } catch (error) {
    const encrypted = error instanceof LegacyPptError && error.code === 'encrypted'
    const errorOptions = {
      type: 'error' as const,
      message: tm(encrypted ? 'encryptedPptxTitle' : failedTitleKey),
      detail: tm(encrypted ? 'encryptedPptxBody' : failedBodyKey),
    }
    if (parent) await dialog.showMessageBox(parent, errorOptions)
    else await dialog.showMessageBox(errorOptions)
    return null
  }
  return r.filePath
}

/**
 * .ppt (97-2003 binary compound document) and encrypted OOXML are unsupported: show an actionable message instead of a parse error.
 * Detection uses the magic number rather than the extension -- a binary ppt with a renamed suffix is caught too. A CFB containing an
 * EncryptedPackage stream is a password-protected pptx and gets dedicated copy (instead of being mislabeled as the legacy format).
 */
async function rejectLegacyPpt(path: string): Promise<boolean> {
  let head: Buffer
  try {
    const fh = await open(path, 'r')
    try {
      head = Buffer.alloc(8)
      await fh.read(head, 0, 8, 0)
    } finally {
      await fh.close()
    }
  } catch {
    return false
  }
  if (!isCfbHeader(head)) return false
  let kind: 'legacy' | 'encrypted' = 'legacy'
  try {
    kind = cfbKind(await readFile(path)) ?? 'legacy'
  } catch {
    // on read failure, fall back to the legacy-format message
  }
  const parent = dialogParent()
  const options = {
    type: 'warning' as const,
    buttons: [tm('legacyPptOk')],
    message: tm(kind === 'encrypted' ? 'encryptedPptxTitle' : 'legacyPptTitle'),
    detail: tm(kind === 'encrypted' ? 'encryptedPptxBody' : 'legacyPptBody'),
  }
  if (parent) await dialog.showMessageBox(parent, options)
  else await dialog.showMessageBox(options)
  return true
}

/** Register the deck's usable embedded fonts before layout; new faces invalidate cached metrics. */
function adoptEmbeddedFonts(opened: OpenedPptx): void {
  try {
    if (registerEmbeddedFonts(listEmbeddedFonts(opened.archive))) resetFontMetrics()
  } catch {
    // Embedded fonts are best-effort: a malformed fntdata must never block opening
  }
  // Metafile pictures draw text through canvas fonts: resolving their facenames here puts the
  // Office-private faces (Yu Gothic UI, MS PGothic…) on the renderer's private-font list before
  // the EMF/WMF previews rasterize.
  try {
    const metrics = getFontMetrics()
    for (const f of listMetafileFonts(opened.archive))
      metrics.displayFamily?.({
        fontFamily: f.family,
        fontSizePx: 100,
        bold: f.bold,
        italic: f.italic,
      })
  } catch {
    // best-effort as well
  }
}

async function openAndBuild(
  wc: WebContents,
  path: string,
  fitWidthPx: number,
): Promise<OpenResult> {
  // Same file already open in another window: attach to that session instead of
  // opening an independent copy (which would silently lose the loser's edits on
  // save). Both windows then see the same live deck; edits propagate via
  // scheduleDeckBroadcast. Untitled sessions have path '' and never alias.
  const wanted = resolve(path)
  for (const [id, existing] of sessions) {
    if (id === wc.id || !existing.path || resolve(existing.path) !== wanted) continue
    sessions.set(wc.id, existing)
    scheduleHistoryNotify(existing)
    await pushRecent(path)
    slidesOpenedHook?.(wc, path)
    return {
      path: existing.path,
      slides: buildAllRenderSlides(existing.opened, fitWidthPx),
      size: { cx: existing.opened.deck.size.cx, cy: existing.opened.deck.size.cy },
      defaultFont: deckDefaultFont(existing.opened),
    }
  }
  const raw = await readFile(path)
  // a 0-byte .pptx is an empty deck, not a corrupt one: open the blank template
  // under the file's own path so Save writes back to it
  const { bytes, recovered } = await maybeRecoverBytes(
    path,
    raw.length === 0 ? await createBlankPptx() : new Uint8Array(raw),
  )
  await shapedMetricsReady() // Lay out only after complex-script shaped metrics are ready, avoiding an init race falling back to estimation
  const opened = await openPptx(bytes)
  adoptEmbeddedFonts(opened)
  sessions.set(wc.id, {
    path,
    opened,
    fitWidthPx,
    undoStack: [],
    redoStack: [],
    ...(recovered ? { metaDirty: true } : {}),
  })
  scheduleHistoryNotify(sessions.get(wc.id)!)
  await pushRecent(path)
  slidesOpenedHook?.(wc, path)
  let slides = buildAllRenderSlides(opened, fitWidthPx)
  // If the first layout pass had complex-script misses (Arabic/Thai etc.), re-lay out once with renderer-measured widths
  if (await refineComplexWidths(wc)) slides = buildAllRenderSlides(opened, fitWidthPx)
  return {
    path,
    slides,
    size: { cx: opened.deck.size.cx, cy: opened.deck.size.cy },
    defaultFont: deckDefaultFont(opened),
  }
}

/** Directory where AI-generated drafts are saved: the configurable default save folder (falls back to <Documents>/GenOffice) */
function getDraftsDir(): string {
  return configuredDefaultSaveDir(app)
}

/** Fallback draft filename: <untitled label>-YYYYMMDD-HHmmss.pptx */
function newDraftFilename(): string {
  const d = new Date()
  const pad = (n: number, w = 2) => String(n).padStart(w, '0')
  const date = `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}`
  const time = `${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}`
  return `${tm('untitledDraft')}-${date}-${time}.pptx`
}

/** Sanitize an AI-provided topic/title into a safe filename base: strip illegal path chars, collapse whitespace, cap length; null if invalid. */
function sanitizeDraftBaseName(raw: string | undefined): string | null {
  if (!raw) return null
  const cleaned = raw
    // eslint-disable-next-line no-control-regex -- stripping control chars is the point here
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    // Strip leading/trailing dots (Windows disallows a trailing dot; a hidden-file prefix is meaningless here)
    .replace(/^\.+|\.+$/g, '')
    .trim()
  if (!cleaned) return null
  return cleaned.length > 40 ? cleaned.slice(0, 40).trim() : cleaned
}

/** Pick a draft path from deckName: append -2/-3… if a same-named file exists; fall back to timestamp naming without a valid deckName. */
function pickDraftPath(draftsDir: string, deckName?: string): string {
  const base = sanitizeDraftBaseName(deckName)
  if (base) {
    let candidate = join(draftsDir, `${base}.pptx`)
    for (let i = 2; existsSync(candidate) && i < 100; i++) {
      candidate = join(draftsDir, `${base}-${i}.pptx`)
    }
    if (!existsSync(candidate)) return candidate
  }
  return join(draftsDir, newDraftFilename())
}

/**
 * Auto-save the draft to <Documents>/GenOffice/<name>.pptx after AI generation completes.
 * Append mode reuses the session's existing draft path (overwrite); replace mode generates a
 * new filename. On successful write, update session.path, pushRecent, slidesOpenedHook.
 * On write failure, degrade silently (console.warn) without blocking the in-memory session.
 */
async function saveDraftAfterGenerate(
  wc: WebContents,
  session: Session,
  bytes: Uint8Array,
  mode: 'replace' | 'append',
  deckName?: string,
): Promise<void> {
  try {
    const draftsDir = getDraftsDir()
    // Ensure the directory exists
    if (!existsSync(draftsDir)) mkdirSync(draftsDir, { recursive: true })

    // Append mode: overwrite if the session already has a draft path; otherwise create a new file too
    let draftPath: string
    if (mode === 'append' && session.path && session.path.startsWith(draftsDir)) {
      draftPath = session.path
    } else {
      draftPath = pickDraftPath(draftsDir, deckName)
    }

    await writeFile(draftPath, Buffer.from(bytes))
    session.path = draftPath
    await pushRecent(draftPath)
    slidesOpenedHook?.(wc, draftPath)
  } catch (err) {
    console.warn(
      '[slides] Failed to persist AI-generated draft to disk; the in-memory session still works:',
      err,
    )
  }
}

/** Theme body (minor) Latin font: fallback shown in the ribbon font box when the selection has no text element. */
function deckDefaultFont(opened: OpenedPptx): string | undefined {
  try {
    const slidePath = opened.archive.readPresentation().slidePaths[0]
    if (!slidePath) return undefined
    const themePath = opened.archive.resolveSlideChain(slidePath).themePath
    const xml = themePath ? opened.archive.readText(themePath) : undefined
    return xml ? parseTheme(xml).minorFont : undefined
  } catch {
    return undefined
  }
}

function findEl(slide: Slide, sourceId: string): TextElement | undefined {
  const el = slide.elements.find((e) => matchesElementRef(e, sourceId))
  if (el && (el.type === 'text' || el.type === 'shape')) return el as TextElement
  return undefined
}

// The single funnel for non-dry transactions in this module: every applied
// batch lands in the session's op journal (collab groundwork).
type ViewSettingsPatch = Partial<Pick<ViewSettings, 'snapToGrid' | 'gridSpacing'>> & {
  guides?: DeckGuide[]
}

/** Writes Grid and Guides choices into the deck without an undo step; false when the file already says so */
/** What Hyperlink to: Other PowerPoint Presentation… offers in its file picker */
const LINKED_DECK_EXTS = ['pptx', 'pptm', 'ppsx', 'ppsm', 'potx', 'potm', 'ppt', 'pps', 'pot']

/**
 * Presentations a running show linked to, innermost last: while one plays in
 * the window's show, what the show reads about its slides comes from it.
 */
type ShowDeck = Pick<Session, 'path' | 'opened' | 'fitWidthPx'>
const linkedDecks = new Map<number, ShowDeck[]>()
/** The linked presentation a window plays, or the one its presenter plays when it is an audience window */
const linkedDeckOf = (id: number): ShowDeck | undefined =>
  linkedDecks.get(id)?.at(-1) ?? linkedDecks.get(audiencePresenterId(id) ?? -1)?.at(-1)
const showDeck = (id: number): ShowDeck | undefined => linkedDeckOf(id) ?? sessions.get(id)
/** The editor under a show that plays a linked presentation shares its window: only the show's reads follow the link */
const deckRead = (id: number, show?: true): ShowDeck | undefined =>
  show ? showDeck(id) : sessions.get(id)
/** The session of a window that has the linked presentation open, when it was taken from one */
const linkedDeckOwner = (linked: ShowDeck): Session | undefined => {
  const open = [...sessions.values()]
  const wanted = linked.path && resolve(linked.path)
  return (
    open.find((s) => s.opened === linked.opened) ??
    (wanted ? open.find((s) => s.path && resolve(s.path) === wanted) : undefined)
  )
}
/** A linked presentation handed to a show that is not playing it yet: reads are still the caller's */
const pendingLinkedDecks = new Map<number, ShowDeck>()

/** The linked presentation as the show plays it: the open one when a window has it, else read from the file. */
async function readLinkedDeck(path: string, fitWidthPx: number): Promise<ShowDeck | null> {
  const ext = deckExtension(path)
  if (ext !== 'pptx' && ext !== 'ppt') return null
  const wanted = resolve(path)
  for (const open of sessions.values()) {
    if (open.path && resolve(open.path) === wanted) return { path, opened: open.opened, fitWidthPx }
  }
  const raw = new Uint8Array(await readFile(path))
  const legacy = ext === 'ppt' && cfbKind(Buffer.from(raw)) === 'legacy'
  const bytes = legacy ? (await convertPptToPptx(raw)).bytes : raw
  await shapedMetricsReady()
  const opened = await openPptx(bytes)
  adoptEmbeddedFonts(opened)
  return opened.deck.slides.length ? { path, opened, fitWidthPx } : null
}

/** The slide a link names in the presentation it leads to: by its id, else its number, else the first. */
function linkedDeckSlide(opened: OpenedPptx, link: LinkedDeckRef): number {
  const ids = [
    ...(opened.archive.readText('ppt/presentation.xml') ?? '').matchAll(
      /<p:sldId\b[^>]*\bid="(\d+)"/g,
    ),
  ].map((m) => Number(m[1]))
  const count = opened.deck.slides.length
  const byId = link.slideId && ids.length === count ? ids.indexOf(link.slideId) : -1
  if (byId >= 0) return byId
  return link.slide && link.slide >= 1 && link.slide <= count ? link.slide - 1 : 0
}

/** Child indexes from a group down to the member with this id; null when it has none. */
function memberPlace(group: SlideElement, memberId: string): number[] | null {
  const children = (group as { children?: SlideElement[] }).children ?? []
  for (let i = 0; i < children.length; i++) {
    if (children[i]!.id === memberId) return [i]
    const below = memberPlace(children[i]!, memberId)
    if (below) return [i, ...below]
  }
  return null
}

const toViewGuide = (g: DeckGuide, size: { cx: number; cy: number }): ViewGuide => {
  const colour = guideColour(g.inner)
  return {
    axis: g.orient === 'vert' ? 'v' : 'h',
    pos: g.pos / (g.orient === 'vert' ? size.cx : size.cy),
    ...(g.inner ? { inner: g.inner } : {}),
    ...(colour ? { color: `#${colour}` } : {}),
    ...(g.userDrawn === false ? { userDrawn: false } : {}),
  }
}

/** a colour picked for the guide replaces the one its XML names */
const toDeckGuide = (g: ViewGuide, size: { cx: number; cy: number }): DeckGuide => {
  const picked =
    g.color &&
    /^#[0-9a-f]{6}$/i.test(g.color) &&
    g.color.slice(1).toUpperCase() !== guideColour(g.inner)
      ? guideColourXml(g.color)
      : g.inner
  return {
    orient: g.axis === 'v' ? 'vert' : 'horz',
    pos: Math.min(1, Math.max(0, g.pos)) * (g.axis === 'v' ? size.cx : size.cy),
    ...(picked ? { inner: picked } : {}),
    ...(g.userDrawn === false ? { userDrawn: false } : {}),
  }
}

function applyViewSettings(session: Session, patch: ViewSettingsPatch): boolean {
  // views stay available read-only; only the file keeps its old choice
  if (Object.keys(patch).length === 0 || session.readOnly) return false
  const r = journaledTxn(session, 'edit', { ops: [{ op: 'setViewSettings', ...patch }] })
  if (r.applied) markMetaDirty(session)
  return !!r.applied
}

const READ_ONLY_ERROR =
  'The presentation is open read-only. Nothing was changed; the reader has to choose Edit Anyway first.'

/** an edit that reached a read-only deck: its windows say why nothing happened */
function notifyReadOnlyBlocked(session: Session): void {
  for (const id of attachedIds(session)) {
    const wc = webContents.fromId(id)
    if (wc && !wc.isDestroyed()) wc.send('slides:read-only-blocked')
  }
}

function journaledTxn(
  session: Session,
  source: Exclude<OpLogEntry['source'], 'reset'>,
  req: TxnRequest,
): TxnResult {
  if (session.readOnly && !req.dryRun) {
    notifyReadOnlyBlocked(session)
    return {
      applied: false,
      failures: req.ops.map((op, index) => ({ index, op, error: READ_ONLY_ERROR })),
    }
  }
  const r = runTxn(session.opened, req)
  if (r.applied) {
    journalOps(session, source, r.records ?? [])
    scheduleDeckBroadcast(session)
  }
  return r
}

/** The text set the editor asks for, with the autofit write-back a text edit brings. Null when nothing applied. */
function setTextInSession(
  session: Session,
  op: EditTextOp,
  run: (req: TxnRequest) => TxnResult,
): { slide: RenderSlide | null } | null {
  const r = run({
    ops: [
      {
        op: 'setText',
        target: { slide: op.slideIndex, el: op.sourceId },
        paragraphs: op.paragraphs,
        ...(op.groupId ? { group: op.groupId } : {}),
      },
    ],
  })
  if (!r.applied) return null
  const levelDirty = (r.records?.[0]?.after as { levelDirty?: boolean } | undefined)?.levelDirty
  if (op.groupId || levelDirty) return { slide: rebuildSlide(session, op.slideIndex) }
  const rendered = applyAutofitResize(
    session,
    op.slideIndex,
    op.sourceId,
    rebuildSlide(session, op.slideIndex),
  )
  return { slide: syncAutofitScale(session, op.slideIndex, op.sourceId, rendered) }
}

/**
 * Typed in a text and taken back there: each state becomes a redo step of the deck, the first
 * one redone first. Every state is set on the deck as it is now, which is what its paragraphs
 * are traced to. The deck and the undo stack stay as they are; false when nothing was kept.
 */
export function keepUndoneText(session: Session, op: UndoneTextOp): boolean {
  if (session.readOnly) return false
  const { states, ...target } = op
  const base = takeSnapshot(session)
  const journal = { log: session.opLog?.slice(), seq: session.opSeq }
  const redo: HistorySnapshot[] = []
  try {
    for (const paragraphs of states) {
      const set = setTextInSession(session, { ...target, paragraphs }, (req) =>
        runTxn(session.opened, req),
      )
      if (set) redo.unshift(takeSnapshot(session))
      restoreSnapshot(session, base)
    }
  } catch (err) {
    restoreSnapshot(session, base)
    throw err
  } finally {
    // the deck is where it was: nothing for the journal to tell
    session.opLog = journal.log
    session.opSeq = journal.seq
  }
  if (redo.length === 0) return false
  session.redoStack = redo
  scheduleHistoryNotify(session)
  return true
}

/**
 * AI batch surface core, shared by the `slides:apply-txn` IPC handler and the
 * shell's MCP slides bridge (one implementation so both stay behaviorally
 * identical): raw ops arrive as one transaction. The registry validates (guided
 * errors), the executor owns atomicity/rollback/journal; dry-run rehearses the
 * plan without touching the deck or its history.
 */
export function applySessionTxn(session: Session, req: ApplyTxnOp): ApplyTxnResult | null {
  const ops = Array.isArray(req?.ops) ? (req.ops as Parameters<typeof runTxn>[1]['ops']) : []
  if (ops.length === 0 || ops.length > 50) {
    return {
      applied: false,
      failures: [
        { index: 0, error: 'ops must be a non-empty array (at most 50 per transaction).' },
      ],
    }
  }
  const isolation = req.isolation === 'per_op' ? ('per_op' as const) : ('atomic' as const)
  const compact = (fails?: Array<{ index: number; error: string }>) =>
    fails?.map((f) => ({ index: f.index, error: f.error }))
  if (req.dryRun) {
    const r = runTxn(session.opened, { ops, isolation, dryRun: true })
    return {
      applied: false,
      dryRun: true,
      plan: r.plan ?? [],
      ...(r.failures?.length ? { failures: compact(r.failures) } : {}),
    }
  }
  // Plan before pushing history (a no-op request must not clear the redo stack)
  const plan = runTxn(session.opened, { ops, isolation, dryRun: true })
  const invalid = plan.failures?.length ?? 0
  if (isolation === 'atomic' ? invalid > 0 : invalid >= ops.length) {
    return { applied: false, failures: compact(plan.failures) }
  }
  pushHistory(session)
  const r = journaledTxn(session, 'batch', { ops, isolation })
  if (!r.applied) {
    session.undoStack.pop()
    return { applied: false, failures: compact(r.failures) }
  }
  // Some ops change only package state (setNotes, a theme commit) and leave no
  // element dirty, so without this the session would still look clean and a
  // close could discard the edit. Element-level ops set their own flags; this
  // covers the archive-only ones.
  markMetaDirty(session)
  // Post-pass mirroring the dedicated shims (autofit/reparse are render concerns and live
  // outside the executor): text ops get autofit resize + fontScale write-back, level changes
  // materialize, and XML-patching ops reparse the page so the final render reflects them.
  // Slides are re-found by the executor-stamped durable id: a numeric target.slide drifts
  // when a later structural op (deleteSlide/moveSlide/duplicateSlide) shifts pages.
  const slideIdxOf = (rec: OpRecord): number => {
    if (rec.slideId)
      return session.opened.deck.slides.findIndex((s) => slideDurableId(s) === rec.slideId)
    return -1
  }
  const renderedByIdx = new Map<number, ReturnType<typeof rebuildSlide>>()
  for (const rec of r.records ?? []) {
    const o = rec.op
    const idx = slideIdxOf(rec)
    if (idx < 0) continue
    if (o.op === 'setTableStyle' || o.op === 'setChart') {
      rebuildSlideWithReparse(session, idx)
      renderedByIdx.delete(idx)
      continue
    }
    const id = o.target?.el
    if (!id || o.group) continue
    if (o.op !== 'setText' && o.op !== 'setFont' && o.op !== 'setParagraphFormat') continue
    if (o.op === 'setText' && (rec.after as { levelDirty?: boolean } | undefined)?.levelDirty)
      continue
    if (
      o.op === 'setParagraphFormat' &&
      (o.format as { indentDelta?: number } | undefined)?.indentDelta
    ) {
      materializeSlide(session.opened, idx)
      renderedByIdx.delete(idx)
      continue
    }
    let rendered = renderedByIdx.has(idx) ? renderedByIdx.get(idx)! : rebuildSlide(session, idx)
    rendered = applyAutofitResize(session, idx, id, rendered)
    rendered = syncAutofitScale(session, idx, id, rendered)
    renderedByIdx.set(idx, rendered)
  }
  return {
    applied: true,
    records: (r.records ?? []).map((rec) => ({
      op: rec.op.op,
      ...(rec.op.target
        ? { target: `${rec.op.target.slide}${rec.op.target.el ? `/${rec.op.target.el}` : ''}` }
        : {}),
      ...(rec.created ? { created: rec.created } : {}),
      ...(opNote(rec) ? { note: opNote(rec) } : {}),
    })),
    ...(r.failures?.length ? { failures: compact(r.failures) } : {}),
    slides: buildAllRenderSlides(session.opened, session.fitWidthPx),
  }
}

/**
 * spAutoFit (autofit='resize', "resize shape to fit text"): after a text change, the box height
 * grows/shrinks with the content and is written back to cy; a wrap="none" body (PowerPoint's
 * click-to-type text box) also follows its widest line in cx. rendered = the rebuilt result
 * after this change; when the size changed, update the transform and rebuild once more.
 * Top-level elements only (group children use a different coordinate system, skip).
 */
function applyAutofitResize(
  session: Session,
  slideIndex: number,
  sourceId: string,
  rendered: RenderSlide | null,
): RenderSlide | null {
  if (!rendered) return rendered
  const slide = session.opened.deck.slides[slideIndex]
  const el = slide ? findEl(slide, sourceId) : undefined
  if (!el?.text || el.text.autofit !== 'resize') return rendered
  const node = rendered.nodes.find((n) => n.sourceId === el.id)
  if (!node || (node.type !== 'shape' && node.type !== 'text') || !node.text) return rendered
  const text = node.text
  const needH = text.contentHeight + text.insets.t + text.insets.b
  const needW = !text.wrap && !text.vert ? nowrapContentWidth(text) : node.box.w
  if (Math.abs(needH - node.box.h) < 1 && Math.abs(needW - node.box.w) < 1) return rendered
  const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
  const scale = session.fitWidthPx / baseWidthPx
  const toEmu = (px: number) => Math.max(Math.round((px / scale) * EMU_PER_PX_96), 1)
  // A nowrap box grows around its alignment: right-aligned text keeps the right edge, centered keeps the center
  const align = text.lines[0]?.align
  const shiftX =
    align === 'right' ? node.box.w - needW : align === 'center' ? (node.box.w - needW) / 2 : 0
  const glue = connectorGlue(slide!)
  el.transform = {
    ...el.transform,
    offset: {
      ...el.transform.offset,
      x: el.transform.offset.x + Math.round((shiftX / scale) * EMU_PER_PX_96),
      cx: toEmu(needW),
      cy: toEmu(needH),
    },
  }
  el.dirtyTransform = true
  followConnectors(slide!, glue)
  return rebuildSlide(session, slideIndex)
}

/** Box width a nowrap body needs: widest laid-out line plus the insets (an empty body keeps the insets alone). */
function nowrapContentWidth(text: RenderTextLayout): number {
  let left = Infinity
  let right = -Infinity
  for (const line of text.lines)
    for (const run of line.runs) {
      left = Math.min(left, run.x)
      right = Math.max(right, run.x + run.widthPx)
    }
  const content = right > left ? right - left : 0
  return content + text.insets.l + text.insets.r
}

/**
 * normAutofit fontScale write-back: when the shrink ratio the layout actually used after a text
 * edit (≤ the stored cap, shrink-only) differs from the stored model value, sync the model and
 * patch the bodyPr attribute — only then does PowerPoint show the same size on open.
 * Triggered only by text edits (resize gestures do not write: the layout cap locks the stored
 * value, and writing back during a gesture would ratchet one way); top-level elements only.
 */
const opNote = (rec: { after?: unknown }) => (rec.after as { note?: string } | undefined)?.note

function syncAutofitScale(
  session: Session,
  slideIndex: number,
  sourceId: string,
  rendered: RenderSlide | null,
): RenderSlide | null {
  if (!rendered) return rendered
  const slide = session.opened.deck.slides[slideIndex]
  const el = slide ? findEl(slide, sourceId) : undefined
  if (!el?.text || el.text.autofit !== 'shrink') return rendered
  const node = rendered.nodes.find((n) => n.sourceId === el.id)
  if (!node || (node.type !== 'shape' && node.type !== 'text') || !node.text) return rendered
  // The plain render honors the stored fontScale as-is (PowerPoint-on-open semantics);
  // after a text edit, re-run the layout with the autofit ladder enabled to find the
  // ratio PowerPoint would now use (still capped at the stored value).
  const refit = layoutText({
    body: el.text,
    boxWidthPx: node.box.w,
    boxHeightPx: node.box.h,
    metrics: getFontMetrics(),
    vp: makeViewport(session.opened.deck.size, session.fitWidthPx),
    refitAutofit: true,
  })
  const effective = refit.fontScale
  const effectiveRed = refit.lnSpcReduction ?? 0
  if (
    Math.abs(effective - (el.text.fontScale ?? 1)) < 0.005 &&
    Math.abs(effectiveRed - (el.text.lnSpcReduction ?? 0)) < 0.005
  )
    return rendered
  el.text.fontScale = effective
  if (effectiveRed) el.text.lnSpcReduction = effectiveRed
  else delete el.text.lnSpcReduction
  el.anchor.originalXml = patchBodyPrAutofit(el.anchor.originalXml, effective, effectiveRed)
  slide!.structureDirty = true
  // The render above used the pre-edit stored scale; redo it at the written-back value
  return rebuildSlide(session, slideIndex) ?? rendered
}

/** Legacy fixed color schemes (AI tools/old files still pass these keys; kept as fallback). */
const CHART_COLOR_SCHEMES: Record<string, string[]> = {
  default: [],
  blue: ['#2E75B6', '#4472C4', '#5B9BD5', '#70AD47', '#ED7D31'],
  warm: ['#ED7D31', '#FFC000', '#FF0000', '#C55A11', '#833C00'],
  cool: ['#0070C0', '#00B0F0', '#00B0A0', '#7030A0', '#2E75B6'],
  mono: ['#404040', '#666666', '#888888', '#AAAAAA', '#CCCCCC'],
}

/** PowerPoint default theme accent sequence (fallback when the deck has no theme colors). */
const FALLBACK_ACCENTS = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47']

/** Mix a hex color with black/white by ratio (for mono-gradient steps). */
function mixHex(hex: string, target: number, ratio: number): string {
  const m = /^#?([0-9a-fA-F]{6})$/.exec(hex)
  if (!m) return hex
  const v = parseInt(m[1]!, 16)
  const ch = (x: number) => Math.round(x + (target - x) * ratio)
  const r = ch((v >> 16) & 255)
  const g = ch((v >> 8) & 255)
  const b = ch(v & 255)
  return `#${((r << 16) | (g << 8) | b).toString(16).padStart(6, '0').toUpperCase()}`
}

/** Current deck's theme accent1..6 (read from the theme part of the first slide's inheritance chain). */
function deckAccents(opened: OpenedPptx): string[] {
  const slide = opened.deck.slides[0]
  if (!slide) return FALLBACK_ACCENTS
  try {
    const chain = opened.archive.resolveSlideChain(slide.path)
    const xml = chain.themePath ? opened.archive.readText(chain.themePath) : null
    const colors = xml ? parseTheme(xml).colors : undefined
    const acc = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6']
      .map((k) => colors?.[k])
      .filter((c): c is string => !!c)
    return acc.length >= 3 ? acc : FALLBACK_ACCENTS
  } catch {
    return FALLBACK_ACCENTS
  }
}

/** Theme-derived color schemes for the chart "Change Colors" gallery: two colorful sets + one mono gradient per accent. */
function chartColorSchemes(
  opened: OpenedPptx,
): Array<{ key: string; label: string; colors: string[] }> {
  const acc = deckAccents(opened)
  const rot = [...acc.slice(3), ...acc.slice(0, 3)]
  const mono = (c: string) => [
    mixHex(c, 0, 0.25),
    c,
    mixHex(c, 255, 0.25),
    mixHex(c, 255, 0.45),
    mixHex(c, 255, 0.65),
  ]
  return [
    { key: 'default', label: tm('schemeThemeDefault'), colors: [] },
    { key: 'colorful', label: tm('schemeColorful'), colors: acc },
    { key: 'colorful2', label: tm('schemeColorful2'), colors: rot },
    ...acc.map((c, i) => ({
      key: `mono-accent${i + 1}`,
      label: tm('schemeMono', { n: i + 1 }),
      colors: mono(c),
    })),
  ]
}

/** After a successful Slides → PDF export: open the file in a PDF tab (shell)
 * or reveal it in the folder (standalone). Tab-opening failure must not
 * report the export itself as failed — the file is already persisted. */
function openExportedPdf(path: string): void {
  // Headless export must stay silent: no tab, no Finder window.
  if (isHeadlessMode()) return
  try {
    if (runtime.openGeneratedPath?.(path)) return
  } catch (err) {
    console.warn('[slides] Failed to open exported PDF:', err)
  }
  shell.showItemInFolder(path)
}

let ipcRegistered = false

/** Long edge of a search result as a model is shown it: enough to tell what the picture is of */
const IMAGE_THUMB_PX = 512
const MAX_IMAGE_THUMBS = 8

export function registerSlidesIpc(): void {
  if (ipcRegistered) return
  ipcRegistered = true

  // AI-generated slide pages land in app-owned temp directories; sweep
  // expired ones at startup (never at land time — markers can be redeemed
  // more than once), mirroring the sheets pasted-file cleanup.
  void cleanupExpiredGeneratedPages(app.getPath('temp'))

  // shared with the other editor modules — last (identical) registration wins
  ipcMain.removeHandler('app:get-language')
  ipcMain.handle('app:get-language', () => getUiLang())

  // Screen recording: source dispatch for the renderer's navigator.mediaDevices.getDisplayMedia.
  // macOS prefers the system picker (with its permission flow), falling back to the first screen.
  void app.whenReady().then(() => {
    electronSession.defaultSession.protocol.handle('genoffice-slide-media', (request) => {
      const media = readSlideMedia(request.url)
      if (!media) return new Response(null, { status: 404 })
      return new Response(media.body as BodyInit, {
        headers: {
          'Content-Type': media.mime,
          'Content-Length': String(media.body.byteLength),
          'Access-Control-Allow-Origin': '*',
          'Cache-Control': 'no-store',
        },
      })
    })
    try {
      electronSession.defaultSession.setDisplayMediaRequestHandler(
        (request, callback) => {
          // The handler rides the shared default session, so every app's
          // frames reach it; only the Slides renderer may record a screen.
          // On Windows/Linux a grant here is silent (no system picker), and
          // a hostile document one click away in the HTML preview otherwise
          // gets the user's screen — see display-media-gate.ts.
          if (!isSlidesScreenRecordingSource(request.frame?.url, runtime.rendererDevUrl)) {
            callback({})
            return
          }
          desktopCapturer
            .getSources({ types: ['screen', 'window'] })
            .then((sources) => {
              if (sources[0]) callback({ video: sources[0] })
              else callback({})
            })
            .catch(() => callback({}))
        },
        { useSystemPicker: true },
      )
    } catch {
      /* Older Electron lacks this API: the screen-record button will get no stream and report failure */
    }
  })

  ipcMain.handle('slides:private-font-faces', () => listPrivateFontFaces())
  ipcMain.handle('slides:private-font-data', (_e, id: string) => getPrivateFontData(id))

  initFontStore()
  // Fonts changed (download or local install): rebuild every open session with a fresh
  // registry and push the relaid-out slides + a re-sync ping to all attached windows.
  const afterFontsChanged = (): void => {
    resetFontMetrics()
    const seen = new Set<Session>()
    for (const [wcId, session] of sessions) {
      if (seen.has(session)) continue
      seen.add(session)
      const payload = {
        slides: buildAllRenderSlides(session.opened, session.fitWidthPx),
        size: { cx: session.opened.deck.size.cx, cy: session.opened.deck.size.cy },
      }
      for (const id of attachedIds(session))
        webContents.fromId(id)?.send('slides:deck-changed', payload)
      void wcId
    }
    for (const wc of webContents.getAllWebContents()) wc.send('slides:fonts-changed')
  }
  ipcMain.handle('slides:font-catalog', () => listFontCatalog())
  ipcMain.handle('slides:font-download', async (_e, family: string) => {
    try {
      await downloadFontFamily(family)
      afterFontsChanged()
      return { ok: true }
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) }
    }
  })
  ipcMain.handle('slides:font-install-local', async () => {
    const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
      properties: ['openFile', 'multiSelections'],
      filters: [{ name: 'Fonts', extensions: ['ttf', 'otf', 'ttc', 'otc'] }],
    })
    if (r.canceled || !r.filePaths.length) return { families: [] }
    const families = installLocalFontFiles(r.filePaths)
    if (families.length) afterFontsChanged()
    return { families }
  })
  ipcMain.handle('slides:font-missing', (e) => {
    const session = sessions.get(e.sender.id)
    return session ? missingCatalogFonts(session.opened) : []
  })

  // Shared shim core: one undo step wrapping a transaction; on failure the step is
  // erased (the executor already restored the model, so history stays consistent).
  // Handlers keep only surface translation and result shaping around this.
  // Plan first: pushHistory clears the redo stack (and can evict the oldest undo
  // entry at the cap), so an invalid request must not touch history at all —
  // legacy handlers validated existence before their history push.

  const sessionTxn = (
    session: Session,
    req: TxnRequest,
    source: Exclude<OpLogEntry['source'], 'reset'> = 'edit',
  ): TxnResult | null => {
    const plan = runTxn(session.opened, { ...req, dryRun: true })
    const invalid = plan.failures?.length ?? 0
    if ((req.isolation ?? 'atomic') === 'atomic' ? invalid > 0 : invalid >= req.ops.length)
      return null
    pushHistory(session)
    const r = journaledTxn(session, source, req)
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }
    return r
  }

  ipcMain.handle('slides:open', async (e, fitWidthPx: number) => {
    const parent = dialogParent()
    const options = {
      properties: ['openFile' as const],
      filters: [{ name: 'PowerPoint', extensions: [...OPENABLE_DECK_EXTENSIONS] }],
    }
    const r = await showOpenDialogWithMemory(dialog, parent, options)
    if (r.canceled || !r.filePaths[0]) return null
    const prepared = await preparePresentationForOpen(r.filePaths[0])
    if (!prepared) return null
    if (await rejectLegacyPpt(prepared)) return null
    return openAndBuild(e.sender, prepared, fitWidthPx)
  })

  ipcMain.handle('slides:open-path', async (e, path: string, fitWidthPx: number) => {
    if (!path || !existsSync(path)) return null
    // renderer-facing open channel: a deck this view's user put in front of
    // the app (dropped — the preload bridge records it) or opened before.
    // The channel has no renderer callers today; the check keeps it honest.
    if (process.env.GENOFFICE_E2E !== '1' && !sharedPathGrants().has(e.sender.id, path)) return null
    const prepared = await preparePresentationForOpen(path)
    if (!prepared) return null
    if (await rejectLegacyPpt(prepared)) return null
    return openAndBuild(e.sender, prepared, fitWidthPx)
  })

  ipcMain.handle('slides:consume-pending-open', async (e, fitWidthPx: number) => {
    // renderer app just mounted: safe to reveal the vibrancy material behind
    // the (now painted) page without flashing raw desktop during load
    vibFlip.get(e.sender.id)?.('#00000000')
    const queued = pendingByWc.get(e.sender.id) ?? pendingOpenPath
    if (queued && existsSync(queued)) {
      const dropQueued = () => {
        if (pendingByWc.get(e.sender.id) === queued) pendingByWc.delete(e.sender.id)
        if (pendingOpenPath === queued) pendingOpenPath = null
      }
      // A CFB file (legacy .ppt / encrypted, possibly misnamed .pptx) can never
      // parse: tell the user and drop it, or every relaunch restores a blank tab
      const prepared = await preparePresentationForOpen(queued)
      if (!prepared || (await rejectLegacyPpt(prepared))) {
        dropQueued()
        return null
      }
      // Clear the queue only after a successful open: keep it on parse failure or a mid-flight renderer reload, so a remount can retry
      const result = await openAndBuild(e.sender, prepared, fitWidthPx)
      dropQueued()
      return result
    }
    // No queued path but the main process already has a session (remount after an HMR full
    // reload/crash recovery) -> restore from the session; otherwise the document is lost leaving
    // only the start screen, and reopening the same file just activates this empty tab with no
    // way to self-heal
    const session = sessions.get(e.sender.id)
    if (session) {
      session.fitWidthPx = fitWidthPx
      return {
        path: session.path,
        slides: buildAllRenderSlides(session.opened, fitWidthPx),
        size: { cx: session.opened.deck.size.cx, cy: session.opened.deck.size.cy },
        defaultFont: deckDefaultFont(session.opened),
      } satisfies OpenResult
    }
    return null
  })

  // Shim over the canonical setText op (rich-text rebuild, link rels, resource cleanup,
  // level rematerialization live in the op); autofit is a render concern and stays here.
  ipcMain.handle('slides:edit-text', (e, op: EditTextOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    pushHistory(session)
    const r = setTextInSession(session, op, (req) => journaledTxn(session, 'edit', req))
    if (!r) {
      session.undoStack.pop()
      return null
    }
    return r.slide
  })

  ipcMain.handle('slides:keep-undone-text', (e, op: UndoneTextOp) => {
    const session = sessions.get(e.sender.id)
    return !!session && keepUndoneText(session, op)
  })

  // Shim over the canonical setFont op: one per_op transaction covers the whole
  // selection (non-text elements fail their own op and are skipped, matching the
  // legacy "changed if any succeeded" semantics).
  ipcMain.handle('slides:set-element-font', (e, op: SetElementFontOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const font = {
      fontFamily: op.fontFamily,
      fontSizePt: op.fontSizePt,
      fontSizeStep: op.fontSizeStep,
      strike: op.strike,
      bold: op.bold,
      italic: op.italic,
      underline: op.underline,
      color: op.color,
      colorScheme: op.colorScheme,
      cap: op.cap,
      letterSpacingPt: op.letterSpacingPt,
      kernPt: op.kernPt,
      underlineStyle: op.underlineStyle,
      underlineColor: op.underlineColor,
      strikeStyle: op.strikeStyle,
      baselinePct: op.baselinePct,
      eaFontFamily: op.eaFontFamily,
      lang: op.lang,
      noProof: op.noProof,
      outline: op.outline,
      shadow: op.shadow,
      glow: op.glow,
      reflection: op.reflection,
    }
    pushHistory(session)
    const r = journaledTxn(session, 'edit', {
      isolation: 'per_op',
      ops: [
        ...op.sourceIds.map((id) => ({
          op: 'setFont',
          target: { slide: op.slideIndex, el: id },
          font,
          ...(op.groupId ? { group: op.groupId } : {}),
          ...(op.cells ? { cells: op.cells } : {}),
          ...(op.smartArtNode ? { node: op.smartArtNode } : {}),
        })),
        ...(op.members ?? []).map((m) => ({
          op: 'setFont',
          target: { slide: op.slideIndex, el: m.sourceId },
          font,
          group: m.groupId,
        })),
      ],
    })
    if (!r.applied) {
      session.undoStack.pop() // All non-text elements (images etc.): nothing happened, pop the just-pushed history
      return null
    }
    let rendered = rebuildSlide(session, op.slideIndex)
    for (const id of op.sourceIds) {
      rendered = applyAutofitResize(session, op.slideIndex, id, rendered)
      rendered = syncAutofitScale(session, op.slideIndex, id, rendered)
    }
    return rendered
  })

  // Shim over the canonical setParagraphFormat op (same per_op selection semantics as setFont).
  ipcMain.handle('slides:set-element-paragraph-format', (e, op: SetElementParagraphFormatOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const format = {
      bullet: op.bullet,
      bulletChar: op.bulletChar,
      bulletFont: op.bulletFont,
      numType: op.numType,
      startAt: op.startAt,
      bulletImage: op.bulletImage,
      bulletHangEmu: op.bulletHangEmu,
      bulletSizePct: op.bulletSizePct,
      bulletColor: op.bulletColor,
      lineSpacingPct: op.lineSpacingPct,
      lineSpacingPt: op.lineSpacingPt,
      marLEmu: op.marLEmu,
      indentEmu: op.indentEmu,
      spaceBeforePt: op.spaceBeforePt,
      spaceAfterPt: op.spaceAfterPt,
      align: op.align,
      rtl: op.rtl,
      indentDelta: op.indentDelta,
    }
    pushHistory(session)
    const r = journaledTxn(session, 'edit', {
      isolation: 'per_op',
      ops: [
        ...op.sourceIds.map((id) => ({
          op: 'setParagraphFormat',
          target: { slide: op.slideIndex, el: id },
          format,
          ...(op.groupId ? { group: op.groupId } : {}),
          ...(op.cells ? { cells: op.cells } : {}),
        })),
        ...(op.members ?? []).map((m) => ({
          op: 'setParagraphFormat',
          target: { slide: op.slideIndex, el: m.sourceId },
          format,
          group: m.groupId,
        })),
      ],
    })
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }
    if (op.indentDelta) {
      // Level changes affect inherited defaults; bake into bytes then reparse
      materializeSlide(session.opened, op.slideIndex)
      return rebuildSlide(session, op.slideIndex)
    }
    let rendered = rebuildSlide(session, op.slideIndex)
    for (const id of op.sourceIds) {
      rendered = applyAutofitResize(session, op.slideIndex, id, rendered)
      rendered = syncAutofitScale(session, op.slideIndex, id, rendered)
    }
    return rendered
  })

  // px→EMU (inverting the viewport scale) for one setTransform. In-group editing: the
  // pixel box is in the px of the group the member sits in (with the ext/chExt scaling of
  // every group above it baked in); divide that out, then add the group's child origin.
  const transformPayload = (
    session: Session,
    slideIndex: number,
    fitWidthPx: number,
    item: Omit<EditTransformOp, 'slideIndex' | 'fitWidthPx' | 'preview'>,
  ) => {
    const slide = session.opened.deck.slides[slideIndex]
    if (!slide) return null
    const childId = item.groupId
      ? resolveGroupChildId(slide, item.groupId, item.sourceId)
      : item.sourceId
    const grpChild = item.groupId ? findGroupChild(slide, item.groupId, childId) : null
    if (item.groupId && !grpChild) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    let box: { x: number; y: number; cx: number; cy: number }
    if (grpChild) {
      const { sx, sy, originX, originY } = groupMemberScale(grpChild.grp, grpChild.chain)
      box = {
        x: toEmu(item.xPx / sx) + originX,
        y: toEmu(item.yPx / sy) + originY,
        cx: toEmu(item.wPx / sx),
        cy: toEmu(item.hPx / sy),
      }
    } else {
      box = { x: toEmu(item.xPx), y: toEmu(item.yPx), cx: toEmu(item.wPx), cy: toEmu(item.hPx) }
    }
    return {
      op: 'setTransform' as const,
      target: { slide: slideIndex, el: item.sourceId },
      box,
      rotDeg: item.rotationDeg,
      // Tables redistribute gridCol widths / tr heights so the file matches the frame
      ...(item.groupId ? { group: item.groupId } : { resizeTableGrid: true }),
    }
  }

  // Preview-gesture undo bookkeeping for setTransform ops (a surface concern, so it stays
  // here): one whole drag = one undo step, whether it sizes one object or a selection.
  const transformGesture = (
    session: Session,
    ops: NonNullable<ReturnType<typeof transformPayload>>[],
    preview: boolean | undefined,
  ): boolean => {
    // Validate BEFORE the preview bookkeeping: a failed first preview must not set
    // transformPreview (later frames would skip pushHistory and the eventual commit
    // would lose its undo step) and must not clear the redo stack.
    if (runTxn(session.opened, { dryRun: true, ops }).failures?.length) return false
    // The first preview pushes a pre-gesture snapshot; later previews and the final commit do not.
    let pushed = false
    if (preview) {
      if (!session.transformPreview) {
        session.previewRedo = session.redoStack
        pushHistory(session)
        pushed = true
        session.transformPreview = true
      }
    } else if (session.transformPreview) {
      session.transformPreview = false
      session.previewRedo = undefined
    } else {
      pushHistory(session)
      pushed = true
    }
    // Journal only the settled commit: preview frames would flood the ring with
    // intermediate boxes (undo coalesces the gesture the same way via transformPreview).
    const r =
      preview && !session.readOnly
        ? runTxn(session.opened, { ops })
        : journaledTxn(session, 'edit', { ops })
    if (r.applied) return true
    // Apply-time failure (e.g. a group-child slice that validation cannot see):
    // unwind everything this call did, including the preview flag it set — a stuck
    // flag would make later frames skip pushHistory and cost the commit its undo step.
    if (pushed) {
      session.undoStack.pop()
      if (preview) {
        session.transformPreview = false
        if (session.previewRedo) session.redoStack = session.previewRedo
        session.previewRedo = undefined
      }
    }
    return false
  }

  ipcMain.handle('slides:edit-transform', (e, op: EditTransformOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const payload = transformPayload(session, op.slideIndex, op.fitWidthPx, op)
    if (!payload) return null
    return transformGesture(session, [payload], op.preview)
      ? rebuildSlide(session, op.slideIndex)
      : null
  })

  // Escape mid-resize: the preview frames live in the model and their undo snapshot is the
  // pre-gesture state, so restoring that snapshot and dropping it leaves no trace of the gesture
  ipcMain.handle('slides:cancel-transform-preview', (e, op: { slideIndex: number }) => {
    const session = sessions.get(e.sender.id)
    if (!session || !session.transformPreview) return null
    session.transformPreview = false
    const snap = session.undoStack.pop()
    if (snap) restoreSnapshot(session, snap)
    if (session.previewRedo) session.redoStack = session.previewRedo
    session.previewRedo = undefined
    scheduleHistoryNotify(session)
    scheduleDeckBroadcast(session)
    return rebuildSlide(session, op.slideIndex)
  })

  // A multi-selection nudge/rotate/resize: every item commits exactly like edit-transform,
  // the whole batch is one undo step (PowerPoint undoes the action, not each shape).
  ipcMain.handle('slides:edit-transform-multi', (e, op: EditTransformMultiOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const ops: NonNullable<ReturnType<typeof transformPayload>>[] = []
    for (const item of op.items) {
      const payload = transformPayload(session, op.slideIndex, op.fitWidthPx, item)
      if (!payload) return null
      ops.push(payload)
    }
    if (!ops.length) return null
    return transformGesture(session, ops, op.preview) ? rebuildSlide(session, op.slideIndex) : null
  })

  // Connector endpoint drag: box+flip re-derived from the two endpoints;
  // attach/detach writes a:stCxn/a:endCxn so the connector follows later shape moves
  ipcMain.handle('slides:edit-connector-endpoints', (e, op: EditConnectorEndpointsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setConnectorEndpoints',
          target: { slide: op.slideIndex, el: op.sourceId },
          p1: { x: toEmu(op.x1Px), y: toEmu(op.y1Px) },
          p2: { x: toEmu(op.x2Px), y: toEmu(op.y2Px) },
          start: op.start,
          end: op.end,
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  // Read-only: RenderSlide for every page of the current session (E2E driver/debug use, no state change)
  ipcMain.handle('slides:get-render-slides', (e) => {
    // the editor's window keeps reading its own deck; only its audience window follows the show
    const linked = audiencePresenterId(e.sender.id) != null ? linkedDeckOf(e.sender.id) : undefined
    if (linked) return buildAllRenderSlides(linked.opened, linked.fitWidthPx)
    const session = sessions.get(e.sender.id)
    if (!session) return null
    return session.opened.deck.slides.map((_, i) => rebuildSlide(session, i))
  })

  // Shim: the whole selection is one atomic transaction of setTransform ops — the
  // executor's plan step reproduces the legacy "every element must exist" gate.
  ipcMain.handle('slides:batch-edit-transform', (e, op: BatchEditTransformOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: op.items.map((item) => ({
        op: 'setTransform',
        target: { slide: op.slideIndex, el: item.sourceId },
        box: { x: toEmu(item.xPx), y: toEmu(item.yPx), cx: toEmu(item.wPx), cy: toEmu(item.hPx) },
        rotDeg: item.rotationDeg,
        // Legacy parity: the batch path never redistributed table grids
      })),
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  // AI batch surface: raw ops arrive as one transaction — the shared core in
  // applySessionTxn (validation, atomicity/rollback/journal, autofit render pass)
  // is the same code the shell's MCP slides bridge drives.
  ipcMain.handle('slides:apply-txn', (e, req: ApplyTxnOp): ApplyTxnResult | null => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    return applySessionTxn(session, req)
  })

  // The whole edit script as ONE transaction: the collected primitives arrive in a
  // single IPC, compile to ops (script-map), and apply atomically — the executor
  // owns validation, rollback and the journal. Autofit is a render concern and
  // stays here, mirroring the per-op shims the script used to fan out to.
  ipcMain.handle('slides:apply-edit-script', (e, op: ApplyEditScriptOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const ops = mapScriptOps(session.opened, op)
    if (ops.length === 0) return null
    const plan = runTxn(session.opened, { ops, dryRun: true })
    if (plan.failures?.length) return { error: plan.failures[0]!.error }
    pushHistory(session)
    const r = journaledTxn(session, 'script', { ops })
    if (!r.applied) {
      session.undoStack.pop()
      return { error: r.failures?.[0]?.error ?? 'the transaction could not be applied' }
    }
    let rendered = rebuildSlide(session, op.slideIndex)
    const notes: string[] = []
    for (const rec of r.records ?? []) {
      const o = rec.op
      const id = o.target?.el
      const note = opNote(rec)
      if (note) notes.push(`${id ?? o.op}: ${note}`)
      if (!id || o.group || !rendered) continue
      if (o.op === 'setText') {
        // Level changes rematerialized inside the op; autofit would fight the reparse
        if ((rec.after as { levelDirty?: boolean } | undefined)?.levelDirty) continue
        rendered = applyAutofitResize(session, op.slideIndex, id, rendered)
        rendered = syncAutofitScale(session, op.slideIndex, id, rendered)
      } else if (o.op === 'setFont' || o.op === 'setParagraphFormat') {
        rendered = applyAutofitResize(session, op.slideIndex, id, rendered)
        rendered = syncAutofitScale(session, op.slideIndex, id, rendered)
      }
    }
    return rendered ? { slide: rendered, ...(notes.length ? { notes } : {}) } : null
  })
  // The URLs come from image search results: fetchRemoteImage refuses private targets, and a
  // body that does not decode as a picture is not passed on
  ipcMain.handle(
    'slides:image-thumbs',
    (_e, urls: unknown): Promise<({ base64: string; mime: string } | null)[]> =>
      Promise.all(
        (Array.isArray(urls) ? urls.slice(0, MAX_IMAGE_THUMBS) : []).map(async (url) => {
          try {
            const resp = await fetchRemoteImage(String(url))
            if (!resp || !resp.ok) return null
            const buf = await readBodyCapped(resp, MAX_REMOTE_IMAGE_BYTES)
            if (!thumbSourceFits(buf)) return null
            const image = nativeImage.createFromBuffer(Buffer.from(buf))
            const { width, height } = image.getSize()
            if (!width || !height) return null
            const scale = Math.min(1, IMAGE_THUMB_PX / Math.max(width, height))
            const thumb = image.resize({
              width: Math.max(1, Math.round(width * scale)),
              height: Math.max(1, Math.round(height * scale)),
              quality: 'good',
            })
            return { base64: thumb.toJPEG(75).toString('base64'), mime: 'image/jpeg' }
          } catch {
            return null
          }
        }),
      ),
  )
  const pageSpecOf = async (
    specJson: string,
    style: unknown,
    size: ReturnType<typeof validSlideSize>,
  ): Promise<ReturnType<typeof parsePageSpecObject>> => {
    const canvas = size ? canvasForSlideSize(size) : undefined
    const found = extractPageSpecJson(specJson)
    if (!found.ok) return found
    // A deck style written as data: its names on the page become values first.
    const deckStyle = typeof style === 'string' ? parseDeckStyle(style) : undefined
    const styled = applyDeckStyle(found.value, deckStyle?.ok ? deckStyle.style : undefined)
    const page = await expandPageLayout(styled, {
      fontMetrics: getFontMetrics(),
      ...(canvas ? { canvasW: canvas.w, canvasH: canvas.h } : {}),
      ...(size ? { slideSize: size } : {}),
    })
    return parsePageSpecObject(page, canvas?.w, canvas?.h)
  }
  // ── Single-page generation: a JSON slide spec written by the renderer's LLM call is built
  // directly into a one-slide pptx with pptx-engine primitives. Returns a marker that
  // slides:land-generated-pages redeems for the bytes.
  ipcMain.handle(
    'slides:local-page-generate',
    async (
      _e,
      op: { specJson: string; size?: unknown; style?: unknown; imageAlternates?: unknown },
    ): Promise<LocalPageResult> => {
      const size = validSlideSize(op?.size)
      const alternates = readPictureAlternates(op?.imageAlternates)
      const canvas = size ? canvasForSlideSize(size) : undefined
      try {
        const parsed = await pageSpecOf(String(op?.specJson ?? ''), op?.style, size)
        if (!parsed.ok) return { ok: false, error: parsed.error }
        const started = Date.now()
        const { bytes, imageFailures } = await buildPagePptx(
          parsed.spec,
          {
            fontMetrics: getFontMetrics(),
            fetchImage: (picture) =>
              loadWithAlternates(picture, alternates, async (url) => {
                const resp = await fetchRemoteImage(url)
                if (!resp || !resp.ok) return null
                const buf = await readBodyCapped(resp, MAX_REMOTE_IMAGE_BYTES)
                const mime = sniffImageMime(buf) ?? resp.headers.get('content-type') ?? ''
                // a 200 that carries a block page is a refused download
                if (!buf.length || !/^image\//i.test(mime)) return null
                const ext = /png/.test(mime)
                  ? 'png'
                  : /gif/.test(mime)
                    ? 'gif'
                    : /webp/.test(mime)
                      ? 'webp'
                      : /bmp/.test(mime)
                        ? 'bmp'
                        : 'jpg'
                return { bytes: buf, ext }
              }),
            imageDims: (bytes) => {
              try {
                const s = nativeImage.createFromBuffer(Buffer.from(bytes)).getSize()
                return s.width > 0 && s.height > 0 ? s : null
              } catch {
                return null
              }
            },
          },
          canvas?.w,
          size,
        )
        console.log(
          `[local-slide] page generated: bytes=${bytes.length} imageFails=${imageFailures.length} ms=${Date.now() - started}`,
        )
        const dir = join(app.getPath('temp'), 'genoffice-local-pages')
        mkdirSync(dir, { recursive: true })
        const path = join(dir, `${randomUUID()}.pptx`)
        await writeFile(path, bytes)
        issuedGeneratedPages.add(path)
        // A page that cannot be measured still lands; the review only feeds the repair round.
        const review = await reviewBuiltPage(bytes, parsed.spec, {
          metrics: getFontMetrics(),
          names: parsed.names,
        }).catch(() => ({ issues: [], notes: [] }))
        const issues = pageRepairIssues(parsed.warnings, review)
        return {
          ok: true,
          marker: GENERATED_PAGE_PREFIX + path,
          ...(imageFailures.length ? { imageFailures } : {}),
          ...(issues.length ? { issues, notes: review.notes } : {}),
          ...(pagePatchFirst(parsed.warnings, review) ? { patchFirst: true } : {}),
        }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  // What a page spec still arriving already draws. Display only: nothing is kept or landed.
  ipcMain.handle(
    'slides:local-page-draft',
    async (
      _e,
      op: { partial: string; have: number; fitWidthPx: number; size?: unknown; style?: unknown },
    ): Promise<{ slide: RenderSlide; elements: number } | null> => {
      const draft = draftPageSpecJson(String(op?.partial ?? ''))
      const fitWidthPx = Number(op?.fitWidthPx)
      if (!draft || draft.elements <= Number(op?.have) || !(fitWidthPx > 0)) return null
      try {
        const size = validSlideSize(op.size)
        const parsed = await pageSpecOf(draft.json, op.style, size)
        if (!parsed.ok) return null
        const { bytes } = await buildPagePptx(
          withPicturePlaces(parsed.spec),
          { fontMetrics: getFontMetrics(), fetchImage: async () => null },
          size ? canvasForSlideSize(size).w : undefined,
          size,
        )
        const opened = await openPptx(bytes)
        const slide = opened.deck.slides[0]
        if (!slide) return null
        promoteSlideBackground(slide, opened.deck.size)
        autofitGeneratedTextBoxes(slide)
        return {
          slide: buildRenderSlide(slide, opened.deck.size, {
            fitWidthPx,
            metrics: getFontMetrics(),
          }),
          elements: draft.elements,
        }
      } catch {
        return null
      }
    },
  )

  ipcMain.handle(
    'slides:land-generated-pages',
    async (
      e,
      pageMarkers: string[],
      fitWidthPx: number,
      mode?: 'replace' | 'append' | 'replace_at' | 'insert_at',
      atIndex?: number,
      deckName?: string,
    ): Promise<
      | (OpenResult & {
          appendedFrom?: number
          replacedIndex?: number
          insertedIndex?: number
          fallbackReason?: string
          imageFailures?: { page: number; url: string }[]
        })
      | { error: string }
    > => {
      // Every page arrives as a marker (genpptx:<path> written by
      // slides:local-page-generate, pointing at a one-slide pptx temp file); this handler only
      // reads and lands the bytes.
      // replace: assemble the whole batch into one multi-page pptx as the new deck base.
      // append/replace_at/insert_at: land the extracted pages as insertSlidePptx ops
      // (earlier pages are untouched; landing shows up in the op journal like any edit).
      const readCloudPage = async (marker: string): Promise<{ bytes: Uint8Array }> => {
        if (!marker.startsWith(GENERATED_PAGE_PREFIX))
          throw new Error('expected a generated page marker')
        const path = marker.slice(GENERATED_PAGE_PREFIX.length)
        if (!issuedGeneratedPages.has(path)) throw new Error('unknown generated page marker')
        return { bytes: new Uint8Array(await readFile(path)) }
      }
      const assembleDeck = async (): Promise<{ bytes: Uint8Array }> => {
        const perPage = await Promise.all(pageMarkers.map(readCloudPage))
        const base = await openPptx(perPage[0]!.bytes)
        for (const one of perPage.slice(1)) await mergeSlideFromPptx(base, one.bytes)
        for (const s of base.deck.slides) {
          promoteSlideBackground(s, base.deck.size)
          autofitGeneratedTextBoxes(s)
        }
        return { bytes: await savePptx(base) }
      }

      try {
        // Append: extract only the "new pages" and land them into the existing in-memory
        // deck as one per_op transaction. Already-landed pages stay untouched
        // (O(N) rather than O(N²)); no dependency on stored PageVisualData.
        if (mode === 'append') {
          const existing = sessions.get(e.sender.id)
          if (!existing) {
            return { error: tm('errNoDeckAppend') }
          }
          const opened = existing.opened
          const beforeCount = opened.deck.slides.length
          // Push an undo snapshot: appending is an ordinary edit, ⌘Z should return to the
          // pre-append state (previously the undoStack was simply cleared, making all of the
          // user's prior manual edits non-undoable — inconsistent with replace_at behavior)
          // Extract every page first (pure reads), then land them as insertSlidePptx ops so
          // the journal and undo see generation like any other edit.
          const sources: MergeSlideSource[] = []
          let lastErr: string | undefined
          for (const marker of pageMarkers) {
            try {
              const one = await readCloudPage(marker)
              const source = await extractMergeSlideSource(one.bytes)
              if (source) sources.push(source)
              else lastErr = tm('errMergeFailed')
            } catch (pageErr) {
              lastErr = pageErr instanceof Error ? pageErr.message : String(pageErr)
            }
          }
          let merged = 0
          if (sources.length > 0) {
            pushHistory(existing)
            const r = journaledTxn(existing, 'generate', {
              isolation: 'per_op',
              ops: sources.map((source) => ({ op: 'insertSlidePptx', source })),
            })
            merged = r.records?.length ?? 0
            if (merged === 0) existing.undoStack.pop() // Nothing happened, pop the just-pushed snapshot
            if (!lastErr) lastErr = r.failures?.[0]?.error
          }
          if (merged === 0) {
            return { error: tm('errAppendFailed', { reason: lastErr ?? tm('errUnknown') }) }
          }
          existing.fitWidthPx = fitWidthPx
          // Save the draft: persist the current complete deck
          const bytes = await savePptx(opened)
          await saveDraftAfterGenerate(e.sender, existing, bytes, 'append', deckName)
          // Draft now matches memory: reopen from the output bytes to clear dirty (same as
          // slides:save) — otherwise pure AI generation (per-page append merges mark
          // structureDirty) would trigger the close confirmation even without edits
          if (existing.path) {
            existing.opened = await openPptx(bytes)
            existing.metaDirty = false
          }
          return {
            path: existing.path,
            slides: buildAllRenderSlides(existing.opened, fitWidthPx),
            size: { cx: existing.opened.deck.size.cx, cy: existing.opened.deck.size.cy },
            defaultFont: deckDefaultFont(existing.opened),
            appendedFrom: beforeCount,
            ...(lastErr && merged < pageMarkers.length
              ? { fallbackReason: tm('errPartialAppend', { reason: lastErr }) }
              : {}),
          }
        }

        // Redo one page in place: the insertSlidePptx op merges the extracted page at the
        // end, moves it to atIndex and drops the displaced old page — one atomic txn, one
        // undo snapshot, so ⌘Z rolls back to the old page.
        if (mode === 'replace_at') {
          const existing = sessions.get(e.sender.id)
          if (!existing) {
            return { error: tm('errNoDeckReplace') }
          }
          const opened = existing.opened
          const total = opened.deck.slides.length
          if (atIndex == null || !Number.isInteger(atIndex) || atIndex < 0 || atIndex >= total) {
            return { error: tm('errIndexRange', { max: total - 1 }) }
          }
          const marker = pageMarkers[0]
          if (!marker || pageMarkers.length !== 1) {
            return { error: tm('errReplaceNeedsOne') }
          }
          const one = await readCloudPage(marker)
          const source = await extractMergeSlideSource(one.bytes)
          if (!source) {
            return { error: tm('errMergeFailed') }
          }
          pushHistory(existing)
          const r = journaledTxn(existing, 'generate', {
            ops: [{ op: 'insertSlidePptx', source, at: atIndex, replace: true }],
          })
          if (!r.applied) {
            existing.undoStack.pop() // The executor already restored the deck
            return { error: r.failures?.[0]?.error ?? tm('errReplaceFailed') }
          }
          existing.fitWidthPx = fitWidthPx
          const bytes = await savePptx(opened)
          await saveDraftAfterGenerate(e.sender, existing, bytes, 'append', deckName)
          if (existing.path) {
            existing.opened = await openPptx(bytes)
            existing.metaDirty = false
          }
          return {
            path: existing.path,
            slides: buildAllRenderSlides(existing.opened, fitWidthPx),
            size: { cx: existing.opened.deck.size.cx, cy: existing.opened.deck.size.cy },
            defaultFont: deckDefaultFont(existing.opened),
            replacedIndex: atIndex,
          }
        }

        // Insert one page at atIndex (later pages shift back): used to regenerate a failed middle
        // page from generate_deck and put it back in place. Same op as replace_at but without
        // dropping an old page; atIndex=total lands at the end without a move.
        if (mode === 'insert_at') {
          const existing = sessions.get(e.sender.id)
          if (!existing) {
            return { error: tm('errNoDeckInsert') }
          }
          const opened = existing.opened
          const total = opened.deck.slides.length
          if (atIndex == null || !Number.isInteger(atIndex) || atIndex < 0 || atIndex > total) {
            return { error: tm('errIndexRange', { max: total }) }
          }
          const marker = pageMarkers[0]
          if (!marker || pageMarkers.length !== 1) {
            return { error: tm('errInsertNeedsOne') }
          }
          const one = await readCloudPage(marker)
          const source = await extractMergeSlideSource(one.bytes)
          if (!source) {
            return { error: tm('errMergeFailed') }
          }
          pushHistory(existing)
          const r = journaledTxn(existing, 'generate', {
            ops: [{ op: 'insertSlidePptx', source, at: atIndex }],
          })
          if (!r.applied) {
            existing.undoStack.pop() // The executor already restored the deck
            return { error: r.failures?.[0]?.error ?? tm('errInsertFailed') }
          }
          existing.fitWidthPx = fitWidthPx
          const bytes = await savePptx(opened)
          await saveDraftAfterGenerate(e.sender, existing, bytes, 'append', deckName)
          if (existing.path) {
            existing.opened = await openPptx(bytes)
            existing.metaDirty = false
          }
          return {
            path: existing.path,
            slides: buildAllRenderSlides(existing.opened, fitWidthPx),
            size: { cx: existing.opened.deck.size.cx, cy: existing.opened.deck.size.cy },
            defaultFont: deckDefaultFont(existing.opened),
            insertedIndex: atIndex,
          }
        }

        // replace mode: assemble the whole batch into one multi-page pptx as the new deck base.
        const { bytes } = await assembleDeck()
        const opened = await openPptx(bytes)
        const replaceSession: Session = {
          path: '',
          opened,
          fitWidthPx,
          undoStack: [],
          redoStack: [],
        }
        const old = sessions.get(e.sender.id)
        carryHistoryForReplacement(old, replaceSession)
        sessions.set(e.sender.id, replaceSession)
        // Re-point windows that shared the old session, or they diverge onto a dead deck
        if (old) for (const id of attachedIds(old)) sessions.set(id, replaceSession)
        // Save the draft: await completion so the real path is returned; on failure degrade silently (session.path stays '')
        await saveDraftAfterGenerate(e.sender, replaceSession, bytes, 'replace', deckName)
        scheduleDeckBroadcast(replaceSession)
        return {
          path: replaceSession.path,
          slides: buildAllRenderSlides(opened, fitWidthPx),
          size: { cx: opened.deck.size.cx, cy: opened.deck.size.cy },
          defaultFont: deckDefaultFont(opened),
        }
      } catch (err) {
        return { error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    'slides:new-blank',
    async (e, fitWidthPx: number, size?: unknown, grid?: unknown): Promise<OpenResult> => {
      const opened = await openPptx(await createBlankPptx())
      // the renderer's saved default size; anything a .pptx cannot store keeps the template
      const side = (v: unknown): v is number =>
        typeof v === 'number' && Number.isInteger(v) && v >= 914400 && v <= 51206400
      const s = size as { cx?: unknown; cy?: unknown } | undefined
      if (s && side(s.cx) && side(s.cy)) setSlideSize(opened, s.cx, s.cy)
      // the renderer's saved Grid and Guides default; written before the session exists, so the deck opens clean
      const g = grid as { snapToGrid?: unknown; gridSpacingEmu?: unknown } | undefined
      if (g && typeof g.snapToGrid === 'boolean' && typeof g.gridSpacingEmu === 'number') {
        setViewSettings(opened, { snapToGrid: g.snapToGrid, gridSpacing: g.gridSpacingEmu })
      }
      sessions.set(e.sender.id, { path: '', opened, fitWidthPx, undoStack: [], redoStack: [] })
      scheduleHistoryNotify(sessions.get(e.sender.id)!)
      return {
        path: '',
        slides: buildAllRenderSlides(opened, fitWidthPx),
        size: { cx: opened.deck.size.cx, cy: opened.deck.size.cy },
        defaultFont: deckDefaultFont(opened),
      }
    },
  )

  ipcMain.handle('slides:add-element', (e, op: AddElementOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const paragraphs: Paragraph[] | undefined = op.paragraphs?.length
      ? (op.paragraphs as Paragraph[])
      : op.text
        ? op.text.split('\n').map((line) => ({ runs: [{ text: line }] }))
        : undefined
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addElement',
          target: { slide: op.slideIndex },
          kind: op.kind,
          offset: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
          ...(paragraphs ? { paragraphs } : {}),
          ...(op.fillColor ? { fill: op.fillColor } : {}),
          ...(op.stroke
            ? {
                stroke: {
                  color: op.stroke.color,
                  widthEmu: Math.round(op.stroke.widthPt * EMU_PER_PT),
                },
              }
            : {}),
          ...(op.bodyPr ? { bodyPr: op.bodyPr } : {}),
        },
      ],
    })
    if (!r) return null
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: r.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:insert-equation', (e, op: InsertEquationOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const scale = op.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'insertEquation',
          target: { slide: op.slideIndex },
          latex: op.latex,
          box: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
        },
      ],
    })
    if (!r) return null
    const sourceId = r.records![0]!.created![0]!
    // PowerPoint fits the box to the equation and leaves it centred where the box was asked for
    let rebuilt = applyAutofitResize(
      session,
      op.slideIndex,
      sourceId,
      rebuildSlide(session, op.slideIndex),
    )
    const el = findEl(session.opened.deck.slides[op.slideIndex]!, sourceId)
    if (el) {
      const o = el.transform.offset
      const x = Math.round(toEmu(op.xPx + op.wPx / 2) - o.cx / 2)
      const y = Math.round(toEmu(op.yPx + op.hPx / 2) - o.cy / 2)
      el.transform = { ...el.transform, offset: { ...o, x, y } }
      el.dirtyTransform = true
      rebuilt = rebuildSlide(session, op.slideIndex)
    }
    return rebuilt ? { slide: rebuilt, sourceId } : null
  })

  ipcMain.handle(
    'slides:equation-latex',
    (e, slideIndex: number, sourceId: string, para: number, run: number, where?: EquationPlace) => {
      const slide = sessions.get(e.sender.id)?.opened.deck.slides[slideIndex]
      if (!slide) return null
      let text: TextBody | undefined
      if (where?.cell) {
        const table = slide.elements.find((el) => matchesElementRef(el, sourceId))
        if (table?.type === 'table')
          text = (table as TableElement).rows[where.cell.row]?.[where.cell.col]?.text
      } else if (where?.groupId) {
        const member = findGroupMember(slide, where.groupId, sourceId)?.chain.at(-1)
        text = (member as TextElement | undefined)?.text
      } else text = findEl(slide, sourceId)?.text
      const found = text?.paragraphs[para]?.runs[run]
      return found?.rawXml ? equationLatex(found) : null
    },
  )

  // Shim over the canonical op (see @genoffice/pptx-ops): the op owns validation/mutation/journal;
  // the shim keeps session lookup, undo bookkeeping, and RenderSlide rebuilding.
  ipcMain.handle('slides:delete-element', (e, op: DeleteElementOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    pushHistory(session)
    const r = journaledTxn(session, 'edit', {
      ops: [{ op: 'deleteElement', target: { slide: op.slideIndex, el: op.sourceId } }],
    })
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  // Whole-selection delete as one undo step. per_op mirrors the old per-element
  // loop: an id that already vanished is skipped instead of aborting the rest.
  ipcMain.handle('slides:delete-elements', (e, op: DeleteElementsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !op.sourceIds.length) return null
    const r = sessionTxn(
      session,
      op.groupId
        ? {
            // one op: a group left with one member is dissolved once every member is gone
            ops: [
              {
                op: 'deleteElement' as const,
                target: { slide: op.slideIndex },
                group: op.groupId,
                els: op.sourceIds,
              },
            ],
          }
        : {
            isolation: 'per_op',
            ops: op.sourceIds.map((id) => ({
              op: 'deleteElement' as const,
              target: { slide: op.slideIndex, el: id },
            })),
          },
    )
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  // Shim over the canonical setStroke op: pt→EMU/angle conversion is surface translation
  // and stays here; validation/mutation/journal live in the op.
  ipcMain.handle('slides:edit-stroke', (e, op: EditStrokeOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const patch = op.stroke
      ? {
          color: op.stroke.color,
          widthEmu: Math.round(op.stroke.widthPt * EMU_PER_PT),
          ...(op.stroke.dash ? { dash: op.stroke.dash } : {}),
          ...(op.stroke.cap ? { cap: op.stroke.cap } : {}),
          ...(op.stroke.join ? { join: op.stroke.join } : {}),
          ...(op.stroke.compound ? { compound: op.stroke.compound } : {}),
          ...(op.stroke.gradient
            ? {
                gradient: {
                  stops: op.stroke.gradient.stops,
                  angle: Math.round(op.stroke.gradient.angleDeg * 60000),
                },
              }
            : {}),
        }
      : null
    if (!op.sameStep) pushHistory(session)
    const r = journaledTxn(session, 'edit', {
      ops: [
        {
          op: 'setStroke',
          target: { slide: op.slideIndex, el: op.sourceId },
          stroke: patch,
          ...(op.groupId ? { group: op.groupId } : {}),
          ...(op.smartArtNode ? { node: op.smartArtNode } : {}),
        },
      ],
    })
    if (!r.applied) {
      if (!op.sameStep) session.undoStack.pop()
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  // Mirror elements across their own axis: flipH/flipV is the only way to
  // point an arrow the other way — rotation cannot express a single-axis mirror
  ipcMain.handle('slides:flip-elements', (e, op: FlipElementOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'flipElements',
          target: { slide: op.slideIndex },
          els: op.sourceIds,
          axis: op.axis,
          ...(op.groupId ? { group: op.groupId } : {}),
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  const srcRectOps = (
    session: Session,
    slideIndex: number,
    fitWidthPx: number | undefined,
    items: EditPictureSrcRectsOp['items'],
  ): TxnRequest['ops'] => {
    const scale = fitWidthPx ? fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96) : 0
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    return items.flatMap((item): TxnRequest['ops'] => {
      const target = { slide: slideIndex, el: item.sourceId }
      const box =
        item.boxPx && scale
          ? {
              x: toEmu(item.boxPx.x),
              y: toEmu(item.boxPx.y),
              cx: toEmu(item.boxPx.w),
              cy: toEmu(item.boxPx.h),
            }
          : null
      if (!item.groupId) {
        return [{ op: 'setPictureSrcRect', target, srcRect: item.srcRect, ...(box ? { box } : {}) }]
      }
      // a member: crop and frame go into its own bytes inside the group, the frame in its own axes
      return [
        {
          op: 'setPictureSrcRect',
          target,
          group: item.groupId,
          srcRect: item.srcRect,
          ...(item.frame ? { frame: item.frame } : {}),
        },
      ]
    })
  }

  ipcMain.handle('slides:edit-picture-src-rect', (e, op: EditPictureSrcRectOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: srcRectOps(session, op.slideIndex, op.fitWidthPx, [op]),
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:edit-picture-src-rects', (e, op: EditPictureSrcRectsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !Array.isArray(op.items) || op.items.length === 0) return null
    const r = sessionTxn(session, {
      ops: srcRectOps(session, op.slideIndex, op.fitWidthPx, op.items),
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:group-elements', (e, op: GroupElementsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [{ op: 'groupElements', target: { slide: op.slideIndex }, els: op.sourceIds }],
    })
    if (!r) return null
    const renderSlide = rebuildSlide(session, op.slideIndex)
    return renderSlide ? { slide: renderSlide, groupId: r.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:ungroup-element', (e, op: UngroupElementOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [{ op: 'ungroupElement', target: { slide: op.slideIndex, el: op.sourceId } }],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  // Shim over the canonical setBackground op (one slide per op; apply-to-all fans out;
  // the full-bleed backdrop repaint lives in the op). File dialogs stay here.
  ipcMain.handle('slides:edit-background', async (e, op: EditBackgroundOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slides = session.opened.deck.slides
    const before = slides.map((s) => s.path)
    const targets = op.slideIndex === -1 ? slides : [slides[op.slideIndex]].filter(Boolean)
    if (targets.length === 0) return null

    if (op.kind === 'image') {
      let source: { bytes: Uint8Array; ext: string } | { mediaPath: string }
      if (op.pick !== false) {
        const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
          title: tm('dlgInsertImage'),
          properties: ['openFile' as const],
          filters: [
            {
              name: tm('filterImages'),
              extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'],
            },
          ],
        })
        if (r.canceled || !r.filePaths[0]) return null
        const bytes = await readFile(r.filePaths[0])
        source = {
          bytes: new Uint8Array(bytes),
          ext: r.filePaths[0].split('.').pop()!.toLowerCase(),
        }
      } else {
        // Reuse an already-landed background image (mode change / apply-to-all)
        const src = slides[op.sourceSlideIndex ?? op.slideIndex]
        if (src?.background?.type !== 'image') return null
        source = { mediaPath: src.background.mediaRef }
      }
      pushHistory(session)
      // The picked bytes land as one media part; further slides only add a rel to it
      // (each op reports the landed media path, threaded into the next op's source)
      let landed: string | null = null
      for (const [i, s] of slides.entries()) {
        if (!targets.includes(s)) continue
        const r = journaledTxn(session, 'edit', {
          ops: [
            {
              op: 'setBackground',
              target: { slide: i },
              kind: 'image',
              source: landed ? { mediaPath: landed } : source,
              tile: op.mode === 'tile',
            },
          ],
        })
        if (r.applied) {
          const used = (r.records![0]!.after as { mediaPath?: string } | undefined)?.mediaPath
          if (used) landed = used
        }
      }
      if (!landed) {
        session.undoStack.pop()
        return null
      }
    } else {
      const common: Record<string, unknown> =
        op.kind === 'solid'
          ? { kind: 'solid', color: op.color }
          : op.kind === 'gradient'
            ? {
                kind: 'gradient',
                from: op.from,
                to: op.to,
                ...(op.angleDeg !== undefined ? { angleDeg: op.angleDeg } : {}),
                ...(op.radial ? { radial: true } : {}),
              }
            : op.kind === 'reset'
              ? { kind: 'reset' }
              : { kind: 'graphics', hidden: op.hidden }
      pushHistory(session)
      const r = journaledTxn(session, 'edit', {
        ops: slides
          .map((s, i) => ({ s, i }))
          .filter(({ s }) => targets.includes(s))
          .map(({ i }) => ({ op: 'setBackground', target: { slide: i }, ...common })),
      })
      if (!r.applied) {
        session.undoStack.pop()
        return null
      }
    }
    session.fitWidthPx = op.fitWidthPx
    return buildSlideUpdate(
      session,
      before,
      targets.map((s) => slides.indexOf(s)),
    )
  })

  ipcMain.handle('slides:edit-image-fill', async (e, op: EditFillImageOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide || op.targets.length === 0) return null
    let bytes: Uint8Array
    let ext: string
    if (op.source) {
      // bundled texture preset: bytes shipped inline, no picker
      bytes = new Uint8Array(Buffer.from(op.source.base64, 'base64'))
      ext = op.source.ext.toLowerCase()
    } else {
      const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
        title: tm('dlgInsertImage'),
        properties: ['openFile' as const],
        filters: [
          {
            name: tm('filterImages'),
            extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'],
          },
        ],
      })
      if (r.canceled || !r.filePaths[0]) return null
      bytes = new Uint8Array(await readFile(r.filePaths[0]))
      ext = r.filePaths[0].split('.').pop()!.toLowerCase()
    }
    pushHistory(session)
    // The picked bytes land as one media part; further targets only add rels to it
    // (each op reports the landed media path, threaded into the next op's source)
    let landed: string | null = null
    let applied = 0
    for (const target of op.targets) {
      const r = journaledTxn(session, 'edit', {
        ops: [
          {
            op: 'setImageFill',
            target: { slide: op.slideIndex, el: target.sourceId },
            source: landed ? { mediaPath: landed } : { bytes, ext },
            tile: op.mode === 'tile',
            ...(target.groupId ? { group: target.groupId } : {}),
          },
        ],
      })
      if (r.applied) {
        applied += 1
        const used = (r.records![0]!.after as { mediaPath?: string } | undefined)?.mediaPath
        if (used) landed = used
      }
    }
    if (!applied) {
      session.undoStack.pop()
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  // Replace picture: the renderer swaps the bytes in place through replacePictureBytes
  ipcMain.handle('slides:pick-picture-file', async () => {
    const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
      title: tm('dlgReplacePicture'),
      properties: ['openFile' as const],
      filters: [
        {
          name: tm('filterImages'),
          extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'],
        },
      ],
    })
    if (r.canceled || !r.filePaths[0]) return null
    const filePath = r.filePaths[0]
    return {
      base64: (await readFile(filePath)).toString('base64'),
      ext: filePath.split('.').pop()!.toLowerCase(),
    }
  })
  ipcMain.handle('slides:insert-image', async (e, slideIndex: number, fitWidthPx: number) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[slideIndex]
    if (!slide) return null
    const parent = dialogParent()
    const options = {
      title: tm('dlgInsertImage'),
      properties: ['openFile' as const],
      filters: [
        {
          name: tm('filterImages'),
          extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'tif', 'tiff'],
        },
      ],
    }
    const r = await showOpenDialogWithMemory(dialog, parent, options)
    if (r.canceled || !r.filePaths[0]) return null
    const filePath = r.filePaths[0]
    const bytes = await readFile(filePath)
    const ext = filePath.split('.').pop()!.toLowerCase()

    const deckSize = session.opened.deck.size
    let natural: { width: number; height: number } | null = null
    if (ext === 'tif' || ext === 'tiff') {
      const decoded = tiffToPng(new Uint8Array(bytes))
      if (decoded) natural = { width: decoded.width, height: decoded.height }
    } else {
      const img = nativeImage.createFromPath(filePath)
      if (!img.isEmpty()) natural = img.getSize()
    }
    const offset = pictureFrame(
      { width: deckSize.cx, height: deckSize.cy },
      natural,
      imageDpiFromBytes(new Uint8Array(bytes)),
      DEFAULT_PICTURE_DPI,
    )

    const txn = sessionTxn(session, {
      ops: [
        {
          op: 'addPicture',
          target: { slide: slideIndex },
          bytes: new Uint8Array(bytes),
          ext,
          offset,
        },
      ],
    })
    if (!txn) return { error: 'unsupported' as const, ext }
    session.fitWidthPx = fitWidthPx
    const rebuilt = rebuildSlide(session, slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: txn.records![0]!.created![0]! } : null
  })

  // Shim over the canonical setFill op: gradient normalization is surface translation
  // and stays here; validation/mutation/journal live in the op.
  ipcMain.handle('slides:edit-fill', (e, op: EditFillOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const fill =
      typeof op.fill === 'string'
        ? op.fill
        : 'scheme' in op.fill
          ? { scheme: op.fill.scheme, lumMod: op.fill.lumMod, lumOff: op.fill.lumOff }
          : {
              stops: gradientStops(op.fill.gradient),
              ...((pk) =>
                pk
                  ? {
                      path: pk,
                      ...((ft) => (ft ? { fillTo: ft } : {}))(gradientFillTo(op.fill.gradient)),
                    }
                  : { angle: Math.round((op.fill.gradient.angleDeg ?? 0) * 60000) })(
                gradientPathKind(op.fill.gradient),
              ),
            }
    if (!op.sameStep) pushHistory(session)
    const r = journaledTxn(session, 'edit', {
      ops: [
        {
          op: 'setFill',
          target: { slide: op.slideIndex, el: op.sourceId },
          fill,
          ...(op.groupId ? { group: op.groupId } : {}),
          ...(op.smartArtNode ? { node: op.smartArtNode } : {}),
        },
      ],
    })
    if (!r.applied) {
      if (!op.sameStep) session.undoStack.pop()
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle('slides:add-slide', (e, op: AddSlideOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'duplicateSlide',
          target: { slide: op.sourceIndex },
          ...(op.clearText ? { clearText: true } : {}),
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      index: op.sourceIndex + 1,
    }
  })

  // App-wide, so a slide copied in one tab can be pasted into another deck.
  ipcMain.handle('slides:copy-slides', (e, op: CopySlidesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !op.slideIndexes.length) return false
    const bundles: SlideBundle[] = []
    for (const i of op.slideIndexes) {
      const bundle = copySlide(session.opened, i)
      if (!bundle) return false
      bundles.push(bundle)
    }
    const pngs = op.pngs?.length === bundles.length ? op.pngs : undefined
    slideClipboard = { bundles, ...(pngs ? { pngs } : {}) }
    // Marker so plain ⌘V knows the latest copy was a slide (element copies / external copies overwrite it)
    clipboard.writeBuffer('io.genoffice.slides.slide', Buffer.from('1'))
    return true
  })

  ipcMain.handle('slides:has-slide-clipboard', () => slideClipboard !== null)

  // Several copied slides paste in order; 'picture' mode stacks every bitmap on the anchor slide.
  const performSlidePaste = (
    session: Session,
    op: PasteSlideOp,
    before = session.opened.deck.slides.map((s) => s.path),
    restored: number[] = [],
    clip = slideClipboard,
  ): PasteSlideResult | null => {
    if (!clip) return null
    const picture = op.mode === 'picture'
    const { bundles, pngs } = clip
    if (picture && !pngs) return null
    const r = journaledTxn(session, 'edit', {
      ops: bundles.map((bundle, j) => ({
        op: 'pasteSlide',
        afterIndex: picture ? op.afterIndex : op.afterIndex + j,
        mode: op.mode,
        ...(picture ? { png: pngs![j] } : { bundle }),
      })),
    })
    if (!r.applied) return null
    const rec = r.records![0]!
    session.fitWidthPx = op.fitWidthPx
    // Pasted slides are parsed fresh, so no element dirty flag is set: flag the
    // session here or the paste is invisible to the close guard and autosave.
    // repaste-slide re-runs this after restoring a snapshot that cleared the flag.
    markMetaDirty(session)
    const created = r.records!.flatMap((x) => x.created ?? [])
    const index = (rec.after as { index: number }).index
    return {
      ...buildSlideUpdate(session, before, [
        ...restored,
        ...Array.from({ length: picture ? 1 : bundles.length }, (_, j) => index + j),
      ]),
      index,
      count: picture ? 0 : bundles.length,
      ...(created.length ? { sourceIds: created } : {}),
    }
  }

  // Reuse Slides: a second deck opened only to be copied from, one per window
  ipcMain.handle(
    'slides:reuse-pick',
    async (e, fitWidthPx: number): Promise<ReuseSource | null> => {
      const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
        properties: ['openFile' as const],
        filters: [{ name: 'PowerPoint', extensions: ['pptx'] }],
      })
      const path = r.filePaths[0]
      if (r.canceled || !path) return null
      try {
        const opened = await openPptx(new Uint8Array(await readFile(path)))
        // closed while the file loaded: nothing is left to drop the source later
        if (e.sender.isDestroyed()) return null
        // a deck without slides is nothing to reuse: the source a pane already shows stays loaded
        if (opened.deck.slides.length === 0) return { path, slides: [] }
        if (!reuseCleanup.has(e.sender)) {
          reuseCleanup.add(e.sender)
          const id = e.sender.id
          e.sender.once('destroyed', () => reuseSources.delete(id))
        }
        reuseSources.set(e.sender.id, opened)
        return { path, slides: buildAllRenderSlides(opened, fitWidthPx) }
      } catch {
        return { path, slides: [] }
      }
    },
  )

  ipcMain.handle('slides:reuse-close', (e) => {
    reuseSources.delete(e.sender.id)
  })

  ipcMain.handle('slides:reuse-insert', (e, op: ReuseInsertOp) => {
    const session = sessions.get(e.sender.id)
    const source = reuseSources.get(e.sender.id)
    if (!session || !source) return null
    const bundles: SlideBundle[] = []
    for (const i of op.slideIndexes) {
      const bundle = copySlide(source, i)
      if (!bundle) return null
      bundles.push(bundle)
    }
    if (bundles.length === 0) return null
    pushHistory(session)
    const r = performSlidePaste(
      session,
      {
        afterIndex: op.afterIndex,
        fitWidthPx: op.fitWidthPx,
        mode: op.keepSource ? 'source' : 'theme',
      },
      undefined,
      undefined,
      { bundles },
    )
    if (!r) session.undoStack.pop()
    return r
  })

  // Slides from an outline file: one title-and-content slide per top-level line
  ipcMain.handle(
    'slides:import-outline',
    async (e, op: ImportOutlineOp): Promise<ImportOutlineResult | null> => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
        properties: ['openFile' as const],
        filters: [{ name: tm('filterSupported'), extensions: [...OUTLINE_EXTENSIONS] }],
      })
      const path = r.filePaths[0]
      if (r.canceled || !path) return null
      const ext = extname(path).slice(1).toLowerCase()
      // the picker's "all files" lets anything through: only what has a reader is read
      if (!(OUTLINE_EXTENSIONS as readonly string[]).includes(ext)) return { error: 'unreadable' }
      let outline: OutlineSlide[]
      try {
        if ((await stat(path)).size > MAX_OUTLINE_BYTES) return { error: 'unreadable' }
        const raw = await readFile(path)
        const text =
          ext === 'docx'
            ? await docxToText(new Uint8Array(raw))
            : raw.toString(ext === 'rtf' ? 'latin1' : 'utf8')
        outline = parseOutline(text, outlineKindFor(ext))
      } catch {
        return { error: 'unreadable' }
      }
      // the window may have closed, or opened another deck, while the file was picked and read
      if (e.sender.isDestroyed() || sessions.get(e.sender.id) !== session) return null
      if (outline.length === 0) return { error: 'empty' }
      const before = session.opened.deck.slides.map((s) => s.path)
      const first = Math.min(Math.max(op.afterIndex, 0), before.length - 1) + 1
      pushHistory(session)
      const done = insertOutlineSlides(
        session.opened,
        first,
        outline,
        (ops) => journaledTxn(session, 'edit', { ops }).applied,
      )
      if (done !== 'ok') {
        const snap = session.undoStack.pop()
        if (snap) restoreSnapshot(session, snap)
        return { error: 'unreadable' }
      }
      session.fitWidthPx = op.fitWidthPx
      markMetaDirty(session)
      return {
        ...buildSlideUpdate(
          session,
          before,
          outline.map((_, j) => first + j),
        ),
        index: first,
        count: outline.length,
      }
    },
  )

  ipcMain.handle('slides:paste-slide', (e, op: PasteSlideOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !slideClipboard) return null
    pushHistory(session)
    const r = performSlidePaste(session, op)
    if (!r) {
      session.undoStack.pop()
      return null
    }
    lastSlidePaste.set(e.sender.id, {
      afterIndex: op.afterIndex,
      undoLen: session.undoStack.length,
      changed: op.mode === 'picture' ? [r.index] : [],
    })
    return r
  })

  // Paste-options floater: undo the just-completed paste and redo it with another
  // mode. Refused when anything (edits, ⌘Z) touched the deck in between.
  ipcMain.handle('slides:repaste-slide', (e, op: RepasteSlideOp) => {
    const session = sessions.get(e.sender.id)
    const rec = lastSlidePaste.get(e.sender.id)
    if (!session || !slideClipboard || !rec) return null
    if (session.undoStack.length !== rec.undoLen) return null
    const snap = session.undoStack.pop()
    if (!snap) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    restoreSnapshot(session, snap)
    pushHistory(session)
    const r = performSlidePaste(
      session,
      {
        afterIndex: rec.afterIndex,
        fitWidthPx: op.fitWidthPx,
        mode: op.mode,
      },
      before,
      rec.changed,
    )
    if (!r) {
      session.undoStack.pop()
      return null
    }
    rec.undoLen = session.undoStack.length
    rec.changed = op.mode === 'picture' ? [r.index] : []
    return r
  })

  ipcMain.handle('slides:add-blank-slide', (e, op: AddBlankSlideOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, {
      ops: [
        { op: 'addBlankSlide', target: { slide: op.sourceIndex } },
        // ops are validated against the pre-transaction deck, so move the existing
        // source slide down past the new one rather than targeting the new index
        ...(op.before
          ? [{ op: 'moveSlide', target: { slide: op.sourceIndex }, to: op.sourceIndex + 1 }]
          : []),
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    // Always: the blank slide is parsed fresh, so neither structureDirty nor an
    // element dirty flag is set and the insert would otherwise be unsaveable.
    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      index: op.before ? op.sourceIndex : op.sourceIndex + 1,
    }
  })

  // 'builtin:<key>' virtual paths get injected into the package on first use
  const resolveLayoutPath = (session: Session, layoutPath?: string): string | undefined => {
    if (!layoutPath?.startsWith(BUILTIN_LAYOUT_PREFIX)) return layoutPath
    return (
      ensureBuiltinLayout(
        session.opened.archive,
        session.opened.deck.size,
        layoutPath.slice(BUILTIN_LAYOUT_PREFIX.length),
      ) ?? undefined
    )
  }

  ipcMain.handle('slides:add-slide-with-layout', (e, op: AddSlideWithLayoutOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    // 'builtin:' resolution may inject a layout part — do it before the undo snapshot
    // is taken so a failed insert still rolls back to a consistent package
    pushHistory(session)
    const layoutPath = resolveLayoutPath(session, op.layoutPath)
    const r = layoutPath
      ? journaledTxn(session, 'edit', {
          ops: [{ op: 'addSlideWithLayout', target: { slide: op.sourceIndex }, layoutPath }],
        })
      : null
    if (!r?.applied) {
      session.undoStack.pop()
      return null
    }
    session.fitWidthPx = op.fitWidthPx
    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      index: op.sourceIndex + 1,
    }
  })

  ipcMain.handle('slides:get-layouts', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const layouts = listSlideLayouts(session.opened.archive)
    // Decks whose own layouts carry no placeholders (AI-generated single blank layout)
    // get the built-in standard set, injected into the package on first use
    if (shouldOfferBuiltinLayouts(layouts)) {
      layouts.push(
        ...builtinLayoutInfos(session.opened.deck.size, new Set(layouts.map((l) => l.name))),
      )
    }
    return { layouts, size: { ...session.opened.deck.size } }
  })

  // ── Master edit view ───────────────────────────────────────────────
  // Exception to the fidelity rule: only parts the user actively changed in master view are
  // written back, using the same byte surgery as slides. Every commit writes the entry + fully
  // reparses all slides — inheritance takes effect immediately, and each undo snapshot's
  // (slides model, entries) pair stays self-consistent (rendering and file don't diverge after
  // undo).
  const buildMasterRenderSlide = (session: Session): RenderSlide | null => {
    const me = session.masterEdit
    if (!me) return null
    return buildRenderSlide(me.slide, masterSize(session), {
      fitWidthPx: me.page?.fitWidthPx ?? session.fitWidthPx,
      media: makeMediaResolver(session.opened),
      metrics: getFontMetrics(),
      now: new Date(),
    })
  }
  const masterSize = (session: Session): SlideSize =>
    session.masterEdit?.page?.size ?? session.opened.deck.size

  // A deck without the master shows PowerPoint's default one. Its parts are written
  // with the first edit, inside that edit's undo step, so only looking leaves the deck
  // as it was and undoing the edit takes the master away again.
  const inMasterStep = <T>(session: Session, run: () => T | null): T | null => {
    const page = session.masterEdit?.page
    if (!page?.pending) return run()
    const entries = session.opened.archive.entries as Map<string, Uint8Array>
    const before = new Map(entries)
    beginHistoryBatch(session)
    ensurePageMaster(session.opened.archive, page.kind)
    const r = run()
    if (r) {
      page.pending = false
    } else {
      entries.clear()
      for (const [path, bytes] of before) entries.set(path, bytes)
    }
    endHistoryBatch(session)
    return r
  }

  // Master edits run as part-addressed op transactions seeded with the live
  // master slide: ops mutate me.slide itself (parse-time ids stay stable for
  // the renderer's selection/editing state — a fresh parse would re-mint them)
  // and the executor's flush serializes that same object to the entry.
  const masterTxn = (session: Session, me: { partPath: string; slide: Slide }, op: Op) =>
    inMasterStep(session, () =>
      sessionTxn(session, { ops: [op], parts: new Map([[me.partPath, me.slide]]) }),
    )

  const masterEditDone = (session: Session): RenderSlide | null => {
    markMetaDirty(session)
    return buildMasterRenderSlide(session)
  }

  const enterPageMaster = (
    session: Session,
    kind: PageMasterKind,
    fitWidthPx: number,
  ): MasterEnterResult | null => {
    const { archive } = session.opened
    const entries = archive.entries as Map<string, Uint8Array>
    const have = pageMasterPath(archive, kind)
    const before = have ? null : new Map(entries)
    const partPath = have ?? ensurePageMaster(archive, kind)
    const slide = partPath ? parseMasterPart(archive, partPath) : null
    if (before) {
      entries.clear()
      for (const [path, bytes] of before) entries.set(path, bytes)
    }
    if (!partPath || !slide) return null
    session.masterEdit = {
      partPath,
      slide,
      page: {
        kind,
        size: notesPageSize(archive),
        fitWidthPx,
        ...(before ? { pending: true } : {}),
      },
    }
    const rendered = buildMasterRenderSlide(session)
    return rendered
      ? { view: kind, items: [{ partPath, kind: 'master', name: '', slide: rendered }] }
      : null
  }

  ipcMain.handle(
    'slides:master-set-placeholder',
    (e, op: MasterSetPlaceholderOp): RenderSlide | null => {
      const session = sessions.get(e.sender.id)
      const me = session?.masterEdit
      if (!session || !me?.page) return null
      const r = sessionTxn(session, {
        ops: [
          {
            op: 'setMasterPlaceholder',
            master: me.page.kind,
            placeholder: op.placeholder,
            visible: op.visible,
          },
        ],
      })
      if (!r) return null
      // the op wrote the part itself: the model is read again from it
      const slide = parseMasterPart(session.opened.archive, me.partPath)
      if (!slide) return null
      me.slide = slide
      me.page.pending = false
      return masterEditDone(session)
    },
  )

  ipcMain.handle('slides:notes-page-texts', (e, slideIndexes: number[]): NotesPageText[][] => {
    const session = sessions.get(e.sender.id)
    if (!session) return []
    const { archive, deck } = session.opened
    const first = firstSlideNumber(archive)
    const now = new Date()
    const dateText = (type: string, lang: string | undefined) => formatDateField(type, now, lang)
    return slideIndexes.map((i) => {
      const slide = deck.slides[i]
      return slide
        ? notesPageTexts(archive, notesPathForSlide(archive, slide.path), first + i, dateText)
        : []
    })
  })

  ipcMain.handle('slides:handout-page-texts', (e, pages: number): HandoutPageTexts | null => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const { archive } = session.opened
    const now = new Date()
    const dateText = (type: string, lang: string | undefined) => formatDateField(type, now, lang)
    return {
      page: notesPageSize(archive),
      pages: Array.from({ length: Math.max(0, Math.min(pages, 5000)) }, (_, i) =>
        handoutPageTexts(archive, i + 1, dateText),
      ),
    }
  })

  ipcMain.handle('slides:handout-setup', (e): HandoutSetup | null => {
    const session = sessions.get(e.sender.id)
    return session ? readHandoutSetup(session.opened) : null
  })

  ipcMain.handle(
    'slides:master-set-handout-setup',
    (e, op: Pick<HandoutSetup, 'orientation'>): RenderSlide | null => {
      const session = sessions.get(e.sender.id)
      const page = session?.masterEdit?.page
      if (!session || !page) return null
      const r = sessionTxn(session, {
        ops: [{ op: 'setHandoutSetup', orientation: op.orientation }],
      })
      if (!r) return null
      markMetaDirty(session)
      // the page may have turned: the master is read again on the page as it now is
      return enterPageMaster(session, page.kind, page.fitWidthPx)?.items[0]?.slide ?? null
    },
  )

  ipcMain.handle('slides:notes-page-frames', (e): NotesFramesInfo | null => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const own = notesPageFrames(session.opened.archive)
    return {
      frames: own ?? defaultNotesPageFrames(session.opened.archive),
      fromMaster: !!own,
    }
  })

  ipcMain.handle(
    'slides:master-enter',
    (e, fitWidthPx: number, view: MasterViewKind = 'slide'): MasterEnterResult | null => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      // coming from another master view, that one's edit target is dropped first
      session.masterEdit = null
      if (view !== 'slide') return enterPageMaster(session, view, fitWidthPx)
      session.fitWidthPx = fitWidthPx
      const items: MasterEnterResult['items'] = []
      for (const p of listMasterParts(session.opened.archive)) {
        const slide = parseMasterPart(session.opened.archive, p.partPath)
        if (!slide) continue
        const rendered = buildRenderSlide(slide, session.opened.deck.size, {
          fitWidthPx,
          media: makeMediaResolver(session.opened),
          metrics: getFontMetrics(),
          now: new Date(),
        })
        items.push({ partPath: p.partPath, kind: p.kind, name: p.name, slide: rendered })
        if (!session.masterEdit) session.masterEdit = { partPath: p.partPath, slide }
      }
      return items.length ? { view: 'slide', items } : null
    },
  )

  ipcMain.handle('slides:master-open', (e, partPath: string) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    // a page master not written yet has no part to read: the one being shown stays
    const now = session.masterEdit
    if (now?.page && now.partPath === partPath) return buildMasterRenderSlide(session)
    const slide = parseMasterPart(session.opened.archive, partPath)
    if (!slide) return null
    session.masterEdit = { partPath, slide }
    return buildMasterRenderSlide(session)
  })

  ipcMain.handle('slides:master-close', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    session.masterEdit = null
    // Edits were materialized one by one; here we only fetch the full render tree
    return buildAllRenderSlides(session.opened, session.fitWidthPx)
  })

  ipcMain.handle('slides:master-edit-text', (e, op: MasterEditTextOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me) return null
    const r = masterTxn(session, me, {
      op: 'setText',
      target: { part: me.partPath, el: op.sourceId },
      paragraphs: op.paragraphs,
    })
    if (!r) return null
    return masterEditDone(session)
  })

  ipcMain.handle('slides:master-edit-transform', (e, op: MasterEditTransformOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me) return null
    const el = me.slide.elements.find((x) => x.id === op.sourceId)
    if (!el) return null
    const baseWidthPx = masterSize(session).cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    if (op.preview) {
      // Previews are not persisted: mutate the live master slide only (the final
      // commit at drag end goes through the op executor against the entry bytes)
      if (!session.transformPreview) {
        pushHistory(session)
        session.transformPreview = true
      }
      el.transform = {
        ...el.transform,
        offset: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
        rot: Math.round(op.rotationDeg * 60000),
      }
      return buildMasterRenderSlide(session)
    }
    const payload = {
      op: 'setTransform',
      target: { part: me.partPath, el: op.sourceId },
      box: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
      rotDeg: op.rotationDeg,
    }
    const seed = new Map([[me.partPath, me.slide]])
    const r = inMasterStep(session, (): TxnResult | null => {
      if (!session.transformPreview) return sessionTxn(session, { ops: [payload], parts: seed })
      // The gesture's first preview frame already pushed the undo step
      session.transformPreview = false
      const applied = journaledTxn(session, 'edit', { ops: [payload], parts: seed })
      return applied.applied ? applied : null
    })
    if (!r) return null
    return masterEditDone(session)
  })

  ipcMain.handle('slides:master-edit-fill', (e, op: MasterEditFillOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me) return null
    const fill =
      typeof op.fill === 'string'
        ? op.fill
        : {
            stops: gradientStops(op.fill.gradient),
            ...((pk) =>
              pk
                ? {
                    path: pk,
                    ...((ft) => (ft ? { fillTo: ft } : {}))(gradientFillTo(op.fill.gradient)),
                  }
                : { angle: Math.round((op.fill.gradient.angleDeg ?? 0) * 60000) })(
              gradientPathKind(op.fill.gradient),
            ),
          }
    const r = masterTxn(session, me, {
      op: 'setFill',
      target: { part: me.partPath, el: op.sourceId },
      fill,
    })
    if (!r) return null
    return masterEditDone(session)
  })

  ipcMain.handle('slides:master-edit-stroke', (e, op: MasterEditStrokeOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me) return null
    const r = masterTxn(session, me, {
      op: 'setStroke',
      target: { part: me.partPath, el: op.sourceId },
      stroke: op.stroke
        ? { color: op.stroke.color, widthEmu: Math.round(op.stroke.widthPt * EMU_PER_PT) }
        : null,
    })
    if (!r) return null
    return masterEditDone(session)
  })

  ipcMain.handle('slides:master-delete-element', (e, op: MasterDeleteElementOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me) return null
    const r = masterTxn(session, me, {
      op: 'deleteElement',
      target: { part: me.partPath, el: op.sourceId },
    })
    if (!r) return null
    return masterEditDone(session)
  })

  // Insert a text box / preset shape / line onto the current master or layout
  // part. Pixel geometry converts like slides:add-element; the op is the same
  // part-addressed addElement the slide path runs, so undo/journal/save all
  // behave like the other master edits.
  ipcMain.handle('slides:master-add-element', (e, op: MasterAddElementOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me) return null
    const baseWidthPx = masterSize(session).cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = masterTxn(session, me, {
      op: 'addElement',
      target: { part: me.partPath },
      kind: op.kind,
      offset: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
      ...(op.paragraphs?.length ? { paragraphs: op.paragraphs as Paragraph[] } : {}),
      ...(op.fillColor ? { fill: op.fillColor } : {}),
      ...(op.stroke
        ? {
            stroke: {
              color: op.stroke.color,
              widthEmu: Math.round(op.stroke.widthPt * EMU_PER_PT),
            },
          }
        : {}),
      ...(op.bodyPr ? { bodyPr: op.bodyPr } : {}),
    })
    const sourceId = r?.records?.[0]?.created?.[0]
    if (!r || !sourceId) return null
    return { slide: masterEditDone(session), sourceId }
  })

  ipcMain.handle('slides:edit-picture-opacity', (e, op: EditPictureOpacityOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setPictureOpacity',
          target: { slide: op.slideIndex, el: op.sourceId },
          opacity: op.opacity,
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:set-slide-size', (e, op: SetSlideSizeOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, { ops: [{ op: 'setSlideSize', cx: op.cx, cy: op.cy }] })
    if (!r) return null
    markMetaDirty(session)
    return buildAllRenderSlides(session.opened, session.fitWidthPx)
  })

  ipcMain.handle('slides:get-slide-size', (e) => {
    const session = sessions.get(e.sender.id)
    return session ? { ...session.opened.deck.size } : null
  })

  ipcMain.handle('slides:set-slide-layout', (e, op: SetSlideLayoutOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    pushHistory(session)
    const layoutPath = resolveLayoutPath(session, op.layoutPath)
    // A named layout that fails to resolve is an error; an absent layoutPath means reset
    const r =
      op.layoutPath && !layoutPath
        ? null
        : journaledTxn(session, 'edit', {
            ops: [
              {
                op: 'setSlideLayout',
                target: { slide: op.slideIndex },
                ...(layoutPath ? { layoutPath } : {}),
              },
            ],
          })
    if (!r?.applied) {
      session.undoStack.pop()
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle('slides:find-replace', (e, op: FindReplaceOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'findReplace',
          find: op.find,
          replace: op.replace,
          matchCase: op.matchCase,
          firstOnly: op.firstOnly,
          slideIndex: op.slideIndex,
          elementId: op.elementId,
        },
      ],
    })
    if (!r) return { count: 0, update: null }
    const { count, changedSlides } = r.records![0]!.after as {
      count: number
      changedSlides: number[]
    }
    return { count, update: buildSlideUpdate(session, before, changedSlides) }
  })

  ipcMain.handle('slides:delete-slide', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, { ops: [{ op: 'deleteSlide', target: { slide: slideIndex } }] })
    if (!r) return null
    markMetaDirty(session)
    return buildSlideUpdate(session, before)
  })

  // Highest index first: every op is validated against the pre-transaction deck
  // and applied in sequence, so the remaining indexes stay valid.
  ipcMain.handle('slides:delete-slides', (e, op: DeleteSlidesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const indexes = [...new Set(op.slideIndexes)].sort((a, b) => b - a)
    if (!indexes.length || indexes.length >= session.opened.deck.slides.length) return null
    const r = sessionTxn(session, {
      ops: indexes.map((i) => ({ op: 'deleteSlide' as const, target: { slide: i } })),
    })
    if (!r) return null
    markMetaDirty(session)
    return buildSlideUpdate(session, before)
  })

  ipcMain.handle('slides:duplicate-slides', (e, op: DuplicateSlidesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const steps = planSlideDuplicates(op.slideIndexes)
    if (!steps.length) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, {
      ops: steps.map((st) =>
        'duplicate' in st
          ? { op: 'duplicateSlide' as const, target: { slide: st.duplicate } }
          : { op: 'moveSlide' as const, target: { slide: st.from }, to: st.to },
      ),
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    // Not just for multi-slide plans: a single duplicate is parsed fresh too and
    // would otherwise leave the deck changed but reported clean.
    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      index: Math.max(...op.slideIndexes) + 1,
    }
  })

  ipcMain.handle('slides:set-slides-hidden', (e, op: SetSlidesHiddenOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !op.slideIndexes.length) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, {
      ops: op.slideIndexes.map((i) => ({
        op: 'setHidden' as const,
        target: { slide: i },
        hidden: op.hidden,
      })),
    })
    return r ? buildSlideUpdate(session, before, op.slideIndexes) : null
  })

  ipcMain.handle('slides:edit-table-cell', (e, op: EditTableCellOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: (op.cells ?? [{ row: op.row, col: op.col }]).map((cell) => ({
        op: 'setTableCell',
        target: { slide: op.slideIndex, el: op.sourceId },
        row: cell.row,
        col: cell.col,
        paragraphs: op.paragraphs,
      })),
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:table-merge', (e, op: TableMergeIpcOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'tableMerge',
          target: { slide: op.slideIndex, el: op.sourceId },
          kind: op.kind,
          row: op.row,
          col: op.col,
          ...(op.kind === 'merge-range' ? { row2: op.row2, col2: op.col2 } : {}),
          ...(op.kind === 'split' && op.cols !== undefined ? { cols: op.cols } : {}),
          ...(op.kind === 'split' && op.rows !== undefined ? { rows: op.rows } : {}),
          ...(op.kind === 'split' && op.cells ? { cells: op.cells } : {}),
        },
      ],
    })
    if (!r) return null
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt
      ? { slide: rebuilt, sourceId: (r.records![0]!.after as { elementId: string }).elementId }
      : null
  })

  ipcMain.handle('slides:table-structure', (e, op: TableStructureIpcOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'tableStructure',
          target: { slide: op.slideIndex, el: op.sourceId },
          kind: op.kind,
          index: op.index,
          ...(op.before ? { before: true } : {}),
          ...(op.count ? { count: op.count } : {}),
        },
      ],
    })
    if (!r) return null
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt
      ? { slide: rebuilt, sourceId: (r.records![0]!.after as { elementId: string }).elementId }
      : null
  })

  ipcMain.handle('slides:set-table-row-height', (e, op: SetTableRowHeightOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const r = sessionTxn(session, {
      ops: (op.rows ?? [op.row]).map((row) => ({
        op: 'setTableRowHeight',
        target: { slide: op.slideIndex, el: op.sourceId },
        row,
        hEmu: (op.hPx / scale) * EMU_PER_PX_96,
      })),
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:distribute-table', (e, op: DistributeTableOp) => {
    const session = sessions.get(e.sender.id)
    const el = session?.opened.deck.slides[op.slideIndex]?.elements.find((x) =>
      matchesElementRef(x, op.sourceId),
    )
    if (!session || el?.type !== 'table') return null
    const sizes = op.axis === 'rows' ? el.rowHeights : el.colWidths
    const part = sizes.slice(op.from, op.to + 1)
    if (part.length < 2) return null
    const each = part.reduce((a, b) => a + b, 0) / part.length
    const target = { slide: op.slideIndex, el: op.sourceId }
    const r = sessionTxn(session, {
      ops: part.map((_size, i) =>
        op.axis === 'rows'
          ? { op: 'setTableRowHeight', target, row: op.from + i, hEmu: each }
          : { op: 'setTableColWidth', target, col: op.from + i, wEmu: each },
      ),
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:set-table-cell-anchor', (e, op: SetTableCellAnchorOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: (op.cells ?? [{ row: op.row, col: op.col }]).map((cell) => ({
        op: 'setTableCellAnchor',
        target: { slide: op.slideIndex, el: op.sourceId },
        row: cell.row,
        col: cell.col,
        anchor: op.anchor,
        ...(op.centered !== undefined ? { centered: op.centered } : {}),
      })),
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:set-table-cell-margins', (e, op: SetTableCellMarginsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setTableCellMargins',
          target: { slide: op.slideIndex, el: op.sourceId },
          cells: op.cells,
          margins: op.margins,
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:set-table-cell-vert', (e, op: SetTableCellVertOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setTableCellTextDirection',
          target: { slide: op.slideIndex, el: op.sourceId },
          cells: op.cells,
          vert: op.vert,
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:set-table-col-width', (e, op: SetTableColWidthOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const r = sessionTxn(session, {
      ops: (op.cols ?? [op.col]).map((col) => ({
        op: 'setTableColWidth',
        target: { slide: op.slideIndex, el: op.sourceId },
        col,
        wEmu: (op.wPx / scale) * EMU_PER_PX_96,
      })),
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:edit-table-style', (e, op: EditTableStyleOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return null
    // A reparse regenerates element ids: look up the new id by element index; the renderer uses it to keep the selection
    const elIdx = slide.elements.findIndex((el) => matchesElementRef(el, op.sourceId))
    pushHistory(session)
    const { slideIndex, sourceId, ...style } = op
    const r = journaledTxn(session, 'edit', {
      ops: [{ op: 'setTableStyle', target: { slide: slideIndex, el: sourceId }, ...style }],
    })
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }
    // The patch is written on anchor.originalXml; a materialize reparse is needed before it shows in the render model
    const rebuilt = rebuildSlideWithReparse(session, op.slideIndex)
    if (!rebuilt) return null
    const newId = session.opened.deck.slides[op.slideIndex]?.elements[elIdx]?.id ?? null
    return { slide: rebuilt, sourceId: newId }
  })

  ipcMain.handle('slides:edit-chart', async (e, op: EditChartOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return null
    // A reparse regenerates element ids: look up the new id by element index (a member by its
    // place in its group); the renderer uses it to keep the selection
    const elIdx = slide.elements.findIndex((el) => matchesElementRef(el, op.groupId ?? op.sourceId))
    const top = slide.elements[elIdx]
    const place = op.groupId && top ? memberPlace(top, op.sourceId) : []
    if (!top || !place) return null
    const at = (el: SlideElement | undefined): SlideElement | undefined =>
      place.reduce((m, i) => (m as { children?: SlideElement[] } | undefined)?.children?.[i], el)
    // Confirm before the first edit of a chart from an imported file: editing rebuilds it from the template,
    // and unmodeled fine-grained formatting (number formats/trendlines/error bars/per-point styles) is lost
    const chartEl = at(top) as { type?: string; descr?: string } | undefined
    if (chartEl?.type === 'chart' && chartEl.descr !== 'aislides-chart') {
      const parent = dialogParent()
      const options = {
        type: 'warning' as const,
        buttons: [tm('chartSimplifyOk'), tm('btnCancel')],
        defaultId: 0,
        cancelId: 1,
        message: tm('chartSimplifyTitle'),
        detail: tm('chartSimplifyBody'),
      }
      const r = parent
        ? await dialog.showMessageBox(parent, options)
        : await dialog.showMessageBox(options)
      if (r.response !== 0) return null
    }
    const patch: Parameters<typeof editChartElement>[3] = {
      ...(op.kind ? { kind: engineChartKind(op.kind) } : {}),
      ...(isHorizontalBarKind(op.kind) ? { barDir: 'bar' as const } : {}),
      ...(op.categories ? { categories: op.categories } : {}),
      ...(op.series ? { series: op.series } : {}),
      ...(op.title !== undefined ? { title: op.title } : {}),
      ...(op.colorScheme
        ? {
            colorScheme:
              chartColorSchemes(session.opened).find((s) => s.key === op.colorScheme)?.colors ??
              CHART_COLOR_SCHEMES[op.colorScheme],
          }
        : {}),
      ...(op.legendPos ? { legendPos: op.legendPos } : {}),
      ...(op.dataLabels !== undefined ? { dataLabels: op.dataLabels } : {}),
      ...(op.gridlines !== undefined ? { gridlines: op.gridlines } : {}),
      ...(op.minorGridlines !== undefined ? { minorGridlines: op.minorGridlines } : {}),
      ...(op.catGridlines !== undefined ? { catGridlines: op.catGridlines } : {}),
      ...(op.catMinorGridlines !== undefined ? { catMinorGridlines: op.catMinorGridlines } : {}),
      ...(op.holeSizePct !== undefined ? { holeSizePct: op.holeSizePct } : {}),
      ...(op.dataLabelSpec ? { dataLabelSpec: op.dataLabelSpec } : {}),
      ...(op.valAxisTickOut !== undefined ? { valAxisTickOut: op.valAxisTickOut } : {}),
      ...(op.catAxisTickOut !== undefined ? { catAxisTickOut: op.catAxisTickOut } : {}),
      ...(op.catAxisHidden !== undefined ? { catAxisHidden: op.catAxisHidden } : {}),
      ...(op.catAxisLineHidden !== undefined ? { catAxisLineHidden: op.catAxisLineHidden } : {}),
      ...(op.dropLines !== undefined ? { dropLines: op.dropLines } : {}),
      ...(op.hiLowLines !== undefined ? { hiLowLines: op.hiLowLines } : {}),
      ...(op.dataTable !== undefined ? { dataTable: op.dataTable } : {}),
      ...(op.catAxisTitle !== undefined ? { catAxisTitle: op.catAxisTitle } : {}),
      ...(op.valAxisTitle !== undefined ? { valAxisTitle: op.valAxisTitle } : {}),
      ...(op.gapWidthPct !== undefined ? { gapWidthPct: op.gapWidthPct } : {}),
      ...(op.overlapPct !== undefined ? { overlapPct: op.overlapPct } : {}),
      ...(op.valAxisHidden !== undefined ? { valAxisHidden: op.valAxisHidden } : {}),
      ...(op.switchRowCol ? { switchRowCol: true } : {}),
      ...(op.pointColors ? { pointColors: op.pointColors } : {}),
      ...(op.seriesColors ? { seriesColors: op.seriesColors } : {}),
      ...(op.seriesShapes ? { seriesShapes: op.seriesShapes } : {}),
    }
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setChart',
          target: { slide: op.slideIndex, el: op.sourceId },
          ...(op.groupId ? { group: op.groupId } : {}),
          patch,
        },
      ],
    })
    if (!r) return null
    // The chart part XML is updated; reparse the whole page to refresh the model
    const rebuilt = rebuildSlideWithReparse(session, op.slideIndex)
    if (!rebuilt) return null
    const topAfter = session.opened.deck.slides[op.slideIndex]?.elements[elIdx]
    return {
      slide: rebuilt,
      sourceId: at(topAfter)?.id ?? null,
      ...(op.groupId && topAfter ? { groupId: topAfter.id } : {}),
    }
  })

  ipcMain.handle('slides:chart-color-schemes', (e) => {
    const session = sessions.get(e.sender.id)
    return session ? chartColorSchemes(session.opened) : null
  })

  ipcMain.handle(
    'slides:get-chart-data',
    (e, slideIndex: number, sourceId: string, groupId?: string) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const slide = session.opened.deck.slides[slideIndex]
      if (!slide) return null
      return getChartElementData(slide, sourceId, session.opened, groupId)
    },
  )

  ipcMain.handle('slides:reorder-element', (e, op: ReorderElementOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        { op: 'reorderElement', target: { slide: op.slideIndex, el: op.sourceId }, dir: op.dir },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:list-objects', (e, slideIndex: number): SlideObjectRow[] => {
    const slide = sessions.get(e.sender.id)?.opened.deck.slides[slideIndex]
    if (!slide) return []
    // read from the group's bytes: the model leaves a hidden member out
    const rowsOf = (list: GroupMemberRow[], models: SlideElement[]): SlideObjectChildRow[] =>
      [...list].reverse().map((m) => {
        const model = models.find((c) => String(c.nvId ?? '') === m.nvId)
        return {
          sourceId: model?.id ?? `nv:${m.nvId}`,
          nvId: m.nvId,
          kind: model?.type ?? m.kind,
          name: m.name,
          hidden: m.hidden,
          locked: m.locked,
          ...(m.children
            ? {
                children: rowsOf(
                  m.children,
                  model?.type === 'group' ? (model as GroupElement).children : [],
                ),
              }
            : {}),
        }
      })
    const members = (el: SlideElement): SlideObjectChildRow[] | undefined =>
      el.type === 'group'
        ? rowsOf(groupMemberRows(el.anchor.originalXml), (el as GroupElement).children)
        : undefined
    return [...slide.elements].reverse().map((el) => {
      const children = members(el)
      const key = elementDurableId(el)
      return {
        sourceId: el.id,
        kind: el.type,
        ...elementNvProps(el),
        ...(key ? { key } : {}),
        ...(children ? { children } : {}),
      }
    })
  })

  // Like hiding: every lock reparses the slide, so the objects are followed by position
  ipcMain.handle('slides:set-objects-locked', (e, op: SetObjectsLockedOp) => {
    const session = sessions.get(e.sender.id)
    const elements = session?.opened.deck.slides[op.slideIndex]?.elements
    if (!session || !elements) return null
    const positions = op.sourceIds
      .map((id) => elements.findIndex((el) => el.id === id))
      .filter(
        (at) =>
          at >= 0 &&
          (op.aspect
            ? isAspectLockedXml(elements[at]!.anchor.originalXml)
            : elementNvProps(elements[at]!).locked) !== op.locked,
      )
    if (positions.length === 0) return null
    pushHistory(session)
    let applied = 0
    for (const at of positions) {
      const el = session.opened.deck.slides[op.slideIndex]?.elements[at]
      if (!el) continue
      const r = journaledTxn(session, 'edit', {
        ops: [
          {
            op: op.aspect ? 'setElementAspectLock' : 'setElementLocked',
            target: { slide: op.slideIndex, el: el.id },
            locked: op.locked,
          },
        ],
      })
      if (r.applied) applied += 1
    }
    if (applied === 0) {
      session.undoStack.pop()
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  // one step back or forward at a time, all in one transaction: one undo step
  const orderOps = (slideIndex: number, from: readonly string[], to: readonly string[]) => {
    const order = [...from]
    const ops: TxnRequest['ops'] = []
    to.forEach((id, want) => {
      const at = order.indexOf(id)
      for (let i = at; i > want; i--) {
        ops.push({ op: 'reorderElement', target: { slide: slideIndex, el: id }, dir: 'backward' })
      }
      order.splice(at, 1)
      order.splice(want, 0, id)
    })
    return ops
  }

  const reorderTo = (e: Electron.IpcMainInvokeEvent, slideIndex: number, to: string[]) => {
    const session = sessions.get(e.sender.id)
    const elements = session?.opened.deck.slides[slideIndex]?.elements
    if (!session || !elements) return null
    const from = elements.map((el) => el.id)
    if (to.length !== from.length || !from.every((id) => to.includes(id))) return null
    const ops = orderOps(slideIndex, from, to)
    if (ops.length === 0) return null
    return sessionTxn(session, { ops }) ? rebuildSlide(session, slideIndex) : null
  }

  ipcMain.handle('slides:set-object-order', (e, op: SetObjectOrderOp) =>
    reorderTo(e, op.slideIndex, op.sourceIds),
  )

  ipcMain.handle('slides:move-object', (e, op: MoveObjectOp) => {
    const elements = sessions.get(e.sender.id)?.opened.deck.slides[op.slideIndex]?.elements
    if (!elements) return null
    const to = elements.map((el) => el.id).filter((id) => id !== op.sourceId)
    if (to.length === elements.length) return null
    to.splice(Math.max(0, Math.min(to.length, op.toIndex)), 0, op.sourceId)
    return reorderTo(e, op.slideIndex, to)
  })

  ipcMain.handle('slides:edit-group-member', (e, op: EditGroupMemberOp) => {
    const session = sessions.get(e.sender.id)
    const edit = op.edit as { name?: string; hidden?: boolean; locked?: boolean; to?: number }
    const kind =
      typeof edit?.name === 'string'
        ? { op: 'setElementName', name: edit.name }
        : typeof edit?.hidden === 'boolean'
          ? { op: 'setElementHidden', hidden: edit.hidden }
          : typeof edit?.locked === 'boolean'
            ? { op: 'setElementLocked', locked: edit.locked }
            : typeof edit?.to === 'number'
              ? { op: 'reorderElement', to: edit.to }
              : null
    const elements = () => session?.opened.deck.slides[op.slideIndex]?.elements ?? []
    const top = elements().find((x) => matchesElementRef(x, op.groupId))
    if (!session || !kind || !top || !Array.isArray(op.members) || !op.members.length) return null
    // every op re-reads the slide and renews its ids: the group and its members go by what lasts
    const group = elementDurableId(top) ?? op.groupId
    const nvIdOf = (el: SlideElement, id: string): string | undefined => {
      for (const child of (el as { children?: SlideElement[] }).children ?? []) {
        const found = child.id === id ? child.nvId : nvIdOf(child, id)
        if (found != null) return String(found)
      }
      return undefined
    }
    const r = sessionTxn(session, {
      ops: op.members.map((member) => ({
        ...kind,
        target: { slide: op.slideIndex, el: nvIdOf(top, member) ?? member },
        group,
      })),
    })
    const rebuilt = r && rebuildSlide(session, op.slideIndex)
    const after = elements().find((x) => matchesElementRef(x, group))
    return rebuilt && after ? { slide: rebuilt, groupId: after.id } : null
  })

  ipcMain.handle('slides:get-view-settings', (e): DeckViewSettings | null => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const { cx, cy } = session.opened.deck.size
    const view = readViewSettings(session.opened)
    return {
      showGuides: view.showGuides,
      snapToGrid: view.snapToGrid,
      gridSpacing: view.gridSpacing / cx,
      gridSpacingEmu: view.gridSpacing,
      guides: view.guides?.map((g) => toViewGuide(g, { cx, cy })) ?? null,
    }
  })

  const partGuidesOf = (session: Session, partPath: string | undefined): ViewGuide[] => {
    const kind = partPath ? guidePartKind(partPath) : null
    if (!partPath || !kind) return []
    return parsePartGuides(session.opened.archive.readText(partPath), kind).map((g) =>
      toViewGuide(g, session.opened.deck.size),
    )
  }

  ipcMain.handle('slides:master-guides', (e): ViewGuide[] => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    return session && me && !me.page ? partGuidesOf(session, me.partPath) : []
  })

  ipcMain.handle('slides:master-set-guides', (e, guides: ViewGuide[]): boolean => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session || !me || me.page || session.readOnly || !Array.isArray(guides)) return false
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setPartGuides',
          part: me.partPath,
          guides: guides.map((g) => toDeckGuide(g, session.opened.deck.size)),
        },
      ],
      parts: new Map([[me.partPath, me.slide]]),
    })
    if (!r) return false
    markMetaDirty(session)
    return true
  })

  ipcMain.handle('slides:inherited-guides', (e, of: number | string): InheritedGuides => {
    const session = sessions.get(e.sender.id)
    if (!session) return { layout: [], master: [] }
    if (typeof of === 'string') {
      if (guidePartKind(of) !== 'layout') return { layout: [], master: [] }
      const open = session.masterEdit?.partPath === of ? session.masterEdit.slide : null
      const master = (open ?? parseMasterPart(session.opened.archive, of))?.masterPath
      return { layout: [], master: partGuidesOf(session, master) }
    }
    const slide = session.opened.deck.slides[of]
    return {
      layout: partGuidesOf(session, slide?.layoutPath),
      master: partGuidesOf(session, slide?.masterPath),
    }
  })

  ipcMain.handle('slides:set-view-settings', (e, op: SetViewSettingsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const { cx, cy } = session.opened.deck.size
    const patch: ViewSettingsPatch = {
      ...(typeof op.snapToGrid === 'boolean' ? { snapToGrid: op.snapToGrid } : {}),
      ...(typeof op.gridSpacingEmu === 'number' ? { gridSpacing: op.gridSpacingEmu } : {}),
      ...(Array.isArray(op.guides)
        ? {
            guides: op.guides.map((g) => toDeckGuide(g, { cx, cy })),
          }
        : {}),
    }
    session.view = { ...session.view, ...patch }
    return applyViewSettings(session, patch)
  })

  // Every op reparses the slide and renews its element ids, so the objects are
  // followed by position; one history entry covers the whole pick
  ipcMain.handle('slides:set-objects-hidden', (e, op: SetObjectsHiddenOp) => {
    const session = sessions.get(e.sender.id)
    const elements = session?.opened.deck.slides[op.slideIndex]?.elements
    if (!session || !elements) return null
    const positions = op.sourceIds
      .map((id) => elements.findIndex((el) => el.id === id))
      .filter((at) => at >= 0 && elementNvProps(elements[at]!).hidden !== op.hidden)
    if (positions.length === 0) return null
    pushHistory(session)
    let applied = 0
    for (const at of positions) {
      const el = session.opened.deck.slides[op.slideIndex]?.elements[at]
      if (!el) continue
      const r = journaledTxn(session, 'edit', {
        ops: [
          {
            op: 'setElementHidden',
            target: { slide: op.slideIndex, el: el.id },
            hidden: op.hidden,
          },
        ],
      })
      if (r.applied) applied += 1
    }
    if (applied === 0) {
      session.undoStack.pop()
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle('slides:rename-object', (e, op: RenameObjectOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        { op: 'setElementName', target: { slide: op.slideIndex, el: op.sourceId }, name: op.name },
      ],
    })
    if (!r) return null
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt
      ? { slide: rebuilt, sourceId: (r.records![0]!.after as { elementId: string }).elementId }
      : null
  })

  // Both reparse the slide, so the answer names the object's new id
  const reparsedEdit = (
    e: Electron.IpcMainInvokeEvent,
    slideIndex: number,
    op: TxnRequest['ops'][number],
  ) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, { ops: [op] })
    const rebuilt = r && rebuildSlide(session, slideIndex)
    return rebuilt
      ? { slide: rebuilt, sourceId: (r.records![0]!.after as { elementId: string }).elementId }
      : null
  }
  ipcMain.handle('slides:format-picture', (e, op: FormatPictureOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    let patch = op.patch
    if (op.sizeFromImage && patch.size) {
      const { opened } = session
      const el = opened.deck.slides[op.slideIndex]?.elements.find((x) => x.id === op.sourceId)
      const natural =
        el?.type === 'picture'
          ? pictureNaturalSize(opened.archive.readBytes(el.mediaRef), (bytes) => {
              try {
                const s = nativeImage.createFromBuffer(Buffer.from(bytes)).getSize()
                return s.width > 0 && s.height > 0 ? s : null
              } catch {
                return null
              }
            })
          : null
      if (natural) {
        const cy = Math.round((patch.size.cx * natural.height) / natural.width)
        patch = { ...patch, size: { cx: patch.size.cx, cy } }
      }
    }
    const targets = op.targets ?? [{ sourceId: op.sourceId }]
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'formatPicture',
          target: { slide: op.slideIndex, el: targets[0]!.sourceId },
          targets: targets.map((t) => ({
            el: t.sourceId,
            ...(t.groupId ? { group: t.groupId } : {}),
            ...(t.baked ? { baked: t.baked } : {}),
            ...(t.imageEffects !== undefined ? { imageEffects: t.imageEffects } : {}),
          })),
          patch,
        },
      ],
    })
    const rebuilt = r && rebuildSlide(session, op.slideIndex)
    if (!rebuilt) return null
    const after = r.records![0]!.after as {
      elementId: string
      targets: Array<{ elementId: string; groupId?: string }>
    }
    return {
      slide: rebuilt,
      sourceId: after.elementId,
      targets: after.targets.map((t) => ({
        sourceId: t.elementId,
        ...(t.groupId ? { groupId: t.groupId } : {}),
      })),
    }
  })
  // The image a picture's effects are worked out from, and the effects it has now
  ipcMain.handle('slides:picture-effect-source', (e, op: PictureTargetRef) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[op.slideIndex]
    if (!session || !slide) return null
    const el = op.groupId
      ? findGroupMember(slide, op.groupId, op.sourceId)?.chain.at(-1)
      : slide.elements.find((x) => x.id === op.sourceId)
    if (!el || el.type !== 'picture') return null
    const base = pictureEffectBase(el)
    const bytes = session.opened.archive.readBytes(base.path)
    const ext = base.path.split('.').pop()!.toLowerCase()
    if (!bytes || !isSupportedImageExt(ext)) return null
    return {
      base64: Buffer.from(bytes).toString('base64'),
      ext,
      effects: base.burnIn ? null : (el.imgEffects ?? null),
    }
  })
  ipcMain.handle('slides:compress-pictures', (e, op: CompressPicturesOp) => {
    const session = sessions.get(e.sender.id)
    const me = session?.masterEdit
    if (!session) return null
    const { opened } = session
    // the open master is a live model: the swaps land on it, so its ids stay
    const partOf = (partPath: string, page: boolean) => {
      const slide = me?.partPath === partPath ? me.slide : parseMasterPart(opened.archive, partPath)
      if (!slide) return []
      const { elements, bodyPrefix, background } = slide
      return [{ part: partPath, slide, elements, ...(page ? { bodyPrefix, background } : {}) }]
    }
    const handout = pageMasterPath(opened.archive, 'handout')
    // the whole file takes its layouts, slide masters and handout master too; never the notes master
    const parts = op.sourceIds
      ? me
        ? partOf(me.partPath, !me.page)
        : []
      : [
          ...listMasterParts(opened.archive).flatMap((p) => partOf(p.partPath, true)),
          ...(handout ? partOf(handout, false) : []),
        ]
    const { ops, before, after } = compressOps(
      [...opened.deck.slides, ...parts],
      (path) => opened.archive.readBytes(path),
      {
        ...op,
        // in Slide Master view the selection is on the open layout or master
        ...(me ? { slideIndex: opened.deck.slides.length } : {}),
        pageSize: opened.deck.size,
      },
      {
        size: (bytes) => {
          const image = nativeImage.createFromBuffer(Buffer.from(bytes))
          return image.isEmpty() ? null : image.getSize()
        },
        dpi: (bytes) => imageDpiFromBytes(bytes),
        opaque: (bytes) => {
          const bgra = nativeImage.createFromBuffer(Buffer.from(bytes)).toBitmap()
          for (let i = 3; i < bgra.length; i += 4) if (bgra[i] !== 255) return false
          return bgra.length > 0
        },
        render: (bytes, plan, quality) => {
          let image = nativeImage.createFromBuffer(Buffer.from(bytes))
          if (plan.crop) image = image.crop(plan.crop)
          image = image.resize({ ...plan.size, quality: 'best' })
          return new Uint8Array(quality === null ? image.toPNG() : image.toJPEG(quality))
        },
      },
    )
    if (!ops.length) return { changed: 0, savedBytes: 0, slides: null }
    // the ops name elements by the ids of this parse, so the same models take them
    const touched = new Map(
      parts
        .filter((p) => ops.some((o) => 'part' in o.target && o.target.part === p.part))
        .map((p) => [p.part, p.slide] as const),
    )
    const r = sessionTxn(session, { ops, ...(touched.size ? { parts: touched } : {}) })
    if (!r) return null
    if (touched.size) markMetaDirty(session)
    const shown = me?.page && buildMasterRenderSlide(session)
    const master = shown
      ? [{ partPath: me.partPath, slide: shown }]
      : me
        ? listMasterParts(session.opened.archive).flatMap((p) => {
            const slide =
              p.partPath === me.partPath
                ? me.slide
                : parseMasterPart(session.opened.archive, p.partPath)
            if (!slide) return []
            const rendered = buildRenderSlide(slide, session.opened.deck.size, {
              fitWidthPx: session.fitWidthPx,
              media: makeMediaResolver(session.opened),
              metrics: getFontMetrics(),
              now: new Date(),
            })
            return [{ partPath: p.partPath, slide: rendered }]
          })
        : undefined
    return {
      changed: ops.length,
      savedBytes: Math.max(0, before - after),
      slides: buildAllRenderSlides(session.opened, session.fitWidthPx),
      ...(touched.size ? { reparsed: true } : {}),
      ...(master ? { master } : {}),
    }
  })
  ipcMain.handle('slides:set-alt-text', (e, op: SetAltTextOp) =>
    reparsedEdit(e, op.slideIndex, {
      op: 'setElementAltText',
      target: { slide: op.slideIndex, el: op.sourceId },
      text: op.text,
    }),
  )
  ipcMain.handle('slides:get-alt-text', (e, op: { slideIndex: number; sourceId: string }) => {
    const el = sessions
      .get(e.sender.id)
      ?.opened.deck.slides[op.slideIndex]?.elements.find((x) => x.id === op.sourceId)
    return el ? elementAltText(el) : ''
  })

  ipcMain.handle(
    'slides:change-shape',
    (e, op: { slideIndex: number; sourceId: string; prst: string; groupId?: string }) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const r = sessionTxn(session, {
        ops: [
          {
            op: 'setShapeGeometry',
            target: { slide: op.slideIndex, el: op.sourceId },
            prst: op.prst,
            ...(op.groupId ? { group: op.groupId } : {}),
          },
        ],
      })
      return r ? rebuildSlide(session, op.slideIndex) : null
    },
  )

  ipcMain.handle(
    'slides:set-shape-adjust',
    (
      e,
      op: {
        slideIndex: number
        sourceId: string
        adjust: Record<string, number>
        groupId?: string
        preview?: boolean
      },
    ) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const payload = {
        op: 'setShapeAdjust',
        target: { slide: op.slideIndex, el: op.sourceId },
        adjust: op.adjust,
        ...(op.groupId ? { group: op.groupId } : {}),
      }
      // Validate before the preview bookkeeping (same contract as edit-transform):
      // a failed first preview must not set transformPreview or clear the redo stack.
      if (runTxn(session.opened, { dryRun: true, ops: [payload] }).failures?.length) return null
      // Gesture undo semantics: one whole drag = one undo step. The first preview
      // pushes a pre-gesture snapshot; later previews and the final commit do not.
      let pushed = false
      if (op.preview) {
        if (!session.transformPreview) {
          pushHistory(session)
          session.transformPreview = true
          pushed = true
        }
      } else if (session.transformPreview) {
        session.transformPreview = false
      } else {
        pushHistory(session)
        pushed = true
      }
      const r = journaledTxn(session, 'edit', { ops: [payload] })
      if (!r.applied) {
        if (pushed) {
          session.undoStack.pop()
          if (op.preview) session.transformPreview = false
        }
        return null
      }
      return rebuildSlide(session, op.slideIndex)
    },
  )

  // Edit Points: same gesture-undo contract as set-shape-adjust (one drag = one undo step)
  ipcMain.handle('slides:set-shape-geometry', (e, op: SetShapeGeometryOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const scale = op.fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const payload = {
      op: 'setShapeCustomGeometry',
      target: { slide: op.slideIndex, el: op.sourceId },
      path: {
        w: toEmu(op.pathPx.w),
        h: toEmu(op.pathPx.h),
        cmds: op.pathPx.cmds.map((c) => ({ op: c.op, pts: c.pts.map(toEmu) })),
      },
      ...(op.groupId ? { group: op.groupId } : {}),
    }
    if (runTxn(session.opened, { dryRun: true, ops: [payload] }).failures?.length) return null
    let pushed = false
    if (op.preview) {
      if (!session.transformPreview) {
        pushHistory(session)
        session.transformPreview = true
        pushed = true
      }
    } else if (session.transformPreview) {
      session.transformPreview = false
    } else {
      pushHistory(session)
      pushed = true
    }
    const r = journaledTxn(session, 'edit', { ops: [payload] })
    if (!r.applied) {
      if (pushed) {
        session.undoStack.pop()
        if (op.preview) session.transformPreview = false
      }
      return null
    }
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle(
    'slides:set-text-anchor',
    (
      e,
      op: {
        slideIndex: number
        sourceId: string
        sourceIds?: string[]
        members?: Array<{ sourceId: string; groupId: string }>
        anchor: 'top' | 'middle' | 'bottom'
      },
    ) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const r = sessionTxn(session, {
        ops: [
          ...(op.sourceIds ?? [op.sourceId]).map((el) => ({
            op: 'setTextAnchor',
            target: { slide: op.slideIndex, el },
            anchor: op.anchor,
          })),
          ...(op.members ?? []).map((m) => ({
            op: 'setTextAnchor',
            target: { slide: op.slideIndex, el: m.sourceId },
            anchor: op.anchor,
            group: m.groupId,
          })),
        ],
      })
      return r ? rebuildSlide(session, op.slideIndex) : null
    },
  )

  ipcMain.handle(
    'slides:set-text-body-props',
    (
      e,
      op: {
        slideIndex: number
        sourceId: string
        groupId?: string
        targets?: Array<{ sourceId: string; groupId?: string }>
        props: {
          vert?: 'horz' | 'eaVert' | 'vert' | 'vert270' | 'wordArtVert'
          autofit?: 'none' | 'shrink' | 'resize'
          insets?: Partial<{ l: number; t: number; r: number; b: number }>
          wrap?: boolean
          numCol?: number
          /** Gap between columns (EMU) */
          spcCol?: number
        }
      },
    ) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const targets = op.targets ?? [{ sourceId: op.sourceId, groupId: op.groupId }]
      const r = sessionTxn(session, {
        ops: targets.map((t) => ({
          op: 'setTextBodyProps',
          target: { slide: op.slideIndex, el: t.sourceId },
          props: op.props,
          ...(t.groupId ? { group: t.groupId } : {}),
        })),
      })
      if (!r) return null
      if (op.targets) {
        let rendered = rebuildSlide(session, op.slideIndex)
        for (const t of targets) {
          if (t.groupId) continue
          rendered = applyAutofitResize(session, op.slideIndex, t.sourceId, rendered)
          rendered = syncAutofitScale(session, op.slideIndex, t.sourceId, rendered)
        }
        return rendered
      }
      // the autofit pass below measures top-level elements only
      if (op.groupId) return rebuildSlide(session, op.slideIndex)
      // Autofit must take effect immediately on toggle, not only on the next text edit:
      // 'resize' fits the shape height to the content now, 'shrink' runs the ladder and
      // writes the used fontScale back into bodyPr (a bare <a:normAutofit/> opens at
      // 100% in PowerPoint). Insets/wrap/vert changes re-fit under the same rules.
      const rendered = applyAutofitResize(
        session,
        op.slideIndex,
        op.sourceId,
        rebuildSlide(session, op.slideIndex),
      )
      return syncAutofitScale(session, op.slideIndex, op.sourceId, rendered)
    },
  )

  ipcMain.handle('slides:set-effects', (e, op: SetEffectsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const targets = op.targets ?? [{ sourceId: op.sourceId }]
    const r = sessionTxn(session, {
      // one member that takes no effects does not hold back the rest of the selection
      ...(targets.length > 1 ? { isolation: 'per_op' as const } : {}),
      ops: targets.map((t) => ({
        op: 'setEffects',
        target: { slide: op.slideIndex, el: t.sourceId },
        effects: op.effects,
        ...(t.groupId ? { group: t.groupId } : {}),
      })),
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle(
    'slides:merge-shapes',
    (e, op: { slideIndex: number; ids: string[]; mode: MergeShapesMode }) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const r = sessionTxn(session, {
        ops: [
          {
            op: 'mergeShapes',
            target: { slide: op.slideIndex },
            ids: op.ids,
            mode: op.mode,
          },
        ],
      })
      return r ? rebuildSlide(session, op.slideIndex) : null
    },
  )

  ipcMain.handle(
    'slides:convert-to-smartart',
    (e, op: { slideIndex: number; sourceId: string; layout: AddSmartArtOp['layout'] }) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const r = sessionTxn(session, {
        ops: [
          {
            op: 'convertToSmartArt',
            target: { slide: op.slideIndex, el: op.sourceId },
            layout: op.layout,
            // a layout with a real diagram behind it is written as one
            ...(realDiagramLayout(op.layout) ? { real: true } : {}),
          },
        ],
      })
      const created = r?.records?.[0]?.created?.[0]
      const slide = created ? rebuildSlide(session, op.slideIndex) : null
      return slide && created ? { slide, sourceId: created } : null
    },
  )

  // The SmartArt Design tab's edits of a real diagram, each one op in its own undo step
  ipcMain.handle('slides:smartart-edit', (e, op: SmartArtEditOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const target = { slide: op.slideIndex, el: op.sourceId }
    const { edit } = op
    const r = sessionTxn(session, {
      ops: [
        edit.kind === 'node'
          ? {
              op: 'editSmartArtNode',
              target,
              action: edit.action,
              node: edit.node,
              ...(edit.id ? { id: edit.id } : {}),
              ...(edit.text !== undefined ? { text: edit.text } : {}),
              ...(edit.keepChildren ? { keepChildren: true } : {}),
            }
          : edit.kind === 'layout'
            ? { op: 'setSmartArtLayout', target, layout: edit.layout }
            : edit.kind === 'colors'
              ? { op: 'setSmartArtColors', target, colors: edit.colors }
              : edit.kind === 'recolorPictures'
                ? { op: 'setSmartArtColors', target, recolorPictures: edit.on }
                : edit.kind === 'style'
                  ? { op: 'setSmartArtStyle', target, style: edit.style }
                  : edit.kind === 'direction'
                    ? { op: 'setSmartArtDirection', target, rtl: edit.rtl }
                    : edit.kind === 'branch'
                      ? { op: 'setSmartArtBranch', target, node: edit.node, branch: edit.branch }
                      : edit.kind === 'reset'
                        ? { op: 'resetSmartArt', target }
                        : edit.kind === 'picture'
                          ? {
                              op: 'setSmartArtPicture',
                              target,
                              ...(edit.node ? { node: edit.node } : {}),
                              ...(edit.remove
                                ? { remove: true }
                                : {
                                    bytes: new Uint8Array(Buffer.from(edit.base64 ?? '', 'base64')),
                                    ext: edit.ext,
                                  }),
                            }
                          : { op: 'convertSmartArt', target, to: edit.to },
      ],
    })
    const record = r?.records?.[0]
    const after = record?.after as { elementId?: string; node?: number[] } | undefined
    const sourceId = record?.created?.[0] ?? after?.elementId
    const slide = sourceId ? rebuildSlide(session, op.slideIndex) : null
    return slide && sourceId
      ? { slide, sourceId, ...(after?.node ? { node: after.node } : {}) }
      : null
  })

  ipcMain.handle(
    'slides:reroute-connectors',
    (e, op: { slideIndex: number; targets: ElementTarget[] }) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const r = sessionTxn(session, {
        // a connector joined to nothing does not hold back the others
        ...(op.targets.length > 1 ? { isolation: 'per_op' as const } : {}),
        ops: op.targets.map((t) => ({
          op: 'rerouteConnectors',
          target: { slide: op.slideIndex, el: t.sourceId },
          ...(t.groupId ? { group: t.groupId } : {}),
        })),
      })
      return r ? rebuildSlide(session, op.slideIndex) : null
    },
  )

  ipcMain.handle('slides:set-text-effects', (e, op: SetTextEffectsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const { shadow, glow, reflection, warp, camera, bevel, extrusion } = op.effects
    const font = { shadow, glow, reflection }
    const runs = shadow !== undefined || glow !== undefined || reflection !== undefined
    const props = {
      ...(warp !== undefined ? { warp } : {}),
      ...(camera !== undefined || bevel !== undefined || extrusion !== undefined
        ? {
            text3d: {
              ...(camera !== undefined ? { camera } : {}),
              ...(bevel !== undefined ? { bevel } : {}),
              ...(extrusion !== undefined ? { extrusion } : {}),
            },
          }
        : {}),
    }
    const body = Object.keys(props).length > 0
    const r = sessionTxn(session, {
      isolation: 'per_op' as const,
      ops: op.targets.flatMap((t) => {
        const at = {
          target: { slide: op.slideIndex, el: t.sourceId },
          ...(t.groupId ? { group: t.groupId } : {}),
        }
        return [
          ...(runs ? [{ op: 'setFont', ...at, font }] : []),
          ...(body ? [{ op: 'setTextBodyProps', ...at, props }] : []),
        ]
      }),
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  // Our marker still present = the last copy came from this app -> use internal element paste
  // (on macOS custom formats don't appear in availableFormats, so check via readBuffer)
  const clipboardMarker = (format: string) => {
    try {
      return clipboard.readBuffer(format).length > 0
    } catch {
      return false
    }
  }

  const ownSlideCopy = () => !!slideClipboard && clipboardMarker('io.genoffice.slides.slide')
  const ownElementCopy = () =>
    !!elementClipboard && elementClipboardMarkerMatches(elementClipboard.token)

  ipcMain.handle('slides:clipboard-external', (_e, only?: 'image' | 'text') => {
    if (!only && ownSlideCopy()) return { kind: 'slide' }
    if (!only && ownElementCopy()) return { kind: 'internal' }
    if (only !== 'text') {
      const img = clipboard.readImage()
      if (!img.isEmpty())
        return { kind: 'image', base64: img.toPNG().toString('base64'), ext: 'png' }
    }
    if (only !== 'image') {
      const text = clipboard.readText()
      if (text.trim()) return { kind: 'text', text }
    }
    return { kind: 'none' }
  })

  ipcMain.handle('slides:clipboard-contents', (): ClipboardContents => ({
    source: ownSlideCopy() ? 'slide' : ownElementCopy() ? 'elements' : 'external',
    image: !clipboard.readImage().isEmpty(),
    text: clipboard.readText().trim().length > 0,
  }))

  // Menu-enable probe: is there anything a paste would act on? (no image decode)
  ipcMain.handle('slides:clipboard-probe', () => {
    if (ownSlideCopy() || ownElementCopy()) return true
    if (clipboard.availableFormats().some((f) => f.startsWith('image/'))) return true
    return clipboard.readText().trim().length > 0
  })

  /** What a copy or duplicate takes: top-level elements, or members of the group being edited */
  const clipboardItems = (
    session: Session,
    op: { slideIndex: number; sourceIds: string[]; groupId?: string },
  ): ElementClipboardItem[] => {
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return []
    if (op.groupId) {
      const { groupId } = op
      // a member copied with a group it sits in is already in that group's copy
      const picked = op.sourceIds.flatMap((id) => findGroupChild(slide, groupId, id) ?? [])
      return picked
        .filter((m) => !picked.some((o) => o !== m && m.chain.includes(o.child)))
        .flatMap((m) => copyGroupMemberData(session.opened, slide, groupId, m.child.id) ?? [])
    }
    return op.sourceIds
      .map((id) => slide.elements.find((el) => el.id === id))
      .filter((el): el is NonNullable<typeof el> => !!el)
      .map((el) => copyElementData(session.opened, slide, el))
  }

  const pastedElements = (
    session: Session,
    slideIndex: number,
    r: TxnResult,
  ): PastedElements | null => {
    const rec = r.records?.[0]
    const slide = rebuildSlide(session, slideIndex)
    if (!slide || !rec?.created) return null
    const groupId = (rec.after as { group?: string } | undefined)?.group
    return { slide, sourceIds: rec.created, ...(groupId ? { groupId } : {}) }
  }

  ipcMain.handle('slides:copy-elements', (e, op: CopyElementsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return 0
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return 0
    const items = clipboardItems(session, op)
    if (items.length) {
      const token = isElementClipboardToken(op.clipboardToken) ? op.clipboardToken : randomUUID()
      elementClipboard = {
        items,
        cascade: newPasteCascade(op.cut ? null : pageKey(e.sender.id, op.slideIndex)),
        token,
        senderId: e.sender.id,
      }
      // Write our marker to the OS clipboard: an external copy overwrites it, so at paste time it tells whether internal or external is newer
      clipboard.writeBuffer(ELEMENT_CLIPBOARD_FORMAT, Buffer.from(token))
    }
    return items.length
  })

  ipcMain.handle('slides:copy-elements-image', (e, clipboardToken: string, pngBase64: string) => {
    if (!canWriteElementClipboardImage(elementClipboard, e.sender.id, clipboardToken)) return false
    return writeElementClipboardImage(clipboardToken, pngBase64)
  })

  ipcMain.handle('slides:paste-elements', (e, op: PasteElementsOp) => {
    const session = sessions.get(e.sender.id)
    const clip = elementClipboard
    if (!session || !clip?.items.length) return null
    if (!session.opened.deck.slides[op.slideIndex]) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    // Cascade only past occupied spots: the first paste onto another page lands
    // at the source coordinates exactly; the copy page and repeat
    // pastes keep shifting 16px per landing relative to the original.
    const target = pageKey(e.sender.id, op.slideIndex)
    const shiftPx = pasteShiftPx(clip.cascade, target)
    const shift = Math.round((shiftPx / scale) * EMU_PER_PX_96)
    // a copy of a group member lands on the slide as it stood there; only Duplicate stays in the group
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'pasteElements',
          target: { slide: op.slideIndex },
          items: clip.items.map(({ member: _member, ...item }) => item),
          dx: shift,
          dy: shift,
        },
      ],
    })
    if (!r) return null
    recordPaste(clip.cascade, target)
    session.fitWidthPx = op.fitWidthPx
    return pastedElements(session, op.slideIndex, r)
  })

  // Duplicate in place (⌘D / Option+drag copy): does not touch the app clipboard; the caller supplies the offset
  ipcMain.handle('slides:duplicate-elements', (e, op: DuplicateElementsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return null
    const items = clipboardItems(session, op)
    if (!items.length) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'pasteElements',
          target: { slide: op.slideIndex },
          items,
          dx: toEmu(op.dxPx),
          dy: toEmu(op.dyPx),
          ...(op.groupId ? { group: op.groupId } : {}),
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    return pastedElements(session, op.slideIndex, r)
  })

  ipcMain.handle('slides:add-table', (e, op: AddTableOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    if (!session.opened.deck.slides[op.slideIndex]) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const rowH = op.rowHeightEmu && op.rowHeightEmu > 0 ? Math.round(op.rowHeightEmu) : null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addTable',
          target: { slide: op.slideIndex },
          rows: op.rows,
          cols: op.cols,
          offset: {
            x: toEmu(op.xPx),
            y: toEmu(op.yPx),
            cx: toEmu(op.wPx),
            cy: rowH ? rowH * op.rows : toEmu(op.hPx),
          },
          ...(rowH ? { rowHeightsEmu: Array.from({ length: op.rows }, () => rowH) } : {}),
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: r.records![0]!.created![0]! } : null
  })

  // Freehand ink stroke commit: one transparent PNG picture element per stroke (cNvPr name has
  // the aislides-ink prefix, descr stores the vector points as JSON); undo/save/thumbnails all
  // go through the existing picture-element pipeline.
  ipcMain.handle('slides:add-ink', (e, op: AddInkOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addPicture',
          target: { slide: op.slideIndex },
          bytes: new Uint8Array(Buffer.from(op.base64, 'base64')),
          ext: 'png',
          offset: {
            x: toEmu(op.xPx),
            y: toEmu(op.yPx),
            cx: Math.max(1, toEmu(op.wPx)),
            cy: Math.max(1, toEmu(op.hPx)),
          },
          name: `aislides-ink ${Date.now().toString(36)}`,
          descr: op.payload,
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: r.records![0]!.created![0]! } : null
  })

  // ── New insert capabilities: charts / SmartArt / icon bitmaps / audio-video / 3D / links / header-footer ──

  ipcMain.handle('slides:add-chart', (e, op: AddChartOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !session.opened.deck.slides[op.slideIndex]) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addChart',
          target: { slide: op.slideIndex },
          kind: engineChartKind(op.kind),
          ...(isHorizontalBarKind(op.kind) ? { barDir: 'bar' as const } : {}),
          ...(op.title ? { title: op.title } : {}),
          ...(op.gridlines ? { gridlines: true } : {}),
          ...(op.gapWidthPct !== undefined ? { gapWidthPct: op.gapWidthPct } : {}),
          ...(op.overlapPct !== undefined ? { overlapPct: op.overlapPct } : {}),
          ...(op.catAxisTickOut ? { catAxisTickOut: true } : {}),
          categories: op.categories,
          series: op.series,
          offset: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: r.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:add-smartart', (e, op: AddSmartArtOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !session.opened.deck.slides[op.slideIndex]) return null
    const baseWidthPx = session.opened.deck.size.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addSmartArt',
          target: { slide: op.slideIndex },
          layout: op.layout,
          items: op.items,
          ...(realDiagramLayout(op.layout) ? { real: true } : {}),
          offset: { x: toEmu(op.xPx), y: toEmu(op.yPx), cx: toEmu(op.wPx), cy: toEmu(op.hPx) },
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: r.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:add-image-bytes', (e, op: AddImageBytesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return null
    const deckSize = session.opened.deck.size
    const baseWidthPx = deckSize.cx / EMU_PER_PX_96
    const scale = op.fitWidthPx / baseWidthPx
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    const bytes = new Uint8Array(Buffer.from(op.base64, 'base64'))
    let offset: { x: number; y: number; cx: number; cy: number }
    if ('naturalPx' in op) {
      offset = pictureFrame(
        { width: deckSize.cx, height: deckSize.cy },
        op.naturalPx,
        imageDpiFromBytes(bytes),
        DEFAULT_PICTURE_DPI,
        {
          center: op.centerPx ? { x: toEmu(op.centerPx.x), y: toEmu(op.centerPx.y) } : undefined,
          minEmu: toEmu(24),
        },
      )
    } else {
      offset = {
        x: toEmu(op.xPx),
        y: toEmu(op.yPx),
        cx: Math.max(1, toEmu(op.wPx)),
        cy: Math.max(1, toEmu(op.hPx)),
      }
    }
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addPicture',
          target: { slide: op.slideIndex },
          bytes,
          ext: op.ext,
          offset,
          ...(op.name ? { name: op.name } : {}),
        },
      ],
    })
    if (!r) return { error: 'unsupported' as const, ext: op.ext }
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: r.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:replace-picture-bytes', (e, op: ReplacePictureBytesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slide = session.opened.deck.slides[op.slideIndex]
    if (!slide) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'replacePicture',
          target: { slide: op.slideIndex, el: op.sourceId },
          bytes: new Uint8Array(Buffer.from(op.base64, 'base64')),
          ext: op.ext,
          ...(op.keepSrcRect ? { keepSrcRect: true } : {}),
        },
      ],
    })
    if (!r) return { error: 'unsupported' as const, ext: op.ext }
    return rebuildSlide(session, op.slideIndex)
  })

  // In-app playback caveats: AVI has no Chromium demuxer at all; mp4/m4v/mov
  // with e.g. AC-3/DTS audio plays silent.
  const mediaPlaybackWarning = (kind: 'video' | 'audio', ext: string, bytes: Uint8Array) => {
    if (kind !== 'video') return null
    if (ext === 'avi') return tm('mediaAviBody')
    if (ext === 'mp4' || ext === 'm4v' || ext === 'mov') {
      const codec = unplayableAudioCodec(bytes)
      if (codec) return tm('mediaNoAudioBody', { codec })
    }
    return null
  }

  // Video poster frame prefers the system thumbnail (QuickLook), falling back to a solid color on failure.
  const videoPoster = async (filePath: string) => {
    try {
      const thumb = await nativeImage.createThumbnailFromPath(filePath, { width: 960, height: 540 })
      if (!thumb.isEmpty()) return { bytes: new Uint8Array(thumb.toPNG()), ext: 'png' }
    } catch {
      /* Solid-color fallback */
    }
    return undefined
  }

  const embedMedia = async (
    session: Session,
    slideIndex: number,
    kind: 'video' | 'audio',
    bytes: Uint8Array,
    ext: string,
    name: string | undefined,
    opts: { filePath?: string; natural?: Size | null; center?: Point; fitWidthPx: number },
  ): Promise<AddMediaResult | null> => {
    const poster = kind === 'video' && opts.filePath ? await videoPoster(opts.filePath) : undefined
    const deckSize = session.opened.deck.size
    const slideSize = { width: deckSize.cx, height: deckSize.cy }
    const offset =
      kind === 'video'
        ? videoFrame(slideSize, opts.natural ?? videoSize(bytes, ext), opts.center)
        : audioFrame(slideSize, opts.center)
    const txn = sessionTxn(session, {
      ops: [
        {
          op: 'addMedia',
          target: { slide: slideIndex },
          kind,
          bytes,
          ext,
          ...(poster ? { poster } : {}),
          offset,
          ...(name ? { name } : {}),
        },
      ],
    })
    if (!txn) return null
    session.fitWidthPx = opts.fitWidthPx
    const rebuilt = rebuildSlide(session, slideIndex)
    if (!rebuilt) return null
    const warning = mediaPlaybackWarning(kind, ext, bytes)
    return {
      slide: rebuilt,
      sourceId: txn.records![0]!.created![0]!,
      ...(warning ? { warning } : {}),
    }
  }

  // Show a dialog to pick video/audio and embed it.
  ipcMain.handle(
    'slides:insert-media',
    async (e, slideIndex: number, kind: 'video' | 'audio', fitWidthPx: number) => {
      const session = sessions.get(e.sender.id)
      if (!session || !session.opened.deck.slides[slideIndex]) return null
      const parent = dialogParent()
      const filters =
        kind === 'video'
          ? [{ name: tm('filterVideo'), extensions: [...VIDEO_EXTS] }]
          : [{ name: tm('filterAudio'), extensions: [...AUDIO_EXTS] }]
      const options = {
        title: kind === 'video' ? tm('dlgInsertVideo') : tm('dlgInsertAudio'),
        properties: ['openFile' as const],
        filters,
      }
      const r = await showOpenDialogWithMemory(dialog, parent, options)
      if (r.canceled || !r.filePaths[0]) return null
      const filePath = r.filePaths[0]
      const bytes = new Uint8Array(await readFile(filePath))
      const ext = filePath.split('.').pop()!.toLowerCase()
      const fileName = baseName(filePath)

      // Warn up front, before the file lands on the slide
      const detail = mediaPlaybackWarning(kind, ext, bytes)
      if (detail) {
        const warn = {
          type: 'warning' as const,
          buttons: [tm('legacyPptOk')],
          message: tm('mediaUnsupportedTitle'),
          detail,
        }
        if (parent) await dialog.showMessageBox(parent, warn)
        else await dialog.showMessageBox(warn)
      }

      const result = await embedMedia(session, slideIndex, kind, bytes, ext, fileName, {
        filePath,
        fitWidthPx,
      })
      return result ? { slide: result.slide, sourceId: result.sourceId } : null
    },
  )

  // Double-click playback: read the media bytes of an audio/video element (embedded converts to dataUrl, external links return as-is)
  const AV_MIME: Record<string, string> = {
    mp4: 'video/mp4',
    m4v: 'video/mp4',
    // Chromium refuses to even load video/quicktime, but demuxes QuickTime bytes
    // fine through the ISO-BMFF path when served as video/mp4
    mov: 'video/mp4',
    webm: 'video/webm',
    avi: 'video/x-msvideo',
    mp3: 'audio/mpeg',
    wav: 'audio/wav',
    m4a: 'audio/mp4',
    aac: 'audio/aac',
    ogg: 'audio/ogg',
  }
  const elementAtAnyDepth = (els: SlideElement[], id: string): SlideElement | undefined => {
    for (const el of els) {
      if (el.id === id) return el
      const below =
        el.type === 'group' ? elementAtAnyDepth((el as GroupElement).children, id) : undefined
      if (below) return below
    }
    return undefined
  }
  ipcMain.handle('slides:get-effect-sound-url', (e, slideIndex: number, rId: string) => {
    const session = showDeck(e.sender.id)
    const sound = session && readSlideSoundBytes(session.opened, slideIndex, rId)
    if (!sound) return null
    const mime = AV_MIME[sound.ext] ?? 'audio/wav'
    return `data:${mime};base64,${Buffer.from(sound.bytes).toString('base64')}`
  })

  ipcMain.handle('slides:media-data', (e, slideIndex: number, sourceId: string) => {
    const session = showDeck(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    if (!session || !slide) return null
    const el = elementAtAnyDepth(slide.elements, sourceId)
    if (!el || el.type !== 'picture') return null
    const media = (
      el as { media?: { kind: 'video' | 'audio'; target?: string; external?: boolean } }
    ).media
    if (!media?.target) return null
    if (media.external) return { kind: media.kind, dataUrl: media.target }
    const bytes = session.opened.archive.readBytes(media.target)
    if (!bytes) return null
    const ext = media.target.split('.').pop()?.toLowerCase() ?? ''
    const mime = AV_MIME[ext] ?? (media.kind === 'video' ? 'video/mp4' : 'audio/mpeg')
    return {
      kind: media.kind,
      dataUrl: `data:${mime};base64,${Buffer.from(bytes).toString('base64')}`,
    }
  })

  // Media recorded by the renderer (screen-recording webm) or dropped on the canvas: placed like an inserted file
  ipcMain.handle('slides:add-media-bytes', async (event, op: AddMediaBytesOp) => {
    const session = sessions.get(event.sender.id)
    if (!session || !session.opened.deck.slides[op.slideIndex]) return null
    let bytes: Uint8Array
    try {
      if (
        'path' in op &&
        // canvas media drops are OS drops: the preload bridge records their
        // paths in the ledger, and the embed verifies against it
        !sharedPathGrants().has(event.sender.id, op.path)
      ) {
        return null
      }
      bytes =
        'path' in op
          ? new Uint8Array(await readFile(op.path))
          : new Uint8Array(Buffer.from(op.base64, 'base64'))
    } catch {
      return null
    }
    const deckSize = session.opened.deck.size
    const scale = op.fitWidthPx / (deckSize.cx / EMU_PER_PX_96)
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    return embedMedia(session, op.slideIndex, op.kind, bytes, op.ext, op.name, {
      filePath: 'path' in op ? op.path : undefined,
      natural: op.natural,
      center: op.centerPx ? { x: toEmu(op.centerPx.x), y: toEmu(op.centerPx.y) } : undefined,
      fitWidthPx: op.fitWidthPx,
    })
  })

  // 3D model (simplified): glb embed + poster placeholder image
  ipcMain.handle('slides:pick-model3d', async () => {
    const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
      title: tm('dlgInsert3d'),
      properties: ['openFile' as const],
      filters: [{ name: tm('filter3d'), extensions: ['glb'] }],
    })
    if (r.canceled || !r.filePaths[0]) return null
    const bytes = await readFile(r.filePaths[0])
    return { name: baseName(r.filePaths[0]), bytes: new Uint8Array(bytes) }
  })

  ipcMain.handle('slides:add-model3d', (e, op: AddModel3dOp) => {
    const session = sessions.get(e.sender.id)
    if (!session || !session.opened.deck.slides[op.slideIndex]) return null
    const deckSize = session.opened.deck.size
    const cy = Math.round(deckSize.cy * 0.5)
    const cx = Math.round(cy * op.aspect)
    const txn = sessionTxn(session, {
      ops: [
        {
          op: 'addModel3d',
          target: { slide: op.slideIndex },
          bytes: op.bytes,
          ext: 'glb',
          ...(op.posterBase64
            ? {
                poster: {
                  bytes: new Uint8Array(Buffer.from(op.posterBase64, 'base64')),
                  ext: 'png',
                },
              }
            : {}),
          offset: {
            x: Math.round((deckSize.cx - cx) / 2),
            y: Math.round((deckSize.cy - cy) / 2),
            cx,
            cy,
          },
          name: op.name,
        },
      ],
    })
    if (!txn) return null
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, op.slideIndex)
    return rebuilt ? { slide: rebuilt, sourceId: txn.records![0]!.created![0]! } : null
  })

  ipcMain.handle('slides:model3d-data', (e, slideIndex: number, sourceId: string) => {
    const session = sessions.get(e.sender.id)
    const el = session?.opened.deck.slides[slideIndex]?.elements.find((x) => x.id === sourceId)
    const target = el?.type === 'picture' ? el.model3d?.target : undefined
    const bytes = target ? session!.opened.archive.readBytes(target) : undefined
    return bytes ? new Uint8Array(bytes) : null
  })

  ipcMain.handle('slides:set-model3d-view', (e, op: SetModel3dViewOp) => {
    const session = sessions.get(e.sender.id)
    if (!session?.opened.deck.slides[op.slideIndex]) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setModel3dView',
          target: { slide: op.slideIndex, el: op.sourceId },
          ...op.rot,
          ...(op.posterBase64 ? { poster: op.posterBase64, posterExt: 'png' } : {}),
        },
      ],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:set-link', (e, op: SetLinkOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    // A javascript:/file: target must never be saved into the package.
    if (
      op.target?.kind === 'url' &&
      safeExternalUrl(op.target.url, { allowedProtocols: DECK_LINK_PROTOCOLS }) === null
    ) {
      return null
    }
    const r = sessionTxn(session, {
      ops: [{ op: 'setLink', target: { slide: op.slideIndex, el: op.sourceId }, link: op.target }],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  ipcMain.handle('slides:get-link', (e, slideIndex: number, sourceId: string) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    return getElementLink(session.opened, slideIndex, sourceId)
  })

  ipcMain.handle('slides:get-slide-links', (e, slideIndex: number) => {
    const session = showDeck(e.sender.id)
    if (!session) return []
    return getSlideLinks(session.opened, slideIndex).map(({ elementId, target }) => ({
      sourceId: elementId,
      target,
    }))
  })

  ipcMain.handle('slides:get-run-links', (e, slideIndex: number) => {
    const session = showDeck(e.sender.id)
    if (!session) return []
    return getRunLinks(session.opened, slideIndex).map(({ elementId, ...rest }) => ({
      sourceId: elementId,
      ...rest,
    }))
  })

  ipcMain.handle(
    'slides:get-actions',
    (e, slideIndex: number, sourceId: string, groupId?: string) => {
      const session = sessions.get(e.sender.id)
      const slide = session?.opened.deck.slides[slideIndex]
      if (!session || !slide) return {}
      if (groupId) return getElementActions(session.opened, slideIndex, sourceId, groupId)
      const el = slide.elements.find((x) => matchesElementRef(x, sourceId))
      return el ? getElementActions(session.opened, slideIndex, el.id) : {}
    },
  )

  ipcMain.handle('slides:set-actions', (e, op: SetActionsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    // A javascript:/file: target must never be saved into the package as a URL link;
    // a link to a file is one the show asks about before it opens anything.
    for (const action of [op.click, op.hover]) {
      const link = action?.link
      if (
        link?.kind === 'url' &&
        safeExternalUrl(link.url, { allowedProtocols: DECK_LINK_PROTOCOLS }) === null
      ) {
        return null
      }
      if (
        (link?.kind === 'file' || link?.kind === 'presentation') &&
        actionFilePath(link.target, session.path ?? null) === null
      ) {
        return null
      }
    }
    const elements = () => session.opened.deck.slides[op.slideIndex]?.elements ?? []
    const topId = op.groupId ?? op.sourceId
    const top = elements().find((x) => matchesElementRef(x, topId))
    if (!top) return null
    const ref = elementDurableId(top) ?? topId
    // a member is found again by its place in the group: the re-read gives every object a new id
    const place = op.groupId ? memberPlace(top, op.sourceId) : []
    if (!place) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setAction',
          target: { slide: op.slideIndex, el: op.sourceId },
          ...(op.groupId ? { group: op.groupId } : {}),
          ...(op.click !== undefined ? { click: op.click } : {}),
          ...(op.hover !== undefined ? { hover: op.hover } : {}),
        },
      ],
    })
    const rebuilt = r && rebuildSlide(session, op.slideIndex)
    if (!rebuilt) return null
    const topAfter = elements().find((x) => matchesElementRef(x, ref))
    let after = topAfter
    for (const i of place) after = (after as { children?: SlideElement[] })?.children?.[i]
    return {
      slide: rebuilt,
      sourceId: after?.id ?? op.sourceId,
      ...(op.groupId && topAfter ? { groupId: topAfter.id } : {}),
    }
  })

  ipcMain.handle('slides:get-slide-actions', (e, slideIndex: number) => {
    const session = showDeck(e.sender.id)
    if (!session) return []
    return getSlideActions(session.opened, slideIndex).map(({ elementId, ...actions }) => ({
      sourceId: elementId,
      ...actions,
    }))
  })

  ipcMain.handle(
    'slides:pick-action-file',
    async (
      e,
      kind: 'file' | 'presentation',
      labels: { title: string; filter: string },
    ): Promise<ActionFilePick | null> => {
      const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
        title: labels.title,
        properties: ['openFile' as const],
        ...(kind === 'presentation'
          ? { filters: [{ name: labels.filter, extensions: LINKED_DECK_EXTS }] }
          : {}),
      })
      const path = r.filePaths[0]
      if (r.canceled || !path) return null
      const pick = { target: pathToFileURL(path).href, name: basename(path) }
      if (kind !== 'presentation') return pick
      try {
        const other = await openPptx(new Uint8Array(await readFile(path)))
        const ids = [
          ...(other.archive.readText('ppt/presentation.xml') ?? '').matchAll(
            /<p:sldId\b[^>]*\bid="(\d+)"/g,
          ),
        ].map((m) => Number(m[1]))
        const titles = readDeckProperties(other).contents.titles
        const previews = await (async () => {
          await shapedMetricsReady()
          adoptEmbeddedFonts(other)
          return buildAllRenderSlides(other, sessions.get(e.sender.id)?.fitWidthPx ?? 960)
        })().catch(() => null)
        return {
          ...pick,
          slides: titles,
          ...(ids.length === titles.length ? { slideIds: ids } : {}),
          ...(previews?.length === titles.length ? { previews } : {}),
        }
      } catch {
        // a deck this app cannot read still opens at its first slide
        return pick
      }
    },
  )

  /**
   * The file a link names, once it may be opened and the reader said yes: the
   * one gate for the system's app and for a presentation played in the show.
   */
  const approvedActionFile = async (
    e: Electron.IpcMainInvokeEvent,
    target: string,
    labels: ActionFileLabels,
  ): Promise<string | null> => {
    const session = showDeck(e.sender.id)
    if (!session || typeof target !== 'string') return null
    const path = actionFilePath(target, session.path ?? null)
    const parent = BrowserWindow.fromWebContents(e.sender) ?? dialogParent()
    const say = async (options: Electron.MessageBoxOptions) =>
      parent ? dialog.showMessageBox(parent, options) : dialog.showMessageBox(options)
    const isFile = path
      ? await stat(path).then(
          (st) => st.isFile(),
          () => false,
        )
      : false
    if (!path || !isFile || opensAsProgram(path)) {
      await say({
        type: 'warning',
        message: path && isFile ? labels.blocked : labels.missing,
        detail: path ?? target,
      })
      return null
    }
    // the deck may come from anyone: nothing on this machine opens without a yes
    const r = await say({
      type: 'question',
      buttons: [labels.open, labels.cancel],
      defaultId: 1,
      cancelId: 1,
      message: labels.ask.replace('{name}', basename(path)),
      detail: `${path}\n\n${labels.warn}`,
    })
    return r.response === 0 ? path : null
  }

  ipcMain.handle(
    'slides:open-action-file',
    async (e, target: string, labels: ActionFileLabels): Promise<boolean> => {
      const path = await approvedActionFile(e, target, labels)
      return !!path && (await shell.openPath(path)) === ''
    },
  )

  ipcMain.handle(
    'slides:open-linked-deck',
    async (e, link: LinkedDeckRef, labels: ActionFileLabels): Promise<LinkedDeck | null> => {
      const path = await approvedActionFile(e, link?.target, labels)
      const own = sessions.get(e.sender.id)
      if (!path || !own) return null
      const linked = await readLinkedDeck(path, own.fitWidthPx).catch(() => null)
      if (!linked) {
        // not a deck this app plays: the system's app for it, as before
        await shell.openPath(path)
        return null
      }
      try {
        const deck = {
          slides: buildAllRenderSlides(linked.opened, linked.fitWidthPx),
          startAt: linkedDeckSlide(linked.opened, link),
          customShows: readCustomShows(linked.opened),
          canKeepInk: !!linkedDeckOwner(linked) || deckExtension(path) === 'pptx',
          notes: linked.opened.deck.slides.map((s) => ({
            text: getSlideNotes(linked.opened.archive, s.path),
            equations: getSlideNotesEquations(linked.opened.archive, s.path),
          })),
        }
        pendingLinkedDecks.set(e.sender.id, linked)
        return deck
      } catch {
        // a deck that opened but cannot be laid out: the show carries on without it
        return null
      }
    },
  )

  ipcMain.handle('slides:activate-linked-deck', (e) => {
    const linked = pendingLinkedDecks.get(e.sender.id)
    if (!linked) return false
    pendingLinkedDecks.delete(e.sender.id)
    linkedDecks.set(e.sender.id, [...(linkedDecks.get(e.sender.id) ?? []), linked])
    return true
  })

  /**
   * Keep on the ink question of a linked presentation's show. One a window has open takes
   * the ink as an edit of its own. One read from its file closes with the show, so it is
   * asked about as PowerPoint asks, and Save writes the file.
   */
  ipcMain.handle(
    'slides:keep-linked-deck-ink',
    async (e, op: AddInkToSlidesOp): Promise<LinkedInkKept> => {
      const linked = linkedDecks.get(e.sender.id)?.at(-1)
      if (!linked) return 'discarded'
      const opsOn = (deck: Pick<Session, 'opened'>) =>
        op.slides
          .filter((s) => deck.opened.deck.slides[s.slideIndex] && s.ink.strokes.length)
          .map((s) => inkPartOp(deck, s.slideIndex, op.fitWidthPx, s.ink))
      if (!opsOn(linked).length) return 'discarded'
      const keepInWindow = (owner: Session): LinkedInkKept => {
        const ops = opsOn(owner)
        if (!ops.length) return 'discarded'
        // not written: the show stays up with the ink, as on Cancel
        if (!sessionTxn(owner, { ops })) return 'cancel'
        const payload = {
          slides: buildAllRenderSlides(owner.opened, owner.fitWidthPx),
          size: { cx: owner.opened.deck.size.cx, cy: owner.opened.deck.size.cy },
        }
        for (const id of attachedIds(owner))
          webContents.fromId(id)?.send('slides:deck-changed', payload)
        return 'kept'
      }
      const owner = linkedDeckOwner(linked)
      if (owner) return keepInWindow(owner)
      if (deckExtension(linked.path ?? '') !== 'pptx') return 'discarded'
      const parent = BrowserWindow.fromWebContents(e.sender) ?? dialogParent()
      const options = {
        type: 'warning' as const,
        message: tm('linkedSaveMsg', { path: linked.path! }),
        buttons: [tm('menuSave'), tm('btnDontSave'), tm('btnCancel')],
        defaultId: 0,
        cancelId: 2,
        noLink: true,
      }
      const { response } = parent
        ? await dialog.showMessageBox(parent, options)
        : await dialog.showMessageBox(options)
      if (response === 2) return 'cancel'
      if (response === 1) return 'discarded'
      // the show went on without this presentation while the question was up
      if (linkedDecks.get(e.sender.id)?.at(-1) !== linked) return 'discarded'
      const shown = linked.opened
      try {
        // a window may have saved the file since the link read it: the ink goes onto what is there now
        const now = await readLinkedDeck(linked.path!, linked.fitWidthPx)
        // checked after the read too: a window opened while it ran holds the file
        const opened = linkedDeckOwner(linked) ?? (now && linkedDeckOwner(now))
        if (opened) return keepInWindow(opened)
        const ops = now ? opsOn(now) : []
        if (!now || !ops.length) throw new Error(`${linked.path}: ${tm('errUnreadable')}`)
        if (!runTxn(now.opened, { ops }).applied) return 'cancel'
        linked.opened = now.opened
        await writeDeckFile(linked.opened, linked.path!)
        return 'kept'
      } catch (err) {
        // the ink went onto a copy: the show keeps the deck it plays, and stays up with its ink
        linked.opened = shown
        await dialog.showMessageBox({ type: 'error', message: String(err) })
        return 'cancel'
      }
    },
  )

  ipcMain.handle('slides:linked-deck-slides', (e) => {
    const linked = linkedDecks.get(e.sender.id)?.at(-1)
    if (!linked) return null
    // a window that opened the file since holds the ink
    const deck = linkedDeckOwner(linked) ?? linked
    return buildAllRenderSlides(deck.opened, linked.fitWidthPx)
  })

  ipcMain.handle('slides:close-linked-deck', (e, pendingOnly?: boolean) => {
    pendingLinkedDecks.delete(e.sender.id)
    const frames = linkedDecks.get(e.sender.id)
    if (pendingOnly || !frames) return
    if (frames.length <= 1) linkedDecks.delete(e.sender.id)
    else linkedDecks.set(e.sender.id, frames.slice(0, -1))
  })

  ipcMain.handle('slides:get-action-sound-url', (e, slideIndex: number, rId: string) => {
    const session = showDeck(e.sender.id)
    const bytes = session && readActionSoundBytes(session.opened, slideIndex, rId)
    return bytes ? `data:audio/wav;base64,${Buffer.from(bytes).toString('base64')}` : null
  })

  /** The picture an object shown as content carries, sized in EMU; null when the file cannot be drawn. */
  const objectPreview = async (bytes: Uint8Array, ext: string): Promise<OlePreview | null> => {
    const drawn = await runtime.renderObjectPreview?.(bytes, ext).catch(() => null)
    if (!drawn || !(drawn.widthPt > 0) || !(drawn.heightPt > 0)) return null
    return {
      png: drawn.png,
      cx: Math.round(drawn.widthPt * EMU_PER_PT),
      cy: Math.round(drawn.heightPt * EMU_PER_PT),
    }
  }

  const MAX_PACKAGE_OBJECT_BYTES = 512 * 1024 * 1024

  // Insert > Object: the renderer never names a path; it gets a token for the file the user picked
  // any other file goes in as a Package object, except what the system would run
  const pickedObjects = new Map<string, { senderId: number; path: string; ext: OleObjectExt }>()
  ipcMain.handle('slides:pick-object-file', async (e) => {
    const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
      title: tm('dlgInsertObject'),
      properties: ['openFile' as const],
      filters: [
        { name: tm('filterOfficeFiles'), extensions: Object.keys(OLE_PACKAGE_KINDS) },
        { name: tm('filterAll'), extensions: ['*'] },
      ],
    })
    const path = r.filePaths[0]
    if (r.canceled || !path) return null
    if (opensAsProgram(path)) return { blocked: true as const }
    const named = extname(path).slice(1).toLowerCase()
    const ext = isOlePackageExt(named) ? named : 'bin'
    for (const [token, picked] of pickedObjects) {
      if (picked.senderId === e.sender.id) pickedObjects.delete(token)
    }
    const token = randomUUID()
    pickedObjects.set(token, { senderId: e.sender.id, path, ext })
    return { token, name: basename(path), ext: named }
  })

  ipcMain.handle('slides:insert-object', async (e, op: InsertObjectOp) => {
    const session = sessions.get(e.sender.id)
    if (!session?.opened.deck.slides[op.slideIndex]) return null
    const slidePath = session.opened.deck.slides[op.slideIndex]!.path
    let bytes: Uint8Array
    let ext: OleObjectExt
    if (op.create) {
      if (!NEW_OLE_EXTS.includes(op.create)) return null
      ext = op.create
      bytes = await blankOlePackage(op.create)
    } else {
      const picked = op.token ? pickedObjects.get(op.token) : undefined
      if (!op.token || picked?.senderId !== e.sender.id) return null
      pickedObjects.delete(op.token)
      ext = picked.ext
      try {
        bytes = new Uint8Array(await readFile(picked.path))
      } catch {
        return null
      }
      if (ext === 'bin')
        bytes = writePackageObject({ fileName: basename(picked.path), data: bytes })
    }
    const preview =
      op.displayAsIcon === false && ext !== 'bin' ? await objectPreview(bytes, ext) : null
    // the await let other edits in: the slide may have moved or gone
    const at = session.opened.deck.slides.findIndex((s) => s.path === slidePath)
    if (sessions.get(e.sender.id) !== session || at < 0) return null
    const deckSize = session.opened.deck.size
    const scale = op.fitWidthPx / (deckSize.cx / EMU_PER_PX_96)
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    // content comes in at its own size (a slide at half of it), brought down to the slide when larger
    const own = ext !== 'bin' && OLE_PACKAGE_KINDS[ext].progId.startsWith('PowerPoint') ? 0.5 : 1
    const fit = preview ? Math.min(own, deckSize.cx / preview.cx, deckSize.cy / preview.cy) : 1
    const cx = Math.max(1, preview ? Math.round(preview.cx * fit) : toEmu(op.wPx))
    const cy = Math.max(1, preview ? Math.round(preview.cy * fit) : toEmu(op.hPx))
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addOleObject',
          target: { slide: at },
          bytes,
          ext,
          icon: preview?.png ?? new Uint8Array(Buffer.from(op.iconBase64, 'base64')),
          ...(preview ? { content: { cx: preview.cx, cy: preview.cy } } : {}),
          offset: {
            x: Math.round((deckSize.cx - cx) / 2),
            y: Math.round((deckSize.cy - cy) / 2),
            cx,
            cy,
          },
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    const rebuilt = rebuildSlide(session, at)
    return rebuilt
      ? {
          slide: rebuilt,
          slideIndex: at,
          sourceId: r.records![0]!.created![0]!,
          asContent: !!preview,
        }
      : null
  })

  // Copies of embedded files out for editing, by the folder each sits in: what the
  // file's app saves there goes back into the object it came from.
  const openObjects = new Map<string, { wcId: number; close: () => void }>()
  const closeOpenObjects = (wcId: number) => {
    for (const [dir, watched] of openObjects) {
      if (watched.wcId !== wcId) continue
      watched.close()
      openObjects.delete(dir)
    }
  }

  const followObjectCopy = (
    wc: WebContents,
    file: string,
    slidePath: string,
    ref: string,
    opened: Uint8Array,
    /** `bin`: the file is the one a Package object carries */
    ext: OleObjectExt,
  ) => {
    const dir = dirname(file)
    let last: Buffer = Buffer.from(opened)
    let timer: ReturnType<typeof setTimeout> | null = null
    const takeBack = async () => {
      const session = sessions.get(wc.id)
      const slideIndex = session?.opened.deck.slides.findIndex((s) => s.path === slidePath) ?? -1
      if (!session || slideIndex < 0) return
      let bytes: Buffer
      try {
        bytes = await readFile(file)
      } catch {
        // between the app's delete and its rename of the new copy
        return
      }
      if (bytes.length === 0 || bytes.equals(last)) return
      const slide = session.opened.deck.slides[slideIndex]!
      const shown = findOleObject(slide, ref)?.el
      let data: Uint8Array | null = new Uint8Array(bytes)
      let preview: Awaited<ReturnType<typeof objectPreview>> = null
      if (ext === 'bin') {
        const held = shown ? readOlePackage(session.opened, slide, shown) : null
        data =
          held?.ext === 'bin' && bytes.length <= MAX_PACKAGE_OBJECT_BYTES
            ? rewritePackageObject(held.bytes, data, MAX_PACKAGE_OBJECT_BYTES)
            : null
      } else if (shown && oleShowsContent(shown, slide)) {
        preview = await objectPreview(data, ext)
      }
      if (!data) return
      const at = session.opened.deck.slides.findIndex((s) => s.path === slidePath)
      if (sessions.get(wc.id) !== session || at < 0) return
      // found again after the await: it may have been grouped, ungrouped or deleted meanwhile
      const now = findOleObject(session.opened.deck.slides[at]!, ref)
      if (!now) return
      const r = sessionTxn(session, {
        ops: [
          {
            op: 'setOleObjectData',
            target: { slide: at, el: ref },
            ...(now.group ? { group: now.group } : {}),
            bytes: data,
            ...(preview ? { preview } : {}),
          },
        ],
      })
      if (!r) return
      last = bytes
      markMetaDirty(session)
      if (!preview) return
      const payload = {
        slides: buildAllRenderSlides(session.opened, session.fitWidthPx),
        size: { cx: session.opened.deck.size.cx, cy: session.opened.deck.size.cy },
      }
      for (const id of attachedIds(session))
        webContents.fromId(id)?.send('slides:deck-changed', payload)
    }
    // one at a time: drawing the picture takes a while, and a later save must not land first
    let queue: Promise<void> = Promise.resolve()
    // the folder, not the file: an app that saves by rename leaves a watch on the file behind
    const watcher = watch(dir, () => {
      if (timer) clearTimeout(timer)
      timer = setTimeout(() => {
        queue = queue.then(takeBack).catch(() => {})
      }, 600)
    })
    watcher.on('error', () => {})
    openObjects.set(dir, {
      wcId: wc.id,
      close: () => {
        if (timer) clearTimeout(timer)
        watcher.close()
      },
    })
    wc.once('destroyed', () => closeOpenObjects(wc.id))
  }

  /**
   * A Package object's file, out as a copy for the system to open: never what the
   * system would run, and (the deck may come from anyone) only after a yes.
   * `opened` is told where the copy went.
   */
  const openPackagedFile = async (
    wc: WebContents,
    bin: Uint8Array,
    labels: ActionFileLabels,
    opened: (file: string, data: Uint8Array) => void,
  ): Promise<boolean> => {
    const packed = readPackageObject(bin, MAX_PACKAGE_OBJECT_BYTES)
    const name = packed && embeddedFileName(packed.fileName)
    if (!packed || !name) return false
    const parent = BrowserWindow.fromWebContents(wc) ?? dialogParent()
    const say = async (options: Electron.MessageBoxOptions) =>
      parent ? dialog.showMessageBox(parent, options) : dialog.showMessageBox(options)
    // told or asked here: either way the caller has nothing left to report
    if (opensAsProgram(name)) {
      await say({ type: 'warning', message: labels.blocked, detail: name })
      return true
    }
    const r = await say({
      type: 'question',
      buttons: [labels.open, labels.cancel],
      defaultId: 1,
      cancelId: 1,
      message: labels.ask.replace('{name}', name),
      detail: labels.warn,
    })
    if (r.response !== 0) return true
    const dir = join(app.getPath('temp'), 'genoffice-embedded-objects', randomUUID())
    await mkdir(dir, { recursive: true })
    const file = join(dir, name)
    await writeFile(file, packed.data)
    if ((await shell.openPath(file)) !== '') return false
    opened(file, packed.data)
    return true
  }

  ipcMain.handle(
    'slides:open-object',
    async (e, slideIndex: number, sourceId: string, labels: ActionFileLabels) => {
      const session = sessions.get(e.sender.id)
      const slide = session?.opened.deck.slides[slideIndex]
      const found = slide ? findOleObject(slide, sourceId) : null
      const pkg = session && slide && found ? readOlePackage(session.opened, slide, found.el) : null
      if (!session || !slide || !found || !pkg) return false
      try {
        const { ref } = found
        if (pkg.ext === 'bin') {
          return await openPackagedFile(e.sender, pkg.bytes, labels, (file, data) => {
            if (!session.readOnly) followObjectCopy(e.sender, file, slide.path, ref, data, 'bin')
          })
        }
        const dir = join(app.getPath('temp'), 'genoffice-embedded-objects', randomUUID())
        await mkdir(dir, { recursive: true })
        const file = join(dir, `${OLE_PACKAGE_KINDS[pkg.ext].name}.${pkg.ext}`)
        await writeFile(file, pkg.bytes)
        if ((await shell.openPath(file)) !== '') return false
        if (!session.readOnly) {
          followObjectCopy(e.sender, file, slide.path, ref, pkg.bytes, pkg.ext)
        }
        return true
      } catch {
        return false
      }
    },
  )

  const inkPictureOp = (
    session: Session,
    slideIndex: number,
    fitWidthPx: number,
    ink: Omit<AddInkOp, 'slideIndex' | 'fitWidthPx'>,
    seq: number,
  ) => {
    const scale = fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    const toEmu = (px: number) => Math.round((px / scale) * EMU_PER_PX_96)
    return {
      op: 'addPicture' as const,
      target: { slide: slideIndex },
      bytes: new Uint8Array(Buffer.from(ink.base64, 'base64')),
      ext: 'png',
      offset: {
        x: toEmu(ink.xPx),
        y: toEmu(ink.yPx),
        cx: Math.max(1, toEmu(ink.wPx)),
        cy: Math.max(1, toEmu(ink.hPx)),
      },
      name: `aislides-ink ${Date.now().toString(36)}${seq.toString(36)}`,
      descr: ink.payload,
    }
  }

  const inkStrokeOp = (
    session: Session,
    slideIndex: number,
    fitWidthPx: number,
    ink: InkStrokeOp,
  ) => {
    const scale = fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    return {
      op: 'addInk' as const,
      target: { slide: slideIndex },
      points: ink.points.map((px) => Math.round((px / scale) * EMU_PER_PX_96)),
      color: ink.color,
      tool: ink.tool,
      ...(ink.brush ? { brush: ink.brush } : {}),
      picture: new Uint8Array(Buffer.from(ink.base64, 'base64')),
    }
  }

  const inkPartOp = (
    session: Pick<Session, 'opened'>,
    slideIndex: number,
    fitWidthPx: number,
    ink: InkPartOp,
  ) => {
    const scale = fitWidthPx / (session.opened.deck.size.cx / EMU_PER_PX_96)
    return {
      op: 'addInk' as const,
      target: { slide: slideIndex },
      strokes: ink.strokes.map((s) => ({
        ...s,
        points: s.points.map((px) => Math.round((px / scale) * EMU_PER_PX_96)),
      })),
      picture: new Uint8Array(Buffer.from(ink.base64, 'base64')),
    }
  }

  ipcMain.handle('slides:replace-ink', (e, op: ReplaceInkOp) => {
    const session = sessions.get(e.sender.id)
    if (!session?.opened.deck.slides[op.slideIndex] || !op.remove.length) return null
    const r = sessionTxn(session, {
      ops: [
        ...op.remove.map((id) => ({
          op: 'deleteElement' as const,
          target: { slide: op.slideIndex, el: id },
        })),
        ...op.add.map((ink, i) => inkPictureOp(session, op.slideIndex, op.fitWidthPx, ink, i)),
        ...(op.strokes ?? []).map((ink) => inkStrokeOp(session, op.slideIndex, op.fitWidthPx, ink)),
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    return rebuildSlide(session, op.slideIndex)
  })

  ipcMain.handle('slides:add-ink-to-slides', (e, op: AddInkToSlidesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const ops = op.slides
      .filter((s) => session.opened.deck.slides[s.slideIndex] && s.ink.strokes.length)
      .map((s) => inkPartOp(session, s.slideIndex, op.fitWidthPx, s.ink))
    if (!ops.length || !sessionTxn(session, { ops })) return null
    session.fitWidthPx = op.fitWidthPx
    return session.opened.deck.slides.map((_, i) => rebuildSlide(session, i))
  })

  ipcMain.handle(
    'slides:delete-ink',
    (e, targets: Array<{ slideIndex: number; sourceIds: string[] }>) => {
      const session = sessions.get(e.sender.id)
      if (!session) return null
      const ops = targets.flatMap((t) =>
        t.sourceIds.map((id) => ({
          op: 'deleteElement' as const,
          target: { slide: t.slideIndex, el: id },
        })),
      )
      if (!ops.length || !sessionTxn(session, { ops })) return null
      return session.opened.deck.slides.map((_, i) => rebuildSlide(session, i))
    },
  )

  ipcMain.handle('slides:screen-sources', (e) =>
    listScreenSources(hostWindowFor(e.sender)?.getMediaSourceId()),
  )

  ipcMain.handle(
    'slides:capture-screen-source',
    async (e, op: { id: string; hideWindow?: boolean }) => {
      const win = op.hideWindow ? hostWindowFor(e.sender) : undefined
      if (!win) return captureScreenSource(op.id)
      // Screen Clipping shows what is behind this window, as PowerPoint steps aside for it
      win.hide()
      try {
        await new Promise((done) => setTimeout(done, 350))
        return await captureScreenSource(op.id)
      } finally {
        win.show()
      }
    },
  )

  ipcMain.handle('slides:apply-header-footer', (e, op: HeaderFooterOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'applyHeaderFooter',
          settings: {
            footer: op.footer ?? null,
            slideNum: !!op.slideNum,
            date: op.date ?? null,
            ...(op.dateAuto ? { dateAuto: true } : {}),
          },
        },
      ],
    })
    if (!r) return null
    session.fitWidthPx = op.fitWidthPx
    return buildAllRenderSlides(session.opened, op.fitWidthPx)
  })

  ipcMain.handle('slides:get-page-header-footer', (e): PageHeaderFooter | null => {
    const session = sessions.get(e.sender.id)
    return session ? readPageHeaderFooter(session.opened.archive) : null
  })

  ipcMain.handle('slides:apply-page-header-footer', (e, settings: PageHeaderFooter): boolean => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const r = sessionTxn(session, { ops: [{ op: 'applyPageHeaderFooter', settings }] })
    if (!r) return false
    markMetaDirty(session)
    return true
  })

  ipcMain.handle('slides:get-header-footer', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    return slide ? readHeaderFooter(slide) : { footer: null, slideNum: false, date: null }
  })

  // Apply a theme (Design tab theme gallery): rewrite theme*.xml colors/fonts. Scheme-referenced
  // content follows and authored colors stay, as in PowerPoint. Resolved colors come from the
  // parse-time inheritance chain, so the deck reparses in memory afterwards.
  ipcMain.handle('slides:apply-theme', (e, op: ApplyThemeOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const payload = {
      op: 'applyTheme',
      name: op.name,
      colors: op.colors,
      ...(op.majorFont ? { majorFont: op.majorFont } : {}),
      ...(op.minorFont ? { minorFont: op.minorFont } : {}),
    }
    // Plan first so an invalid request doesn't clear the redo stack
    const plan = runTxn(session.opened, { ops: [payload], dryRun: true })
    if (plan.failures?.length) return { error: plan.failures[0]!.error }
    pushHistory(session)
    const r = journaledTxn(session, 'edit', { ops: [payload] })
    if (!r.applied) {
      session.undoStack.pop()
      return { error: r.failures?.[0]?.error ?? 'applyTheme failed' }
    }
    const after = r.records![0]!.after as { patched: number }
    if (after.patched === 0) {
      // Nothing matched the spec; the op only baked pending edits — not an undo step
      session.undoStack.pop()
      return null
    }
    // Reparse so every element's resolved colors/fonts refresh. In-memory
    // (reparseDeck) instead of savePptx -> openPptx: the zip roundtrip's
    // contiguous buffer fails on large decks
    session.opened = reparseDeck(session.opened)
    // Reopening cleared element-level dirty; the session-level flag preserves the "unsaved" state (reset on save)
    markMetaDirty(session)
    session.fitWidthPx = op.fitWidthPx
    return buildAllRenderSlides(session.opened, op.fitWidthPx)
  })

  ipcMain.handle('slides:list-replaceable-fonts', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return []
    return listReplaceableFonts(session.opened, session.opened.deck.slides.map(patchSlideXml))
  })

  // Entry surgery like apply-theme: the deck reparses in memory so resolved fonts refresh
  ipcMain.handle('slides:replace-font', (e, op: ReplaceFontOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const payload = { op: 'replaceFont', from: op.from, to: op.to }
    const plan = runTxn(session.opened, { ops: [payload], dryRun: true })
    if (plan.failures?.length) return { error: plan.failures[0]!.error }
    pushHistory(session)
    const r = journaledTxn(session, 'edit', { ops: [payload] })
    if (!r.applied) {
      session.undoStack.pop()
      return { error: r.failures?.[0]?.error ?? 'replaceFont failed' }
    }
    session.opened = reparseDeck(session.opened)
    markMetaDirty(session)
    session.fitWidthPx = op.fitWidthPx
    return buildAllRenderSlides(session.opened, op.fitWidthPx)
  })

  ipcMain.handle('slides:get-theme-colors', (e) => {
    const session = sessions.get(e.sender.id)
    return session ? readThemeScheme(session.opened) : null
  })

  ipcMain.handle('slides:get-theme-palette', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    if (!session || !slide) return null
    try {
      return themePalette(session.opened.archive, slide)
    } catch {
      return null
    }
  })

  // A variant swaps the theme's colour scheme only; the deck reparses so resolved colours refresh
  ipcMain.handle('slides:set-theme-colors', (e, op: SetThemeColorsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const payload = { op: 'setThemeColors', name: op.name, colors: op.colors }
    const plan = runTxn(session.opened, { ops: [payload], dryRun: true })
    if (plan.failures?.length) return null
    pushHistory(session)
    const r = journaledTxn(session, 'edit', { ops: [payload] })
    if (!r.applied) {
      session.undoStack.pop()
      return null
    }
    session.opened = reparseDeck(session.opened)
    markMetaDirty(session)
    session.fitWidthPx = op.fitWidthPx
    return buildAllRenderSlides(session.opened, op.fitWidthPx)
  })

  // Templates live in one folder of their own, where Save as Template… starts and the gallery reads
  const templatesDir = async (): Promise<string> => {
    const dir = join(app.getPath('userData'), 'Templates')
    await mkdir(dir, { recursive: true })
    return dir
  }
  const TEMPLATE_FILE = /\.(potx|pptx)$/i
  const MAX_GALLERY_TEMPLATES = 60
  const MAX_THUMBNAIL_BYTES = 2 * 1024 * 1024

  // A template is a copy of the deck declared as one: the session keeps its own file.
  // `previewPng` is the first slide as the renderer drew it, for a deck with no preview picture.
  ipcMain.handle('slides:save-as-template', async (e, defaultName: string, previewPng?: string) => {
    const session = sessions.get(e.sender.id)
    if (!session) return { ok: false, error: 'no file open' }
    const options = {
      defaultPath: join(await templatesDir(), `${defaultName || tm('untitledDeck')}.potx`),
      filters: [{ name: 'PowerPoint Template', extensions: ['potx'] }],
    }
    const r = await showSaveDialogWithMemory(dialog, dialogParent(), options, getDraftsDir())
    if (r.canceled || !r.filePath) return { ok: false }
    let thumbnail: Uint8Array | undefined
    try {
      const image = previewPng
        ? nativeImage.createFromBuffer(Buffer.from(previewPng, 'base64'))
        : null
      if (image && !image.isEmpty()) thumbnail = image.resize({ width: 256 }).toJPEG(85)
    } catch {
      /* the template is saved without a preview picture */
    }
    try {
      await atomicWriteVia(r.filePath, (tmp) => saveTemplateToFile(session.opened, tmp, thumbnail))
      return { ok: true, path: r.filePath }
    } catch (err) {
      return { ok: false, error: String(err) }
    }
  })

  ipcMain.handle('slides:list-templates', async (): Promise<TemplateEntry[]> => {
    const dir = await templatesDir()
    const names = (await readdir(dir))
      .filter((name) => TEMPLATE_FILE.test(name) && !name.startsWith('.') && !name.startsWith('~$'))
      .sort((a, b) => a.localeCompare(b))
      .slice(0, MAX_GALLERY_TEMPLATES)
    const entries: TemplateEntry[] = []
    for (const name of names) {
      try {
        const picture = await readPackageThumbnail(await readFile(join(dir, name)))
        entries.push(
          picture && picture.data.length <= MAX_THUMBNAIL_BYTES
            ? {
                name,
                thumbnail: `data:${picture.mime};base64,${Buffer.from(picture.data).toString('base64')}`,
              }
            : { name },
        )
      } catch {
        entries.push({ name })
      }
    }
    return entries
  })

  // `fromGallery` names a file of the templates folder; without it the reader picks one
  ipcMain.handle(
    'slides:new-from-template',
    async (e, fitWidthPx: number, fromGallery?: string): Promise<OpenResult | null> => {
      let filePath: string
      if (fromGallery !== undefined) {
        const name = String(fromGallery)
        if (name !== basename(name) || !TEMPLATE_FILE.test(name)) return null
        filePath = join(await templatesDir(), name)
        if (!existsSync(filePath)) return null
      } else {
        const options = {
          defaultPath: await templatesDir(),
          properties: ['openFile' as const],
          filters: [{ name: 'PowerPoint Template', extensions: ['potx'] }],
        }
        const r = await showOpenDialogWithMemory(dialog, dialogParent(), options)
        if (r.canceled || !r.filePaths[0]) return null
        filePath = r.filePaths[0]
      }
      const opened = await openPptx(await readFile(filePath))
      setPackageKind(opened.archive, 'presentation')
      sessions.set(e.sender.id, { path: '', opened, fitWidthPx, undoStack: [], redoStack: [] })
      scheduleHistoryNotify(sessions.get(e.sender.id)!)
      return {
        path: '',
        slides: buildAllRenderSlides(opened, fitWidthPx),
        size: { cx: opened.deck.size.cx, cy: opened.deck.size.cy },
        defaultFont: deckDefaultFont(opened),
      }
    },
  )

  // File > Properties: the docProps parts, and what the file system says about the file
  ipcMain.handle('slides:get-properties', async (e): Promise<DeckPropertiesInfo | null> => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    let file: DeckFileInfo | null = null
    if (session.path) {
      try {
        const info = await stat(session.path)
        file = {
          path: session.path,
          sizeBytes: info.size,
          createdMs: info.birthtimeMs,
          modifiedMs: info.mtimeMs,
        }
      } catch {
        /* a file that is gone has only its stored properties */
      }
    }
    return { ...readDeckProperties(session.opened), file }
  })

  ipcMain.handle('slides:set-properties', (e, changes: DeckPropertyChanges) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const r = sessionTxn(session, { ops: [{ op: 'setProperties', ...changes }] })
    if (!r) return false
    markMetaDirty(session)
    return true
  })

  // File > Always Open Read-Only, and the read-only state the reader chose on opening
  ipcMain.handle('slides:get-read-only', (e): ReadOnlyState => {
    const session = sessions.get(e.sender.id)
    return {
      recommended: !!session && readReadOnlyRecommended(session.opened),
      readOnly: !!session?.readOnly,
      // a deck with no file of its own (new, or made from a template) has nothing to keep from changes
      asked: !!session?.readOnlyAsked || !session?.path,
    }
  })

  ipcMain.handle('slides:set-read-only-recommended', (e, on: boolean) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const r = sessionTxn(session, { ops: [{ op: 'setReadOnlyRecommended', on: !!on }] })
    if (!r) return false
    // whoever sets the mark is editing the deck: it is not asked again in this session
    session.readOnlyAsked = true
    markMetaDirty(session)
    return true
  })

  ipcMain.handle('slides:set-read-only', (e, on: boolean) => {
    const session = sessions.get(e.sender.id)
    if (!session) return
    session.readOnly = !!on
    session.readOnlyAsked = true
    // Grid and Guides chosen while read-only reach the file once it can be edited
    if (!on && session.view) applyViewSettings(session, session.view)
    for (const id of attachedIds(session)) {
      const wc = webContents.fromId(id)
      if (wc && !wc.isDestroyed() && id !== e.sender.id) wc.send('slides:read-only', !!on)
    }
  })

  // File > Rename… / Move…: the deck's own file takes a new name or folder
  const moveOpenDeck = async (
    e: Electron.IpcMainInvokeEvent,
    target: (from: string) => string | null,
  ): Promise<FileMoveResult> => {
    const session = sessions.get(e.sender.id)
    const from = session?.path
    if (!session || !from || !existsSync(from)) return { ok: false, error: 'missing' }
    const to = target(from)
    if (!to) return { ok: false, error: 'badName' }
    if (to === from) return { ok: true, path: from }
    // a case-only rename meets the file itself on a case-insensitive disk
    if (existsSync(to) && !sameFile(from, to)) return { ok: false, error: 'exists' }
    try {
      await moveFile(from, to)
    } catch {
      return { ok: false, error: 'failed' }
    }
    // the recovery copy is keyed on the path
    const recovery = autosavePathFor(from)
    if (existsSync(recovery)) await moveFile(recovery, autosavePathFor(to)).catch(() => {})
    session.path = to
    if (slidesFileMovedHook) slidesFileMovedHook(from, to)
    else await replaceSlidesRecentFile(from, to)
    syncAttachedPaths(session, to)
    return { ok: true, path: to }
  }
  ipcMain.handle('slides:rename-file', (e, name: unknown) =>
    moveOpenDeck(e, (from) => (typeof name === 'string' ? renamedDeckPath(from, name) : null)),
  )
  ipcMain.handle('slides:move-file', async (e): Promise<FileMoveResult | null> => {
    const from = sessions.get(e.sender.id)?.path
    const options = {
      title: tMenu('menuMove').replace(/…$/, ''),
      defaultPath: from ? dirname(from) : undefined,
      properties: ['openDirectory' as const, 'createDirectory' as const],
    }
    const r = await showOpenDialogWithMemory(dialog, dialogParent(), options)
    if (r.canceled || !r.filePaths[0]) return null
    return moveOpenDeck(e, (path) => join(r.filePaths[0]!, basename(path)))
  })

  // The spelling check follows the language of the text being edited. macOS picks the
  // language itself and offers no way to state one, so there this is left alone.
  let spellLanguagesBefore: string[] | null = null
  ipcMain.handle('slides:set-spell-languages', (e, langs: string[] | null) => {
    if (process.platform === 'darwin') return
    const ses = e.sender.session
    const known = ses.availableSpellCheckerLanguages
    const wanted = (langs ?? []).flatMap((tag) => {
      const exact = known.find((k) => k.toLowerCase() === String(tag).toLowerCase())
      const base = known.find((k) => k.toLowerCase() === String(tag).split('-')[0]!.toLowerCase())
      return exact ? [exact] : base ? [base] : []
    })
    try {
      if (wanted.length) {
        spellLanguagesBefore ??= ses.getSpellCheckerLanguages()
        ses.setSpellCheckerLanguages([...new Set(wanted)])
      } else if (spellLanguagesBefore) {
        ses.setSpellCheckerLanguages(spellLanguagesBefore)
        spellLanguagesBefore = null
      }
    } catch {
      /* a language the checker refuses leaves it as it was */
    }
  })

  ipcMain.handle('slides:set-transition', (e, op: SetTransitionOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const slides = session.opened.deck.slides
    const idxs =
      op.slideIndex === -1 ? slides.map((_, i) => i) : slides[op.slideIndex] ? [op.slideIndex] : []
    if (idxs.length === 0) return false
    const r = sessionTxn(session, {
      ops: idxs.map((i) => ({
        op: 'setTransition',
        target: { slide: i },
        kind: op.kind,
        ...(op.variant ? { variant: op.variant } : {}),
      })),
    })
    return r !== null
  })

  // left out for a slide without one
  const transitionSound = (slide: Slide): { sound?: TransitionSound } => {
    const sound = readSlideTransitionSoundXml(slide.bodySuffix)
    if (sound.kind === 'none') return {}
    return {
      sound:
        sound.kind === 'file'
          ? { kind: 'file', name: sound.name, loop: sound.loop }
          : { kind: 'stop' },
    }
  }
  const transitionInfo = (slide: Slide): TransitionInfo => ({
    kind: getSlideTransition(slide),
    ...getSlideTransitionOptions(slide),
    advanceMs: getSlideAdvanceTime(slide),
    ...transitionSound(slide),
  })

  ipcMain.handle('slides:set-transition-sound', (e, op: SetTransitionSoundOp) => {
    const session = sessions.get(e.sender.id)
    if (!session?.opened.deck.slides[op.slideIndex]) return false
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'setTransitionSound',
          target: { slide: op.slideIndex },
          ...(op.sound !== undefined ? { sound: op.sound } : { loop: op.loop }),
        },
      ],
    })
    return r !== null
  })

  ipcMain.handle('slides:pick-sound-file', async (_e, title: string) => {
    const r = await showOpenDialogWithMemory(dialog, dialogParent(), {
      title,
      properties: ['openFile' as const],
      filters: [{ name: 'WAV', extensions: ['wav'] }],
    })
    if (r.canceled || !r.filePaths[0]) return null
    const bytes = await readFile(r.filePaths[0])
    return { name: basename(r.filePaths[0]), wavBase64: bytes.toString('base64') }
  })

  ipcMain.handle('slides:get-transition-sound-url', (e, slideIndex: number) => {
    const session = showDeck(e.sender.id)
    const bytes = session && readSlideTransitionSoundBytes(session.opened, slideIndex)
    return bytes ? `data:audio/wav;base64,${Buffer.from(bytes).toString('base64')}` : null
  })

  ipcMain.handle(
    'slides:get-transition-info',
    (e, slideIndex: number, show?: true): TransitionInfo => {
      const slide = deckRead(e.sender.id, show)?.opened.deck.slides[slideIndex]
      return slide
        ? transitionInfo(slide)
        : { kind: 'none', variant: null, durationMs: null, advanceOnClick: true, advanceMs: null }
    },
  )

  ipcMain.handle('slides:set-transition-options', (e, op: SetTransitionOptionsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session?.opened.deck.slides[op.slideIndex]) return false
    const target = { slide: op.slideIndex }
    const { variant, durationMs, advanceOnClick, advanceMs } = op
    const r = sessionTxn(session, {
      ops: [
        ...(variant !== undefined || durationMs !== undefined || advanceOnClick !== undefined
          ? [{ op: 'setTransitionOptions', target, variant, durationMs, advanceOnClick }]
          : []),
        ...(advanceMs !== undefined ? [{ op: 'setAdvanceTime', target, ms: advanceMs }] : []),
      ],
    })
    return r !== null
  })

  ipcMain.handle('slides:apply-transition-to-all', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    if (!session?.opened.deck.slides[slideIndex]) return false
    // no other slide to give it to: nothing is written, and the caller is told so
    if (session.opened.deck.slides.length < 2) return false
    // copied as the file has it, so a direction the model does not list stays what it is
    const r = sessionTxn(session, {
      ops: session.opened.deck.slides.flatMap((_, i) =>
        i === slideIndex ? [] : [{ op: 'copyTransition', target: { slide: i }, from: slideIndex }],
      ),
    })
    return r !== null
  })

  ipcMain.handle('slides:get-transition', (e, slideIndex: number) => {
    const session = showDeck(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    return slide ? getSlideTransition(slide) : 'none'
  })

  ipcMain.handle('slides:get-show-timing', (e, slideIndex: number): ShowTiming => {
    const slide = showDeck(e.sender.id)?.opened.deck.slides[slideIndex]
    if (!slide) return { advanceMs: null, narrationIds: [] }
    const narration = new Set(narrationSpids(slide))
    const targets = animTargets(slide)
    const called = mediaCallSpids(slide).flatMap((spid) => targets.get(spid)?.el.id ?? [])
    const { advanceOnClick, ...transition } = getSlideTransitionOptions(slide)
    return {
      advanceOnClick,
      transition,
      ...transitionSound(slide),
      advanceMs: getSlideAdvanceTime(slide),
      narrationIds: slide.elements
        .filter((el) => narration.has(elementSpid(el) ?? -1))
        .map((el) => el.id),
      ...(called.length ? { mediaCallIds: called } : {}),
    }
  })

  ipcMain.handle('slides:get-show-setup', (e) => {
    const session = sessions.get(e.sender.id)
    return session ? readShowSetup(session.opened) : null
  })

  ipcMain.handle('slides:set-show-setup', (e, setup: ShowSetup) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const r = sessionTxn(session, { ops: [{ op: 'setShowSetup', setup }] })
    if (!r) return false
    markMetaDirty(session)
    return true
  })

  ipcMain.handle('slides:get-custom-shows', (e) => {
    const session = sessions.get(e.sender.id)
    return session ? readCustomShows(session.opened) : []
  })

  ipcMain.handle('slides:set-custom-shows', (e, shows: StoredCustomShow[]) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const r = sessionTxn(session, { ops: [{ op: 'setCustomShows', shows }] })
    if (!r) return false
    markMetaDirty(session)
    return true
  })

  // Rehearsal timing save: batch-write each page's auto-advance time (<p:transition advTm>, ms)
  ipcMain.handle('slides:set-advance-times', (e, op: SetAdvanceTimesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const slides = session.opened.deck.slides
    const targets = op.times.filter((t) => slides[t.slideIndex])
    if (targets.length === 0) return false
    const r = sessionTxn(session, {
      ops: targets.map((t) => ({
        op: 'setAdvanceTime',
        target: { slide: t.slideIndex },
        ms: t.ms,
      })),
    })
    return r !== null
  })

  // ── Slide Show > Record: narration per slide plus its advance time, one undo step ──
  ipcMain.handle('slides:save-recording', (e, op: SaveRecordingOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slides = session.opened.deck.slides
    const recorded = op.slides.filter((s) => slides[s.slideIndex])
    if (recorded.length === 0) return null
    const r = sessionTxn(session, {
      ops: recorded.flatMap((s) => [
        {
          op: 'addNarration',
          target: { slide: s.slideIndex },
          bytes: s.wavBase64,
          ext: 'wav',
          durationMs: s.durationMs,
        },
        { op: 'setAdvanceTime', target: { slide: s.slideIndex }, ms: s.advanceMs },
      ]),
    })
    return r ? slides.map((_, i) => rebuildSlide(session, i)) : null
  })

  ipcMain.handle('slides:clear-narration', (e, slideIndexes: number[]) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const slides = session.opened.deck.slides
    const targets = slideIndexes.filter((i) => slides[i] && narrationSpids(slides[i]).length > 0)
    if (targets.length === 0) return null
    const r = sessionTxn(session, {
      ops: targets.map((i) => ({ op: 'clearNarration', target: { slide: i } })),
    })
    return r ? slides.map((_, i) => rebuildSlide(session, i)) : null
  })

  ipcMain.handle('slides:microphone-access', async () => {
    if (process.platform !== 'darwin') return true
    if (systemPreferences.getMediaAccessStatus('microphone') === 'granted') return true
    return systemPreferences.askForMediaAccess('microphone')
  })

  // an effect that names theme colours is played with the deck's own
  const animColorsOf = (
    a: SlideAnimation,
    scheme: Record<string, string> | undefined,
  ): Pick<AnimationItem, 'schemeColors'> => {
    const program = (a.presetXml && parProgram(a.presetXml)) || presetProgram(a.effect, a.variant)
    const schemeColors = program && scheme ? animSchemeColors(program, scheme) : undefined
    return schemeColors ? { schemeColors } : {}
  }

  // ── Shape animations (<p:timing>; the spid <-> temporary element id mapping happens here) ──
  ipcMain.handle('slides:get-animations', (e, slideIndex: number, show?: true): AnimationItem[] => {
    const session = deckRead(e.sender.id, show)
    const slide = session?.opened.deck.slides[slideIndex]
    if (!slide) return []
    const typeLabel: Record<string, string> = {
      text: tm('labelTextBox'),
      shape: tm('labelShape'),
      picture: tm('labelPicture'),
      group: tm('labelGroup'),
      table: tm('labelTable'),
      chart: tm('labelChart'),
      passthrough: tm('labelObject'),
    }
    const out: AnimationItem[] = []
    const scheme = readThemeScheme(session.opened)?.colors
    const render = (alone: Slide): RenderSlide =>
      buildRenderSlide(alone, session.opened.deck.size, {
        fitWidthPx: session.fitWidthPx,
        media: makeMediaResolver(session.opened, slide.path),
        metrics: getFontMetrics(),
        slideNo: slideIndex + 1,
        now: new Date(),
      })
    const animTextOf = (
      a: SlideAnimation,
      { el, groups }: AnimTarget,
    ): Pick<AnimationItem, 'buildUnits' | 'buildSteps' | 'buildBody' | 'textVariants'> => {
      const program = (a.presetXml && parProgram(a.presetXml)) || presetProgram(a.effect, a.variant)
      if (!program) return {}
      const top = groups[0]
      const build = program.build
        ? animBuildOf(slide, el, a.paragraph, program.build.unit, render, top)
        : undefined
      const variants = animTextVariants(
        slide,
        el,
        a.paragraph,
        animTextStyles(program),
        render,
        top,
      )
      return {
        ...(build &&
        (build.units > 1 || (build.units === 1 && (build.body || program.build!.stepMs === 0)))
          ? {
              buildUnits: build.units,
              ...(build.steps !== build.units - 1 ? { buildSteps: build.steps } : {}),
              ...(build.body ? { buildBody: true } : {}),
            }
          : {}),
        ...(variants.length ? { textVariants: variants } : {}),
      }
    }
    const refOf = animRefs(slide, (el) => el.name || typeLabel[el.type] || tm('labelObject'))
    for (const a of getSlideAnimations(slide)) {
      const ref = refOf(a.spid)
      if (!ref) continue // Leftover animations whose target shape was deleted are not echoed back
      const by = a.triggerSpid != null ? refOf(a.triggerSpid) : undefined
      // nothing can start an effect whose trigger shape is gone
      if (a.triggerSpid != null && !by) continue
      const part = ref.target && diagramPartOf(ref.target.el, a.presetXml)
      const sound = animEffectSound(a.presetXml)
      const name = ref.name || tm('labelObject')
      out.push({
        sourceId: ref.id,
        ...(ref.groupId ? { groupId: ref.groupId } : {}),
        ...(part ? { partIds: part.ids } : {}),
        ...(sound ? { sound } : {}),
        targetName: part?.text ? `${name}: ${part.text}` : name,
        effect: a.effect,
        trigger: a.trigger,
        durationMs: a.durationMs,
        delayMs: a.delayMs,
        // a modelled directional effect carries its own direction; a top wipe must not
        // come back to the player as a bare 'wipe' and play bottom-up
        ...(a.direction != null ? { direction: a.direction } : {}),
        ...(a.variant ? { variant: a.variant } : {}),
        ...(a.motionPath != null ? { motionPath: a.motionPath } : {}),
        ...(a.pathPreset != null ? { pathPreset: a.pathPreset } : {}),
        ...(a.pathLocked ? { pathLocked: true } : {}),
        ...(a.paragraph != null ? { paragraph: a.paragraph } : {}),
        ...(a.presetXml != null ? { presetXml: a.presetXml } : {}),
        ...animColorsOf(a, scheme),
        ...(ref.target ? animTextOf(a, ref.target) : {}),
        ...(by
          ? {
              triggerId: by.id,
              ...(by.groupId ? { triggerGroupId: by.groupId } : {}),
              triggerName: by.name || tm('labelObject'),
            }
          : {}),
      })
    }
    return out
  })

  // Pairing keys for Morph transitions: sourceId changes on every reparse, so match across pages by cNvPr id/name
  ipcMain.handle('slides:get-shape-keys', (e, slideIndex: number, show?: true): ShapeKey[] => {
    const session = deckRead(e.sender.id, show)
    const slide = session?.opened.deck.slides[slideIndex]
    if (!slide) return []
    return slide.elements.map((el) => ({
      sourceId: el.id,
      spid: elementSpid(el),
      name: el.name ?? '',
    }))
  })

  ipcMain.handle('slides:set-animations', (e, op: SetAnimationsOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const r = sessionTxn(session, {
      ops: [{ op: 'setAnimations', target: { slide: op.slideIndex }, items: op.items }],
    })
    return r !== null
  })

  ipcMain.handle('slides:set-hidden', (e, op: SetSlideHiddenOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, {
      ops: [{ op: 'setHidden', target: { slide: op.slideIndex }, hidden: op.hidden }],
    })
    return r ? rebuildSlide(session, op.slideIndex) : null
  })

  // ── Section management: presentation.xml surgery, riding on snapshot undo and savePptx ──
  ipcMain.handle('slides:get-sections', (e) => {
    const session = sessions.get(e.sender.id)
    return session ? getSections(session.opened) : []
  })

  // Section shims share one shape: single op, metaDirty, echo the op's section payload back.
  const sectionShim = (e: Electron.IpcMainInvokeEvent, op: Record<string, unknown>) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const r = sessionTxn(session, { ops: [op as Parameters<typeof runTxn>[1]['ops'][0]] })
    if (!r) return null
    markMetaDirty(session)
    return r.records![0]!.after
  }

  ipcMain.handle('slides:set-sections', (e, sections: SectionInfo[]) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    if (!sectionShim(e, { op: 'setSections', sections })) return null
    return getSections(session.opened)
  })

  ipcMain.handle('slides:add-section', (e, op: AddSectionOp) =>
    sectionShim(e, { op: 'addSection', atSlideIndex: op.atSlideIndex, name: op.name }),
  )

  ipcMain.handle('slides:rename-section', (e, op: RenameSectionOp) =>
    sectionShim(e, { op: 'renameSection', id: op.id, name: op.name }),
  )

  ipcMain.handle('slides:remove-section', (e, op: RemoveSectionOp) =>
    sectionShim(e, { op: 'removeSection', id: op.id }),
  )

  // Section header + its slides in one undo step. Slides go highest index first so the
  // numeric targets stay valid as the deck shrinks; the deck keeps at least one slide.
  ipcMain.handle('slides:remove-section-slides', (e, op: RemoveSectionSlidesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const total = session.opened.deck.slides.length
    const { lead, sections } = normalizeSections(getSections(session.opened), total)
    const indices = op.id == null ? lead : sections.find((s) => s.id === op.id)?.slideIndices
    if (!indices || indices.length >= total) return null
    const ops: Parameters<typeof runTxn>[1]['ops'] = [...indices]
      .reverse()
      .map((i) => ({ op: 'deleteSlide', target: { slide: i } }))
    if (op.id != null) ops.push({ op: 'removeSection', id: op.id })
    if (!ops.length) return null
    const r = sessionTxn(session, { ops })
    if (!r) return null
    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      sections: getSections(session.opened),
    }
  })

  // Drag to reorder slides (sldIdLst + deck.slides + section membership)
  ipcMain.handle('slides:move-slide', (e, op: MoveSlideOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const r = sessionTxn(session, {
      ops: [{ op: 'moveSlide', target: { slide: op.fromIndex }, to: op.toIndex }],
    })
    if (!r) return null
    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      sections: getSections(session.opened),
    }
  })

  ipcMain.handle('slides:move-slides', (e, op: MoveSlidesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const steps = planSlideMoves(session.opened.deck.slides.length, op.slideIndexes, op.insertAt)
    if (!steps.length) return null
    const r = sessionTxn(session, {
      ops: steps.map((st) => ({ op: 'moveSlide' as const, target: { slide: st.from }, to: st.to })),
    })
    if (!r) return null
    markMetaDirty(session)
    return {
      ...buildSlideUpdate(session, before),
      sections: getSections(session.opened),
    }
  })

  // Moving a whole section changes slide order (sldIdLst + deck.slides)
  ipcMain.handle('slides:move-section', (e, op: MoveSectionOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = session.opened.deck.slides.map((s) => s.path)
    const sections = sectionShim(e, { op: 'moveSection', id: op.id, dir: op.dir })
    if (!sections) return null
    return {
      ...buildSlideUpdate(session, before),
      sections,
    }
  })

  // ── Speaker notes / comments (archive surgery, riding on snapshot undo and savePptx) ────
  ipcMain.handle('slides:get-notes', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    return session && slide ? getSlideNotes(session.opened.archive, slide.path) : ''
  })

  ipcMain.handle('slides:get-notes-equations', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    return session && slide ? getSlideNotesEquations(session.opened.archive, slide.path) : []
  })

  ipcMain.handle('slides:set-notes', (e, op: SetNotesOp) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    const r = sessionTxn(session, {
      ops: [{ op: 'setNotes', target: { slide: op.slideIndex }, text: op.text }],
    })
    if (r) markMetaDirty(session)
    return r !== null
  })

  ipcMain.handle('slides:get-comments', (e, slideIndex: number) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[slideIndex]
    return session && slide ? getSlideComments(session.opened.archive, slide.path) : []
  })

  ipcMain.handle('slides:add-comment', (e, op: AddCommentOp) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[op.slideIndex]
    if (!session || !slide) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'addComment',
          target: { slide: op.slideIndex },
          author: commentAuthorName(),
          text: op.text,
        },
      ],
    })
    if (!r) return null
    markMetaDirty(session)
    return getSlideComments(session.opened.archive, slide.path)
  })

  ipcMain.handle('slides:delete-comment', (e, op: DeleteCommentOp) => {
    const session = sessions.get(e.sender.id)
    const slide = session?.opened.deck.slides[op.slideIndex]
    if (!session || !slide) return null
    const r = sessionTxn(session, {
      ops: [
        {
          op: 'deleteComment',
          target: { slide: op.slideIndex },
          authorId: op.authorId,
          idx: op.idx,
        },
      ],
    })
    if (!r) return null
    markMetaDirty(session)
    return getSlideComments(session.opened.archive, slide.path)
  })

  // System clipboard while text-editing (menu commands are echoed back by the renderer per context)
  ipcMain.handle('slides:native-clipboard', (e, op: NativeClipboardOp) => {
    if (op === 'cut') e.sender.cut()
    else if (op === 'copy') e.sender.copy()
    else if (op === 'pasteAndMatchStyle') e.sender.pasteAndMatchStyle()
    else e.sender.paste()
  })

  ipcMain.handle('slides:show-character-viewer', () => {
    // a system panel cannot be driven by the e2e suite: it keeps the in-app dialog
    if (process.env.GENOFFICE_E2E === '1') return false
    if (process.platform !== 'darwin' || !app.isEmojiPanelSupported()) return false
    app.showEmojiPanel()
    return true
  })

  ipcMain.handle('slides:history-batch-begin', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    beginHistoryBatch(session)
    return true
  })

  ipcMain.handle('slides:history-batch-end', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const before = endHistoryBatch(session)
    return before ? registerAiSnapshot(session, before) : null
  })

  ipcMain.handle('slides:ai-snapshot-restore', (e, id: number) => {
    const session = sessions.get(e.sender.id)
    if (!session || session.masterEdit || session.historyBatch) return null
    if (!restoreAiSnapshot(session, id)) return null
    keepView(session)
    scheduleDeckBroadcast(session)
    return buildAllRenderSlides(session.opened, session.fitWidthPx)
  })

  // Grid and guides follow the user, not the history: a snapshot from before a
  // guide was added must not take the guide away
  const keepView = (session: Session): void => {
    if (session.view) applyViewSettings(session, session.view)
  }

  ipcMain.handle('slides:undo', (e) => {
    const session = sessions.get(e.sender.id)
    // Undo disabled in master view: the masterEdit.slide model cannot roll back with snapshots (v1 trade-off; undoable after exiting)
    if (!session || session.masterEdit) return null
    settleStaleHistoryBatch(session)
    if (session.undoStack.length === 0) return null
    session.redoStack.push(takeSnapshot(session))
    restoreSnapshot(session, session.undoStack.pop()!)
    keepView(session)
    scheduleHistoryNotify(session)
    scheduleDeckBroadcast(session)
    return buildAllRenderSlides(session.opened, session.fitWidthPx)
  })

  ipcMain.handle('slides:redo', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session || session.masterEdit) return null
    settleStaleHistoryBatch(session)
    if (session.redoStack.length === 0) return null
    session.undoStack.push(takeSnapshot(session))
    restoreSnapshot(session, session.redoStack.pop()!)
    keepView(session)
    scheduleHistoryNotify(session)
    scheduleDeckBroadcast(session)
    return buildAllRenderSlides(session.opened, session.fitWidthPx)
  })

  // live-buffer bridge for the shell versions panel (2026-12-24): the deck
  // model lives in this main process. Stats only need the dirty flag (no
  // serialization on the 1s poll); commit/diff serialize the live deck in
  // memory without touching the file on disk.
  ipcMain.handle('slides:versions-buffer', async (e, purpose: unknown) => {
    const id = e.sender.id
    const session = sessions.get(id)
    if (!session) return { bytes: null, text: null, dirty: false }
    const dirty = slidesIsDirty(id)
    if (purpose !== 'full') return { bytes: null, text: null, dirty }
    try {
      const bytes = await savePptx(session.opened)
      return { bytes, text: null, dirty }
    } catch (err) {
      return { bytes: null, text: null, dirty, error: String(err) }
    }
  })

  ipcMain.handle('slides:is-dirty', (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return false
    return (
      !!session.metaDirty ||
      session.opened.deck.slides.some(
        (s) => s.structureDirty || s.elements.some((el) => el.dirty || el.dirtyTransform),
      )
    )
  })

  ipcMain.handle('slides:save', async (e) => {
    const session = sessions.get(e.sender.id)
    if (!session) return { ok: false, error: 'no file open' }
    // Untitled (new blank file): the first save lands silently in the drafts folder (Save As keeps its dialog)
    if (!session.path) {
      const draftsDir = getDraftsDir()
      if (!existsSync(draftsDir)) mkdirSync(draftsDir, { recursive: true })
      session.path = pickDraftPath(draftsDir, tm('untitledDeck'))
      await pushRecent(session.path)
      slidesOpenedHook?.(e.sender, session.path)
    }
    try {
      const metaRevAtSave = session.metaRev ?? 0
      await writeDeckFile(session.opened, session.path)
      autosaveBackoff.delete(session.path)
      void rm(autosavePathFor(session.path), { force: true }).catch(() => {})
      dropUntitledRecovery(e.sender.id)
      // Bake the saved patches back into the in-memory model (clears dirty, syncs
      // anchor.originalXml with disk) — a full reopen would re-read and unzip the
      // whole package, doubling save latency on large decks. Element ids survive,
      // but the renderer still expects the render tree in the response.
      commitSaved(session.opened)
      if ((session.metaRev ?? 0) === metaRevAtSave) session.metaDirty = false
      return {
        ok: true,
        path: session.path,
        slides: buildAllRenderSlides(session.opened, session.fitWidthPx),
      }
    } catch (err) {
      return { ok: false, error: String(err) }
    }
  })

  ipcMain.handle('slides:save-as', async (e, defaultName: string) => {
    const session = sessions.get(e.sender.id)
    if (!session) return { ok: false, error: 'no file open' }
    const parent = dialogParent()
    const options = {
      defaultPath: saveAsSuggestion(session.path, defaultName),
      filters: [{ name: 'PowerPoint', extensions: ['pptx'] }],
    }
    const r = await showSaveDialogWithMemory(dialog, parent, options, getDraftsDir())
    if (r.canceled || !r.filePath) return { ok: false }
    try {
      const metaRevAtSave = session.metaRev ?? 0
      await writeDeckFile(session.opened, r.filePath)
      session.path = r.filePath
      autosaveBackoff.delete(r.filePath)
      dropUntitledRecovery(e.sender.id)
      await pushRecent(r.filePath)
      syncAttachedPaths(session, r.filePath)
      commitSaved(session.opened)
      if ((session.metaRev ?? 0) === metaRevAtSave) session.metaDirty = false
      return {
        ok: true,
        path: r.filePath,
        slides: buildAllRenderSlides(session.opened, session.fitWidthPx),
      }
    } catch (err) {
      return { ok: false, error: String(err) }
    }
  })

  // ── Export (PDF / images): the renderer renders hi-res PNGs with offscreen Konva; the main process handles dialogs/writing ──

  ipcMain.handle('slides:pick-export-dir', async () => {
    const parent = dialogParent()
    const options = {
      title: tm('dlgPickExportDir'),
      buttonLabel: tm('btnExport'),
      properties: ['openDirectory' as const, 'createDirectory' as const],
    }
    const r = await showOpenDialogWithMemory(dialog, parent, options)
    return r.canceled || !r.filePaths[0] ? null : r.filePaths[0]
  })

  ipcMain.handle(
    'slides:export-images',
    async (_e, op: ExportImagesOp): Promise<ExportImagesResult> => {
      try {
        const ext = op.format === 'jpg' ? 'jpg' : 'png'
        const paths = buildExportImagePaths(op.dir, op.baseName, op.pngsBase64.length, ext)
        for (let i = 0; i < paths.length; i++) {
          await writeFile(paths[i], Buffer.from(op.pngsBase64[i], 'base64'))
        }
        return { ok: true, paths }
      } catch (err) {
        return { ok: false, error: String(err) }
      }
    },
  )

  ipcMain.handle('slides:pick-export-pdf-path', async (_e, defaultName: string) => {
    const parent = dialogParent()
    const options = {
      title: tm('dlgExportPdf'),
      defaultPath: defaultName,
      filters: [{ name: 'PDF', extensions: ['pdf'] }],
    }
    const r = await showSaveDialogWithMemory(dialog, parent, options, getDraftsDir())
    return r.canceled || !r.filePath ? null : r.filePath
  })

  ipcMain.handle('slides:pick-export-video-path', async (_e, defaultName: string) => {
    const options = {
      title: tm('dlgExportVideo'),
      defaultPath: defaultName,
      filters: [{ name: 'MP4', extensions: ['mp4'] }],
    }
    const r = await showSaveDialogWithMemory(dialog, dialogParent(), options, getDraftsDir())
    return r.canceled || !r.filePath ? null : r.filePath
  })
  registerVideoExportIpc(ipcMain)

  ipcMain.handle(
    'slides:save-picture',
    async (_e, op: SavePictureOp): Promise<SavePictureResult> => {
      const options = {
        title: tm('dlgSavePicture'),
        defaultPath: `${op.defaultName}.png`,
        filters: [{ name: 'PNG', extensions: ['png'] }],
      }
      const r = await showSaveDialogWithMemory(dialog, dialogParent(), options, getDraftsDir())
      if (r.canceled || !r.filePath) return { ok: false }
      try {
        await writeFile(r.filePath, Buffer.from(op.pngBase64, 'base64'))
        return { ok: true, path: r.filePath }
      } catch (err) {
        return { ok: false, error: String(err) }
      }
    },
  )

  ipcMain.handle('slides:export-pdf', async (_e, op: ExportPdfOp): Promise<ExportPdfResult> => {
    return exportSlidesPdf({
      ...op,
      // hidden window: without this, throttled timers/rAF stall the
      // PRINT_READY_SCRIPT settle wait (same as the headless export window)
      createWindow: () =>
        new BrowserWindow({
          show: false,
          webPreferences: { sandbox: true, backgroundThrottling: false },
        }),
      openExportedPdf,
    })
  })

  // The driver option groups one queue advertises, for the print dialog's
  // dropdowns (same surface the PDF dialog exposes; genoffice#2347's chain).
  ipcMain.handle('slides:printer-options', async (_e, queue: unknown) => {
    if (typeof queue !== 'string' || !/^[A-Za-z0-9_.+-]{1,128}$/.test(queue)) return []
    const groups = await queryPrinterOptions(queue)
    return groups.filter((g) => DRIVER_OPTION_NAMES.includes(g.name))
  })

  ipcMain.handle('slides:printers', async (e) => {
    const printers = await e.sender.getPrintersAsync()
    return printers.map((p) => ({ name: p.name, displayName: p.displayName || p.name }))
  })

  ipcMain.handle(
    'slides:print',
    async (e, op: PrintSlidesOp): Promise<{ ok: boolean; error?: string }> => {
      // Page assembly is shared with the renderer's print-preview pane (print-html.ts)
      const html = buildPrintDocumentHtml({
        srcs: op.pngsBase64.map((b64) => `data:image/png;base64,${b64}`),
        ratio: op.widthPx / op.heightPx,
        layout: op.layout ?? 'full',
        ...(op.notes ? { notes: op.notes } : {}),
        ...(op.notesMaths ? { notesMaths: op.notesMaths } : {}),
        ...(op.notesFrames ? { notesFrames: op.notesFrames } : {}),
        ...(op.notesTexts ? { notesTexts: op.notesTexts } : {}),
        ...(op.handoutTexts ? { handoutTexts: op.handoutTexts } : {}),
        ...(op.orientation ? { orientation: op.orientation } : {}),
        ...(op.frame ? { frame: true } : {}),
        ...(op.numbers ? { numbers: op.numbers } : {}),
        ...(op.outline ? { outline: op.outline } : {}),
      })
      const owner = hostWindowFor(e.sender) ?? dialogParent()
      const buildWindow = (visibleDialog: boolean) =>
        new BrowserWindow({
          show: false,
          ...(owner && !owner.isDestroyed() ? { parent: owner } : {}),
          // Windows attaches the native dialog to the printed window: only the
          // system-dialog route needs it visible and sized
          ...(process.platform === 'win32' && visibleDialog
            ? {
                width: 900,
                height: 700,
                autoHideMenuBar: true,
                closable: false,
                skipTaskbar: true,
              }
            : {}),
          webPreferences: { sandbox: true },
        })
      const paperIn = printPageSizeIn(op.layout ?? 'full', op.orientation, op.widthPx / op.heightPx)
      const landscape = paperIn.width > paperIn.height
      const paperOptions = {
        landscape,
        pageSize: {
          width: Math.round(Math.min(paperIn.width, paperIn.height) * 25_400),
          height: Math.round(Math.max(paperIn.width, paperIn.height) * 25_400),
        },
      }
      const opts = printJobOptions(op.job)
      if (opts.silent) {
        const win = buildWindow(false)
        let tempDir: string | null = null
        try {
          tempDir = (await loadPrintHtml(win, html, 'slides.html', 'genoffice-slides-print-'))
            .tempDir
          if (process.platform === 'darwin') {
            // Chromium's silent print can drop a job outright on macOS — no
            // queue entry, no callback error (genoffice#2347). Bake the sheets
            // at the layout's own paper and spool through lp instead.
            const printed = await win.webContents.printToPDF(
              printToPdfOptionsFor({
                marginsIn: { top: 0, bottom: 0, left: 0, right: 0 },
                widthIn: paperIn.width,
                heightIn: paperIn.height,
              }),
            )
            return printPdfViaCups(printed, opts)
          }
          const result = await new Promise<{ success: boolean; failureReason: string }>(
            (resolve) => {
              win.webContents.print(
                { ...opts, ...paperOptions, printBackground: true },
                (success, failureReason) => resolve({ success, failureReason }),
              )
            },
          )
          return printOutcome(result.success, result.failureReason, true)
        } catch (err) {
          return { ok: false, error: err instanceof Error ? err.message : String(err) }
        } finally {
          if (tempDir) await rm(tempDir, { recursive: true, force: true })
          if (!win.isDestroyed()) win.destroy()
        }
      }
      const win = buildWindow(true)
      return printSlidesHtml(html, win, process.platform, paperOptions)
    },
  )

  ipcMain.handle('slides:recent', () => readRecent())

  // ---- headless export mode (--headless-export) ----

  ipcMain.handle('slides:consume-headless-export', (e): string | null => {
    const target = headlessExportTargets.get(e.sender.id) ?? null
    headlessExportTargets.delete(e.sender.id)
    return target
  })

  ipcMain.on('slides:headless-export-done', (e, result: unknown) => {
    const settle = headlessExportWaiters.get(e.sender.id)
    if (!settle) return
    headlessExportWaiters.delete(e.sender.id)
    const state = result as { ok?: unknown; error?: unknown } | null
    settle({
      ok: state?.ok === true,
      ...(typeof state?.error === 'string' ? { error: state.error } : {}),
    })
  })

  // ── Show fullscreen: macOS native fullscreen is an animated Space transition, so
  // the slideshow would render windowed for ~1s mid-flight. Instead one call covers
  // everything while the show's black root hides the relayout: the tab view bleeds
  // over the tab strip (shell hook) and the window snaps via simpleFullScreen (same
  // trick as the audience window in presenter-show.ts). The renderer skips HTML
  // fullscreen on macOS entirely. Snap is skipped when the user already fullscreened
  // the window into its own Space; Windows/Linux keep HTML fullscreen (instant there)
  // and only need the bleed. Release is debounced: React strict-mode remounts and
  // presenter→show handoffs flip off→on within a tick, and honoring the off
  // immediately makes the window visibly bounce. ──
  let showFsRelease: ReturnType<typeof setTimeout> | null = null
  ipcMain.handle('slides:show-fullscreen', (e, on: boolean) => {
    // a detached editor window fullscreens itself, never the shell behind it
    const win = hostWindowFor(e.sender)
    if (!win || win.isDestroyed()) return
    const wc = e.sender
    if (showFsRelease) {
      clearTimeout(showFsRelease)
      showFsRelease = null
    }
    if (on) {
      showChrome.setBleed?.(wc, true)
      if (process.platform === 'darwin' && !win.isFullScreen()) {
        win.setFullScreenable(false)
        if (!win.isSimpleFullScreen()) win.setSimpleFullScreen(true)
      }
      // The snap can leave the window's first responder on the shell chrome view, so
      // keys land in the tab-strip renderer (Esc dead until a click on the show).
      // win.focus() must NOT be used here — it focuses the shell renderer itself.
      // Focus the tab's webContents now and once more on the next tick (the snap's
      // responder change lands async). HTML fullscreen used to do this implicitly.
      wc.focus()
      setTimeout(() => {
        if (!wc.isDestroyed()) wc.focus()
      }, 50)
    } else {
      showFsRelease = setTimeout(() => {
        showFsRelease = null
        if (!wc.isDestroyed()) showChrome.setBleed?.(wc, false)
        if (win.isDestroyed()) return
        if (process.platform === 'darwin') {
          if (win.isSimpleFullScreen()) win.setSimpleFullScreen(false)
          win.setFullScreenable(true)
        }
      }, 150)
    }
  })

  // ── Chat attachments (slides:files-*) ──
  registerAttachmentIpc()

  // ── Presenter-view multi-screen show (registered inside registerSlidesIpc: shell
  // aggregate mode only calls this function) ──
  registerPresenterIpc()

  registerSlidesOnlyAiIpc()
}

// ── project-store IPC (standalone mode) ───────────────────────────────────
// In shell mode docs-main.registerProjectIpc registers these centrally (idempotent guard,
// registers once). Slides standalone calls this function.

let slidesProjectStore: ProjectStore | null = null
let slidesProjectIpcRegistered = false

function getSlidesProjectStore(): ProjectStore {
  if (!slidesProjectStore) slidesProjectStore = new ProjectStore(app.getPath('userData'))
  return slidesProjectStore
}

export function registerProjectIpc(): void {
  if (slidesProjectIpcRegistered) return
  slidesProjectIpcRegistered = true

  ipcMain.handle(
    'project:resolveChat',
    (_event, args: { filePath: string | null; tempChatId?: string }) => {
      const store = getSlidesProjectStore()
      store.ensureDefaultProject()
      if (!args.filePath) {
        return { projectId: 'default', chatId: args.tempChatId ?? `unsaved-${Date.now()}` }
      }
      return store.resolveChatForFile(args.filePath)
    },
  )

  ipcMain.handle(
    'project:appendChat',
    (
      _event,
      args: {
        projectId: string
        chatId: string
        role: 'user' | 'assistant'
        text: string
        tools?: Array<{
          name: string
          summary: string
          isError?: boolean
          input?: string
          output?: string
        }>
        attachments?: Array<{ name: string; path?: string; ext?: string; sizeBytes?: number }>
        scope?: { label: string; text?: string }
      },
    ) => {
      if (args.role !== 'user' && args.role !== 'assistant') {
        throw new Error(`Invalid chat role: ${String(args.role)}`)
      }
      if (typeof args.text !== 'string' || args.text.length > 200_000) {
        throw new Error('Invalid chat text: must be a string up to 200000 chars')
      }
      if (args.tools && !Array.isArray(args.tools)) throw new Error('Invalid chat tools')
      if (args.attachments && !Array.isArray(args.attachments)) {
        throw new Error('Invalid chat attachments')
      }
      const msg: Parameters<ProjectStore['appendChatMessage']>[2] = {
        role: args.role,
        text: args.text,
      }
      if (args.tools) msg.tools = args.tools
      if (args.attachments) msg.attachments = args.attachments
      if (args.scope) msg.scope = args.scope

      getSlidesProjectStore().appendChatMessage(args.projectId, args.chatId, msg)
    },
  )

  ipcMain.handle(
    'project:loadChat',
    (_event, args: { projectId: string; chatId: string; limit?: number }) => {
      return getSlidesProjectStore().loadChat(args.projectId, args.chatId, args.limit ?? 200)
    },
  )

  ipcMain.handle(
    'project:rebindChat',
    (
      _event,
      args: { projectId: string; tempChatId: string; newChatId?: string; newFilePath?: string },
    ) => {
      const store = getSlidesProjectStore()
      if (args.newFilePath) {
        return store.rebindChatToFile(args.projectId, args.tempChatId, args.newFilePath)
      }
      if (args.newChatId) store.rebindChat(args.projectId, args.tempChatId, args.newChatId)
      return { projectId: args.projectId, chatId: args.newChatId ?? args.tempChatId }
    },
  )
}

/** hidden export windows: webContents id -> the PDF path the renderer must write */
const headlessExportTargets = new Map<number, string>()
/** settled by 'slides:headless-export-done' (or by the renderer dying) */
const headlessExportWaiters = new Map<number, (result: HeadlessSlidesReport) => void>()

interface HeadlessSlidesReport {
  ok: boolean
  error?: string
}

/**
 * Render `input` to `outPath` with no visible window: a hidden slides
 * renderer opens the deck through the normal pending-open queue, rasterizes
 * every visible page offscreen exactly as the File menu export does, and
 * hands the PNGs to the same hidden print window (main/pdf-export.ts).
 */
export async function exportSlidesPdfHeadless(
  input: string,
  outPath: string,
  timeoutMs = 300_000,
): Promise<void> {
  registerSlidesIpc()
  const win = new BrowserWindow({
    show: false,
    width: 1280,
    height: 840,
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      backgroundThrottling: false,
    },
  })
  const wcId = win.webContents.id
  trackSlidesWebContents(win.webContents)
  pendingByWc.set(wcId, input)
  headlessExportTargets.set(wcId, outPath)
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    const report = await new Promise<HeadlessSlidesReport>((resolve) => {
      headlessExportWaiters.set(wcId, resolve)
      win.webContents.on('render-process-gone', (_event, details) =>
        resolve({ ok: false, error: `slides renderer stopped (${details.reason})` }),
      )
      timer = setTimeout(
        () => resolve({ ok: false, error: `slides export timed out after ${timeoutMs}ms` }),
        timeoutMs,
      )
      void win.webContents.loadURL(rendererUrl(runtime.rendererDevUrl, 'slides'))
    })
    if (!report.ok) throw new Error(report.error ?? 'slides export failed')
  } finally {
    if (timer) clearTimeout(timer)
    headlessExportWaiters.delete(wcId)
    headlessExportTargets.delete(wcId)
    pendingByWc.delete(wcId)
    if (!win.isDestroyed()) win.destroy()
  }
}

export function createSlidesWindow(openPath?: string | null): BrowserWindow {
  const win = new BrowserWindow({
    width: 1280,
    height: 840,
    title: 'GenOffice Slides',
    ...(process.platform === 'darwin'
      ? { titleBarStyle: 'hiddenInset' as const }
      : {
          titleBarStyle: 'hidden' as const,
          titleBarOverlay: { color: '#ffffff', symbolColor: '#444444', height: 40 },
        }),
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  trackSlidesWebContents(win.webContents)
  standaloneWindows.set(win.webContents.id, win)
  const standaloneWcId = win.webContents.id
  win.on('closed', () => standaloneWindows.delete(standaloneWcId))
  // The focused window owns the process-global menu-command target and the app
  // menu (the shell's tab manager re-claims both on its own window's focus)
  win.on('focus', () => {
    setActiveSlidesWebContents(win.webContents)
    installSlidesMenu()
  })
  // Titles are owned by the main process (initial file name, Save As updates);
  // the renderer's static <title> must not overwrite them
  win.on('page-title-updated', (event) => event.preventDefault())
  // Close guard for standalone-window mode (tab mode runs the same flow via the shell's tab-manager/window-close path)
  win.on('close', (event) => {
    if (!slidesIsDirty(win.webContents.id)) return
    event.preventDefault()
    void requestSlidesClose(win.webContents, win).then((proceed) => {
      // destroy() exits bypassing this handler (close() would re-enter the guard)
      if (proceed && !win.isDestroyed()) win.destroy()
    })
  })

  void win.loadURL(rendererUrl(runtime.rendererDevUrl, 'slides'))

  if (openPath) {
    win.setTitle(basename(openPath))
    // The launch file is still queued and the renderer opens it when it mounts
    // (consume-pending-open). Opening it here as well parses it twice: the two
    // results reach the renderer in either order, and the one it keeps may not
    // be the session's, so every edit addressed by element id silently fails.
    if (openPath !== pendingOpenPath) {
      win.webContents.once('did-finish-load', async () => {
        try {
          const result = await openAndBuild(win.webContents, openPath, 1280)
          win.webContents.send('slides:opened', result)
        } catch {
          /* ignore */
        }
      })
    }
  }
  return win
}

/** per-webContents background setter: opaque white while (re)loading, flipped
 * to transparent by consume-pending-open once the renderer has mounted, so the
 * vibrancy hole never shows the raw desktop behind an unpainted page */
const vibFlip = new Map<number, (color: string) => void>()

function armVibrancy(view: WebContentsView): void {
  if (process.platform !== 'darwin') return
  const setColor = (c: string) => view.setBackgroundColor(c)
  setColor('#ffffff')
  // view.webContents becomes undefined after destroy, so grab the id beforehand
  const wcId = view.webContents.id
  vibFlip.set(wcId, setColor)
  view.webContents.on('did-start-loading', () => setColor('#ffffff'))
  view.webContents.once('destroyed', () => vibFlip.delete(wcId))
}

/** Tab version of createSlidesWindow: same runtime/IPC, hosted in the shell's WebContentsView */
export function createSlidesView(openPath?: string | null): WebContentsView {
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  registerSlidesIpc()
  trackSlidesWebContents(view.webContents)
  armVibrancy(view)
  // The renderer calls consumePendingOpen on mount; use that to avoid a did-finish-load timing race
  if (openPath && existsSync(openPath)) pendingByWc.set(view.webContents.id, openPath)
  // mode=tab: the shell's tab strip owns the traffic lights / caption buttons,
  // so the ribbon must not reserve space for them
  void view.webContents.loadURL(rendererUrl(runtime.rendererDevUrl, 'slides', { mode: 'tab' }))
  return view
}

/** Items the shell injects into the File menu (e.g. Back to Home) */
let extraFileMenuItems: Electron.MenuItemConstructorOptions[] = []
export function setSlidesExtraFileMenuItems(items: Electron.MenuItemConstructorOptions[]): void {
  extraFileMenuItems = items
}

/** Tab mode: Cmd+W closes the current tab rather than the whole shell window */
let newDeckHook: (() => void) | null = null
/** the shell opens a new deck in a tab; a standalone window opens another window */
export function setSlidesNewDeckHook(fn: (() => void) | null): void {
  newDeckHook = fn
}

let closeActiveTabHook: (() => void) | null = null
export function setSlidesCloseTabHook(fn: (() => void) | null): void {
  closeActiveTabHook = fn
}

/** the toggles each tab last reported; a build reads the active tab's, a report from it patches the live menu */
const commandStateByWc = new Map<number, CommandMenuState>()

function menuTarget(): WebContents | undefined {
  return windowRefs.activeWebContents ?? BrowserWindow.getFocusedWindow()?.webContents
}

ipcMain.on('slides:command-state', (event, value: unknown) => {
  const id = event.sender.id
  if (!commandStateByWc.has(id)) event.sender.once('destroyed', () => commandStateByWc.delete(id))
  const next = toCommandMenuState(value)
  commandStateByWc.set(id, next)
  if (id !== menuTarget()?.id) return
  const menu = Menu.getApplicationMenu()
  if (!menu) return
  applyMenuChecks(menu, TOGGLE_COMMANDS, next)
  applyMenuEnabled(menu.items, next)
})

const TOGGLE_COMMANDS = (Object.keys(COMMANDS) as CommandId[]).filter(
  (id) => (COMMANDS[id] as CommandDef).toggle,
)

export function buildSlidesMenu(): Menu {
  // viaKey: the item's chord rather than a click on it, where the renderer treats the two apart
  const send = (cmd: CommandId, payload?: string, viaKey?: boolean) =>
    menuTarget()?.send('slides:menu', cmd, payload, viaKey)
  const isMac = process.platform === 'darwin'
  const labels = appMenuLabels(getUiLang())
  const appMenu = appMenuTemplate(process.platform, labels, {
    appLabel: app.name,
    extra: [settingsMenuItem(labels)],
  })
  const hostLabels: Record<string, string> = {
    menuWindow: labels.window,
    menuSelectAll: labels.selectAll,
    menuNameWithAi: labels.nameWithAi,
  }
  const text = (key: string): string =>
    hostLabels[key] ?? (isMenuStringKey(key) ? tMenu(key) : tm(key as Parameters<typeof tm>[0]))
  const reported = (): CommandMenuState | undefined => {
    const id = menuTarget()?.id
    return id !== undefined ? commandStateByWc.get(id) : undefined
  }
  const checked = reported()?.checked
  const commandItem = (
    id: CommandId,
    label: string,
    payload?: string,
  ): Electron.MenuItemConstructorOptions => {
    const def: CommandDef = COMMANDS[id]
    const accelerator = payload === undefined ? acceleratorFor(id, isMac) : undefined
    return {
      label,
      ...(accelerator ? { accelerator } : {}),
      id: menuItemId(id, payload),
      enabled: !isMenuItemDisabled(reported(), id, payload),
      ...(def.toggle ? { type: 'checkbox' as const, checked: !!checked?.includes(id) } : {}),
      click: (item, _window, event) => {
        if (def.toggle) restoreMenuCheck(item, id, reported())
        send(id, payload, clickedByAccelerator(event))
      },
    }
  }
  const recent = readSlidesRecentFiles()
    .filter((p) => existsSync(p))
    .slice(0, 10)
  const slots: Record<MenuSlot, Electron.MenuItemConstructorOptions[]> = {
    'new-presentation': [
      {
        label: tMenu('menuNewPresentation'),
        ...(isMac ? { accelerator: 'Cmd+N' } : {}),
        click: () => (newDeckHook ? newDeckHook() : createSlidesWindow()),
      },
    ],
    'open-recent': [
      {
        id: OPEN_RECENT_MENU_ID,
        label: tMenu('menuOpenRecent'),
        submenu:
          recent.length > 0
            ? recent.map((p) => ({
                label: basename(p),
                toolTip: p,
                // picked from the user's own recent list: the renderer may open it
                click: () => {
                  const wc = menuTarget()
                  if (wc) sharedPathGrants().grant(wc.id, [p])
                  send('open-recent', p)
                },
              }))
            : [{ label: tMenu('menuNoRecent'), enabled: false }],
      },
    ],
    'open-new-window': [
      {
        // Detached second editor window on the same saved file: it attaches to
        // the shared session (openAndBuild), so both windows co-edit live
        label: tm('menuOpenNewWindow'),
        click: () => {
          const wc = menuTarget()
          const path = wc ? sessions.get(wc.id)?.path : undefined
          if (path) createSlidesWindow(path)
        },
      },
    ],
    'extra-file-items':
      extraFileMenuItems.length > 0 ? [{ type: 'separator' }, ...extraFileMenuItems] : [],
    // ⌘W / Ctrl+W closes the presentation, as in PowerPoint on both platforms
    // (Ctrl+F4 too: tab-keys.ts in the shell)
    close: [
      closeActiveTabHook
        ? {
            label: tm('menuClose'),
            accelerator: 'CmdOrCtrl+W',
            click: () => closeActiveTabHook?.(),
          }
        : { role: 'close', label: tm('menuClose') },
    ],
    settings: [{ type: 'separator' }, settingsMenuItem(labels)],
    'dev-tools': [{ type: 'separator' }, toggleDevToolsItem(labels)],
    // macOS keeps its own Minimize / Zoom / Bring All to Front; Windows has no Zoom or Front
    'window-items': isMac
      ? [{ role: 'minimize', label: labels.minimize }, { role: 'zoom' }, { role: 'front' }]
      : [{ label: labels.minimize, click: (_item, win) => win?.minimize() }],
  }
  const build = (nodes: readonly MenuNode[]): Electron.MenuItemConstructorOptions[] =>
    nodes.flatMap((node): Electron.MenuItemConstructorOptions[] => {
      if (node === '---') return [{ type: 'separator' }]
      if (typeof node === 'string')
        return [commandItem(node, text((COMMANDS[node] as CommandDef).menuKey ?? node))]
      if ('slot' in node) return slots[node.slot]
      if ('submenu' in node) return [{ label: text(node.submenu), submenu: build(node.items) }]
      if ('role' in node) return [{ role: node.role, label: text(node.label) }]
      return [commandItem(node.cmd, text(node.label), node.payload)]
    })
  const tops: readonly MenuTop[] = MENU_LAYOUT
  const template: Electron.MenuItemConstructorOptions[] = [
    ...(appMenu ? [appMenu] : []),
    ...tops.map((top) => ({
      label: text(top.label),
      ...(top.role ? { role: top.role } : {}),
      submenu: build(top.items),
    })),
    helpMenuTemplate(labels),
  ]
  const menu = Menu.buildFromTemplate(template)
  applyMenuEnabled(menu.items, reported())
  return menu
}

export function installSlidesMenu(): void {
  Menu.setApplicationMenu(buildSlidesMenu())
}

/**
 * Attach a proxy to the main process's global fetch. Environment variables take priority;
 * otherwise, after app ready, read the system proxy via session.resolveProxy() (the critical
 * path for packaged builds launched by double-click).
 */
async function applyMainProcessProxy(): Promise<void> {
  const setDispatcher = async (proxyUrl: string) => {
    // spawned gsk CLI children do their own fetch and never see the
    // dispatcher below — forward the proxy to them via env
    setGskProxyUrl(proxyUrl)
    try {
      const { setGlobalDispatcher } = await import('undici')
      // loopback stays direct: a Custom provider on 127.0.0.1 must not ride
      // the proxy as an absolute-form request (genoffice#2084)
      setGlobalDispatcher(await createMainProcessProxyDispatcher(proxyUrl))
      // strip user:pass credentials before logging
      console.log('[proxy] main-process fetch via', proxyUrl.replace(/\/\/[^@/]*@/, '//***@'))
    } catch (e) {
      console.warn('[proxy] failed to set proxy dispatcher:', e)
    }
  }
  const envProxy =
    process.env.HTTPS_PROXY ||
    process.env.https_proxy ||
    process.env.HTTP_PROXY ||
    process.env.http_proxy ||
    process.env.ALL_PROXY ||
    process.env.all_proxy
  if (envProxy) {
    await setDispatcher(envProxy)
    return
  }
  // No environment variables: read the system proxy (requires app ready)
  try {
    await app.whenReady()
    // PAC/rule proxies answer per-host: probe the host the login flow, the
    // Genspark LLM proxy and the gsk CLI actually target
    const resolved = await electronSession.defaultSession.resolveProxy('https://www.genspark.ai/')
    // resolveProxy returns strings like "PROXY 127.0.0.1:1087" or "DIRECT"
    const m = /PROXY\s+([^;]+)/i.exec(resolved || '')
    if (m) {
      await setDispatcher(`http://${m[1].trim()}`)
    } else {
      console.log('[proxy] system proxy = DIRECT, no dispatcher set')
    }
  } catch (e) {
    console.warn('[proxy] resolveProxy failed:', e)
  }
}

export function startSlidesStandalone(): void {
  registerRendererScheme()
  installNavigationGuard(app)
  installContextMenu(app, () => contextMenuLabels(getUiLang()))
  // Optional debug switch: enable CDP only in dev with SLIDES_CDP_PORT explicitly set (for
  // automated testing/troubleshooting); packaged builds (isPackaged) are unaffected.
  if (!app.isPackaged && process.env.SLIDES_CDP_PORT) {
    app.commandLine.appendSwitch('remote-debugging-port', process.env.SLIDES_CDP_PORT)
    app.commandLine.appendSwitch('remote-allow-origins', '*')
  }
  // GENOFFICE_USER_DATA: test drivers point this at a scratch dir so automated
  // instances get their own userData AND single-instance lock (the lock is scoped
  // to userData), allowing parallel instances alongside a normal dev run.
  if (!app.isPackaged && process.env.GENOFFICE_USER_DATA) {
    app.setPath('userData', process.env.GENOFFICE_USER_DATA)
  }
  // The main process's Node fetch (undici) does not use the system proxy by default, so access
  // from mainland China to overseas LLM APIs like api.anthropic.com hits ETIMEDOUT on direct
  // connections. Route the global dispatcher through the proxy; the renderer (Chromium) uses
  // the system proxy on its own and is unaffected. Prefer environment variables (terminal
  // launches); packaged builds launched by double-click don't inherit terminal environment
  // variables, so fall back to Electron session.resolveProxy() reading the system proxy
  // settings.
  void applyMainProcessProxy()
  if (!app.requestSingleInstanceLock()) {
    app.quit()
    return
  }

  app.on('open-file', (event, path) => {
    event.preventDefault()
    if (app.isReady()) {
      const win = BrowserWindow.getAllWindows()[0]
      if (win) {
        openAndBuild(win.webContents, path, 1280).then((r) =>
          win.webContents.send('slides:opened', r),
        )
        win.focus()
      } else createSlidesWindow(path)
    } else pendingOpenPath = path
  })

  const argPath = process.argv.find((a) => a.toLowerCase().endsWith('.pptx'))
  if (argPath && existsSync(argPath)) pendingOpenPath = argPath

  app.whenReady().then(async () => {
    installRendererProtocol({ slides: join(__dirname, '../renderer') })
    setUiLang(normalizeLang(process.env.GENOFFICE_LANG ?? app.getLocale()))
    registerSlidesIpc()
    registerAiIpc()
    registerProjectIpc()
    Menu.setApplicationMenu(buildSlidesMenu())
    const win = createSlidesWindow(pendingOpenPath)
    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createSlidesWindow()
    })

    // Test-only: with SLIDES_SMOKE_SHOT=/path, take a screenshot after loading and quit
    if (!app.isPackaged && process.env.SLIDES_SMOKE_SHOT) {
      win.webContents.once('did-finish-load', async () => {
        await new Promise((r) => setTimeout(r, 1800))
        try {
          const info = await win.webContents.executeJavaScript(
            `({ thumbs: document.querySelectorAll('.thumb').length,` +
              ` canvases: document.querySelectorAll('canvas').length,` +
              ` empty: !!document.querySelector('.empty') })`,
          )

          console.log('SMOKE_INFO=' + JSON.stringify(info))
          const png = await win.webContents.capturePage()
          const { writeFileSync } = await import('node:fs')
          writeFileSync(process.env.SLIDES_SMOKE_SHOT!, png.toPNG())

          console.log('SMOKE_SHOT_OK')
        } catch (e) {
          console.error('SMOKE_ERR', e)
        }
        app.quit()
      })
    }
  })

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit()
  })
}
